Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Bidirectional translation (English <-> Chinese)
' ==========================================================

Option Explicit

' Configuration
' Note: Protected API Key as requested by user.
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache to store translation results during a session
Private TranslationCache As Object

' Add to right-click menu (Cell, Row, Column)
Public Sub AddToContextMenu()
    Call RemoveFromContextMenu

    Dim BarNames As Variant
    Dim i As Integer
    BarNames = Array("Cell", "Row", "Column")

    Dim ContextMenu As Object
    Dim MyMenu As Object
    Dim ClearBtn As Object

    For i = LBound(BarNames) To UBound(BarNames)
        Set ContextMenu = Application.CommandBars(BarNames(i))

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set ClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With ClearBtn
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim i As Integer
    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(BarNames) To UBound(BarNames)
        Application.CommandBars(BarNames(i)).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarNames(i)).Controls("清空翻译缓存").Delete
    Next i
    On Error GoTo 0
End Sub

' Clear the session cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空", 64 ' vbInformation
End Sub

' User Defined Function (UDF) for use in formulas: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "[错误值]"
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(cleanText) Then
        QWEN_TRANSLATE = TranslationCache(cleanText)
        Exit Function
    End If

    ' Call API (Silent Mode for UDF)
    Dim result As String
    result = CallQwenAPI(cleanText, True)

    If result <> "" Then
        TranslationCache(cleanText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "[翻译失败]"
    End If
End Function

' Main entry point for selection translation (Batch Mode)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skippedErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the used range
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", 33) = 2 Then ' vbYesNo + vbQuestion = 33, vbNo = 2
            Exit Sub
        End If
    End If

    Application.Cursor = 2 ' xlWait
    Application.Calculation = -4135 ' xlCalculationManual
    count = 0
    skippedErrors = False

    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    For Each cell In targetRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                ' Check Cache
                If TranslationCache.Exists(sourceText) Then
                    translatedText = TranslationCache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, True)
                    If translatedText <> "" Then TranslationCache(sourceText) = translatedText
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skippedErrors Then
                    If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误？", 36) = 7 Then ' vbYesNo + vbQuestion = 36, vbNo = 7
                        Exit For
                    Else
                        skippedErrors = True
                    End If
                End If
            End If
        End If
    Next cell

    Application.Calculation = -4105 ' xlCalculationAutomatic
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", 64 ' vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", 16 ' vbCritical
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt defines the translation behavior
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    ' 0 = use default, 60s for connect, 30s for send, 120s for receive
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        ' Extract content from choices
        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", 16
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices 节点", 16
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & _
                   UTF8BytesToString(http.ResponseBody), 16
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "网络或系统错误: " & Err.Description, 16
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters correctly for Excel 2007
Private Function JsonEscape(ByVal text As String) As String
    Dim i As Long
    Dim charCode As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(text)
        char = Mid(text, i, 1)
        charCode = AscW(char)

        Select Case charCode
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 47: res = res & "\/"  ' Forward slash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case Is < 32, Is > 127
                ' Escape Unicode and control characters as \uXXXX
                Dim hexVal As String
                ' Handle negative values from AscW for certain Unicode chars
                Dim val As Long
                val = charCode
                If val < 0 Then val = val + 65536
                hexVal = Hex(val)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Specifically handles ADODB.Stream and strips UTF-8 BOM
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream adds a 3-byte BOM (EF BB BF) for UTF-8
    ' We skip it to provide a clean JSON payload
    stream.Position = 3
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then Exit Function

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    UTF8BytesToString = stream.ReadText
    stream.Close
End Function

' Auto-run procedures
Sub Auto_Open()
    On Error Resume Next
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    On Error Resume Next
    Call RemoveFromContextMenu
End Sub
