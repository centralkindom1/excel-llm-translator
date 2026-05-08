Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Translation Cache
Private pCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim barName As Variant

    ' Add to Cell, Row, and Column menus
    bars = Array("Cell", "Row", "Column")

    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Delete if already exists
        On Error Resume Next
        ContextMenu.Controls("Qwen 翻译").Delete
        ContextMenu.Controls("清空翻译缓存").Delete
        On Error GoTo 0

        ' Add Translate Menu
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Menu
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh icon
        End With
    Next barName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    bars = Array("Cell", "Row", "Column")
    On Error Resume Next
    For Each barName In bars
        Application.CommandBars(barName).Controls("Qwen 翻译").Delete
        Application.CommandBars(barName).Controls("清空翻译缓存").Delete
    Next barName
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' User Defined Function for Excel Formula
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Invalid input"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim processed As Long
    Dim prevCalc As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells in used range to avoid millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0
    processed = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False And IsError(cell.Value) = False Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" Then
                    cell.Value = translatedText
                    processed = processed + 1
                ElseIf Not skipErrors Then
                    If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否继续并忽略后续错误？", vbYesNo + vbExclamation) = vbNo Then
                        GoTo CleanUp
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = prevCalc
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If processed > 0 Or count > 0 Then
        MsgBox "翻译完成！已处理 " & processed & " / " & count & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic with Cache Support
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialization of cache
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If pCache.Exists(text) Then
        CallQwenAPI = pCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim errMsg As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        errMsg = "请在 QwenTranslator 模块中设置您的 API_KEY"
        If Not SilentMode Then MsgBox errMsg, vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8 bytes (clean)
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                pCache.Item(text) = CallQwenAPI
            Else
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: choices 缺失", vbCritical
            CallQwenAPI = ""
        End If
    Else
        errMsg = "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox errMsg, vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    errMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode characters using \uXXXX format and escapes control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        ' Handle surrogate pairs if necessary, but AscW is usually enough for Basic Multilingual Plane
        ' In VBA, AscW returns a signed 16-bit integer (-32768 to 32767)
        If code < 0 Then code = code + 65536

        Select Case code
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(code)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Removes BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte
    Dim cleanBytes() As Byte
    Dim i As Long

    If str = "" Then
        StringToUTF8Bytes = bytes
        Exit Function
    End If

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    bytes = stream.Read
    stream.Close

    ' Check for UTF-8 BOM (EF BB BF) and strip it
    ' VBA arrays returned from stream.Read are 0-based
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ReDim cleanBytes(UBound(bytes) - 3)
            For i = 0 To UBound(cleanBytes)
                cleanBytes(i) = bytes(i + 3)
            Next i
            StringToUTF8Bytes = cleanBytes
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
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
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
