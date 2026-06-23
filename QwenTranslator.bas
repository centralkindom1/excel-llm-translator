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
Private TranslationCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim barNames As Variant
    Dim barName As Variant

    ' Remove existing first
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column context menus
    barNames = Array("Cell", "Row", "Column")

    For Each barName In barNames
        Set ContextMenu = Application.CommandBars(barName)

        ' Add Translation button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next barName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim barNames As Variant
    Dim barName As Variant
    Dim ctrl As CommandBarControl
    Dim i As Integer

    barNames = Array("Cell", "Row", "Column")
    On Error Resume Next
    For Each barName In barNames
        ' We loop backwards to safely delete multiple items if they exist
        For i = Application.CommandBars(barName).Controls.Count To 1 Step -1
            Set ctrl = Application.CommandBars(barName).Controls(i)
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next i
    Next barName
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for cell formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim processed As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process used range within selection
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp

    ' Save current state
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    skipErrors = False
    processed = 0

    For Each cell In targetRange
        ' Only translate cells with text and not pure numbers/errors
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                processed = processed + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processed & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误？", vbYesNoCancel + vbExclamation) = vbNo Then
                        ' Continue showing errors
                    ElseIf vbCancel Then
                        GoTo CleanUp
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = -4143 ' xlDefault
    Application.Calculation = oldCalculation
    Application.StatusBar = False

    If Err.Number <> 0 Then
        MsgBox "发生错误: " & Err.Description, vbCritical
    ElseIf processed > 0 Then
        MsgBox "翻译完成！已处理 " & processed & " 个文本单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialization of Cache
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache first
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: resolve, connect, send, receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Use ResponseBody with custom decoder to handle UTF-8 properly
        responseText = UTF8BytesToString(http.ResponseBody)

        ' Parse JSON response
        Set json = JsonConverter.ParseJson(responseText)

        ' Validate response structure
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Store in cache
                TranslationCache.Add text, result
                CallQwenAPI = result
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
        CallQwenAPI = ""
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Robust JSON String Escaping
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"   ' backslash
            Case 47: res = res & "\/"   ' forward slash
            Case 8:  res = res & "\b"   ' backspace
            Case 12: res = res & "\f"   ' form feed
            Case 10: res = res & "\n"   ' newline
            Case 13: res = res & "\r"   ' carriage return
            Case 9:  res = res & "\t"   ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control chars and non-ASCII (including Chinese)
                ' Note: DashScope handles literal UTF-8, but \uXXXX is safer for transport
                Dim hexVal As String
                ' Ensure we get 4 hex digits
                Dim valToHex As Long
                valToHex = c
                If valToHex < 0 Then valToHex = valToHex + 65536 ' Handle negative AscW
                hexVal = Hex(valToHex)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (using ADODB.Stream)
Private Function StringToUTF8Bytes(ByVal strText As String) As Variant
    Dim objStream As Object
    Set objStream = CreateObject("ADODB.Stream")
    objStream.Type = 2 ' adTypeText
    objStream.Charset = "utf-8"
    objStream.Open
    objStream.WriteText strText

    objStream.Position = 0
    objStream.Type = 1 ' adTypeBinary

    ' Strip BOM (EF BB BF) if present
    Dim bytes() As Byte
    bytes = objStream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            Dim newLen As Long
            newLen = UBound(bytes) - 3
            If newLen < 0 Then
                StringToUTF8Bytes = Empty
            Else
                ReDim strippedBytes(newLen)
                Dim j As Long
                For j = 0 To newLen
                    strippedBytes(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = strippedBytes
            End If
            objStream.Close
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
    objStream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (using ADODB.Stream)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then Exit Function

    Dim objStream As Object
    Set objStream = CreateObject("ADODB.Stream")
    objStream.Type = 1 ' adTypeBinary
    objStream.Open
    objStream.Write bytes

    objStream.Position = 0
    objStream.Type = 2 ' adTypeText
    objStream.Charset = "utf-8"

    UTF8BytesToString = objStream.ReadText
    objStream.Close
End Function

' Auto-run procedures in standard modules for reliable menu registration
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
