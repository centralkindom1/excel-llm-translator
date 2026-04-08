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

' Cache to store results and avoid redundant API calls
Private TranslationCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' Delete if already exists
    Call RemoveFromContextMenu

    Set ContextMenu = Application.CommandBars("Cell")

    ' Add Translation Button
    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With MyMenu
        .Caption = "Qwen 翻译"
        .OnAction = "TranslateSelection"
        .FaceId = 316 ' Book icon
        .BeginGroup = True
    End With

    ' Add Clear Cache Button
    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With MyMenu
        .Caption = "清空翻译缓存"
        .OnAction = "ClearTranslationCache"
        .FaceId = 1991 ' Eraser/Clear icon
    End With
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    Application.CommandBars("Cell").Controls("清空翻译缓存").Delete
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Integer
    Dim total As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    Set selectedRange = Selection
    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    For Each cell In selectedRange
        DoEvents ' Keep Excel responsive
        ' Only translate cells with text and not numeric, and not error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' User Defined Function (UDF) for formula use
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal cellValue As Variant) As String
    If IsError(cellValue) Then
        QWEN_TRANSLATE = "Error: Cell contains error"
        Exit Function
    End If

    Dim text As String
    text = Trim(CStr(cellValue))

    If text = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(text, SilentMode:=True)
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, errors are returned as strings instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim trimmedText As String

    trimmedText = Trim(text)
    If trimmedText = "" Then Exit Function

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache
    If TranslationCache.Exists(trimmedText) Then
        CallQwenAPI = TranslationCache(trimmedText)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = IIf(SilentMode, "Error: API_KEY not set", "")
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(trimmedText) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: resolve, connect, send, receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to cache
            TranslationCache(trimmedText) = CallQwenAPI
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = IIf(SilentMode, "Error: Invalid API response", "")
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = IIf(SilentMode, "Error: " & errMsg, "")
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = IIf(SilentMode, "Error: " & Err.Description, "")
End Function

' Helper: Escape string for JSON
' Handles special characters and control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String
    Dim code As Integer

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case code
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' slash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' horizontal tab
            Case 0 To 31, Is > 127
                ' Control characters and Non-ASCII characters
                res = res & "\u" & Right("0000" & Hex(code), 4)
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip BOM (Byte Order Mark) if present (EF BB BF)
    ' This ensures compatibility with APIs that do not expect a BOM
    If stream.Size >= 3 Then
        stream.Position = 3
    End If

    StringToUTF8Bytes = stream.Read
    stream.Close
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
