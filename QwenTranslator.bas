Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"

' Module-level cache for translations
Private TranslationCache As Object
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Ensure clean state
    Call RemoveFromContextMenu

    ' For each cell context menu (Excel has different ones for different views)
    For Each ContextMenu In Application.CommandBars
        If ContextMenu.Name = "Cell" Then
            ' Add Translate Button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With CacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next ContextMenu
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cb As CommandBar
    On Error Resume Next
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清空翻译缓存").Delete
        End If
    Next cb
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abortTranslation As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only intersect with UsedRange to avoid infinite loops on whole column selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "选中区域为空", vbExclamation
        Exit Sub
    End If

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    abortTranslation = False

    For Each cell In selectedRange
        If abortTranslation Then Exit For

        ' Only translate cells with text and not numeric or errors
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents ' Keep UI responsive

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" And InStr(translatedText, "[Error:") = 0 Then
                    cell.Value = translatedText
                ElseIf InStr(translatedText, "[Error:") > 0 Then
                    If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误继续翻译？", vbYesNo + vbCritical) = vbNo Then
                        abortTranslation = True
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 And Not abortTranslation Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    ElseIf abortTranslation Then
        MsgBox "翻译已中止。已处理 " & count & " 个单元格。", vbExclamation
    End If
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空", vbInformation
    End If
End Sub

' User Defined Function for formula use
' Example: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "[Error: Input is an Excel Error]"
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in SilentMode (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' API Call Logic
' SilentMode: If True, returns error messages as strings instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache first
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[Error: API Key missing]"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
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

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                If json("choices")(1).Exists("message") Then
                    If json("choices")(1)("message").Exists("content") Then
                        CallQwenAPI = json("choices")(1)("message")("content")
                        ' Update cache
                        If Not TranslationCache.Exists(text) Then
                            TranslationCache.Add text, CallQwenAPI
                        End If
                    Else
                        If Not SilentMode Then MsgBox "API 返回结果缺少 content", vbCritical
                        CallQwenAPI = "[Error: Missing content]"
                    End If
                Else
                    If Not SilentMode Then MsgBox "API 返回结果缺少 message", vbCritical
                    CallQwenAPI = "[Error: Missing message]"
                End If
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbCritical
                CallQwenAPI = "[Error: Empty choices]"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "[Error: Invalid JSON structure]"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[Error: " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "[Error: " & Err.Description & "]"
End Function

' Helper: Escape string for JSON
' Escapes control characters and non-ASCII characters to \uXXXX format
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        If a < 0 Then a = a + 65536 ' Normalize negative AscW

        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8: res = res & "\b"  ' Backspace
            Case 9: res = res & "\t"  ' Tab
            Case 10: res = res & "\n" ' Newline
            Case 12: res = res & "\f" ' Form feed
            Case 13: res = res & "\r" ' Carriage return
            Case 0 To 31, 127 To 65535
                ' Escape control and non-ASCII characters
                res = res & "\u" & Right("0000" & Hex(a), 4)
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Removes UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    ' Position 0 now contains the 3-byte BOM (EF BB BF)
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Check for BOM (EF BB BF)
    If stream.Size >= 3 Then
        Dim bom As Variant
        bom = stream.Read(3)
        If bom(0) <> 239 Or bom(1) <> 187 Or bom(2) <> 191 Then
            ' No BOM found, reset position
            stream.Position = 0
        End If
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
