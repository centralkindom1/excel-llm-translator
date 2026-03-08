Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Supports: Right-click menu, UDF (=QWEN_TRANSLATE), Caching
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache to save API calls
Private TranslationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As Object ' Late Binding: CommandBar
    Dim MyMenu As Object      ' Late Binding: CommandBarControl
    Dim cBar As Object

    ' Delete if already exists in all "Cell" bars
    Call RemoveFromContextMenu

    ' Iterate through all CommandBars named "Cell" (Normal and Page Break Preview)
    For Each cBar In Application.CommandBars
        If cBar.Name = "Cell" Then
            ' Type 1 = msoControlButton
            Set MyMenu = cBar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            Set MyMenu = cBar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Clear icon
            End With
        End If
    Next cBar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cBar As Object
    On Error Resume Next
    For Each cBar In Application.CommandBars
        If cBar.Name = "Cell" Then
            cBar.Controls("Qwen 翻译").Delete
            cBar.Controls("清空翻译缓存").Delete
        End If
    Next cBar
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' UDF: QWEN_TRANSLATE
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal sourceText As Variant) As String
    If IsError(sourceText) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim txt As String
    txt = Trim(CStr(sourceText))

    If txt = "" Or IsNumeric(txt) Then
        QWEN_TRANSLATE = txt
        Exit Function
    End If

    ' Call API in silent mode (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(txt, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim apiErrorCount As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workRange Is Nothing Then
        MsgBox "未在工作区域内发现可翻译内容。", vbExclamation
        Exit Sub
    End If

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了约 " & total & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    apiErrorCount = 0

    For Each cell In workRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    apiErrorCount = apiErrorCount + 1
                    ' If multiple errors occur, ask if user wants to continue
                    If apiErrorCount >= 3 Then
                        If MsgBox("API 调用连续出现错误，是否停止后续翻译？", vbYesNo + vbCritical) = vbYes Then
                            Exit For
                        Else
                            apiErrorCount = 0 ' Reset counter and try again
                        End If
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

' API Call Logic
' SilentMode = True: Return error msg as string (for UDF)
' SilentMode = False: Show error msg boxes (for selection)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Call InitCache

    ' Check Cache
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
        CallQwenAPI = IIf(SilentMode, "#NO_KEY#", "")
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            Dim result As String
            result = json("choices")(1)("message")("content")

            ' Store in Cache
            TranslationCache.Item(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = IIf(SilentMode, "#ERR_FORMAT#", "")
        End If
    Else
        Dim errResp As String
        errResp = UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & errResp, vbCritical
        CallQwenAPI = IIf(SilentMode, "#API_ERR_" & http.Status & "#", "")
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = IIf(SilentMode, "#ERR: " & Err.Description & "#", "")
End Function

' Helper: Escape string for JSON (Robust version)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim charCode As Long
    Dim result As String
    Dim char As String

    result = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        charCode = AscW(char)

        Select Case charCode
            Case 34: result = result & "\"""  ' Quotation mark
            Case 92: result = result & "\\"    ' Backslash
            Case 47: result = result & "\/"    ' Forward slash
            Case 8:  result = result & "\b"    ' Backspace
            Case 12: result = result & "\f"    ' Form feed
            Case 10: result = result & "\n"    ' New line
            Case 13: result = result & "\r"    ' Carriage return
            Case 9:  result = result & "\t"    ' Tab
            Case 0 To 31
                ' Other control characters
                result = result & "\u" & Right("0000" & Hex(charCode), 4)
            Case Else
                result = result & char
        End Select
    Next i

    JsonEscape = """" & result & """"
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
