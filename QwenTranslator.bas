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

' Cache dictionary (Module-level)
Private TranslationCache As Object

' Excel UDF: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim sourceText As String

    If IsError(text) Then
        QWEN_TRANSLATE = "[Error: Input cell has error]"
        Exit Function
    End If

    sourceText = Trim(CStr(text))
    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Try cache first
    If Not TranslationCache Is Nothing Then
        If TranslationCache.Exists(sourceText) Then
            QWEN_TRANSLATE = TranslationCache(sourceText)
            Exit Function
        End If
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(sourceText, True)

    ' Update cache
    If QWEN_TRANSLATE <> "" Then
        InitCache
        TranslationCache(sourceText) = QWEN_TRANSLATE
    End If
End Function

' Utility to clear cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Internal cache initializer
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As CommandBar
    Dim MyMenu As Object

    ' Always remove first to avoid duplicates
    Call RemoveFromContextMenu

    ' Loop through all "Cell" type CommandBars (Normal, Page Break Preview, etc.)
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' 1. Add "Qwen 翻译"
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' 2. Add "清空翻译缓存"
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next cb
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
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    skipErrors = False

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    For Each cell In selectedRange
        ' Basic safety checks
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents

                sourceText = Trim(CStr(cell.Value))

                ' Use cache if available
                translatedText = ""
                If Not TranslationCache Is Nothing Then
                    If TranslationCache.Exists(sourceText) Then
                        translatedText = TranslationCache(sourceText)
                    End If
                End If

                If translatedText = "" Then
                    translatedText = CallQwenAPI(sourceText)
                    ' Update cache
                    If Left(translatedText, 7) <> "[Error:" Then
                        InitCache
                        TranslationCache(sourceText) = translatedText
                    End If
                End If

                If Left(translatedText, 7) <> "[Error:" Then
                    cell.Value = translatedText
                Else
                    If Not skipErrors Then
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNo + vbQuestion) = vbYes Then
                            skipErrors = True
                        Else
                            GoTo Cleanup
                        End If
                    End If
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译任务结束！已处理 " & count & " 个文本单元格。", vbInformation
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
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[Error: API Key not set]"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (Resolve, Connect, Send, Receive) in milliseconds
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
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "[Error: Unexpected API response]"
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[Error: API request failed " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "[Error: " & Err.Description & "]"
End Function

' Helper: Escape string for JSON (Handles control characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String
    Dim code As Integer

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)
        Select Case code
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' slash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' formfeed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' tab
            Case 0 To 31, 127 To 159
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

    ' To remove the UTF-8 BOM if present
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    If stream.Size >= 3 Then stream.Position = 3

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
