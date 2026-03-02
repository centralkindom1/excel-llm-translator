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

' Module-level cache to reduce API calls
Private TranslationCache As Object

' Get or initialize the cache
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear the cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl

    ' Clean up first across all Cell type CommandBars
    Call RemoveFromContextMenu

    For Each Bar In Application.CommandBars
        ' "Cell" is the standard context menu, but there can be multiple
        If Bar.Name = "Cell" Then
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            Set MyClearMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With MyClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Clear icon
            End With
        End If
    Next Bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    On Error Resume Next
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            Bar.Controls("Qwen 翻译").Delete
            Bar.Controls("清空翻译缓存").Delete
        End If
    Next Bar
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
    Dim abortBatch As Boolean
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the UsedRange
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    abortBatch = False
    skipErrors = False

    For Each cell In selectedRange
        ' Ensure the cell value isn't an Excel error (e.g., #N/A)
        If Not IsError(cell.Value) Then
            ' Only translate cells with text and not numeric
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = CStr(cell.Value)
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If InStr(translatedText, "Error:") = 1 Then
                    If Not skipErrors Then
                        Dim response As VbMsgBoxResult
                        response = MsgBox("翻译失败：" & translatedText & vbCrLf & "是否忽略后续错误？", vbYesNoCancel + vbCritical)
                        If response = vbYes Then
                            skipErrors = True
                        ElseIf response = vbCancel Then
                            abortBatch = True
                            Exit For
                        End If
                    End If
                ElseIf translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If

        DoEvents ' Keep Excel responsive
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If abortBatch Then
        MsgBox "批量处理已中止。已完成 " & count & " 个单元格。", vbExclamation
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' User Defined Function for Excel Formulas
Public Function QWEN_TRANSLATE(ByVal text As String) As String
    If Trim(text) = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If
    ' Use SilentMode = True for UDF to avoid message box interruptions
    QWEN_TRANSLATE = CallQwenAPI(text, True)
End Function

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache first
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(text) Then
        CallQwenAPI = cache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        MsgBox "请在代码中设置您的 API_KEY", vbCritical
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
            Dim result As String
            result = json("choices")(1)("message")("content")
            ' Save to cache
            cache(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: API format mismatch"
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    Dim i As Long
    Dim charCode As Integer
    Dim char As String

    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        charCode = AscW(char)

        Select Case charCode
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8: res = res & "\b"  ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9: res = res & "\t"  ' Tab
            Case 0 To 31 ' Other control characters
                res = res & "\u" & Right("0000" & Hex(charCode), 4)
            Case Else
                res = res & char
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
