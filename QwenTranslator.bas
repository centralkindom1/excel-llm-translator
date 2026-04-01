Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007 (VBA 6.0/7.0)
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache to reduce API calls
Private translationCache As Object

' --- Context Menu Management ---

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim MyMenu As CommandBarControl

    Call RemoveFromContextMenu

    ' Iterate through all bars named "Cell" (Excel has multiple for different views)
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Add Translation button
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Refresh icon
            End With
        End If
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As CommandBar
    On Error Resume Next
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
        End If
    Next bar
    On Error GoTo 0
End Sub

' --- Translation Logic ---

' User Defined Function (UDF) for use in formulas
' Example: =QWEN_TRANSLATE(A1)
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

    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation (Sub)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abort As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process cells within the used range of the sheet
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, selectedRange.Worksheet.UsedRange)

    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count

    ' Confirmation for large batches
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion, "Qwen 翻译确认") = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    abort = False

    For Each cell In workRange
        ' Only translate cells with text and not error/numeric
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    ' API Error occurred (CallQwenAPI shows MsgBox in non-silent mode)
                    If MsgBox("翻译中断。是否继续处理剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                        abort = True
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Not abort And count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' Clear the module-level cache
Public Sub ClearTranslationCache()
    Set translationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' --- Internal API Helper ---

' API Call Logic
' SilentMode: If True, suppress MsgBox errors (used for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialization of Cache
    If translationCache Is Nothing Then
        Set translationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache first
    If translationCache.Exists(text) Then
        CallQwenAPI = translationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "#ERR: NO KEY"
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt handles English <-> Chinese bidirectional translation
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Detect the language and translate to the opposite (English to Chinese, or Chinese to English). Only output the translated text without any explanation or conversational filler.""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (resolve, connect, send, receive) in milliseconds
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8 bytes
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        ' Validate JSON structure before access
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                Dim content As String
                content = json("choices")(1)("message")("content")

                ' Store in cache and return
                translationCache.Add text, content
                CallQwenAPI = content
                Exit Function
            End If
        End If

        If Not SilentMode Then
            MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        Else
            CallQwenAPI = "#ERR: FORMAT"
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
            CallQwenAPI = ""
        Else
            CallQwenAPI = "#ERR: HTTP " & http.Status
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "连接 API 时发生错误: " & Err.Description, vbCritical
        CallQwenAPI = ""
    Else
        CallQwenAPI = "#ERR: " & Err.Description
    End If
End Function

' --- Utility Helpers ---

' Robust JSON Escaping
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String
    Dim code As Integer

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case "/"
                res = res & "\/"
            Case Chr(8)  ' Backspace
                res = res & "\b"
            Case Chr(12) ' Form feed
                res = res & "\f"
            Case vbLf
                res = res & "\n"
            Case vbCr
                res = res & "\r"
            Case vbTab
                res = res & "\t"
            Case Else
                If code < 32 Then
                    ' Control characters
                    res = res & "\u" & Right("0000" & Hex(code), 4)
                Else
                    res = res & c
                End If
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Convert String to UTF-8 Byte Array using ADODB.Stream
' This handles non-ASCII characters correctly for API requests
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM if present (some APIs don't like it)
    If stream.Size >= 3 Then
        stream.Position = 3
    End If

    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Convert UTF-8 Byte Array to String using ADODB.Stream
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

' --- Auto-run procedures ---

Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
