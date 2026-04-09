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

' Module-level cache to store translation results
Private TranslationCache As Object

' Initialize the cache
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear the cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' User Defined Function (UDF) for Excel formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Invalid Input"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    InitCache

    ' Check cache first
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API (SilentMode = True to avoid message boxes in formulas)
    Dim result As String
    result = CallQwenAPI(strText, True)

    ' Cache the result if successful
    If result <> "" And Left(result, 6) <> "Error:" Then
        TranslationCache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
' Iterates through all "Cell" commandbars to handle different view modes
Public Sub AddToContextMenu()
    Dim bar As Object ' Use Object for late binding compatibility
    Dim MyMenu As Object
    Dim MyClearMenu As Object

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set MyClearMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With MyClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Clear icon
            End With
        End If
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As Object
    On Error Resume Next
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
        End If
    Next bar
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
    Dim apiErrorCount As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize range to only include used cells in the selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    apiErrorCount = 0

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    InitCache

    For Each cell In selectedRange
        ' Only translate cells with text and not error/numeric
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And IsNumeric(sourceText) = False Then
                count = count + 1
                Application.StatusBar = "正在处理 Qwen 翻译 (" & count & " / " & total & ")..."

                ' Check cache
                If TranslationCache.Exists(sourceText) Then
                    cell.Value = TranslationCache.Item(sourceText)
                Else
                    ' Call API with SilentMode := True for batch processing
                    translatedText = CallQwenAPI(sourceText, True)
                    If translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                        cell.Value = translatedText
                        TranslationCache.Item(sourceText) = translatedText
                    Else
                        apiErrorCount = apiErrorCount + 1
                        If apiErrorCount >= 3 Then
                            If MsgBox("连续多次 API 请求失败，是否停止？", vbYesNo + vbCritical) = vbYes Then
                                Exit For
                            End If
                            apiErrorCount = 0 ' Reset if user wants to continue
                        End If
                    End If
                End If

                ' Keep Excel responsive
                DoEvents
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译处理完成！已尝试处理 " & count & " 个单元格。", vbInformation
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
        CallQwenAPI = "Error: API_KEY not set"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' Note: JsonEscape(text) already includes the surrounding double quotes
    Dim jsonContent As String
    jsonContent = JsonEscape(text)

    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & jsonContent & "}" & _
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
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid Response Format"
        End If
    Else
        Dim errDesc As String
        errDesc = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDesc & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errDesc
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles control characters and non-ASCII characters for robust API compatibility
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Integer
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        Select Case a
            Case 34 ' "
                res = res & "\"""
            Case 92 ' \
                res = res & "\\"
            Case 8 ' backspace
                res = res & "\b"
            Case 12 ' formfeed
                res = res & "\f"
            Case 10 ' newline
                res = res & "\n"
            Case 13 ' carriage return
                res = res & "\r"
            Case 9 ' tab
                res = res & "\t"
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters as \uXXXX
                res = res & "\u" & Right("0000" & Hex(a), 4)
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Specifically handles the 3-byte BOM (EF BB BF) by skipping it if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM if ADODB.Stream added it (usually 3 bytes)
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
