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

' Cache for translations to improve performance and reduce API calls
Private TranslationCache As Object

' Initialize Cache
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' User Defined Function for Excel Formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Input is an error value"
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

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl

    ' Delete if already exists
    Call RemoveFromContextMenu

    Set ContextMenu = Application.CommandBars("Cell")

    ' Add Translate button
    Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
    With MyMenu
        .Caption = "Qwen 翻译"
        .OnAction = "TranslateSelection"
        .FaceId = 316 ' Book icon
        .BeginGroup = True
    End With

    ' Add Clear Cache button
    Set MyClearMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
    With MyClearMenu
        .Caption = "清空翻译缓存"
        .OnAction = "ClearTranslationCache"
        .FaceId = 1991 ' Refresh/Clear icon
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
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only intersecting with UsedRange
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
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And IsNumeric(cell.Value) = False Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If Left(translatedText, 6) = "Error:" Then
                    If Not skipErrors Then
                        Dim response As VbMsgBoxResult
                        response = MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNoCancel + vbCritical)
                        If response = vbYes Then
                            skipErrors = True
                        ElseIf response = vbCancel Then
                            GoTo ExitSub
                        End If
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

ExitSub:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache first
    InitCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY not set"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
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
            Dim result As String
            result = json("choices")(1)("message")("content")
            CallQwenAPI = result
            ' Store in cache
            TranslationCache(text) = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid API Response"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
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
            Case 34: res = res & "\""" ' "
            Case 92: res = res & "\\"  ' \
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Handle Unicode or other control characters
                If c < 0 Then c = c + 65536
                res = res & "\u" & Right("0000" & Hex(c), 4)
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

    ' Handle BOM (EF BB BF)
    Dim fullBytes() As Byte
    fullBytes = stream.Read

    If UBound(fullBytes) >= 2 Then
        If fullBytes(0) = &HEF And fullBytes(1) = &HBB And fullBytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            Dim length As Long
            length = UBound(fullBytes) - 3
            If length >= 0 Then
                ReDim strippedBytes(length)
                Dim j As Long
                For j = 0 To length
                    strippedBytes(j) = fullBytes(j + 3)
                Next j
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = "" ' Should not happen with BOM
            End If
        Else
            StringToUTF8Bytes = fullBytes
        End If
    Else
        StringToUTF8Bytes = fullBytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then Exit Function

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
