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

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As Object ' CommandBar
    Dim btn As Object ' CommandBarButton

    ' Loop through all 'Cell' type bars (handles different views like Page Break Preview)
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Remove existing items to avoid duplicates
            On Error Resume Next
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
            On Error GoTo 0

            ' Add "Qwen 翻译"
            Set btn = bar.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
            With btn
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316
                .BeginGroup = True
            End With

            ' Add "清空翻译缓存"
            Set btn = bar.Controls.Add(Type:=1, temporary:=True)
            With btn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Clear icon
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

' Cache to store translation results to save API calls
Private TranslationCache As Object

' User Defined Function for Excel formulas
' Usage: =QWEN_TRANSLATE(A1)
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

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    Else
        MsgBox "缓存本就为空。", vbInformation
    End If
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only work on cells within the used range to avoid processing millions of empty cells
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In targetRange
        ' Basic safety check for cell value
        If IsError(cell.Value) Then GoTo NextCell

        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents ' Keep Excel responsive

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                ' UDF and TranslateSelection share the same API call logic and cache
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If Left(translatedText, 6) = "ERROR:" Then
                    If Not skipErrors Then
                        If MsgBox("翻译过程中发生错误: " & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNo + vbQuestion) = vbYes Then
                            skipErrors = True
                        Else
                            GoTo ExitProc
                        End If
                    End If
                ElseIf translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
NextCell:
    Next cell

ExitProc:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Trim whitespace
    text = Trim(text)
    If text = "" Then Exit Function

    ' Initialize Cache if not already
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Return from cache if exists
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "ERROR: API KEY MISSING"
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
    ' 0 means use default for resolve, 60s for connect, 30s for send, 120s for receive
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
            If json("choices").count > 0 Then
                Dim result As String
                result = json("choices")(1)("message")("content")
                ' Cache the result
                TranslationCache(text) = result
                CallQwenAPI = result
            Else
                If Not SilentMode Then MsgBox "API 返回 Choices 为空", vbCritical
                CallQwenAPI = "ERROR: EMPTY CHOICES"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "ERROR: INVALID JSON"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "ERROR: " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "ERROR: " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    Dim i As Long
    Dim c As String
    Dim a As Integer

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)
        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 47: res = res & "\/" ' Slash
            Case 8: res = res & "\b" ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9: res = res & "\t" ' Horizontal tab
            Case 0 To 31
                ' Control characters
                res = res & "\u" & Right("0000" & Hex(a), 4)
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
    ' Skip UTF-8 BOM if present (EF BB BF)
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
