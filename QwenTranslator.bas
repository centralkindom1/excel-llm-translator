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

' Cache to store translation results
Private TranslationCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As Object ' Late Binding
    Dim MyMenu As Object ' Late Binding

    ' Remove existing to avoid duplicates
    Call RemoveFromContextMenu

    ' Iterate through all CommandBars named "Cell"
    ' Excel has multiple "Cell" command bars (e.g., for different view modes)
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' Type:=1 is msoControlButton
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Clear icon
            End With
        End If
    Next cb
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cb As Object
    On Error Resume Next
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清空翻译缓存").Delete
        End If
    Next cb
    On Error GoTo 0
End Sub

' Clear the internal translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for direct cell usage
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim strText As String

    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    strText = Trim(CStr(text))
    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API
    Dim result As String
    result = CallQwenAPI(strText, True)

    ' Update cache if success
    If result <> "" And Left(result, 6) <> "Error:" Then
        TranslationCache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "未在选中区域发现有效数据。", vbExclamation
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
    abortBatch = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents ' Keep UI responsive

            sourceText = cell.Value

            ' Try cache first
            If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

            If TranslationCache.Exists(sourceText) Then
                translatedText = TranslationCache.Item(sourceText)
            Else
                translatedText = CallQwenAPI(sourceText)
                If translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                    TranslationCache.Item(sourceText) = translatedText
                ElseIf Left(translatedText, 6) = "Error:" Then
                    ' Optional: Handle API error in batch
                    If MsgBox("API 调用失败: " & translatedText & vbCrLf & "是否跳过后续错误并继续？", vbYesNo + vbCritical) = vbNo Then
                        abortBatch = True
                    End If
                End If
            End If

            If Not abortBatch And translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                cell.Value = translatedText
            End If

            If abortBatch Then Exit For
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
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
            CallQwenAPI = json("choices")(1)("message")("content")
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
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
            Case 34: res = res & "\"""
            Case 92: res = res & "\\"
            Case 47: res = res & "\/"
            Case 8:  res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9:  res = res & "\t"
            Case 0 To 31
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

    ' Skip BOM if present
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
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
