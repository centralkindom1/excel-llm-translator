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

' Module-level cache for translations
Private TranslationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for use in cell formulas: =QWEN_TRANSLATE(A1)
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

    ' Use cache to avoid redundant API calls
    Call InitCache
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache(strText)
        Exit Function
    End If

    Dim result As String
    ' Call API in silent mode (no MsgBox)
    result = CallQwenAPI(strText, True)

    ' Cache result if successful
    If result <> "" And Left(result, 7) <> "[ERROR]" Then
        TranslationCache(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' Delete if already exists
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    On Error GoTo 0

    Set ContextMenu = Application.CommandBars("Cell")
    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)

    With MyMenu
        .Caption = "Qwen 翻译"
        .OnAction = "TranslateSelection"
        .FaceId = 316 ' Book icon
        .BeginGroup = True
    End With

    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With MyMenu
        .Caption = "清空 Qwen 缓存"
        .OnAction = "ClearTranslationCache"
        .FaceId = 47 ' Lightning icon or Clear icon
    End With
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    Application.CommandBars("Cell").Controls("清空 Qwen 缓存").Delete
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

    ' Optimization: only process cells that are within the used range of the sheet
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

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                ' Use the UDF logic to benefit from caching
                translatedText = QWEN_TRANSLATE(sourceText)

                ' Only update if no error occurred
                If translatedText <> "" And Left(translatedText, 7) <> "[ERROR]" Then
                    cell.Value = translatedText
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
' SilentMode: If True, returns error message as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[ERROR] API_KEY not set"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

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
            CallQwenAPI = "[ERROR] Invalid API Response"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[ERROR] " & errorMsg
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "[ERROR] " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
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
