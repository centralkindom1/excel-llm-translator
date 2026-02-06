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
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for use in cell formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal source As Variant) As String
    If IsError(source) Then
        QWEN_TRANSLATE = "[Error]"
        Exit Function
    End If

    Dim text As String
    text = Trim(CStr(source))

    If text = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode to avoid MsgBox in formulas
    QWEN_TRANSLATE = CallQwenAPI(text, True)
End Function

' Main entry point for selection translation (Right-click menu)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Integer
    Dim total As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    Set selectedRange = Selection
    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

            sourceText = cell.Value
            ' In selection mode, we allow MsgBox for errors if something goes wrong
            translatedText = CallQwenAPI(sourceText, False)

            If translatedText <> "" Then
                cell.Value = translatedText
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
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim sysPrompt As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[Config Error]"
        Exit Function
    End If

    ' System prompt for bidirectional translation
    sysPrompt = "You are a professional translator. If the input is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text. Do not provide any explanation, prefixes, or formatting."

    ' Prepare JSON payload using JsonConverter for safety
    Dim root As Object: Set root = CreateObject("Scripting.Dictionary")
    Dim messages As Object: Set messages = New Collection
    Dim sysMsg As Object: Set sysMsg = CreateObject("Scripting.Dictionary")
    Dim userMsg As Object: Set userMsg = CreateObject("Scripting.Dictionary")

    sysMsg.Add "role", "system"
    sysMsg.Add "content", sysPrompt
    userMsg.Add "role", "user"
    userMsg.Add "content", text

    messages.Add sysMsg
    messages.Add userMsg

    root.Add "model", MODEL_NAME
    root.Add "messages", messages

    payload = JsonConverter.ConvertToJson(root)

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
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回的 choices 为空", vbCritical
                CallQwenAPI = "[API Error: Empty Choices]"
            End If
        ElseIf json.Exists("error") Then
            If Not SilentMode Then MsgBox "API 返回错误: " & json("error")("message"), vbCritical
            CallQwenAPI = "[API Error: " & json("error")("message") & "]"
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: " & response, vbCritical
            CallQwenAPI = "[API Format Error]"
        End If
    Else
        Dim errorMsg As String
        On Error Resume Next
        errorMsg = UTF8BytesToString(http.ResponseBody)
        On Error GoTo ErrorHandler

        If errorMsg = "" Then errorMsg = "未知网络错误"

        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & errorMsg, vbCritical
        CallQwenAPI = "[HTTP Error " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "[Error: " & Err.Description & "]"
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
