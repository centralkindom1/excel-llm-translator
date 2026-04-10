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

' Translation Cache
Private m_Cache As Object

' Helper to get or create cache
Private Function GetCache() As Object
    If m_Cache Is Nothing Then
        Set m_Cache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = m_Cache
End Function

' Clear the cache
Public Sub ClearTranslationCache()
    Set m_Cache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for cell formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As Variant
    If IsError(text) Then
        QWEN_TRANSLATE = text
        Exit Function
    End If

    Dim sText As String
    sText = Trim(CStr(text))

    If sText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Use silent mode for UDF to avoid annoying MsgBoxes during recalculation
    QWEN_TRANSLATE = CallQwenAPI(sText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl

    ' Ensure clean start
    Call RemoveFromContextMenu

    Set ContextMenu = Application.CommandBars("Cell")

    ' 1. Translate Button
    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With MyMenu
        .Caption = "Qwen 翻译"
        .OnAction = "TranslateSelection"
        .FaceId = 316 ' Book icon
        .BeginGroup = True
    End With

    ' 2. Clear Cache Button
    Set ClearBtn = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With ClearBtn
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
    Dim processed As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process cells in UsedRange to avoid hanging on entire column selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    processed = 0

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    On Error Resume Next
    For Each cell In selectedRange
        ' Skip cells with errors or empty cells
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, False)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                        processed = processed + 1
                    End If
                End If

                ' Keep Excel responsive
                DoEvents
            End If
        End If
    Next cell
    On Error GoTo 0

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & processed & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, errors are returned as strings instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim cache As Object

    Set cache = GetCache()
    If cache.Exists(text) Then
        CallQwenAPI = cache(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API_KEY"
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

    ' Set timeouts (Resolve, Connect, Send, Receive) in milliseconds
    http.SetTimeouts 0, 60000, 30000, 120000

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
            cache(text) = result ' Cache the result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Unexpected API Response Format"
        End If
    Else
        Dim errorDetail As String
        errorDetail = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorDetail & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errorDetail
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String
    Dim code As Long

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)
        If code < 0 Then code = code + 65536 ' Handle unsigned 16-bit

        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case Chr(8)  ' \b
                res = res & "\b"
            Case Chr(12) ' \f
                res = res & "\f"
            Case Chr(10) ' \n
                res = res & "\n"
            Case Chr(13) ' \r
                res = res & "\r"
            Case Chr(9)  ' \t
                res = res & "\t"
            Case Else
                If code < 32 Or code > 127 Then
                    ' Escape control characters and non-ASCII characters as \uXXXX
                    Dim hexCode As String
                    hexCode = Hex(code)
                    res = res & "\u" & String(4 - Len(hexCode), "0") & hexCode
                Else
                    res = res & c
                End If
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

    ' Position back to start to read as binary
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream might add a UTF-8 BOM (EF BB BF)
    ' Most APIs are fine with it, but some might prefer without.
    ' We check and skip if present.
    If stream.Size >= 3 Then
        Dim bomCheck As Variant
        bomCheck = stream.Read(3)
        ' If it's the UTF-8 BOM, keep position at 3
        ' Otherwise, reset to 0
        If Not (IsArray(bomCheck)) Then
             stream.Position = 0
        ElseIf bomCheck(0) = &HEF And bomCheck(1) = &HBB And bomCheck(2) = &HBF Then
             ' Position is already at 3 after Read(3)
        Else
             stream.Position = 0
        End If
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
