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

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearCacheMenu As CommandBarControl

    ' Delete if already exists
    Call RemoveFromContextMenu

    Set ContextMenu = Application.CommandBars("Cell")

    ' Add Translate button
    Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
    With MyMenu
        .Caption = "Qwen 翻译"
        .OnAction = "TranslateSelection"
        .FaceId = 316 ' Book icon
        .BeginGroup = True
    End With

    ' Add Clear Cache button
    Set ClearCacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
    With ClearCacheMenu
        .Caption = "清空翻译缓存"
        .OnAction = "ClearTranslationCache"
        .FaceId = 1991 ' Eraser/Cleanup icon
    End With
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    Application.CommandBars("Cell").Controls("清空翻译缓存").Delete
    On Error GoTo 0
End Sub

' Utility to clear cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells within the used range to avoid infinite loops on entire column selection
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Initialize Cache if needed
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    count = 0
    skipErrors = False

    For Each cell In workRange
        ' Only translate cells with text and not numeric, and skip errors
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                sourceText = Trim(CStr(cell.Value))

                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                    DoEvents ' Keep Excel responsive

                    ' Check Cache
                    If TranslationCache.Exists(sourceText) Then
                        translatedText = TranslationCache(sourceText)
                    Else
                        translatedText = CallQwenAPI(sourceText)
                        ' Cache result
                        If translatedText <> "" And Not translatedText Like "Error:*" Then
                            TranslationCache.Add sourceText, translatedText
                        End If
                    End If

                    If translatedText <> "" And Not translatedText Like "Error:*" Then
                        cell.Value = translatedText
                    ElseIf Not skipErrors And translatedText Like "Error:*" Then
                        If MsgBox("翻译失败: " & translatedText & Chr(13) & Chr(10) & "是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                            skipErrors = True
                        Else
                            Exit For
                        End If
                    End If
                End If
            End If
        End If
    Next cell

    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' User Defined Function for direct cell use
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Input is cell error"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache(strText)
        Exit Function
    End If

    ' Call API in silent mode (no message boxes for UDF)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)

    ' Cache result if successful
    If QWEN_TRANSLATE <> "" And Not TranslationCache.Exists(strText) Then
        TranslationCache.Add strText, QWEN_TRANSLATE
    End If
End Function

' API Call Logic
' SilentMode: If True, errors are returned as strings instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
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

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    ' 0 means use default or system settings for Resolve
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
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回格式异常: No choices", vbCritical
                CallQwenAPI = "Error: No choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Missing choices key"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON including Unicode
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        If a = 34 Then ' "
            res = res & "\"""
        ElseIf a = 92 Then ' \
            res = res & "\\"
        ElseIf a = 8 Then ' \b
            res = res & "\b"
        ElseIf a = 9 Then ' \t
            res = res & "\t"
        ElseIf a = 10 Then ' \n
            res = res & "\n"
        ElseIf a = 12 Then ' \f
            res = res & "\f"
        ElseIf a = 13 Then ' \r
            res = res & "\r"
        ElseIf a < 32 Or a > 127 Then
            ' Escape control characters and non-ASCII characters to \uXXXX
            Dim hexVal As String
            ' Handle negative AscW for high Unicode points in VBA
            Dim unsignedA As Long
            If a < 0 Then unsignedA = a + 65536 Else unsignedA = a
            hexVal = Hex(unsignedA)
            res = res & "\u" & Right("0000" & hexVal, 4)
        Else
            res = res & c
        End If
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Stripping BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte
    Dim newBytes() As Byte
    Dim i As Long

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    bytes = stream.Read

    ' Strip BOM (EF BB BF) if ADODB.Stream added it
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            If UBound(bytes) = 2 Then
                StringToUTF8Bytes = "" ' Empty string case
            Else
                ReDim newBytes(UBound(bytes) - 3)
                For i = 0 To UBound(newBytes)
                    newBytes(i) = bytes(i + 3)
                Next i
                StringToUTF8Bytes = newBytes
            End If
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If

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
