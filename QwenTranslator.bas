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

' Cache for translation results to improve performance and reduce API calls
Private TranslationCache As Object

' Helper to get or initialize the translation cache
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim barName As Variant

    ' Excel 2007 has different context menus (Normal, Page Break Preview, etc.)
    bars = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh/Clear icon
        End With
    Next barName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each barName In bars
        Application.CommandBars(barName).Controls("Qwen 翻译").Delete
        Application.CommandBars(barName).Controls("清空翻译缓存").Delete
    Next barName
    On Error GoTo 0
End Sub

' Clear translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for use in Excel formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim sourceText As String

    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    sourceText = Trim(CStr(text))
    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If GetCache.Exists(sourceText) Then
        QWEN_TRANSLATE = GetCache.Item(sourceText)
        Exit Function
    End If

    ' Call API (SilentMode = True to avoid message boxes in UDF)
    QWEN_TRANSLATE = CallQwenAPI(sourceText, True)

    ' Cache result if successful
    If QWEN_TRANSLATE <> "" Then
        GetCache.Item(sourceText) = QWEN_TRANSLATE
    End If
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipError As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the used range of the active sheet
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then
        MsgBox "选中范围内无数据。", vbExclamation
        Exit Sub
    End If

    total = targetRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipError = False

    For Each cell In targetRange
        ' Only translate cells with text and not numeric
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And IsNumeric(sourceText) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                ' Check Cache first
                If GetCache.Exists(sourceText) Then
                    translatedText = GetCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    ' Cache if successful (not an error message)
                    If Left(translatedText, 6) <> "Error:" Then
                        GetCache.Item(sourceText) = translatedText
                    Else
                        ' Handle API Error
                        If Not skipError Then
                            Dim msgRes As VbMsgBoxResult
                            msgRes = MsgBox("翻译失败：" & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNoCancel + vbCritical, "API 错误")
                            If msgRes = vbYes Then
                                skipError = True
                            ElseIf msgRes = vbCancel Then
                                GoTo Cleanup
                            End If
                        End If
                        translatedText = "" ' Don't overwrite cell on error
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, suppress message boxes (used by UDF)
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
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errorMsg
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "Error: " & errDesc
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim ch As String

    res = ""
    For i = 1 To Len(str)
        ch = Mid(str, i, 1)
        c = AscW(ch)

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                ' AscW can return negative values for some Unicode characters (above 32767)
                ' We normalize it to unsigned 16-bit
                Dim uCode As Long
                uCode = c
                If uCode < 0 Then uCode = uCode + 65536
                res = res & "\u" & Right("0000" & Hex(uCode), 4)
            Case Else
                res = res & ch
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' ADODB.Stream might add a BOM, which some APIs don't like.
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    bytes = stream.Read

    ' Check for BOM (EF BB BF)
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ' Strip BOM
            Dim i As Long
            Dim strippedBytes() As Byte
            ReDim strippedBytes(UBound(bytes) - 3)
            For i = 0 To UBound(strippedBytes)
                strippedBytes(i) = bytes(i + 3)
            Next i
            StringToUTF8Bytes = strippedBytes
            stream.Close
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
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
