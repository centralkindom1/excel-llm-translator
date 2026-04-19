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

' Cache for translations
Private m_Cache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As Object
    Dim MyMenu As Object
    Dim ClearMenu As Object

    ' Ensure items are removed first
    Call RemoveFromContextMenu

    ' For each cell context menu (handles different view modes)
    For Each ContextMenu In Application.CommandBars
        If ContextMenu.Name = "Cell" Then
            ' Add Translate button
            ' Type 1 = msoControlButton
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set ClearMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With ClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Clear icon
            End With
        End If
    Next ContextMenu
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim ContextMenu As Object
    On Error Resume Next
    For Each ContextMenu In Application.CommandBars
        If ContextMenu.Name = "Cell" Then
            ContextMenu.Controls("Qwen 翻译").Delete
            ContextMenu.Controls("清空翻译缓存").Delete
        End If
    Next ContextMenu
    On Error GoTo 0
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set m_Cache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Ensure cache is initialized
Private Sub EnsureCache()
    If m_Cache Is Nothing Then
        Set m_Cache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' User Defined Function (UDF) for cell formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error in cell"
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    EnsureCache
    If m_Cache.Exists(cleanText) Then
        QWEN_TRANSLATE = m_Cache(cleanText)
        Exit Function
    End If

    ' Call API in Silent Mode
    Dim result As String
    result = CallQwenAPI(cleanText, True)

    If result <> "" And Left(result, 6) <> "Error:" Then
        m_Cache(cleanText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim processedCount As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the UsedRange
    Set workingRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workingRange Is Nothing Then Exit Sub

    total = workingRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = 2 ' xlWait
    processedCount = 0
    count = 0

    EnsureCache

    For Each cell In workingRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                If m_Cache.Exists(sourceText) Then
                    translatedText = m_Cache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    If translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                        m_Cache(sourceText) = translatedText
                    End If
                End If

                If translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                    cell.Value = translatedText
                    processedCount = processedCount + 1
                ElseIf Left(translatedText, 6) = "Error:" Then
                    ' Stop processing on API error to avoid multiple message boxes
                    If MsgBox("翻译过程中遇到错误: " & translatedText & vbCrLf & "是否继续处理后续单元格？", vbYesNo + vbExclamation) = vbNo Then
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个单元格。", vbInformation
    Else
        MsgBox "未发现需要翻译的有效文本单元格。", vbExclamation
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
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    ' Note: The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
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
    errDesc = Err.Description
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & errDesc, vbCritical
    CallQwenAPI = "Error: " & errDesc
End Function

' Helper: Escape string for JSON (Enhanced Unicode Support)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim charCode As Long
    Dim res As String
    Dim c As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        charCode = AscW(c)
        If charCode < 0 Then charCode = charCode + 65536

        Select Case charCode
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 47: res = res & "\/"  ' Slash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(charCode)
                ' Ensure 4 digits
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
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

    Dim bytes() As Byte
    bytes = stream.Read

    ' ADODB.Stream adds UTF-8 BOM (EF BB BF) by default when writing text
    ' We strip it to ensure maximum compatibility with APIs
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            ReDim strippedBytes(UBound(bytes) - 3)
            Dim j As Long
            For j = 0 To UBound(strippedBytes)
                strippedBytes(j) = bytes(j + 3)
            Next j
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
