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

' Initialize Cache
Private Sub InitializeCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空", vbInformation
    End If
End Sub

' User Defined Function (UDF) for Excel formula usage
' Example: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' UDFs should be silent (no message boxes on error)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl
    Dim bars As Variant
    Dim i As Integer

    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    ' List of context bars to add the menu to
    bars = Array("Cell", "Row", "Column")

    For i = LBound(bars) To UBound(bars)
        Set bar = Application.CommandBars(bars(i))

        ' Add Translate Button
        Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set CacheMenu = bar.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim i As Integer
    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(bars) To UBound(bars)
        Application.CommandBars(bars(i)).Controls("Qwen 翻译").Delete
        Application.CommandBars(bars(i)).Controls("清空翻译缓存").Delete
    Next i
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
    Dim processedCount As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only looking at used cells in the selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Turn off calculations to speed up
    Dim oldCalc As Long
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    Application.Cursor = xlWait
    count = 0
    processedCount = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not error/numeric
        If Not IsError(cell.Value) Then
            If Trim(CStr(cell.Value)) <> "" And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                    processedCount = processedCount + 1
                End If

                DoEvents ' Keep Excel responsive
            End If
        End If
    Next cell

    Application.Calculation = oldCalc
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " / " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: if True, don't show message boxes (used for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache first
    InitializeCache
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
        MsgBox "请在代码中设置您的 API_KEY", vbCritical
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

    ' Send payload as UTF-8 (stripping BOM)
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Store in cache
                TranslationCache(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbExclamation
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters for better API compatibility
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String
    Dim temp As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)
        If code < 0 Then code = code + 65536 ' Handle signed 16-bit

        Select Case code
            Case 34: res = res & "\""" ' Quotation mark
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535 ' Control characters and Unicode
                temp = Hex(code)
                res = res & "\u" & String(4 - Len(temp), "0") & temp
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Also strips the UTF-8 BOM if present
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

    ' Strip UTF-8 BOM (EF BB BF) if it exists
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            Dim length As Long
            length = UBound(bytes) - 2

            If length > 0 Then
                ReDim strippedBytes(length - 1)
                Dim j As Long
                For j = 0 To length - 1
                    strippedBytes(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = Empty
            End If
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
