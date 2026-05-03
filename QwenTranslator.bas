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

' Get or initialize the cache dictionary
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    ' If called from menu, we can show a message, but if called internally maybe not.
    ' We'll add a menu item for this later.
End Sub

' User Defined Function (UDF) for use in Excel formulas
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

    ' Check cache first
    If GetCache.Exists(strText) Then
        QWEN_TRANSLATE = GetCache.Item(strText)
        Exit Function
    End If

    ' Call API in silent mode (no message boxes for UDF)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        GetCache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As Variant
    Dim bars As Variant
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Target common context menus: Cell, Row, Column
    bars = Array("Cell", "Row", "Column")

    For Each bar In bars
        ' Delete if already exists to avoid duplicates
        On Error Resume Next
        Application.CommandBars(bar).Controls("Qwen 翻译").Delete
        Application.CommandBars(bar).Controls("清空翻译缓存").Delete
        On Error GoTo 0

        ' Add Translation Button
        Set MyMenu = Application.CommandBars(bar).Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set CacheMenu = Application.CommandBars(bar).Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCacheMenu"
            .FaceId = 1991 ' Eraser or Refresh icon
        End With
    Next bar
End Sub

' Proxy for menu call
Public Sub ClearTranslationCacheMenu()
    Call ClearTranslationCache
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As Variant
    Dim bars As Variant
    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each bar In bars
        Application.CommandBars(bar).Controls("Qwen 翻译").Delete
        Application.CommandBars(bar).Controls("清空翻译缓存").Delete
    Next bar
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

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    count = 0

    Dim skipErrors As Boolean
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            If IsNumeric(cell.Value) = False Then
                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                    ' Check cache first
                    If GetCache.Exists(sourceText) Then
                        translatedText = GetCache.Item(sourceText)
                    Else
                        translatedText = CallQwenAPI(sourceText, skipErrors)
                        If translatedText <> "" And InStr(translatedText, "Error:") <> 1 Then
                            GetCache.Item(sourceText) = translatedText
                        ElseIf Not skipErrors Then
                            If MsgBox("翻译出错，是否忽略后续错误继续执行？", vbYesNo + vbQuestion) = vbYes Then
                                skipErrors = True
                                translatedText = ""
                            Else
                                Exit For
                            End If
                        End If
                    End If

                    If translatedText <> "" And InStr(translatedText, "Error:") <> 1 Then
                        cell.Value = translatedText
                    End If

                    DoEvents ' Keep Excel responsive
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

' API Call Logic
' SilentMode: If True, suppress message boxes and return error as string (used for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的有效 API_KEY", vbCritical
        CallQwenAPI = IIf(SilentMode, "Error: API_KEY missing", "")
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
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = IIf(SilentMode, "Error: No choices", "")
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices", vbCritical
            CallQwenAPI = IIf(SilentMode, "Error: Invalid JSON structure", "")
        End If
    Else
        Dim errDetails As String
        errDetails = "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox errDetails, vbCritical
        CallQwenAPI = IIf(SilentMode, "Error: " & http.Status, "")
    End If

    Exit Function

ErrorHandler:
    Dim errMsg As String
    errMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = IIf(SilentMode, "Error: " & Err.Description, "")
End Function

' Helper: Escape string for JSON
' Handles Unicode characters using \uXXXX format
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        ' Handle AscW returning negative values for certain Unicode characters
        If a < 0 Then a = a + 65536

        Select Case a
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\" ' backslash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' formfeed
            Case 10: res = res & "\n" ' linefeed
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' tab
            Case 32 To 126
                res = res & c
            Case Else
                ' Escape as \uXXXX
                Dim hexVal As String
                hexVal = Hex(a)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Also strips the UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim binaryData() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read the whole thing
    binaryData = stream.Read
    stream.Close

    ' Strip BOM (EF BB BF) if it exists at the start
    If UBound(binaryData) >= 2 Then
        If binaryData(0) = &HEF And binaryData(1) = &HBB And binaryData(2) = &HBF Then
            Dim strippedData() As Byte
            Dim length As Long
            length = UBound(binaryData) - 2

            If length > 0 Then
                ReDim strippedData(length - 1)
                Dim j As Long
                For j = 0 To length - 1
                    strippedData(j) = binaryData(j + 3)
                Next j
                StringToUTF8Bytes = strippedData
            Else
                StringToUTF8Bytes = Empty
            End If
            Exit Function
        End If
    End If

    StringToUTF8Bytes = binaryData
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
