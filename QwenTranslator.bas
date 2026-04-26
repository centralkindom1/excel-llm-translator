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
Private translationCache As Object

' Get or create cache
Private Function GetCache() As Object
    If translationCache Is Nothing Then
        Set translationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = translationCache
End Function

' Clear cache
Public Sub ClearTranslationCache()
    Set translationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu (Cell, Row, Column)
Public Sub AddToContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    bars = Array("Cell", "Row", "Column")

    ' First remove existing to avoid duplicates
    Call RemoveFromContextMenu

    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh/Clear icon
        End With
    Next barName
End Sub

' Remove from right-click menus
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

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim apiErrorOccurred As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the UsedRange
    Set workRange = Intersect(Selection, Selection.Worksheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual ' Speed up
    count = 0
    apiErrorOccurred = False

    For Each cell In workRange
        ' Skip errors and numbers, only translate non-empty text
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, True) ' Use silent mode to handle errors gracefully

                    If Left(translatedText, 7) = "[Error:" Then
                        apiErrorOccurred = True
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否继续翻译剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                            Exit For
                        End If
                    Else
                        cell.Value = translatedText
                    End If
                End If

                ' Yield to OS to keep Excel responsive
                DoEvents
            End If
        End If
    Next cell

    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    Else
        MsgBox "未发现需要翻译的文本内容。", vbInformation
    End If
End Sub

' User Defined Function (UDF) for cell formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "[Error: Input cell contains an error]"
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' API Call Logic
' SilentMode: If True, returns error description as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim cache As Object

    ' Check Cache
    Set cache = GetCache()
    If cache.Exists(text) Then
        CallQwenAPI = cache(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If SilentMode Then
            CallQwenAPI = "[Error: API Key not set]"
        Else
            MsgBox "请在代码中设置您的 API_KEY", vbCritical
        End If
        Exit Function
    End If

    ' Prepare JSON payload
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    ' Connect: 60s, Send: 30s, Receive: 120s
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
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Store in cache
                cache(text) = result
                CallQwenAPI = result
            Else
                If SilentMode Then
                    CallQwenAPI = "[Error: Empty choices in API response]"
                Else
                    MsgBox "API 返回格式异常: choices 为空", vbCritical
                End If
            End If
        Else
            If SilentMode Then
                CallQwenAPI = "[Error: Missing choices in API response]"
            Else
                MsgBox "API 返回格式异常: 缺少 choices 键", vbCritical
            End If
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If SilentMode Then
            CallQwenAPI = "[Error: " & errorMsg & "]"
        Else
            MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
            CallQwenAPI = ""
        End If
    End If

    Exit Function

ErrorHandler:
    If SilentMode Then
        CallQwenAPI = "[Error: " & Err.Description & "]"
    Else
        MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
        CallQwenAPI = ""
    End If
End Function

' Helper: Escape string for JSON (Supports Unicode and Control Characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs / large Unicode values if necessary (VBA AscW is -32768 to 32767)
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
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

    ' Read bytes and skip BOM if present (EF BB BF)
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ' Strip BOM by shifting or creating a new array
            Dim strippedBytes() As Byte
            Dim length As Long
            length = UBound(bytes) - 2
            If length > 0 Then
                ReDim strippedBytes(length - 1)
                Dim i As Long
                For i = 0 To length - 1
                    strippedBytes(i) = bytes(i + 3)
                Next i
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = bytes ' Should not happen for normal strings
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
