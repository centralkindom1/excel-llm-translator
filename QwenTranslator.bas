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

' Module level translation cache
Private pCache As Object

' Get or initialize cache
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set Cache = pCache
End Property

' Clear cache procedure
Public Sub ClearTranslationCache()
    If Not pCache Is Nothing Then
        pCache.RemoveAll
        MsgBox "翻译缓存已清空", vbInformation
    End If
End Sub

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

    ' Add clear cache button
    Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
    With MyMenu
        .Caption = "清空翻译缓存"
        .OnAction = "ClearTranslationCache"
        .FaceId = 1991 ' Clear icon
    End With
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译").Delete
    Application.CommandBars("Cell").Controls("清空翻译缓存").Delete
    On Error GoTo 0
End Sub

' User Defined Function for in-cell translation
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "错误: 输入单元格包含错误"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Use cache if available
    If Cache.Exists(strText) Then
        QWEN_TRANSLATE = Cache(strText)
        Exit Function
    End If

    ' Call API (Silent mode for UDF)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)

    ' Cache the result
    If QWEN_TRANSLATE <> "" And Not QWEN_TRANSLATE Like "Error:*" Then
        Cache(strText) = QWEN_TRANSLATE
    End If
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Integer
    Dim total As Integer
    Dim originalCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells within the used range to avoid performance issues
    Set selectedRange = Selection
    Set targetRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If targetRange Is Nothing Then
        MsgBox "所选范围内没有内容。", vbExclamation
        Exit Sub
    End If

    total = targetRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    originalCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0

    For Each cell In targetRange
        ' Skip errors, empty cells, and numbers
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在处理 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                ' Use cache or call API
                If Cache.Exists(sourceText) Then
                    cell.Value = Cache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText)
                    If translatedText <> "" Then
                        cell.Value = translatedText
                        Cache(sourceText) = translatedText
                    End If
                End If
            End If
        End If
    Next cell

    Application.Calculation = originalCalculation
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
            CallQwenAPI = "Error: API Response Format Error"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (handles Unicode and control characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long, a As Integer
    Dim charCode As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        a = AscW(char)

        ' Handle signed result from AscW for characters > 32767
        If a < 0 Then
            charCode = a + 65536
        Else
            charCode = a
        End If

        Select Case charCode
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case Is < 32, Is > 127
                ' Escape control characters and non-ASCII characters as \uXXXX
                res = res & "\u" & Right("0000" & Hex(charCode), 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (strips BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim utf8Bytes() As Byte
    Dim cleanBytes() As Byte
    Dim i As Long

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream adds a 3-byte BOM (EF BB BF) for UTF-8
    utf8Bytes = stream.Read
    stream.Close

    ' Strip BOM if present
    If UBound(utf8Bytes) >= 2 Then
        If utf8Bytes(0) = &HEF And utf8Bytes(1) = &HBB And utf8Bytes(2) = &HBF Then
            ReDim cleanBytes(UBound(utf8Bytes) - 3)
            For i = 0 To UBound(cleanBytes)
                cleanBytes(i) = utf8Bytes(i + 3)
            Next i
            StringToUTF8Bytes = cleanBytes
            Exit Function
        End If
    End If

    StringToUTF8Bytes = utf8Bytes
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
