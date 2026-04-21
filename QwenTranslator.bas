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

' Cache Dictionary (Late Bound Scripting.Dictionary)
Private TranslationCache As Object

' Public Function for use in Excel cells
' Example: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal sourceText As Variant) As String
    If IsError(sourceText) Then
        QWEN_TRANSLATE = "Error: Cell contains error"
        Exit Function
    End If

    Dim text As String
    text = Trim(CStr(sourceText))

    If text = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check cache first
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    If TranslationCache.Exists(text) Then
        QWEN_TRANSLATE = TranslationCache.Item(text)
        Exit Function
    End If

    ' Call API (Silent mode for UDF)
    Dim result As String
    result = CallQwenAPI(text, True)

    ' Cache and return
    If Not result Like "Error: *" Then
        TranslationCache.Item(text) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Utility to clear cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim barName As Variant

    ' Excel 2007 has several context menus depending on selection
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
            .FaceId = 1991 ' Eraser icon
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

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCells As Long
    Dim apiFailures As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells if user selects entire column
    Set selectedRange = Intersect(Selection, Selection.Worksheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    totalCells = selectedRange.Cells.Count
    If totalCells > 50 Then
        If MsgBox("您选择了 " & totalCells & " 个有效单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    processedCount = 0
    apiFailures = 0

    For Each cell In selectedRange
        ' Only translate non-empty, non-numeric, non-error cells
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                processedCount = processedCount + 1
                Application.StatusBar = "Qwen 正在翻译 (" & processedCount & " / " & totalCells & ")..."
                DoEvents ' Keep Excel responsive

                translatedText = QWEN_TRANSLATE(sourceText)

                If translatedText Like "Error: *" Then
                    apiFailures = apiFailures + 1
                    If apiFailures >= 3 Then
                        If MsgBox("翻译过程中遇到多次错误: " & translatedText & vbCrLf & "是否继续尝试后续单元格？", vbYesNo + vbQuestion) = vbNo Then
                            Exit For
                        End If
                        apiFailures = 0 ' Reset counter if user wants to continue
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim cleanText As String

    ' Basic validation
    cleanText = Trim(text)
    If cleanText = "" Then
        CallQwenAPI = ""
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY_MISSING"
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(cleanText) & "}" & _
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
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbCritical
                CallQwenAPI = "Error: EMPTY_CHOICES"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: INVALID_FORMAT"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: HTTP_" & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles special characters and non-ASCII for maximum compatibility
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)
        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII as \uXXXX
                Dim hexVal As String
                Dim unsignedC As Long
                unsignedC = c
                If unsignedC < 0 Then unsignedC = unsignedC + 65536
                hexVal = Hex(unsignedC)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Removing BOM)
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
    stream.Close

    ' Remove BOM if present (EF BB BF)
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            ReDim strippedBytes(UBound(bytes) - 3)
            Dim i As Long
            For i = 0 To UBound(strippedBytes)
                strippedBytes(i) = bytes(i + 3)
            Next i
            StringToUTF8Bytes = strippedBytes
            Exit Function
        End If
    End If
    StringToUTF8Bytes = bytes
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    On Error Resume Next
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
