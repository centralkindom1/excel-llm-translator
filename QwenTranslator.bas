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

' Module-level cache
Private pCache As Object

' Get or initialize cache
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set Cache = pCache
End Property

' Clear Cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' User Defined Function (UDF) for Excel formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim strText As String

    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Input is an error value"
        Exit Function
    End If

    strText = Trim(CStr(text))
    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If Cache.Exists(strText) Then
        QWEN_TRANSLATE = Cache.Item(strText)
        Exit Function
    End If

    ' Call API (SilentMode = True)
    Dim result As String
    result = CallQwenAPI(strText, True)

    ' Update Cache if successful
    If Not result Like "Error: *" Then
        Cache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column menus
    bars = Array("Cell", "Row", "Column")

    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next barName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    Dim i As Integer

    On Error Resume Next
    bars = Array("Cell", "Row", "Column")
    For Each barName In bars
        With Application.CommandBars(barName)
            ' Loop backwards to safely delete multiple items
            For i = .Controls.Count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next barName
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
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process used range within selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    On Error GoTo ErrorHandler

    For Each cell In selectedRange
        ' Only translate cells with text and not error/numeric
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                sourceText = Trim(CStr(cell.Value))

                ' Check Cache
                If Cache.Exists(sourceText) Then
                    translatedText = Cache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, skipErrors)
                    If Not translatedText Like "Error: *" Then
                        Cache.Item(sourceText) = translatedText
                    End If
                End If

                If Not translatedText Like "Error: *" And translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf translatedText Like "Error: *" And Not skipErrors Then
                    If MsgBox("翻译过程中遇到错误：" & vbCrLf & translatedText & vbCrLf & vbCrLf & "是否跳过后续错误并继续？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        GoTo Finalize
                    End If
                End If
            End If
        End If
    Next cell

Finalize:
    Application.Cursor = xlDefault
    Application.Calculation = oldCalculation
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
    Exit Sub

ErrorHandler:
    MsgBox "发生意外错误: " & Err.Description, vbCritical
    Resume Finalize
End Sub

' API Call Logic
' SilentMode: True for UDF, False for batch processing with message boxes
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

    ' Set timeouts: resolve, connect, send, receive (ms)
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
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid response format"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (Handles non-ASCII and control characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    Dim i As Long
    Dim c As Long
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Normalize AscW for characters > 32767
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' Line feed
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII to \uXXXX
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Strips BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim fullBytes As Variant

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    fullBytes = stream.Read

    ' Strip BOM (EF BB BF) if present
    If Not IsNull(fullBytes) Then
        If UBound(fullBytes) >= 2 Then
            If fullBytes(0) = &HEF And fullBytes(1) = &HBB And fullBytes(2) = &HBF Then
                stream.Position = 3
                StringToUTF8Bytes = stream.Read
            Else
                StringToUTF8Bytes = fullBytes
            End If
        Else
            StringToUTF8Bytes = fullBytes
        End If
    End If
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (Handles BOM)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then Exit Function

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

    ' Double check if BOM is still there (sometimes ADODB.Stream doesn't strip it)
    If Left(UTF8BytesToString, 1) = ChrW(&HFEFF) Then
        UTF8BytesToString = Mid(UTF8BytesToString, 2)
    End If
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
