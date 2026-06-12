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
Private TranslationCache As Object

' Excel User Defined Function (UDF) for cell formulas
' Use: =QWEN_TRANSLATE(A1)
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

    ' Check Cache
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    If TranslationCache.Exists(cleanText) Then
        QWEN_TRANSLATE = TranslationCache(cleanText)
        Exit Function
    End If

    ' Call API
    Dim result As String
    result = CallQwenAPI(cleanText, True) ' Use SilentMode for UDF

    If result <> "" Then
        TranslationCache(cleanText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "Translation Error"
    End If
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", 64 ' vbInformation
End Sub

' Add to right-click menu
' This is public so users can run it manually if Auto_Open is disabled
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim barName As Variant

    ' Refresh menu first
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column context menus
    bars = Array("Cell", "Row", "Column")

    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Qwen Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Clear Cache button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next barName
End Sub

' Remove from right-click menu (robust)
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    Dim i As Long

    bars = Array("Cell", "Row", "Column")
    On Error Resume Next
    For Each barName In bars
        With Application.CommandBars(barName)
            ' Loop backwards to safely delete multiple potential duplicates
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
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process intersection of selection and used range
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance and UI setup
    On Error GoTo CleanUp
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    count = 0
    skipErrors = False

    For Each cell In targetRange
        ' Only translate cells with text, not errors or pure numbers
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                sourceText = Trim(CStr(cell.Value))

                ' Use Cache if possible
                If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

                If TranslationCache.Exists(sourceText) Then
                    translatedText = TranslationCache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText)
                    If translatedText <> "" Then
                        TranslationCache(sourceText) = translatedText
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("单元格 " & cell.Address & " 翻译失败。是否跳过后续错误并继续？", vbYesNoCancel + vbQuestion) = vbNo Then
                        GoTo CleanUp
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = oldCalculation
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
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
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
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices 字段", vbCritical
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON (Comprehensive)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle 16-bit signed to unsigned conversion for characters > 32767
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case Else
                If c < 32 Or c > 127 Then
                    ' Escape control characters and non-ASCII characters
                    Dim hexVal As String
                    hexVal = Hex(c)
                    res = res & "\u" & Right("0000" & hexVal, 4)
                Else
                    res = res & char
                End If
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (ADODB.Stream)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM if present (EF BB BF)
    Dim binaryData As Variant
    binaryData = stream.Read

    ' Check for BOM and strip it
    If Not IsNull(binaryData) Then
        If UBound(binaryData) >= 2 Then
            If binaryData(0) = 239 And binaryData(1) = 187 And binaryData(2) = 191 Then
                Dim stripped() As Byte
                Dim length As Long
                length = UBound(binaryData) - 2
                If length > 0 Then
                    ReDim stripped(length - 1)
                    Dim j As Long
                    For j = 0 To length - 1
                        stripped(j) = binaryData(j + 3)
                    Next j
                    StringToUTF8Bytes = stripped
                Else
                    StringToUTF8Bytes = binaryData ' Should not happen for normal strings
                End If
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = binaryData
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (ADODB.Stream)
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
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
