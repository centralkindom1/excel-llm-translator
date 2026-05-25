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

' Cache
Private TranslationCache As Object

' Excel UDF for formula use: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Input is an error value"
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
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' API Call (Silent mode for UDF)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        TranslationCache.Item(strText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "Translation Error"
    End If
End Function

' Clear Cache Utility
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl

    ' We want to add it to Cell, Row, and Column right-click menus
    BarNames = Array("Cell", "Row", "Column")

    ' First remove old ones to avoid duplicates
    Call RemoveFromContextMenu

    For Each BarName In BarNames
        On Error Resume Next
        Set ContextMenu = Application.CommandBars(BarName)
        If Not ContextMenu Is Nothing Then
            ' Add Translate button
            Set MyMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set MyClearMenu = ContextMenu.Controls.Add(Type:=msoControlButton, temporary:=True)
            With MyClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser or similar
            End With
        End If
        On Error GoTo 0
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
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
    Dim prevCalc As Long
    Dim abortTranslation As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only intersect with used range to avoid processing millions of empty cells
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then
        MsgBox "未选中有内容的单元格", vbExclamation
        Exit Sub
    End If

    total = targetRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Optimization and UI
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0
    abortTranslation = False

    ' Initialize Cache if needed
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    For Each cell In targetRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & "): " & Left(sourceText, 20) & "..."
                DoEvents ' Keep UI responsive

                ' Check Cache
                If TranslationCache.Exists(sourceText) Then
                    cell.Value = TranslationCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText)
                    If translatedText <> "" Then
                        cell.Value = translatedText
                        TranslationCache.Item(sourceText) = translatedText
                    Else
                        ' Error handled in CallQwenAPI, but we might want to stop if user wants to abort
                        If MsgBox("API 调用失败，是否继续后续翻译？", vbYesNo + vbQuestion) = vbNo Then
                            abortTranslation = True
                            Exit For
                        End If
                    End If
                End If
            End If
        End If
    Next cell

    ' Restore settings
    Application.Calculation = prevCalc
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Not abortTranslation Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    Else
        MsgBox "已中止翻译。已处理 " & count & " 个单元格。", vbWarning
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
        CallQwenAPI = "Error: Missing API_KEY"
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

' Helper: Escape string for JSON (handling Unicode and control characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim charCode As Long

    res = ""
    For i = 1 To Len(str)
        c = AscW(Mid(str, i, 1))
        If c < 0 Then charCode = c + 65536 Else charCode = c

        Select Case charCode
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' forward slash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape as \uXXXX
                Dim hexVal As String
                hexVal = Hex(charCode)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & Mid(str, i, 1)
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

    ' Skip BOM if present
    Dim data As Variant
    data = stream.Read

    ' Check for UTF-8 BOM (EF BB BF)
    If Not IsNull(data) Then
        If UBound(data) >= 2 Then
            If data(0) = &HEF And data(1) = &HBB And data(2) = &HBF Then
                ' Extract data without BOM
                Dim i As Long
                Dim length As Long
                length = UBound(data) - 2
                If length > 0 Then
                    Dim newData() As Byte
                    ReDim newData(length - 1)
                    For i = 0 To length - 1
                        newData(i) = data(i + 3)
                    Next i
                    StringToUTF8Bytes = newData
                Else
                    StringToUTF8Bytes = Empty
                End If
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = data
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Or IsNull(bytes) Then
        UTF8BytesToString = ""
        Exit Function
    End If

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    Dim res As String
    res = stream.ReadText

    ' Strip UTF-8 BOM if present at the beginning of string
    If Len(res) > 0 Then
        If Left(res, 1) = ChrW(&HFEFF) Then
            res = Mid(res, 2)
        End If
    End If

    UTF8BytesToString = res
    stream.Close
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
