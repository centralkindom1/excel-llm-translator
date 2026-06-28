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
Private TranslationCache As Object

' --- Context Menu Management ---

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim Bars As Variant
    Dim i As Integer

    ' List of command bars to add the menu to (Cell, Row, Column)
    Bars = Array("Cell", "Row", "Column")

    ' First remove existing ones
    Call RemoveFromContextMenu

    For i = LBound(Bars) To UBound(Bars)
        Set Bar = Application.CommandBars(Bars(i))

        ' Add Translation button
        Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bars As Variant
    Dim Bar As CommandBar
    Dim i As Integer
    Dim j As Integer

    Bars = Array("Cell", "Row", "Column")
    On Error Resume Next
    For i = LBound(Bars) To UBound(Bars)
        Set Bar = Application.CommandBars(Bars(i))
        ' Loop backwards to safely delete
        For j = Bar.Controls.Count To 1 Step -1
            If Bar.Controls(j).Caption = "Qwen 翻译" Or Bar.Controls(j).Caption = "清空翻译缓存" Then
                Bar.Controls(j).Delete
            End If
        Next j
    Next i
    On Error GoTo 0
End Sub

' --- Main Functionalities ---

' User Defined Function (UDF) for use in formulas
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

    ' SilentMode = True for UDF to avoid message boxes during calculation
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation (Batch Mode)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim startTime As Double
    Dim prevCalcMode As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "选中区域不包含有效内容。", vbExclamation
        Exit Sub
    End If

    total = selectedRange.Cells.count

    ' Confirmation for large range
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Save state and optimize
    prevCalcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    startTime = Timer
    count = 0

    On Error GoTo CleanUp

    For Each cell In selectedRange
        ' Skip if it's an error value
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            ' Only translate cells with text and not purely numeric
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                translatedText = CallQwenAPI(sourceText, False)

                ' If user cancelled or error occurred in CallQwenAPI, it might return empty
                ' We handle that inside CallQwenAPI with MsgBox if SilentMode is False
                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    ' If an error occurred and user wants to abort
                    If MsgBox("翻译过程中遇到错误。是否继续处理剩余单元格？", vbYesNo + vbQuestion) = vbNo Then
                        GoTo CleanUp
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = prevCalcMode
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！" & vbCrLf & _
               "已处理单元格: " & count & vbCrLf & _
               "耗时: " & Format(Timer - startTime, "0.0") & " 秒", vbInformation
    Else
        MsgBox "未发现需要翻译的有效文本。", vbInformation
    End If
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' --- Core API Logic ---

' API Call Logic
' SilentMode: If True, returns error message as string and doesn't show MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialization of Cache
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache first
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[Error: Missing API Key]"
        Exit Function
    End If

    ' Prepare JSON payload
    ' Bidirectional translation logic is defined in the system prompt
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (Resolve, Connect, Send, Receive) in milliseconds
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Use ResponseBody and manual UTF-8 decoding to avoid encoding issues in Excel 2007
        response = UTF8BytesToString(http.ResponseBody)

        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        ' Validate Structure
        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Save to cache
                TranslationCache.Add text, result
                CallQwenAPI = result
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "[Error: Empty choices]"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "[Error: Invalid JSON structure]"
        End If
    Else
        Dim errDesc As String
        errDesc = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDesc & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[Error: " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    Dim errMsg As String
    errMsg = "Error " & Err.Number & ": " & Err.Description
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & errMsg, vbCritical
    CallQwenAPI = "[Error: " & Err.Description & "]"
End Function

' --- Helper Functions ---

' Helper: Escape string for JSON (Supports Unicode)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Normalizing AscW result for characters > 32767
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9:  res = res & "\t"
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & char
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

    ' Strip BOM (EF BB BF) if present (Excel 2007/ADODB.Stream usually adds it)
    Dim fullBytes As Variant
    fullBytes = stream.Read

    If Not IsEmpty(fullBytes) Then
        If UBound(fullBytes) >= 2 Then
            ' Check for UTF-8 BOM: EF BB BF (239 187 191)
            If (fullBytes(0) And 255) = 239 And (fullBytes(1) And 255) = 187 And (fullBytes(2) And 255) = 191 Then
                If UBound(fullBytes) = 2 Then
                    ' Only BOM present
                    StringToUTF8Bytes = Empty
                Else
                    ' Extract everything after BOM
                    Dim strippedStream As Object
                    Set strippedStream = CreateObject("ADODB.Stream")
                    strippedStream.Type = 1
                    strippedStream.Open
                    stream.Position = 3
                    stream.CopyTo strippedStream
                    strippedStream.Position = 0
                    StringToUTF8Bytes = strippedStream.Read
                    strippedStream.Close
                End If
            Else
                StringToUTF8Bytes = fullBytes
            End If
        Else
            StringToUTF8Bytes = fullBytes
        End If
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then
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

    ' ADODB.Stream automatically handles BOM when reading text
    UTF8BytesToString = stream.ReadText
    stream.Close
End Function

' --- Auto Procedures ---

' Should be in a standard module to work as Auto_Open
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
