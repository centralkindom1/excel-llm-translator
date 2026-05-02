Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Features: Bidirectional translation, UDF, Context Menu, Cache
' ==========================================================

Option Explicit

' Configuration
' 注意：API Key 已硬编码。请确保您的账户余额充足。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache
Private mCache As Object

' Initialize or get cache
Private Function GetCache() As Object
    If mCache Is Nothing Then
        Set mCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = mCache
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not mCache Is Nothing Then
        mCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", 64 ' vbInformation
End Sub

' Add to right-click menu
' 提示：如果导入后右键菜单没出现，请手动运行此过程或重新打开 Excel
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl
    Dim menuNames As Variant
    Dim i As Integer

    ' Ensure we start clean to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column context menus for better accessibility
    menuNames = Array("Cell", "Row", "Column")

    For i = LBound(menuNames) To UBound(menuNames)
        On Error Resume Next
        Set ContextMenu = Application.CommandBars(menuNames(i))
        If Not ContextMenu Is Nothing Then
            ' Add Translate Button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, Temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set ClearBtn = ContextMenu.Controls.Add(Type:=1, Temporary:=True)
            With ClearBtn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Clear icon
            End With
        End If
        On Error GoTo 0
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Dim menuNames As Variant
    menuNames = Array("Cell", "Row", "Column")

    Dim i As Integer
    For i = LBound(menuNames) To UBound(menuNames)
        Application.CommandBars(menuNames(i)).Controls("Qwen 翻译").Delete
        Application.CommandBars(menuNames(i)).Controls("清空翻译缓存").Delete
    Next i
    On Error GoTo 0
End Sub

' UDF: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "#VALUE!"
        Exit Function
    End If

    Dim sText As String
    sText = Trim(CStr(text))

    If sText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check cache
    If GetCache().Exists(sText) Then
        QWEN_TRANSLATE = GetCache().Item(sText)
        Exit Function
    End If

    ' Call API in silent mode
    QWEN_TRANSLATE = CallQwenAPI(sText, True)

    ' Cache result if successful
    If QWEN_TRANSLATE <> "" And Not QWEN_TRANSLATE Like "Error: *" Then
        GetCache().Item(sText) = QWEN_TRANSLATE
    End If
End Function

' Main entry point for selection translation (Batch Mode)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCells As Long
    Dim userResponse As VbMsgBoxResult
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only work on cells within the used range of the sheet
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workRange Is Nothing Then
        MsgBox "选中区域内没有可翻译的内容。", 64
        Exit Sub
    End If

    ' Count non-empty and non-numeric cells
    totalCells = 0
    For Each cell In workRange
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            totalCells = totalCells + 1
        End If
    Next cell

    If totalCells = 0 Then
        MsgBox "未找到需要翻译的文本内容。", 64
        Exit Sub
    End If

    ' Threshold check
    If totalCells > 50 Then
        If MsgBox("您选择了 " & totalCells & " 个待翻译单元格，可能需要较长时间，是否继续？", 33) = 2 Then ' vbOKCancel = 1+32, vbCancel = 2
            Exit Sub
        End If
    End If

    ' Speed up and keep UI responsive
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    processedCount = 0

    On Error GoTo Cleanup

    For Each cell In workRange
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processedCount & " / " & totalCells & ")..."
                DoEvents

                ' Check cache first
                If GetCache().Exists(sourceText) Then
                    translatedText = GetCache().Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, True)
                    ' Cache it
                    If translatedText <> "" And Not translatedText Like "Error: *" Then
                        GetCache().Item(sourceText) = translatedText
                    End If
                End If

                ' Apply result if not error
                If translatedText <> "" And Not translatedText Like "Error: *" Then
                    cell.Value = translatedText
                ElseIf translatedText <> "" Then
                    ' Show error and ask to continue or abort
                    userResponse = MsgBox("翻译出错: " & translatedText & Chr(10) & "是否继续翻译剩余单元格？", 307) ' vbYesNoCancel + vbCritical
                    If userResponse = 7 Then ' vbNo
                        Exit For
                    ElseIf userResponse = 2 Then ' vbCancel
                        GoTo Cleanup
                    End If
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False
    Application.Calculation = oldCalculation

    If processedCount > 0 Then
        MsgBox "处理完成！已尝试翻译 " & processedCount & " 个单元格。", 64
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseBody As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", 16
        CallQwenAPI = "Error: API Key Missing"
        Exit Function
    End If

    ' System prompt handles bidirectional translation logic
    ' We escape the user text properly for JSON
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Detect the language of the input. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Return ONLY the translated text without any explanation or conversational filler.""}," & _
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
        responseBody = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(responseBody)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            CallQwenAPI = "Error: Invalid API response format"
        End If
    Else
        Dim errMsg As String
        On Error Resume Next
        errMsg = UTF8BytesToString(http.ResponseBody)
        On Error GoTo ErrorHandler
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(10) & errMsg, 16
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "发生错误: " & Err.Description, 16
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (Supports Unicode)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case code
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b" ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9:  res = res & "\t" ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape as \uXXXX
                Dim hexVal As String
                ' Handle negative AscW results for high Unicode points
                Dim unsignedCode As Long
                unsignedCode = code
                If unsignedCode < 0 Then unsignedCode = unsignedCode + 65536

                hexVal = Hex(unsignedCode)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array using ADODB.Stream
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    ' Position 0 might contain BOM, but usually WriteText with utf-8 adds it
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' To remove UTF-8 BOM (EF BB BF) if present
    Dim bytes() As Byte
    On Error Resume Next
    bytes = stream.Read

    If Err.Number = 0 And Not IsEmpty(bytes) Then
        If UBound(bytes) >= 2 Then
            If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
                ' Strip BOM
                Dim strippedBytes() As Byte
                ReDim strippedBytes(UBound(bytes) - 3)
                Dim j As Long
                For j = 0 To UBound(strippedBytes)
                    strippedBytes(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = bytes
            End If
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If
    On Error GoTo 0

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String using ADODB.Stream
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then Exit Function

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
