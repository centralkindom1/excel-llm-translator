Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Supports Bi-directional translation (ZH <-> EN)
' ==========================================================

Option Explicit

' --- Configuration ---
' Note: Please keep your API_KEY private.
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level Cache (Session-based)
Private Cache As Object

' --- Context Menu Management ---

' Add items to right-click menus (Cell, Row, Column)
Public Sub AddToContextMenu()
    Dim Bar As Variant
    Dim BarNames As Variant
    Dim MyMenu As CommandBarControl

    ' Initialize Cache if not exists
    If Cache Is Nothing Then Set Cache = CreateObject("Scripting.Dictionary")

    ' Clean up first to avoid duplicates
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    Dim i As Integer
    For i = LBound(BarNames) To UBound(BarNames)
        Set MyMenu = Application.CommandBars(BarNames(i)).Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        Set MyMenu = Application.CommandBars(BarNames(i)).Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next i
End Sub

' Remove items from right-click menus using reverse loop for safety
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim i As Integer, j As Integer
    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(BarNames) To UBound(BarNames)
        With Application.CommandBars(BarNames(i))
            For j = .Controls.Count To 1 Step -1
                If .Controls(j).Caption = "Qwen 翻译" Or .Controls(j).Caption = "清空翻译缓存" Then
                    .Controls(j).Delete
                End If
            Next j
        End With
    Next i
    On Error GoTo 0
End Sub

' --- Main Translation Routines ---

' Batch translation for selected range
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim prevCalc As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the UsedRange
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", 36) = 7 Then ' 36 = vbYesNo + vbQuestion, 7 = vbNo
            Exit Sub
        End If
    End If

    ' Speed up by disabling calculations
    prevCalc = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait

    count = 0
    For Each cell In workRange
        ' Skip empty or error cells
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & ")... " & Left(sourceText, 20)

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If

                ' Keep Excel responsive
                If count Mod 5 = 0 Then DoEvents
            End If
        End If
    Next cell

    Application.Cursor = -4143 ' xlDefault
    Application.Calculation = prevCalc
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", 64 ' 64 = vbInformation
    End If
End Sub

' User Defined Function (UDF) for cell formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As Variant
    If IsError(text) Then
        QWEN_TRANSLATE = text
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    If IsNumeric(strText) Then
        QWEN_TRANSLATE = strText
        Exit Function
    End If

    ' UDFs should be silent
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Clear the session cache
Public Sub ClearTranslationCache()
    If Not Cache Is Nothing Then
        Cache.RemoveAll
        MsgBox "翻译缓存已清空。", 64
    End If
End Sub

' --- API Interaction Logic ---

Private Function CallQwenAPI(ByVal text As String, ByVal SilentMode As Boolean) As String
    ' 1. Check Cache first
    If Cache Is Nothing Then Set Cache = CreateObject("Scripting.Dictionary")
    If Cache.Exists(text) Then
        CallQwenAPI = Cache.Item(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请先在 QwenTranslator 模块中配置有效的 API_KEY。", 16 ' 16 = vbCritical
        CallQwenAPI = "#API_KEY_MISSING!"
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim systemPrompt As String

    systemPrompt = "You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes."

    ' Construct JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": """ & systemPrompt & """}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    ' Set timeouts: resolve, connect, send, receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(responseText)

        ' Safe navigation of JSON structure
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                Dim result As String
                result = json("choices")(1)("message")("content")
                ' Store in cache
                Cache.Item(text) = result
                CallQwenAPI = result
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回结构异常。", 16
        CallQwenAPI = "#FORMAT_ERROR!"
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (" & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & Chr(10) & UTF8BytesToString(http.ResponseBody), 16
        CallQwenAPI = "#API_ERR_" & http.Status & "!"
    End If
    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "错误: " & Err.Description, 16
    CallQwenAPI = "#ERROR!"
End Function

' --- Helper Functions ---

' Robust JSON Escaping for VBA (Handles Unicode and Control Characters)
Private Function JsonEscape(ByVal text As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(text)
        char = Mid(text, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs if necessary, but AscW is usually enough for Basic Multilingual Plane
        If c < 0 Then c = c + 65536 ' Convert to unsigned

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 47: res = res & "\/" ' Forward slash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters as \uXXXX
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Convert String to UTF-8 Byte Array (Strip BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read all bytes
    Dim binaryData As Variant
    binaryData = stream.Read

    ' Check for UTF-8 BOM (EF BB BF) and strip it if it exists
    ' This ensures the API correctly interprets the payload
    If Not IsNull(binaryData) Then
        If UBound(binaryData) >= 2 Then
            If binaryData(0) = 239 And binaryData(1) = 187 And binaryData(2) = 191 Then
                ' Create a new stream to hold the data without BOM
                Dim newStream As Object
                Set newStream = CreateObject("ADODB.Stream")
                newStream.Type = 1
                newStream.Open
                stream.Position = 3
                stream.CopyTo newStream
                newStream.Position = 0
                StringToUTF8Bytes = newStream.Read
                newStream.Close
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = binaryData
    stream.Close
End Function

' Convert UTF-8 Byte Array to String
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

' --- Workbook Events ---

' These procedures will run automatically if the code is in a standard module
' and the file is opened/closed. Note: For .xlam, these are best placed in ThisWorkbook.
' But for easy import, we keep them here with clear instructions.

Public Sub Auto_Open()
    On Error Resume Next
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    Call RemoveFromContextMenu
End Sub
