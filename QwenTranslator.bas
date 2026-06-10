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

' Global translation cache
Private translationCache As Object

' Excel User Defined Function (UDF)
' Usage: =QWEN_TRANSLATE(A1)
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

    ' Call API in silent mode for UDF to avoid message boxes
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Clear translation cache
Public Sub ClearTranslationCache()
    Set translationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu (Cell, Row, Column)
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim bars As Variant
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl
    Dim i As Integer

    ' Target common command bars
    bars = Array("Cell", "Row", "Column")

    ' Ensure clean state first
    Call RemoveFromContextMenu

    For i = LBound(bars) To UBound(bars)
        Set bar = Application.CommandBars(bars(i))

        ' Add Translate Button
        Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set MyClearMenu = bar.Controls.Add(Type:=1, temporary:=True)
        With MyClearMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser icon
        End With
    Next i
End Sub

' Remove from right-click menus
Public Sub RemoveFromContextMenu()
    Dim bar As CommandBar
    Dim bars As Variant
    Dim i As Integer
    Dim j As Integer

    On Error Resume Next
    bars = Array("Cell", "Row", "Column")
    For i = LBound(bars) To UBound(bars)
        Set bar = Application.CommandBars(bars(i))
        ' Delete in reverse to avoid index shift issues
        For j = bar.Controls.Count To 1 Step -1
            If bar.Controls(j).Caption = "Qwen 翻译" Or bar.Controls(j).Caption = "清空翻译缓存" Then
                bar.Controls(j).Delete
            End If
        Next j
    Next i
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
    Dim apiErrorCount As Integer
    Dim userAbort As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process the intersection of selection and used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格（包括空单元格），翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Setup error handling to ensure state is restored
    On Error GoTo CleanUp

    ' Disable calculations for speed
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    count = 0
    apiErrorCount = 0
    userAbort = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译 (" & count & " / " & total & ")..."
            DoEvents

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                translatedText = CallQwenAPI(sourceText)

                If Left(translatedText, 5) = "Error" Then
                    apiErrorCount = apiErrorCount + 1
                    If apiErrorCount >= 3 Then
                        If MsgBox("翻译过程中连续出现错误，是否继续？" & vbCrLf & translatedText, vbYesNo + vbExclamation) = vbNo Then
                            userAbort = True
                            Exit For
                        End If
                        apiErrorCount = 0 ' Reset counter if user wants to continue
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

CleanUp:
    ' Restore environment state
    On Error Resume Next
    If oldCalculation <> 0 Then Application.Calculation = oldCalculation
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Err.Number <> 0 Then
        MsgBox "发生非预期错误: " & Err.Description, vbCritical
    ElseIf Not userAbort And count > 0 Then
        MsgBox "处理完成！已尝试翻译 " & count & " 个单元格。", vbInformation
    End If
    On Error GoTo 0
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Initialize cache if needed
    If translationCache Is Nothing Then
        Set translationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache first
    If translationCache.Exists(text) Then
        CallQwenAPI = translationCache(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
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
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                translationCache(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters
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
            Case 34: res = res & "\"""
            Case 92: res = res & "\\"
            Case 47: res = res & "/"
            Case 8: res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9: res = res & "\t"
            Case 0 To 31, 127 To 65535
                ' Normalize AscW for characters > 32767
                If c < 0 Then c = c + 65536
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Stripping BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim utf8Bytes() As Byte
    Dim resultBytes() As Byte
    Dim i As Long

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    utf8Bytes = stream.Read
    stream.Close

    ' Check for UTF-8 BOM (EF BB BF) and strip it if present
    If UBound(utf8Bytes) >= 2 Then
        If utf8Bytes(0) = &HEF And utf8Bytes(1) = &HBB And utf8Bytes(2) = &HBF Then
            ReDim resultBytes(UBound(utf8Bytes) - 3)
            For i = 0 To UBound(resultBytes)
                resultBytes(i) = utf8Bytes(i + 3)
            Next i
            StringToUTF8Bytes = resultBytes
            Exit Function
        End If
    End If

    StringToUTF8Bytes = utf8Bytes
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Or IsEmpty(bytes) Then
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
    UTF8BytesToString = stream.ReadText
    stream.Close

    ' Strip BOM from resulting string if present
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
