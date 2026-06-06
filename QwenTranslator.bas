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
Private TranslationCache As Object
' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Cell is for standard view, Row/Column for header clicks
    BarNames = Array("Cell", "Row", "Column")

    ' First remove any existing ones to avoid duplicates
    Call RemoveFromContextMenu

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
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
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim i As Integer

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        With Application.CommandBars(BarName)
            ' Loop backwards to safely delete multiple items
            For i = .Controls.count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next BarName
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCells As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process cells within the used range of the sheet
    Set workingRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workingRange Is Nothing Then Exit Sub

    totalCells = workingRange.Cells.count

    If totalCells > 50 Then
        If MsgBox("您选择了 " & totalCells & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Disable calculations and UI updates for performance
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    processedCount = 0
    skipErrors = False

    For Each cell In workingRange
        ' Basic safety checks
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            ' Only translate non-empty non-numeric strings
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processedCount & " / " & totalCells & ")..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, skipErrors)

                ' If API returns error (starting with "Error:") and not in skip mode
                If Left(translatedText, 6) = "Error:" And Not skipErrors Then
                    Dim result As VbMsgBoxResult
                    result = MsgBox(translatedText & vbCrLf & "是否跳过后续错误并继续？", vbYesNoCancel + vbCritical)
                    If result = vbYes Then
                        skipErrors = True
                    ElseIf result = vbCancel Then
                        GoTo Cleanup
                    End If
                End If

                If Left(translatedText, 6) <> "Error:" And translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.Calculation = oldCalculation

    If processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个文本单元格。", vbInformation
    End If
End Sub

' User Defined Function (UDF) for direct cell use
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

    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    escapedText = JsonEscape(text)

    ' Prepare JSON payload manually to ensure correct structure
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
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
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Update cache
                TranslationCache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 列表为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim ch As String

    res = ""
    For i = 1 To Len(str)
        ch = Mid(str, i, 1)
        c = AscW(ch)
        ' Handle surrogate pairs / unsigned 16-bit
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' forward slash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & ch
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
    bytes = stream.Read
    stream.Close

    ' Strip UTF-8 BOM (EF BB BF) if present
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim stripped() As Byte
            Dim length As Long
            length = UBound(bytes) - 2
            If length > 0 Then
                ReDim stripped(length - 1)
                Dim j As Long
                For j = 0 To length - 1
                    stripped(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = stripped
            Else
                StringToUTF8Bytes = Empty
            End If
            Exit Function
        End If
    End If
    StringToUTF8Bytes = bytes
End Function

' Helper: Convert UTF-8 Byte Array to String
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

    Dim res As String
    res = stream.ReadText
    stream.Close

    ' Detect and strip UTF-8 BOM if it appears in the resulting string
    If Len(res) > 0 Then
        If AscW(Left(res, 1)) = &HFEFF Or AscW(Left(res, 1)) = &HBBEF Then
            res = Mid(res, 2)
        End If
    End If
    UTF8BytesToString = res
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
