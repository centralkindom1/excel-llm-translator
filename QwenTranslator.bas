Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope OpenAI-compatible)
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Cache for translations to reduce API calls
Private TranslationCache As Object

' Add to right-click menus
Public Sub AddToContextMenu()
    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    Dim Bars As Variant
    Dim BarName As Variant
    Bars = Array("Cell", "Row", "Column")

    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    For Each BarName In Bars
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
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
            .FaceId = 1991 ' Refresh icon
        End With
    Next BarName
End Sub

' Remove from right-click menus
Public Sub RemoveFromContextMenu()
    Dim Bars As Variant
    Dim BarName As Variant
    Dim i As Long

    Bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In Bars
        With Application.CommandBars(BarName)
            ' Use reverse loop to safely delete controls
            For i = .Controls.Count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next BarName
    On Error GoTo 0
End Sub

' Clear the session-based translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for cell formulas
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

    ' Call API in silent mode for UDF
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim oldCalculation As XlCalculation

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process the intersection of selection and used range
    Set selectedRange = Selection
    Set workingRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workingRange Is Nothing Then
        MsgBox "选中区域没有内容。", vbInformation
        Exit Sub
    End If

    total = workingRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp

    ' Performance optimizations
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0

    For Each cell In workingRange
        ' Only translate cells with text and not numeric/errors
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents ' Keep UI responsive

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    ' If API failed and user chose to stop (handled in CallQwenAPI with MsgBox)
                    ' we don't need to do anything extra here
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.Calculation = oldCalculation

    If Err.Number <> 0 Then
        MsgBox "发生错误: " & Err.Description, vbCritical
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode = True: No message boxes (used by UDF)
' SilentMode = False: Show error messages (used by Batch)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialize Cache
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object

    ' Construct JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Use Body for UTF-8 compatibility
        responseText = UTF8BytesToString(http.ResponseBody)

        Set json = JsonConverter.ParseJson(responseText)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Add to cache
                TranslationCache.Add text, result
                CallQwenAPI = result
            Else
                If Not SilentMode Then MsgBox "API 返回的选择列表为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON format"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON, including Unicode support
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim unsignedC As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle signed AscW for characters > 32767
        If c < 0 Then
            unsignedC = c + 65536
        Else
            unsignedC = c
        End If

        Select Case unsignedC
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 47: res = res & "\/" ' Forward slash
            Case 8:  res = res & "\b" ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9:  res = res & "\t" ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters to \uXXXX
                res = res & "\u" & Right("0000" & Hex(unsignedC), 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
Private Function StringToUTF8Bytes(ByVal strText As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText strText
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Strip BOM if present (EF BB BF)
    Dim fullBytes As Variant
    fullBytes = stream.Read

    If Not IsNull(fullBytes) Then
        If UBound(fullBytes) >= 2 Then
            If fullBytes(0) = 239 And fullBytes(1) = 187 And fullBytes(2) = 191 Then
                ' Create a new array without BOM
                Dim size As Long
                size = UBound(fullBytes) - 3
                If size < 0 Then
                    StringToUTF8Bytes = Null
                Else
                    Dim strippedBytes() As Byte
                    ReDim strippedBytes(size)
                    Dim j As Long
                    For j = 0 To size
                        strippedBytes(j) = fullBytes(j + 3)
                    Next j
                    StringToUTF8Bytes = strippedBytes
                End If
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = fullBytes
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then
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

    Dim result As String
    result = stream.ReadText
    stream.Close

    ' Strip UTF-8 BOM if present in string
    If Left(result, 1) = ChrW(&HFEFF) Then
        UTF8BytesToString = Mid(result, 2)
    Else
        UTF8BytesToString = result
    End If
End Function

' Auto-run procedures
' Note: In some environments, Auto_Open might not trigger if in a standard module.
' Manual registration via right-click may be needed first time.
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
