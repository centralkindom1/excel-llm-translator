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

' Cache for translation results
Private TranslationCache As Object

' Get or create cache
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyBtn As CommandBarControl
    Dim MyClearBtn As CommandBarControl

    ' Bar names for Cell, Row, and Column context menus
    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Delete if already exists
        On Error Resume Next
        ContextMenu.Controls("Qwen 翻译").Delete
        ContextMenu.Controls("清空翻译缓存").Delete
        On Error GoTo 0

        ' Add Translate Button
        Set MyBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyBtn
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set MyClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyClearBtn
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser or similar
        End With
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

' User Defined Function for in-cell translation
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim sourceText As String

    If IsError(text) Then
        QWEN_TRANSLATE = "Error in input"
        Exit Function
    End If

    sourceText = Trim(CStr(text))
    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If GetCache().Exists(sourceText) Then
        QWEN_TRANSLATE = GetCache().Item(sourceText)
        Exit Function
    End If

    ' Call API
    QWEN_TRANSLATE = CallQwenAPI(sourceText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim cache As Object
    Dim skipErrors As Boolean
    Dim currentCalc As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells within the used range to avoid performance issues
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    currentCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    count = 0
    Set cache = GetCache()
    skipErrors = False

    On Error Resume Next
    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & ")... " & Left(sourceText, 20)

                If cache.Exists(sourceText) Then
                    translatedText = cache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, True)
                    ' If API fails (returns empty), we might want to stop or skip
                    If translatedText = "" And Not skipErrors Then
                        If MsgBox("翻译中断。是否忽略后续错误？", vbYesNo + vbQuestion) = vbNo Then
                            Exit For
                        Else
                            skipErrors = True
                        End If
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

    Application.Calculation = currentCalc
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个文本单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: if True, don't show MsgBox for errors (useful for batch/UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-61df8f385a7c44239dc5b5410f929cca" = False And InStr(API_KEY, "sk-") = 0 Then
        If Not SilentMode Then MsgBox "请在代码中设置您的有效 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set reasonable timeouts (ms): Resolve, Connect, Send, Receive
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Add to cache
                GetCache().Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbExclamation
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String
    Dim hexVal As String
    Dim unsignedC As Long

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        Select Case c
            Case 34: res = res & "\""" ' "
            Case 92: res = res & "\\" ' \
            Case 8: res = res & "\b" ' backspace (Chr(8))
            Case 12: res = res & "\f" ' form feed (Chr(12))
            Case 10: res = res & "\n" ' line feed (Chr(10))
            Case 13: res = res & "\r" ' carriage return (Chr(13))
            Case 9: res = res & "\t" ' horizontal tab (Chr(9))
            Case 0 To 31, 127 To 65535, Is < 0
                ' Use \uXXXX for control characters and non-ASCII
                ' Note: AscW returns a signed integer, so negative values are for 32768-65535
                unsignedC = c
                If unsignedC < 0 Then unsignedC = unsignedC + 65536
                hexVal = Hex(unsignedC)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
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

    ' Skip BOM (EF BB BF) if present
    Dim fullBytes() As Byte
    fullBytes = stream.Read

    If UBound(fullBytes) >= 2 Then
        If fullBytes(0) = &HEF And fullBytes(1) = &HBB And fullBytes(2) = &HBF Then
            Dim i As Long
            ReDim bytes(UBound(fullBytes) - 3)
            For i = 0 To UBound(bytes)
                bytes(i) = fullBytes(i + 3)
            Next i
            StringToUTF8Bytes = bytes
        Else
            StringToUTF8Bytes = fullBytes
        End If
    Else
        StringToUTF8Bytes = fullBytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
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
