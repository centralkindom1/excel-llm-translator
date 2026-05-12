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
    Dim ClearCacheMenu As CommandBarControl

    ' Ensure cleanup first
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Menu
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Menu
        Set ClearCacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With ClearCacheMenu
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

' User Defined Function for direct cell use
' Usage: =QWEN_TRANSLATE(A1)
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
        QWEN_TRANSLATE = TranslationCache(strText)
        Exit Function
    End If

    ' Call API
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" And Left(result, 6) <> "Error:" Then
        TranslationCache(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Manual Cache Clear
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", 64 ' vbInformation
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the UsedRange
    Set selectedRange = Selection
    Set targetRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If targetRange Is Nothing Then
        MsgBox "选定范围内没有可处理的内容。", 64
        Exit Sub
    End If

    total = targetRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", 4 + 32) = 7 Then ' vbYesNo + vbQuestion = 4+32, vbNo = 7
            Exit Sub
        End If
    End If

    ' Disable automatic calculation for better performance
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    count = 0

    For Each cell In targetRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                translatedText = QWEN_TRANSLATE(sourceText)

                ' If API fails during batch, ask user
                If Left(translatedText, 6) = "Error:" Then
                    Application.Cursor = -4143
                    If MsgBox("翻译过程中遇到错误: " & translatedText & Chr(13) & Chr(10) & "是否继续处理剩余单元格？", 4 + 48) = 7 Then ' vbYesNo + vbExclamation
                        GoTo Cleanup
                    End If
                    Application.Cursor = 2
                ElseIf translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
        DoEvents
    Next cell

Cleanup:
    Application.Calculation = oldCalculation
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", 64 ' vbInformation = 64
    End If
End Sub

' API Call Logic
' SilentMode: If True, returns error message as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim errorMsg As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        errorMsg = "请在代码中设置您的 API_KEY"
        If Not SilentMode Then MsgBox errorMsg, 16 ' vbCritical = 16
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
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
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                errorMsg = "API 返回的 choices 为空"
                If Not SilentMode Then MsgBox errorMsg, 16
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            errorMsg = "API 返回格式异常: 找不到 choices 字段"
            If Not SilentMode Then MsgBox errorMsg, 16
            CallQwenAPI = "Error: Invalid response format"
        End If
    Else
        errorMsg = "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox errorMsg, 16
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    errorMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errorMsg, 16
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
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
            Case 8:  res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9:  res = res & "\t"
            Case 0 To 31, 127 To 65535
                Dim hexVal As String
                Dim unsignedC As Long
                If c < 0 Then unsignedC = c + 65536 Else unsignedC = c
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
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    Dim bytes() As Byte
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim newBytes() As Byte
            ReDim newBytes(UBound(bytes) - 3)
            Dim j As Long
            For j = 0 To UBound(newBytes)
                newBytes(j) = bytes(j + 3)
            Next j
            StringToUTF8Bytes = newBytes
            stream.Close
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Or IsEmpty(bytes) Then Exit Function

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
