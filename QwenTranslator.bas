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

' Module-level cache for translations
Private pTranslationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If pTranslationCache Is Nothing Then
        Set pTranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear translation cache
Public Sub ClearTranslationCache()
    Set pTranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for use in Excel formulas
' Usage: =QWEN_TRANSLATE(A1)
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

    ' Call API with SilentMode = True to avoid message boxes in formulas
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bars As Variant
    Dim Bar As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' Explicitly remove existing ones first
    Call RemoveFromContextMenu

    ' Add to Cell, Row and Column context menus
    Bars = Array("Cell", "Row", "Column")

    For Each Bar In Bars
        Set ContextMenu = Application.CommandBars(Bar)

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Refresh icon
        End With
    Next Bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bars As Variant
    Dim Bar As Variant

    On Error Resume Next
    Bars = Array("Cell", "Row", "Column")
    For Each Bar In Bars
        Application.CommandBars(Bar).Controls("Qwen 翻译").Delete
        Application.CommandBars(Bar).Controls("清空翻译缓存").Delete
    Next Bar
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
    Dim startTime As Double
    Dim oldCalculation As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "所选区域没有需要翻译的内容。", vbInformation
        Exit Sub
    End If

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格（含已使用区域），翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Optimization: Manual calculation and disable events
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.ScreenUpdating = False
    Application.Cursor = xlWait

    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric, and no errors
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                sourceText = Trim(CStr(cell.Value))

                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在通过 Qwen 翻译 (" & count & " / " & total & ")..."
                    DoEvents ' Keep UI responsive

                    translatedText = CallQwenAPI(sourceText, skipErrors)

                    If translatedText <> "" And InStr(translatedText, "Error:") = 0 Then
                        cell.Value = translatedText
                    ElseIf InStr(translatedText, "Error:") > 0 Then
                        If Not skipErrors Then
                            If MsgBox("翻译出错: " & translatedText & Chr(13) & "是否跳过后续错误并继续？", vbYesNo + vbQuestion) = vbYes Then
                                skipErrors = True
                            Else
                                GoTo Cleanup
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, suppress message boxes and return error as string
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    InitCache
    If pTranslationCache.Exists(text) Then
        CallQwenAPI = pTranslationCache.Item(text)
        Exit Function
    End If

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
                ' Cache the result
                pTranslationCache.Add text, CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回格式异常: choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid Response"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & http.Status
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters correctly for JSON payload
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        If c < 0 Then c = c + 65536 ' Handle overflow for characters > 32767

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 47: res = res & "\/"  ' forward slash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' newline
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape non-ASCII and control characters as \uXXXX
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Also handles removing UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte
    Dim cleanBytes() As Byte
    Dim i As Long

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    bytes = stream.Read
    stream.Close

    ' Remove BOM (EF BB BF) if present (3 bytes)
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ReDim cleanBytes(UBound(bytes) - 3)
            For i = 0 To UBound(cleanBytes)
                cleanBytes(i) = bytes(i + 3)
            Next i
            StringToUTF8Bytes = cleanBytes
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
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
