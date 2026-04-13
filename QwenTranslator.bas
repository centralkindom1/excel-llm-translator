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

' User Defined Function for Excel Formulas
' 使用方法: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim strText As String

    If IsError(text) Then
        QWEN_TRANSLATE = "#VALUE!"
        Exit Function
    End If

    strText = Trim(CStr(text))
    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache(strText)
        Exit Function
    End If

    ' Call API
    Dim result As String
    result = CallQwenAPI(strText, True) ' Silent mode for UDF

    ' Cache result if successful (non-empty)
    If result <> "" And Left(result, 6) <> "[错误]" Then
        TranslationCache(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
' Iterates through all 'Cell' bars to handle different Excel views
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl

    Call RemoveFromContextMenu

    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set MyClearMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With MyClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As CommandBar
    On Error Resume Next
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
        End If
    Next bar
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process cells within the used range of the sheet
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, selectedRange.Worksheet.UsedRange)

    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格（含空值），翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In workRange
        ' Ensure UI responsiveness
        DoEvents

        ' Only translate cells with text, not empty, and not numeric/error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            If Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    ' Check Cache First
                    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

                    If TranslationCache.Exists(sourceText) Then
                        translatedText = TranslationCache(sourceText)
                    Else
                        translatedText = CallQwenAPI(sourceText, skipErrors)
                        ' Cache result if successful
                        If translatedText <> "" And Left(translatedText, 6) <> "[错误]" Then
                            TranslationCache(sourceText) = translatedText
                        End If
                    End If

                    If translatedText <> "" Then
                        If Left(translatedText, 6) = "[错误]" Then
                            If Not skipErrors Then
                                Select Case MsgBox("单元格 " & cell.Address & " 翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误？", vbAbortRetryIgnore + vbCritical)
                                    Case vbAbort
                                        GoTo Cleanup
                                    Case vbIgnore
                                        skipErrors = True
                                End Select
                            End If
                        Else
                            cell.Value = translatedText
                        End If
                    End If
                End If
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译任务结束。已处理 " & count & " 个文本单元格。", vbInformation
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
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[错误] 未设置 API KEY"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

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
                CallQwenAPI = "[错误] choices为空"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "[错误] 格式异常"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[错误] " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "[错误] " & Err.Description
End Function

' Clear session-based translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    Else
        MsgBox "缓存为空，无需清空。", vbInformation
    End If
End Sub

' Helper: Escape string for JSON
' Handles control characters and ensures safe transmission
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs or non-standard characters by normalizing AscW
        If c < 0 Then c = c + 65536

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
                ' Escape control characters and non-ASCII as \uXXXX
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

    ' Position 0 is the beginning. Some versions might include BOM.
    ' ADODB.Stream writes BOM (EF BB BF) for UTF-8 by default.
    ' Let's ensure we are sending what the API expects.
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Check for BOM (EF BB BF) and skip if present
    Dim bytes() As Byte
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ' BOM detected, create a new array without it
            Dim noBOM() As Byte
            ReDim noBOM(UBound(bytes) - 3)
            Dim j As Long
            For j = 0 To UBound(noBOM)
                noBOM(j) = bytes(j + 3)
            Next j
            StringToUTF8Bytes = noBOM
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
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
