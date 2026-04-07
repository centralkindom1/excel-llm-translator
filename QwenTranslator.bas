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

' Module-level Cache
Private TranslationCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bar As CommandBar

    ' Remove existing items first
    Call RemoveFromContextMenu

    ' Iterate through all 'Cell' type command bars to ensure it appears in different views
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Add "Qwen 翻译"
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add "清空翻译缓存"
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Clear icon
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

' Utility to clear cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function for Excel Formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "[Error Value]"
        Exit Function
    End If

    Dim strText As String
    strText = CStr(text)

    If Trim(strText) = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result = "" Then
        QWEN_TRANSLATE = "[API Error/Empty]"
    Else
        QWEN_TRANSLATE = result
    End If
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize range to only included used cells within selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "选中区域内没有数据。", vbInformation
        Exit Sub
    End If

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric, and not error values
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = cell.Value
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    ' If API fails, ask user whether to continue
                    If MsgBox("翻译失败，是否跳过后续错误并继续？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If

                ' Allow UI to repaint
                DoEvents
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim trimmedText As String

    trimmedText = Trim(text)
    If trimmedText = "" Then Exit Function

    ' Initialize cache if not exists
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If TranslationCache.Exists(trimmedText) Then
        CallQwenAPI = TranslationCache(trimmedText)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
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
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to Cache
            TranslationCache(trimmedText) = CallQwenAPI
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles special characters and control characters for safe JSON payload
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    Dim i As Long
    Dim c As String
    Dim charCode As Integer

    ' Initial escape for common special characters
    res = str
    res = Replace(res, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, "/", "\/")

    ' More robust escaping for control characters (ASCII < 32)
    Dim finalRes As String
    finalRes = ""
    For i = 1 To Len(res)
        c = Mid(res, i, 1)
        charCode = AscW(c)
        If charCode < 32 Then
            Select Case charCode
                Case 8: finalRes = finalRes & "\b" ' Backspace
                Case 9: finalRes = finalRes & "\t" ' Tab
                Case 10: finalRes = finalRes & "\n" ' Newline
                Case 12: finalRes = finalRes & "\f" ' Form feed
                Case 13: finalRes = finalRes & "\r" ' Carriage return
                Case Else
                    ' Hex escape for other control characters
                    finalRes = finalRes & "\u" & Right("0000" & Hex(charCode), 4)
            End Select
        Else
            finalRes = finalRes & c
        End If
    Next i

    JsonEscape = """" & finalRes & """"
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
    StringToUTF8Bytes = stream.Read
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
