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

' Module-level cache for translations to save tokens and improve performance
Private translationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If translationCache Is Nothing Then
        Set translationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    If Not translationCache Is Nothing Then
        translationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearCacheMenu As CommandBarControl
    Dim cb As CommandBar

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to all 'Cell' type command bars (Normal and Page Break Preview)
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' 1. Translate Button
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' 2. Clear Cache Button
            Set ClearCacheMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With ClearCacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next cb
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cb As CommandBar
    On Error Resume Next
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清空翻译缓存").Delete
        End If
    Next cb
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for use in Excel formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "#VALUE!"
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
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

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间并消耗大量额度，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在处理 Qwen 翻译 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译中断或失败，是否跳过后续错误继续？", vbYesNo + vbQuestion) = vbNo Then
                        Exit For
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译处理完成！", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, returns error as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' 1. Check Cache
    Call InitCache
    If translationCache.Exists(text) Then
        CallQwenAPI = translationCache.Item(text)
        Exit Function
    End If

    ' 2. Check API KEY
    If API_KEY = "" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API_KEY"
        Exit Function
    End If

    ' 3. Prepare Payload
    ' System prompt handles bidirectional translation
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation or filler. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts: resolve, connect, send, receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            Dim result As String
            result = json("choices")(1)("message")("content")

            ' Store in cache
            translationCache.Item(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid API Response"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API Error " & http.Status
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errorMsg
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "Error: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = errDesc
End Function

' Helper: Securely escape string for JSON
' Handles control characters and special JSON characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String
    Dim code As Integer

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case code
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' formfeed
            Case 10: res = res & "\n"  ' newline
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' tab
            Case Is < 32
                ' Escape other control characters as \u00XX
                res = res & "\u" & Right("0000" & Hex(code), 4)
            Case Else
                res = res & c
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array using ADODB.Stream
' This ensures special characters are correctly encoded for the API
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    ' Skip BOM if present
    If stream.Size >= 3 Then stream.Position = 3
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String using ADODB.Stream
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    If IsEmpty(bytes) Then
        UTF8BytesToString = ""
        Exit Function
    End If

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
