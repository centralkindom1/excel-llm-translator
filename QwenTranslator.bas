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

' Module-level cache to store translation results during a session
Private TranslationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache utility
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearCacheBtn As CommandBarControl

    ' Remove existing custom buttons from all Cell-type command bars
    Call RemoveFromContextMenu

    ' Add to all context menus of type "Cell" (e.g., normal view and page break preview)
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set ClearCacheBtn = Bar.Controls.Add(Type:=1, temporary:=True)
            With ClearCacheBtn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Delete icon
            End With
        End If
    Next Bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    On Error Resume Next
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            Bar.Controls("Qwen 翻译").Delete
            Bar.Controls("清空翻译缓存").Delete
        End If
    Next Bar
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for use in formulas
' Example: =QWEN_TRANSLATE(A1)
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

    ' UDFs should be silent (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only intersecting with the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    abortBatch = False

    For Each cell In selectedRange
        If abortBatch Then Exit For

        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, False)

                If Left(translatedText, 6) <> "Error:" Then
                    cell.Value = translatedText
                Else
                    ' If API failed (error message already shown by CallQwenAPI)
                    If MsgBox("是否继续处理剩余单元格？", vbYesNo + vbQuestion) = vbNo Then
                        abortBatch = True
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 And Not abortBatch Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check Cache first
    Call InitCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API Key Missing"
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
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
            Dim result As String
            result = json("choices")(1)("message")("content")

            ' Save to cache
            TranslationCache(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Unexpected Response Format"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case "/"
                res = res & "\/"
            Case Chr(8) ' \b
                res = res & "\b"
            Case Chr(12) ' \f
                res = res & "\f"
            Case vbLf ' \n
                res = res & "\n"
            Case vbCr ' \r
                res = res & "\r"
            Case vbTab ' \t
                res = res & "\t"
            Case Else
                If AscW(c) < 32 Then
                    ' Escape other control characters
                    res = res & "\u" & Right("0000" & Hex(AscW(c)), 4)
                Else
                    res = res & c
                End If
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

    ' Position 0 points to BOM (if any). ADODB.Stream adds BOM for UTF-8.
    ' Qwen API might not like BOM, so we skip it if present.
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' If it's UTF-8 BOM, it's 3 bytes: EF BB BF
    If stream.Size >= 3 Then
        stream.Position = 3
    End If

    StringToUTF8Bytes = stream.Read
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
