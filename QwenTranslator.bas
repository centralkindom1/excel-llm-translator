Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Supports: Right-click menu translation & QWEN_TRANSLATE UDF
' ==========================================================

Option Explicit

' SECURITY WARNING: This file contains a hardcoded API Key as requested by the user.
' DO NOT share this file or push it to a PUBLIC repository without removing the key.
' 安全警告：此文件包含硬编码的 API Key。请勿将此文件分享或推送到公共仓库。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Cache for translations to avoid repeated API calls
Private translationCache As Object

' Initialize Cache
Private Sub InitCache()
    If translationCache Is Nothing Then
        ' Late binding for Dictionary (requires Microsoft Scripting Runtime but works via CreateObject)
        On Error Resume Next
        Set translationCache = CreateObject("Scripting.Dictionary")
        On Error GoTo 0
        If translationCache Is Nothing Then
            MsgBox "无法创建 Dictionary 对象。请确保系统中安装了 Scripting Runtime。", vbCritical
        End If
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set translationCache = Nothing
    MsgBox "翻译缓存已清除。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As Object
    Dim MyMenu As Object
    Dim ClearBtn As Object

    ' Remove existing first
    Call RemoveFromContextMenu

    ' Iterate through all CommandBars to find "Cell" menus
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' Add Translation Button (Type 1 = msoControlButton)
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set ClearBtn = cb.Controls.Add(Type:=1, temporary:=True)
            With ClearBtn
                .Caption = "清除翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 47
            End With
        End If
    Next cb
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cb As Object

    On Error Resume Next
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清除翻译缓存").Delete
        End If
    Next cb
    On Error GoTo 0
End Sub

' UDF: User Defined Function for use in formulas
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
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process the used part of the selection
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
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在处理第 " & count & " 个单元格 (共 " & total & ")..."

                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译过程中出现错误，是否跳过后续错误继续执行？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    MsgBox "翻译处理完成！", vbInformation
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Call InitCache

    ' Check Cache
    If Not translationCache Is Nothing Then
        If translationCache.Exists(text) Then
            CallQwenAPI = translationCache(text)
            Exit Function
        End If
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Prepare JSON payload with robust escaping
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Timeout: Resolve, Connect, Send, Receive
    http.SetTimeouts 5000, 5000, 10000, 30000

    ' Send as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to cache
            If Not translationCache Is Nothing Then
                translationCache(text) = CallQwenAPI
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Robust Helper: Escape string for JSON
' Handles newlines, tabs, and other control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long, c As String, code As Integer
    Dim res As String
    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)
        Select Case code
            Case 34: res = res & "\"""
            Case 92: res = res & "\\"
            Case 47: res = res & "\/"
            Case 8: res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9: res = res & "\t"
            Case 0 To 31, 127 To 65535
                If code < 32 Then
                    res = res & "\u" & Right("0000" & Hex(code), 4)
                Else
                    res = res & c
                End If
            Case Else
                res = res & c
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

' Lifecycle procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
