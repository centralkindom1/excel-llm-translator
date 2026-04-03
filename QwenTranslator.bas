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
Private TranslationCache As Object

' Excel User Defined Function (UDF) for direct translation in cells
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Invalid input cell"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Clear the session-based translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyCacheMenu As CommandBarControl

    ' Ensure cleanup first
    Call RemoveFromContextMenu

    ' Loop through all "Cell" type CommandBars (Normal and Page Break Preview)
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' Type:=1 is msoControlButton
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            Set MyCacheMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyCacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Trash icon
                .BeginGroup = False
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

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim cellValue As Variant

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing huge empty selections
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    skipErrors = False

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    For Each cell In selectedRange
        ' To maintain responsiveness
        DoEvents

        cellValue = cell.Value
        ' Only translate cells with text and not numeric/error
        If Not IsError(cellValue) Then
            If Not IsEmpty(cellValue) And IsNumeric(cellValue) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cellValue))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    Else
                        ' Error occurred in CallQwenAPI (it returns "" on error)
                        If Not skipErrors Then
                            Select Case MsgBox("单元格 " & cell.Address & " 翻译失败。是否跳过后续错误并继续？", vbYesNoCancel + vbExclamation)
                                Case vbYes
                                    skipErrors = True
                                Case vbNo
                                    ' Just continue with normal prompt for next error
                                Case vbCancel
                                    GoTo ExitSub
                            End Select
                        End If
                    End If
                End If
            End If
        End If
    Next cell

ExitSub:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache first
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (resolve, connect, send, receive) in milliseconds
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
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                TranslationCache(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回格式异常：choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常：缺少 choices 字段", vbCritical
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
    Dim c As String
    Dim res As String
    Dim code As Integer

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case Chr(8)
                res = res & "\b"
            Case Chr(12)
                res = res & "\f"
            Case Chr(10)
                res = res & "\n"
            Case Chr(13)
                res = res & "\r"
            Case Chr(9)
                res = res & "\t"
            Case Else
                code = AscW(c)
                If code < 32 Then
                    ' Escape control characters as \u00XX
                    res = res & "\u" & Right("0000" & Hex(code), 4)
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

    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Check for UTF-8 BOM (EF BB BF) and skip it if it exists
    If stream.Size >= 3 Then
        stream.Position = 3
    End If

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
