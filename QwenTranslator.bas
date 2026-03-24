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

' Module level variable for caching (Late Binding for Scripting.Dictionary)
Private TranslationCache As Object

' Initialize Cache if needed
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for Excel formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "#VALUE!"
        Exit Function
    End If

    Dim inputStr As String
    inputStr = Trim(CStr(text))

    If inputStr = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(inputStr, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim i As Integer

    ' Remove existing first
    Call RemoveFromContextMenu

    ' Add to all 'Cell' type bars (handles normal and page break preview)
    For i = 1 To Application.CommandBars.Count
        If Application.CommandBars(i).Name = "Cell" Then
            Set ContextMenu = Application.CommandBars(i)

            ' Add Translate button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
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
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim i As Integer
    On Error Resume Next
    For i = 1 To Application.CommandBars.Count
        If Application.CommandBars(i).Name = "Cell" Then
            Application.CommandBars(i).Controls("Qwen 翻译").Delete
            Application.CommandBars(i).Controls("清空翻译缓存").Delete
        End If
    Next i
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
    Dim apiErrorCount As Integer
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only intersect with UsedRange to avoid massive selections
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workRange Is Nothing Then
        MsgBox "所选范围内没有可处理的内容。", vbExclamation
        Exit Sub
    End If

    total = workRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    apiErrorCount = 0
    abortBatch = False

    For Each cell In workRange
        ' Only translate cells with text and not numeric or error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                sourceText = CStr(cell.Value)
                translatedText = CallQwenAPI(sourceText)

                If Left(translatedText, 6) = "Error:" Then
                    apiErrorCount = apiErrorCount + 1
                    If apiErrorCount = 1 Then
                        If MsgBox("翻译时遇到错误: " & translatedText & vbCrLf & "是否跳过后续错误继续执行？", vbYesNo + vbCritical) = vbNo Then
                            abortBatch = True
                        End If
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If

        If abortBatch Then Exit For
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False

    If abortBatch Then
        MsgBox "用户已终止批量翻译。已完成 " & count & " 个单元格。", vbExclamation
    ElseIf count > 0 Then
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
    If GetCache().Exists(text) Then
        CallQwenAPI = GetCache().Item(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY Missing"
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
        If json.Exists("choices") And json("choices").Count > 0 Then
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to cache
            GetCache().Add text, CallQwenAPI
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid API Response"
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (Robust version)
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
            Case vbLf
                res = res & "\n"
            Case vbCr
                res = res & "\r"
            Case vbTab
                res = res & "\t"
            Case Else
                If AscW(c) < 32 Then
                    res = res & "\u" & Right("0000" & Hex(AscW(c)), 4)
                Else
                    res = res & c
                End If
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Important: Skip BOM (Byte Order Mark) for API compatibility
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream writes BOM (EF BB BF) for UTF-8.
    ' Some APIs don't like it in the middle of JSON.
    If stream.Size >= 3 Then
        stream.Position = 3 ' Skip BOM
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
