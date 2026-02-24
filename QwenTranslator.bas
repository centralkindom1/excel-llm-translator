Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' ==========================================================
' 配置信息 (CONFIGURATION)
' ==========================================================
' ⚠️ 安全警告：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
' 如果您将此代码提交到公共仓库，建议将 API_KEY 设为空字符串。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache to store translation results in the current session
Private pCache As Object

' Get or Create Cache (Late Binding)
Private Function GetCache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = pCache
End Function

' Clear Cache
Public Sub ClearTranslationCache()
    If Not pCache Is Nothing Then
        pCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    ' Iterate through all "Cell" command bars (Normal, Page Break Preview, etc.)
    For Each ContextMenu In Application.CommandBars
        If ContextMenu.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set ClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With ClearBtn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next ContextMenu
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim ContextMenu As CommandBar
    On Error Resume Next
    For Each ContextMenu In Application.CommandBars
        If ContextMenu.Name = "Cell" Then
            ContextMenu.Controls("Qwen 翻译").Delete
            ContextMenu.Controls("清空翻译缓存").Delete
        End If
    Next ContextMenu
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for cell formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim sourceText As String

    ' Handle Excel error values in cells
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    sourceText = Trim(CStr(text))
    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API with SilentMode = True to prevent MsgBox in formulas
    QWEN_TRANSLATE = CallQwenAPI(sourceText, True)
End Function

' Main entry point for selection translation (Right-click menu)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim activeCells As Range

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only looking at used range to avoid processing millions of empty cells
    Set selectedRange = Selection
    On Error Resume Next
    Set activeCells = Intersect(selectedRange, ActiveSheet.UsedRange)
    On Error GoTo 0

    If activeCells Is Nothing Then Exit Sub

    total = activeCells.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0

    For Each cell In activeCells
        ' Check for error before CStr to avoid "Type Mismatch"
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                ' Call API with SilentMode = False for manual selection
                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
        DoEvents ' Keep Excel UI responsive during the loop
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic using WinHttp
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Check Cache first to save tokens and time
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(text) Then
        CallQwenAPI = cache(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Prepare JSON payload
    ' System prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "], ""temperature"": 0.1}"

    ' Use WinHttp for network requests (Standard in Windows)
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8 using ADODB.Stream helper
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter.bas
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure extraction
        If json.Exists("choices") Then
            Dim result As String
            result = json("choices")(1)("message")("content")
            ' Save result to cache
            cache(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles special characters and control characters for safe JSON transmission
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
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' slash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' tab
            Case 0 To 31
                ' Escape other control characters as \u00xx
                res = res & "\u" & Right("0000" & Hex(code), 4)
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert VBA String to UTF-8 Byte Array (using ADODB.Stream)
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

' Helper: Convert UTF-8 Byte Array to VBA String (using ADODB.Stream)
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

' ==========================================================
' 自动运行过程 (AUTO TRIGGERS)
' ==========================================================
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
