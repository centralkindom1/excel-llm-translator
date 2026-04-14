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
Private pCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyMenuClear As CommandBarControl

    ' Ensure old menus are removed first to avoid duplicates
    Call RemoveFromContextMenu

    ' Loop through all "Cell" command bars (Normal, Page Break Preview, etc.)
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Add "Qwen 翻译"
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add "清空翻译缓存"
            Set MyMenuClear = bar.Controls.Add(Type:=1, temporary:=True)
            With MyMenuClear
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Clear icon
            End With
        End If
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Dim bar As CommandBar
    For Each bar In Application.CommandBars
        If bar.Type = 0 Or bar.Type = 1 Or bar.Type = 2 Then ' msoBarTypeNormal, msoBarTypeMenuBar, msoBarTypePopup
            If bar.Name = "Cell" Then
                bar.Controls("Qwen 翻译").Delete
                bar.Controls("清空翻译缓存").Delete
            End If
        End If
    Next bar
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function for Excel Formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "错误: 单元格包含错误值"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode for UDF to avoid message boxes during formula recalculation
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

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the used range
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

    For Each cell In selectedRange
        ' Only translate cells with text, not numeric, and not error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                sourceText = Trim(CStr(cell.Value))

                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                    DoEvents ' Keep UI responsive
                    translatedText = CallQwenAPI(sourceText)

                    ' Only update if no error returned
                    If translatedText <> "" And Not translatedText Like "Error:*" Then
                        cell.Value = translatedText
                    ElseIf translatedText Like "Error:*" Then
                        ' If API fails in batch mode, we stop and notify
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续单元格并继续？", vbYesNo + vbExclamation) = vbNo Then
                            GoTo ExitSub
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

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Cache Logic
    If pCache Is Nothing Then Set pCache = CreateObject("Scripting.Dictionary")
    If pCache.Exists(text) Then
        CallQwenAPI = pCache(text)
        Exit Function
    End If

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
                If json("choices")(1).Exists("message") Then
                    Dim result As String
                    result = json("choices")(1)("message")("content")
                    pCache(text) = result
                    CallQwenAPI = result
                Else
                    If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 message", vbCritical
                    CallQwenAPI = "Error: Invalid Response"
                End If
            Else
                If Not SilentMode Then MsgBox "API 返回格式异常: choices 为空", vbCritical
                CallQwenAPI = "Error: Empty Choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices", vbCritical
            CallQwenAPI = "Error: Missing Choices"
        End If
    Else
        Dim errDesc As String
        errDesc = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDesc & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters to ensure safe API transmission
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs if necessary (VBA AscW returns signed 16-bit)
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Handles BOM (Byte Order Mark) detection and removal for API compatibility
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read first 3 bytes to check for BOM (EF BB BF)
    Dim bom As Variant
    bom = stream.Read(3)
    If Not IsEmpty(bom) Then
        If Not (bom(0) = 239 And bom(1) = 187 And bom(2) = 191) Then
            ' If not BOM, reset position to 0
            stream.Position = 0
        End If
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
