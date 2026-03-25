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

' Module level cache to store translation results
' Key: source text, Value: translated text
Private pTranslationCache As Object

' Initialize the translation cache if it hasn't been already
Private Sub InitCache()
    If pTranslationCache Is Nothing Then
        ' Using Late Binding for Scripting.Dictionary
        Set pTranslationCache = CreateObject("Scripting.Dictionary")
        pTranslationCache.CompareMode = 0 ' BinaryCompare
    End If
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not pTranslationCache Is Nothing Then
        pTranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function (UDF) for translation in Excel cells
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim sourceText As String

    If IsError(text) Then
        QWEN_TRANSLATE = "[错误: 单元格包含错误值]"
        Exit Function
    End If

    sourceText = Trim(CStr(text))
    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check cache first
    InitCache
    If pTranslationCache.Exists(sourceText) Then
        QWEN_TRANSLATE = pTranslationCache(sourceText)
        Exit Function
    End If

    ' Call API (SilentMode = True to avoid message boxes in UDF)
    QWEN_TRANSLATE = CallQwenAPI(sourceText, SilentMode:=True)

    ' Cache the result if successful
    If QWEN_TRANSLATE <> "" Then
        pTranslationCache(sourceText) = QWEN_TRANSLATE
    End If
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As CommandBar
    Dim btnTranslate As CommandBarControl
    Dim btnClearCache As CommandBarControl

    ' Ensure clean state by removing existing items first
    RemoveFromContextMenu

    ' Iterate through all CommandBars of type 'Cell'
    ' This ensures visibility in Normal and Page Break Preview modes
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' Add Translate button
            Set btnTranslate = cb.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With btnTranslate
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set btnClearCache = cb.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With btnClearCache
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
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
    Dim userAborted As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells within the UsedRange to avoid performance issues with entire column selections
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)

    If selectedRange Is Nothing Then
        MsgBox "选定区域为空或不包含有效数据。", vbExclamation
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
    userAborted = False

    InitCache

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                sourceText = Trim(CStr(cell.Value))

                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在处理第 " & count & " 个单元格 (共 " & total & ")..."

                    ' Check cache first
                    If pTranslationCache.Exists(sourceText) Then
                        translatedText = pTranslationCache(sourceText)
                    Else
                        translatedText = CallQwenAPI(sourceText)
                        ' Cache it
                        If translatedText <> "" Then pTranslationCache(sourceText) = translatedText
                    End If

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    Else
                        ' Handle API failures/errors
                        If Not skipErrors Then
                            Select Case MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误？", vbYesNoCancel + vbCritical)
                                Case vbYes: skipErrors = True
                                Case vbCancel: userAborted = True: Exit For
                            End Select
                        End If
                    End If

                    ' Yield to OS to keep Excel responsive
                    DoEvents
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False

    If userAborted Then
        MsgBox "操作已由用户中止。", vbExclamation
    ElseIf count > 0 Then
        MsgBox "翻译完成！共处理了 " & count & " 个单元格。", vbInformation
    Else
        MsgBox "未发现需要翻译的有效文本。", vbInformation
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
        MsgBox "请在代码中设置您的 API_KEY", vbCritical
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
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回的 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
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
' Handles special characters and control characters for safe JSON construction
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Integer
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)
        Select Case a
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\"  ' backslash
            Case 47: res = res & "\/"  ' forward slash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31
                ' Other control characters
                res = res & "\u" & Right("0000" & Hex(a), 4)
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Specifically handles and removes UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM (EF BB BF) if it exists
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
