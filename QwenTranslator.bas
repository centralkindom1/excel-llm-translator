Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Supports: Right-click translation, UDF (Formula), Caching
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module level cache
Private TranslationCache As Object

' --- Context Menu Management ---

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Ensure existing items are removed first to avoid duplicates
    Call RemoveFromContextMenu

    ' Iterate through all "Cell" command bars (Normal, Page Break Preview, etc.)
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            ' Add Translate Button
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set CacheMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With CacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Eraser icon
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

' --- Translation Functions ---

' 1. User Defined Function (UDF) for use in Excel formulas: =QWEN_TRANSLATE(A1)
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

    ' Use CallQwenAPI in SilentMode (suppress Message Boxes for UDF)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' 2. Main entry point for selection translation (Right-click)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the used range to avoid infinite loops on entire columns
    Set selectedRange = Selection
    Set workingRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workingRange Is Nothing Then Exit Sub

    total = workingRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In workingRange
        ' Only translate cells with text and not numeric
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    ' If first error occurs and not in skip mode, ask user
                    If MsgBox("翻译中断。是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If
        End If
        ' Keep UI responsive
        DoEvents
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' --- API and Logic Core ---

' API Call Logic
' SilentMode: If True, returns error message as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Prepare JSON payload
    ' Bidirectional logic is handled by the system prompt
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Detect the language of the input. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Return ONLY the translated text without any explanation or conversational filler.""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    ' 0 (Resolve) uses default, 60s connect, 30s send, 120s receive
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        ' Extract content: choices[0].message.content
        If json.Exists("choices") Then
            Dim choices As Object: Set choices = json("choices")
            If choices.count > 0 Then
                CallQwenAPI = choices(1)("message")("content")
                ' Save to cache
                TranslationCache(text) = CallQwenAPI
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
        CallQwenAPI = ""
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = "Error: " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Clear Cache utility
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' --- Utilities ---

' Helper: Escape string for JSON
' Handles special characters and control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim res As String

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case "/"
                res = res & "\/"
            Case Chr(8) ' Backspace
                res = res & "\b"
            Case Chr(12) ' Form feed
                res = res & "\f"
            Case vbLf
                res = res & "\n"
            Case vbCr
                res = res & "\r"
            Case vbTab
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

' Helper: Convert String to UTF-8 Byte Array (Skips BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM if present (EF BB BF)
    ' This is crucial for compatibility with many APIs
    If stream.Size >= 3 Then
        stream.Position = 3
    End If

    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then Exit Function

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

' --- Auto-run procedures ---

Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
