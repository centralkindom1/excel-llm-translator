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

' Translation Cache
Private pCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl
    Dim Names As Variant
    Dim i As Integer

    ' Standard Cell and Page Break Preview Cell menus
    Names = Array("Cell", "List Range Cell", "Query Cell", "PivotTable Context Menu")

    Call RemoveFromContextMenu

    For i = LBound(Names) To UBound(Names)
        On Error Resume Next
        Set Bar = Application.CommandBars(Names(i))
        If Not Bar Is Nothing Then
            ' Translate Button
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Clear Cache Button
            Set ClearBtn = Bar.Controls.Add(Type:=1, temporary:=True)
            With ClearBtn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh icon
            End With
        End If
        On Error GoTo 0
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Integer

    Names = Array("Cell", "List Range Cell", "Query Cell", "PivotTable Context Menu")

    For i = LBound(Names) To UBound(Names)
        On Error Resume Next
        Set Bar = Application.CommandBars(Names(i))
        If Not Bar Is Nothing Then
            Bar.Controls("Qwen 翻译").Delete
            Bar.Controls("清空翻译缓存").Delete
        End If
        On Error GoTo 0
    Next i
End Sub

' Clear Cache Utility
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' UDF: QWEN_TRANSLATE
' Use this in cells like: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error in input"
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
    Dim processedCount As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the used range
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
    processedCount = 0
    abortBatch = False

    For Each cell In selectedRange
        If abortBatch Then Exit For

        ' Prevent errors with error values in cells
        If Not IsError(cell.Value) Then
            ' Only translate cells with text and not numeric
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, False)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                        processedCount = processedCount + 1
                    Else
                        ' API error happened, CallQwenAPI already showed MsgBox if not silent
                        ' User might want to stop if there are many errors
                        If MsgBox("翻译出错，是否继续处理剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                            abortBatch = True
                        End If
                    End If
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If processedCount > 0 Or abortBatch Then
        MsgBox "翻译任务结束。已成功处理 " & processedCount & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialize cache if needed
    If pCache Is Nothing Then Set pCache = CreateObject("Scripting.Dictionary")

    ' Check Cache
    If pCache.Exists(text) Then
        CallQwenAPI = pCache.Item(text)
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

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: Resolve, Connect, Send, Receive (in ms)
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

        ' Validate Structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Update Cache
                pCache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then
                    MsgBox "API 返回 choices 为空", vbCritical
                    CallQwenAPI = ""
                Else
                    CallQwenAPI = "Error: Empty API Result"
                End If
            End If
        Else
            If Not SilentMode Then
                MsgBox "API 返回格式异常: 缺少 choices", vbCritical
                CallQwenAPI = ""
            Else
                CallQwenAPI = "Error: Invalid API JSON"
            End If
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
            CallQwenAPI = ""
        Else
            CallQwenAPI = "Error: API Request Failed (" & http.Status & ")"
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
        CallQwenAPI = ""
    Else
        CallQwenAPI = "Error: " & Err.Description
    End If
End Function

' Helper: Escape string for JSON
' Handles control characters and special chars correctly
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
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' forward slash
            Case 8: res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t" ' tab
            Case 0 To 31
                ' Other control characters
                res = res & "\u" & Right("0000" & Hex(code), 4)
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Skips UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip BOM (EF BB BF)
    If stream.Size >= 3 Then stream.Position = 3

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
