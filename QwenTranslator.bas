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

' Module-level cache
Private TranslationCache As Object

' Get or create cache
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim b As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' First, clean up
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each b In BarNames
        Set ContextMenu = Application.CommandBars(b)

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache option
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser icon
        End With
    Next b
End Sub

' User Defined Function (UDF) for translation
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

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim b As Variant

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each b In BarNames
        Application.CommandBars(b).Controls("Qwen 翻译").Delete
        Application.CommandBars(b).Controls("清空翻译缓存").Delete
    Next b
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
    Dim calcMode As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, Selection.Worksheet.UsedRange)

    If selectedRange Is Nothing Then
        MsgBox "所选范围内没有内容。", vbExclamation
        Exit Sub
    End If

    total = selectedRange.Cells.count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Disable calculations for performance
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Basic validation
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            If IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, skipErrors)

                    If Left(translatedText, 6) = "Error:" Then
                        If Not skipErrors Then
                            Select Case MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNoCancel + vbCritical)
                                Case vbYes
                                    skipErrors = True
                                Case vbCancel
                                    GoTo CleanUp
                            End Select
                        End If
                    ElseIf translatedText <> "" Then
                        cell.Value = translatedText
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = calcMode
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(text) Then
        CallQwenAPI = cache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API_KEY"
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
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                cache.Add text, CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        Dim errDetails As String
        errDetails = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDetails & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errDetails
    End If

    Exit Function

ErrorHandler:
    Dim errMsg As String
    errMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON with full Unicode support
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' tab
            Case 0 To 31, 127 To 65535, -32768 To -1
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                ' Handle negative AscW for characters > 32767
                Dim unsignedC As Long
                If c < 0 Then
                    unsignedC = c + 65536
                Else
                    unsignedC = c
                End If
                hexVal = Hex(unsignedC)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Strips BOM added by ADODB.Stream)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip BOM (3 bytes)
    If stream.Size > 3 Then
        stream.Position = 3
        StringToUTF8Bytes = stream.Read
    Else
        StringToUTF8Bytes = stream.Read
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (Handles BOM)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    Dim res As String
    res = stream.ReadText

    ' Strip UTF-8 BOM if present (EF BB BF)
    If Len(res) > 0 Then
        If AscW(Left(res, 1)) = &HFEFF Then
            res = Mid(res, 2)
        End If
    End If

    UTF8BytesToString = res
    stream.Close
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
