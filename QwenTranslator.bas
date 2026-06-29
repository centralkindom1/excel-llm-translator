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

' Module level cache
Private TransCache As Object

' Helper to get or create cache
Private Function GetCache() As Object
    If TransCache Is Nothing Then
        Set TransCache = CreateObject("Scripting.Dictionary")
        TransCache.CompareMode = 1 ' Text comparison (case-insensitive)
    End If
    Set GetCache = TransCache
End Function

' Clear cache
Public Sub ClearTranslationCache()
    Set TransCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim Actions As Variant
    Dim FaceIds As Variant
    Dim i As Integer, j As Integer

    Names = Array("Qwen 翻译", "清空翻译缓存")
    Actions = Array("TranslateSelection", "ClearTranslationCache")
    FaceIds = Array(316, 1991)

    ' Iterate through Cell, Row, and Column context menus
    For Each Bar In Application.CommandBars(Array("Cell", "Row", "Column"))
        ' Delete if already exists
        For i = 1 To UBound(Names) + 1
            On Error Resume Next
            ' Reverse loop to delete all instances if multiple exist
            For j = Bar.Controls.count To 1 Step -1
                If Bar.Controls(j).Caption = Names(i - 1) Then
                    Bar.Controls(j).Delete
                End If
            Next j
            On Error GoTo 0
        Next i

        ' Add new items
        For i = 1 To UBound(Names) + 1
            Dim MyMenu As CommandBarControl
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
            With MyMenu
                .Caption = Names(i - 1)
                .OnAction = Actions(i - 1)
                .FaceId = FaceIds(i - 1)
                If i = 1 Then .BeginGroup = True
            End With
        Next i
    Next Bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Integer, j As Integer

    Names = Array("Qwen 翻译", "清空翻译缓存")

    On Error Resume Next
    For Each Bar In Application.CommandBars(Array("Cell", "Row", "Column"))
        For i = 1 To UBound(Names) + 1
            For j = Bar.Controls.count To 1 Step -1
                If Bar.Controls(j).Caption = Names(i - 1) Then
                    Bar.Controls(j).Delete
                End If
            Next j
        Next i
    Next Bar
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for cell formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal sourceText As Variant) As String
    If IsError(sourceText) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim txt As String
    txt = Trim(CStr(sourceText))

    If txt = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode for UDF
    QWEN_TRANSLATE = CallQwenAPI(txt, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim originalCalculation As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Optimization and preparation
    On Error GoTo CleanUp
    originalCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    skipErrors = False
    count = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
            DoEvents ' Keep UI responsive

            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                ' For batch, we can be slightly more silent but report major issues
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" And InStr(translatedText, "Error:") = 0 Then
                    cell.Value = translatedText
                ElseIf InStr(translatedText, "Error:") > 0 And Not skipErrors Then
                    If MsgBox("单元格 " & cell.Address & " 翻译失败：" & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = originalCalculation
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
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY not set"
        Exit Function
    End If

    text = Trim(text)
    If text = "" Then
        CallQwenAPI = ""
        Exit Function
    End If

    ' Check Cache
    If GetCache().Exists(text) Then
        CallQwenAPI = GetCache().Item(text)
        Exit Function
    End If

    ' Prepare JSON payload
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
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
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                GetCache().Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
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

' Helper: Escape string for JSON, handles Unicode
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case code
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                ' Handle signed AscW for characters > 32767
                If code < 0 Then code = code + 65536
                hexVal = Hex(code)
                res = res & "\u" & Right("0000" & hexVal, 4)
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

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
