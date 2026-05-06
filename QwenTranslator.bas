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
Private mCache As Object

' Get or initialize cache
Private Function GetCache() As Object
    If mCache Is Nothing Then
        Set mCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = mCache
End Function

' Clear Cache
Public Sub ClearTranslationCache()
    Set mCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Long
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl

    ' Target common context menus: Cell, Row, Column
    Names = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For i = LBound(Names) To UBound(Names)
        Set Bar = Application.CommandBars(Names(i))

        ' Add Translate Button
        Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set ClearBtn = Bar.Controls.Add(Type:=1, temporary:=True)
        With ClearBtn
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Long

    Names = Array("Cell", "Row", "Column")
    On Error Resume Next
    For i = LBound(Names) To UBound(Names)
        Set Bar = Application.CommandBars(Names(i))
        Bar.Controls("Qwen 翻译").Delete
        Bar.Controls("清空翻译缓存").Delete
    Next i
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for cell formula
' Example: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim sText As String
    sText = Trim(CStr(text))

    If sText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(sText) Then
        QWEN_TRANSLATE = cache.Item(sText)
        Exit Function
    End If

    ' Call API in Silent Mode
    Dim result As String
    result = CallQwenAPI(sText, True)

    ' Cache result if successful
    If Left(result, 6) <> "Error:" Then
        cache.Item(sText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim cache As Object
    Dim skipErrors As Boolean
    Dim oldCalc As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells within the UsedRange to avoid hanging on entire column selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Set cache = GetCache()
    skipErrors = False

    ' Optimize performance
    oldCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    On Error GoTo Cleanup

    count = 0
    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译 (" & count & " / " & total & ")..."

                ' Check Cache
                If cache.Exists(sourceText) Then
                    translatedText = cache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, skipErrors)
                    If Left(translatedText, 6) <> "Error:" Then
                        cache.Item(sourceText) = translatedText
                    ElseIf Not skipErrors Then
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误？", vbYesNo + vbQuestion) = vbYes Then
                            skipErrors = True
                        Else
                            GoTo Cleanup
                        End If
                    End If
                End If

                If Left(translatedText, 6) <> "Error:" Then
                    cell.Value = translatedText
                End If

                ' Allow UI to refresh
                If count Mod 5 = 0 Then DoEvents
            End If
        End If
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.Calculation = oldCalc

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
    Dim errMsg As String
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        errMsg = "请在代码中设置您的 API_KEY"
        If Not SilentMode Then MsgBox errMsg, vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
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
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                errMsg = "API 返回的 choices 为空"
                If Not SilentMode Then MsgBox errMsg, vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            errMsg = "API 返回格式异常: 缺少 choices 字段"
            If Not SilentMode Then MsgBox errMsg, vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        errMsg = "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox errMsg, vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    errMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (including Unicode)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs if necessary, though AscW usually handles most common chars
        If c < 0 Then c = c + 65536 ' Convert to unsigned 16-bit

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' forward slash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                res = res & "\u" & Right("0000" & Hex(c), 4)
            Case Else
                res = res & char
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

    ' Strip UTF-8 BOM if present (EF BB BF)
    Dim bytes() As Byte
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim stripped() As Byte
            ReDim stripped(UBound(bytes) - 3)
            Dim j As Long
            For j = 0 To UBound(stripped)
                stripped(j) = bytes(j + 3)
            Next j
            StringToUTF8Bytes = stripped
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then Exit Function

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
