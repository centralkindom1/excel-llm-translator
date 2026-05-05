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
Private TranslationCache As Object

' Initialize Cache
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache Utility
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", 64 ' vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As Object
    Dim MyMenu As Object
    Dim ClearCacheBtn As Object

    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        On Error Resume Next
        Set ContextMenu = Application.CommandBars(BarName)
        If Not ContextMenu Is Nothing Then
            ' Add Translate Button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set ClearCacheBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With ClearCacheBtn
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Refresh/Clear icon
            End With
        End If
        On Error GoTo 0
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function (UDF)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As Variant
    If IsError(text) Then
        QWEN_TRANSLATE = text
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
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process used cells in selection
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", 33) = 2 Then ' vbOKCancel + vbQuestion = 33, vbCancel = 2
            Exit Sub
        End If
    End If

    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    count = 0
    skipErrors = False

    For Each cell In workRange
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            If Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在处理: " & count & " / " & total
                DoEvents

                sourceText = CStr(cell.Value)
                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误？", 36) = 6 Then ' vbYesNo + vbQuestion = 36, vbYes = 6
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = -4143 ' xlDefault
    Application.Calculation = oldCalculation
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", 64 ' vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Call InitCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在 QwenTranslator 模块中设置有效的 API_KEY", 16 ' vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim utf8Body() As Byte

    ' System prompt handles bidirectional translation logic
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

    utf8Body = StringToUTF8Bytes(payload)
    http.Send utf8Body

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(responseText)

        If Not json Is Nothing Then
            If json.Exists("choices") Then
                Dim content As String
                content = json("choices")(1)("message")("content")
                TranslationCache.Add text, content
                CallQwenAPI = content
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回格式异常", 16
        CallQwenAPI = ""
    Else
        Dim errDesc As String
        errDesc = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDesc & Chr(13) & UTF8BytesToString(http.ResponseBody), 16
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, 16
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON (Supports Unicode)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs or negative AscW
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
Private Function StringToUTF8Bytes(ByVal str As String) As Byte()
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Strip BOM if present (EF BB BF)
    Dim fullBytes() As Byte
    fullBytes = stream.Read

    If UBound(fullBytes) >= 2 Then
        If fullBytes(0) = &HEF And fullBytes(1) = &HBB And fullBytes(2) = &HBF Then
            Dim newLen As Long
            newLen = UBound(fullBytes) - 3
            If newLen >= 0 Then
                Dim bytes() As Byte
                ReDim bytes(newLen)
                Dim j As Long
                For j = 0 To newLen
                    bytes(j) = fullBytes(j + 3)
                Next j
                StringToUTF8Bytes = bytes
            Else
                ' Only BOM present
                Dim emptyBytes() As Byte
                StringToUTF8Bytes = emptyBytes
            End If
        Else
            StringToUTF8Bytes = fullBytes
        End If
    Else
        StringToUTF8Bytes = fullBytes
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
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
