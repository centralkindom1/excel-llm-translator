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

' Initialize Cache
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' User Defined Function for Excel formulas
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

    ' Use CallQwenAPI in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim i As Integer

    ' Bars to add menu to
    bars = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For i = LBound(bars) To UBound(bars)
        Set ContextMenu = Application.CommandBars(bars(i))

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim i As Integer
    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(bars) To UBound(bars)
        Application.CommandBars(bars(i)).Controls("Qwen 翻译").Delete
        Application.CommandBars(bars(i)).Controls("清空翻译缓存").Delete
    Next i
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
    Dim processed As Long
    Dim oldCalc As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo Finalize
    Application.Cursor = xlWait
    oldCalc = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual

    processed = 0
    count = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And IsNumeric(sourceText) = False Then
                processed = processed + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processed & " / " & total & ")..."

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                    count = count + 1
                End If

                DoEvents ' Keep Excel responsive
            End If
        End If
    Next cell

Finalize:
    Application.Cursor = xlDefault
    Application.Calculation = oldCalc
    Application.StatusBar = False
    If processed > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    Call InitCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "错误: API_KEY 未设置"
        Exit Function
    End If

    ' Prepare JSON payload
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
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                TranslationCache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "错误: API 返回为空"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 缺少 choices", vbCritical
            CallQwenAPI = "错误: API 响应结构错误"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & Chr(13) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = errorMsg
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "错误: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode and control characters for robust API communication
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle signed AscW result for high Unicode characters
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' horizontal tab
            Case Is < 32, Is > 127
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

    Dim data As Variant
    data = stream.Read

    ' Strip UTF-8 BOM if present (EF BB BF)
    If Not IsNull(data) Then
        If UBound(data) >= 2 Then
            If data(0) = &HEF And data(1) = &HBB And data(2) = &HBF Then
                Dim newData() As Byte
                Dim size As Long
                size = UBound(data) - 3
                If size >= 0 Then
                    ReDim newData(size)
                    Dim j As Long
                    For j = 0 To size
                        newData(j) = data(j + 3)
                    Next j
                    StringToUTF8Bytes = newData
                Else
                    StringToUTF8Bytes = data
                End If
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = data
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

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
