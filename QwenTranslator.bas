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
Private pCache As Object

' Get or create cache
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set Cache = pCache
End Property

' Clear Cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function for use in formulas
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

    ' Call API (using cache internally)
    ' SilentMode is True to avoid MsgBox popups during recalculations
    QWEN_TRANSLATE = CallQwenAPI(sText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bars As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyBtn As CommandBarControl
    Dim ClearBtn As CommandBarControl

    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column context menus
    Bars = Array("Cell", "Row", "Column")

    For Each BarName In Bars
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Button
        Set MyBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyBtn
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set ClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With ClearBtn
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh/Clear icon
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bars As Variant
    Dim BarName As Variant
    Dim i As Integer

    On Error Resume Next
    Bars = Array("Cell", "Row", "Column")
    For Each BarName In Bars
        ' Loop backwards to safely delete
        For i = Application.CommandBars(BarName).Controls.Count To 1 Step -1
            If Application.CommandBars(BarName).Controls(i).Caption = "Qwen 翻译" Or _
               Application.CommandBars(BarName).Controls(i).Caption = "清空翻译缓存" Then
                Application.CommandBars(BarName).Controls(i).Delete
            End If
        Next i
    Next BarName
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

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by intersecting with UsedRange
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsError(cell.Value) Then
            If Trim(CStr(cell.Value)) <> "" And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否继续后续翻译？", vbYesNo + vbExclamation) = vbNo Then
                        Exit For
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
    Next cell

    Application.Calculation = xlCalculationAutomatic
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Check Cache first
    If Cache.Exists(text) Then
        CallQwenAPI = Cache.Item(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim utf8Body As Variant

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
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

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts: Resolve, Connect, Send, Receive (in ms)
    ' 0 means default
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    utf8Body = StringToUTF8Bytes(payload)
    http.Send utf8Body

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                Cache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        response = UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & response, vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON (Handles Unicode and Control Characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogate pairs / unsigned 16-bit
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' formfeed
            Case 10: res = res & "\n"  ' newline
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control chars and non-ASCII as \uXXXX
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Strip BOM if needed)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream adds a 3-byte BOM (EF BB BF) for UTF-8
    ' Some APIs don't like it in the POST body.
    ' We strip it for compatibility.
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim stripped() As Byte
            Dim length As Long
            length = UBound(bytes) - 2
            If length > 0 Then
                ReDim stripped(length - 1)
                Dim j As Long
                For j = 0 To length - 1
                    stripped(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = stripped
            Else
                StringToUTF8Bytes = bytes ' Empty string case
            End If
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (Handles BOM)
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

    ' ADODB.Stream handles BOM automatically when reading text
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
