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

' User Defined Function for Excel Formulas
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

    ' Call API with SilentMode = True to avoid message boxes in formulas
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim i As Integer
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column menus
    BarNames = Array("Cell", "Row", "Column")

    For i = LBound(BarNames) To UBound(BarNames)
        Set ContextMenu = Application.CommandBars(BarNames(i))

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim i As Integer
    BarNames = Array("Cell", "Row", "Column")
    On Error Resume Next
    For i = LBound(BarNames) To UBound(BarNames)
        Application.CommandBars(BarNames(i)).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarNames(i)).Controls("清空翻译缓存").Delete
    Next i
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only processing the intersection of selection and used range
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In workRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            If IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, False)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    ElseIf Not skipErrors Then
                        If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                            skipErrors = True
                        Else
                            GoTo CleanUp
                        End If
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.Calculation = oldCalculation
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译处理完成！", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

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
        CallQwenAPI = "Error: Missing API Key"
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
            If json("choices").count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Store in cache
                TranslationCache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON (handles Unicode and control characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim tmp As String

    res = ""
    For i = 1 To Len(str)
        c = AscW(Mid(str, i, 1))
        If c < 0 Then c = c + 65536 ' Handle signed integer wrap-around for Unicode

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 47: res = res & "\/"  ' forward slash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' newline
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters to \uXXXX
                tmp = Hex(c)
                res = res & "\u" & String(4 - Len(tmp), "0") & tmp
            Case Else
                res = res & Mid(str, i, 1)
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Strip BOM if present)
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
    bytes = stream.Read
    stream.Close

    ' Check for UTF-8 BOM (EF BB BF) and strip it if necessary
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
                StringToUTF8Bytes = bytes
            End If
            Exit Function
        End If
    End If
    StringToUTF8Bytes = bytes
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
