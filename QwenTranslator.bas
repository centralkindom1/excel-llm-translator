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

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As CommandBar
    Dim names As Variant
    Dim i As Long

    ' Target common context menus: Cell, Row, Column
    names = Array("Cell", "Row", "Column")

    ' First remove existing ones to avoid duplicates
    Call RemoveFromContextMenu

    On Error Resume Next
    For i = LBound(names) To UBound(names)
        Set bar = Application.CommandBars(names(i))
        With bar.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        With bar.Controls.Add(Type:=1, temporary:=True)
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next i
    On Error GoTo 0
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As CommandBar
    Dim names As Variant
    Dim i As Long
    Dim ctrl As CommandBarControl

    names = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(names) To UBound(names)
        Set bar = Application.CommandBars(names(i))
        ' Loop backwards when deleting
        For Each ctrl In bar.Controls
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next ctrl
    Next i
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for worksheet formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim cleanText As String
    cleanText = Trim(CStr(text))

    If cleanText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    Set selectedRange = Selection
    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，进行大批量翻译可能耗时较长并消耗较多 API 额度。是否继续？", _
                  vbYesNo + vbExclamation, "Qwen 翻译确认") = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp

    ' Optimization
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    skipErrors = False
    count = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译 (" & count & " / " & total & ")... [按 Esc 尝试中止]"
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    If Not skipErrors Then
                        If MsgBox("翻译单元格 " & cell.Address & " 时出错。是否跳过后续错误？", vbYesNo + vbQuestion) = vbYes Then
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
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False
    Application.Calculation = oldCalculation

    If Err.Number <> 0 Then
        MsgBox "发生错误: " & Err.Description, vbCritical
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, returns error description as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在 VBA 代码中设置有效的 API_KEY", vbCritical
        CallQwenAPI = "[Error: Missing API Key]"
        Exit Function
    End If

    ' Use a temporary variable for the escaped text to ensure clarity in concatenation
    escapedText = JsonEscape(text)

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (Resolve, Connect, Send, Receive) in milliseconds
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Always use ResponseBody + UTF8BytesToString to avoid ANSI/Unicode issues in Excel 2007
        responseText = UTF8BytesToString(http.ResponseBody)

        Set json = JsonConverter.ParseJson(responseText)

        ' Safe navigation of JSON structure
        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
        CallQwenAPI = "[Error: Invalid Response Format]"
    Else
        Dim errResp As String
        errResp = UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & errResp, vbCritical
        CallQwenAPI = "[Error " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "网络或解析错误: " & Err.Description, vbCritical
    CallQwenAPI = "[Error: " & Err.Description & "]"
End Function

' Improved Helper: Escape string for JSON
' Handles Unicode, control characters, and surrogates
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle unsigned 16-bit
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters to \uXXXX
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
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (with BOM handling)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then
        UTF8BytesToString = ""
        Exit Function
    End If

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    Dim result As String
    result = stream.ReadText

    ' Strip UTF-8 BOM if present (EF BB BF)
    ' In VBA, this appears as ChrW(&HFEFF) at the start if correctly decoded
    If Len(result) > 0 Then
        If Left(result, 1) = ChrW(&HFEFF) Then
            result = Mid(result, 2)
        End If
    End If

    UTF8BytesToString = result
    stream.Close
End Function

' Placeholder for cache clearing if implemented later
Public Sub ClearTranslationCache()
    MsgBox "翻译缓存已清空 (当前版本暂未使用持久化缓存)。", vbInformation
End Sub

' Auto-run procedures
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
