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
Private Cache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If Cache Is Nothing Then
        Set Cache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set Cache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant

    ' Explicitly remove first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column menus
    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)

        ' Qwen Translate Button
        With Bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Clear Cache Button
        With Bar.Controls.Add(Type:=1, temporary:=True)
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant
    Dim i As Long

    On Error Resume Next
    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)
        ' Use reverse loop to delete safely
        If Not Bar Is Nothing Then
            For i = Bar.Controls.Count To 1 Step -1
                If Bar.Controls(i).Caption = "Qwen 翻译" Or Bar.Controls(i).Caption = "清空翻译缓存" Then
                    Bar.Controls(i).Delete
                End If
            Next i
        End If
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
    Dim prevCalcMode As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process the intersection with the used range to avoid whole column selection issues
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Disable automatic calculations for performance
    prevCalcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0

    On Error GoTo CleanUp

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                translatedText = CallQwenAPI(sourceText)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    ' If API failed, ask to continue or abort
                    If MsgBox("第 " & count & " 个单元格翻译失败。是否继续处理剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                        GoTo CleanUp
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = prevCalcMode
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' User Defined Function for direct use in formulas
' =QWEN_TRANSLATE(A1)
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

    ' Call API in silent mode for UDF
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' API Call Logic
' SilentMode: if True, don't show MsgBox on error
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Call InitCache

    ' Check Cache first
    If Cache.Exists(text) Then
        CallQwenAPI = Cache(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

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
        ' Use http.ResponseBody to avoid encoding issues with ResponseText in VBA
        response = UTF8BytesToString(http.ResponseBody)

        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Store in Cache
                Cache.Item(text) = result
                CallQwenAPI = result
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode correctly for VBA
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle control characters and escapes
        Select Case c
            Case 34: res = res & "\""" ' quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' tab
            Case Is < 32, Is > 127
                ' Escape Unicode
                Dim hexVal As String
                ' AscW can return negative for values > 32767
                If c < 0 Then c = c + 65536
                hexVal = Hex(c)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array using ADODB.Stream
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Strip BOM (EF BB BF) if present (optional, but cleaner for some APIs)
    ' ADODB.Stream adds BOM for UTF-8 when using WriteText
    Dim binaryData() As Byte
    binaryData = stream.Read

    ' Check for BOM
    If UBound(binaryData) >= 2 Then
        If binaryData(0) = &HEF And binaryData(1) = &HBB And binaryData(2) = &HBF Then
            ' Skip BOM
            Dim noBom() As Byte
            ReDim noBom(UBound(binaryData) - 3)
            Dim j As Long
            For j = 0 To UBound(noBom)
                noBom(j) = binaryData(j + 3)
            Next j
            StringToUTF8Bytes = noBom
        Else
            StringToUTF8Bytes = binaryData
        End If
    Else
        StringToUTF8Bytes = binaryData
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String using ADODB.Stream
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

    ' ADODB.Stream handles BOM automatically when reading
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
