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

' Add to right-click menus
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant

    BarNames = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For Each BarName In BarNames
        Dim ContextMenu As CommandBar
        Dim MyMenu As CommandBarControl
        Dim CacheMenu As CommandBarControl

        On Error Resume Next
        Set ContextMenu = Application.CommandBars(BarName)
        If Err.Number = 0 Then
            ' Add Translate Button
            Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache Button
            Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
            With CacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
        On Error GoTo 0
    Next BarName
End Sub

' Remove from right-click menus
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim i As Integer

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        With Application.CommandBars(BarName)
            For i = .Controls.Count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next BarName
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = CreateObject("Scripting.Dictionary")
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' UDF for cell formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim strText As String

    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    strText = Trim(CStr(text))
    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check cache
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API in silent mode
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        If Not TranslationCache.Exists(strText) Then
            TranslationCache.Add strText, result
        End If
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
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells if a whole column is selected
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp
    Application.Cursor = 2 ' xlWait
    Application.StatusBar = "准备翻译..."
    Dim oldCalculation As Long
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual

    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                sourceText = Trim(CStr(cell.Value))

                ' Use Cache
                If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

                If TranslationCache.Exists(sourceText) Then
                    translatedText = TranslationCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, skipErrors)
                    If translatedText <> "" Then
                        If Not TranslationCache.Exists(sourceText) Then
                            TranslationCache.Add sourceText, translatedText
                        End If
                    ElseIf Not skipErrors Then
                        If MsgBox("API 请求失败，是否继续处理后续单元格？", vbYesNo + vbExclamation) = vbNo Then
                            GoTo CleanUp
                        Else
                            skipErrors = True
                        End If
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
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
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = ""
        Exit Function
    End If

    ' Prepare JSON payload
    Dim escapedText As String
    escapedText = JsonEscape(text)

    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Timeouts: Resolve, Connect, Send, Receive (ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(responseText)

        ' Qwen API structure
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: 找不到 choices", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)
        ' Normalizing AscW result for characters > 32767
        If a < 0 Then a = a + 65536

        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case Is < 32, Is > 127
                ' Unicode escape
                Dim hexVal As String
                hexVal = Hex(a)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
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

    ' Strip UTF-8 BOM (EF BB BF) if ADODB.Stream added it
    If VarType(StringToUTF8Bytes) = (vbArray + vbByte) Then
        If UBound(StringToUTF8Bytes) >= 2 Then
            If StringToUTF8Bytes(0) = &HEF And StringToUTF8Bytes(1) = &HBB And StringToUTF8Bytes(2) = &HBF Then
                Dim newBytes() As Byte
                Dim newSize As Long
                newSize = UBound(StringToUTF8Bytes) - 3
                If newSize >= 0 Then
                    ReDim newBytes(newSize)
                    Dim j As Long
                    For j = 0 To newSize
                        newBytes(j) = StringToUTF8Bytes(j + 3)
                    Next j
                    StringToUTF8Bytes = newBytes
                Else
                    StringToUTF8Bytes = Empty
                End If
            End If
        End If
    End If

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

    ' Detect and strip UTF-8 BOM if present
    If Len(UTF8BytesToString) >= 1 Then
        If AscW(Left(UTF8BytesToString, 1)) = &HFEFF Then
            UTF8BytesToString = Mid(UTF8BytesToString, 2)
        End If
    End If

    stream.Close
End Function

' Auto-run procedures
Sub Auto_Open()
    Set TranslationCache = CreateObject("Scripting.Dictionary")
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
