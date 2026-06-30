Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
' 注意：请在此处填入您的 API_KEY。
' ⚠️ 安全提示：如果您打算将此文件上传到 GitHub 等公共平台，请务必删除 API_KEY。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache
Private TranslationCache As Object

' --- UI Integration ---

' Add to right-click menu
Public Sub AddToContextMenu()
    Call RemoveFromContextMenu

    Dim bars As Variant
    Dim barName As Variant
    bars = Array("Cell", "Row", "Column")

    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearBtn As CommandBarControl

    On Error Resume Next
    For Each barName In bars
        Set ContextMenu = Application.CommandBars(barName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set ClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With ClearBtn
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next barName
    On Error GoTo 0
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim barName As Variant
    bars = Array("Cell", "Row", "Column")

    Dim ctrl As CommandBarControl
    Dim i As Long

    On Error Resume Next
    For Each barName In bars
        With Application.CommandBars(barName)
            ' Loop backwards to safely delete
            For i = .Controls.count To 1 Step -1
                Set ctrl = .Controls(i)
                If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                    ctrl.Delete
                End If
            Next i
        End With
    Next barName
    On Error GoTo 0
End Sub

' Clear Cache utility
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' --- Core Logic ---

' User Defined Function for formula use: =QWEN_TRANSLATE(A1)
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

    ' UDFs should be silent
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Batch translation for selected range
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim intersectRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process used range to avoid whole column selection hang
    Set intersectRange = Intersect(Selection, ActiveSheet.UsedRange)
    If intersectRange Is Nothing Then Exit Sub

    total = intersectRange.Cells.count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp
    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    skipErrors = False
    count = 0

    For Each cell In intersectRange
        ' Skip if cell is empty, numeric, or an error
        If Not IsError(cell.Value) Then
            If Trim(CStr(cell.Value)) <> "" And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & ")... 按 Esc 键可尝试中断"
                DoEvents ' Keep UI responsive

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, count > 1) ' Silent mode if batch

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf count > 1 And Not skipErrors Then
                    If MsgBox("翻译过程中遇到错误，是否继续处理后续单元格？", vbYesNo + vbQuestion) = vbNo Then
                        Exit For
                    Else
                        skipErrors = True
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！", vbInformation
    End If
End Sub

' --- API Interaction ---

' Call Qwen API with cache and error handling
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialize cache if needed
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    ' Check API KEY
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请先在代码中配置有效的 API_KEY", vbCritical
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim escText As String

    ' Prepare Payload
    escText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: resolve, connect, send, receive (ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Use ResponseBody for correct UTF-8 handling
        responseText = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(responseText)

        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                Dim result As String
                result = json("choices")(1)("message")("content")

                ' Store in cache
                TranslationCache.Add text, result
                CallQwenAPI = result
                Exit Function
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回数据解析失败", vbExclamation
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败" & vbCrLf & "Status: " & http.Status & vbCrLf & _
                   "Response: " & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' --- Helper Functions ---

' Robust JSON String Escaping (Handles Unicode and Control Chars)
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
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape as \uXXXX
                Dim hexVal As String
                hexVal = Hex(c)
                ' Normalize AscW for characters > 32767
                If c < 0 Then hexVal = Hex(c + 65536)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Convert String to UTF-8 Byte Array using ADODB.Stream
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' ADODB.Stream WriteText with UTF-8 usually adds a 3-byte BOM (EF BB BF)
    ' We strip it for API compatibility
    If stream.Size > 3 Then
        stream.Position = 3
        StringToUTF8Bytes = stream.Read
    Else
        StringToUTF8Bytes = ""
    End If
    stream.Close
End Function

' Convert UTF-8 Byte Array to String using ADODB.Stream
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

    ' The stream might contain a BOM. ADODB.Stream handles it automatically
    ' when reading if the charset is set correctly.
    UTF8BytesToString = stream.ReadText
    stream.Close

    ' Strip potential leftover BOM (Excel 2007/VBA quirk)
    If Len(UTF8BytesToString) > 0 Then
        If AscW(Left(UTF8BytesToString, 1)) = &HFEFF Or AscW(Left(UTF8BytesToString, 1)) = &H65279 Then
            UTF8BytesToString = Mid(UTF8BytesToString, 2)
        End If
    End If
End Function

' --- Event Procedures ---

Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
