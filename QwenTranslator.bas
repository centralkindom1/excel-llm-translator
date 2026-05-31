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
Private Cache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Names of context menus to add to
    BarNames = Array("Cell", "Row", "Column")

    ' Clean up first to avoid duplicates
    Call RemoveFromContextMenu

    On Error Resume Next
    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser icon
        End With
    Next BarName
    On Error GoTo 0
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ctrl As CommandBarControl

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        Dim i As Long
        Set ContextMenu = Application.CommandBars(BarName)
        ' Use reverse loop to safely delete controls
        For i = ContextMenu.Controls.count To 1 Step -1
            Set ctrl = ContextMenu.Controls(i)
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next i
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function for Excel formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "[错误: 输入无效]"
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

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCount As Long
    Dim oldCalculation As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only looking at used range in the selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "选中区域没有可翻译的内容。", vbExclamation
        Exit Sub
    End If

    totalCount = selectedRange.Cells.Count

    If totalCount > 50 Then
        If MsgBox("您选择了 " & totalCount & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    processedCount = 0
    abortBatch = False

    For Each cell In selectedRange
        ' Skip if it's an error value or empty/numeric
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processedCount & " / " & totalCount & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    ' Use SilentMode=True for batch, but we can handle errors specifically if we want
                    translatedText = CallQwenAPI(sourceText, True)

                    If Left(translatedText, 4) = "[错误" Then
                        If MsgBox("翻译单元格 " & cell.Address & " 时出错: " & vbCrLf & translatedText & vbCrLf & vbCrLf & "是否继续翻译剩余单元格？", vbYesNo + vbCritical) = vbNo Then
                            abortBatch = True
                            Exit For
                        End If
                    Else
                        cell.Value = translatedText
                    End If
                End If

                ' Keep Excel responsive
                If processedCount Mod 5 = 0 Then DoEvents
            End If
        End If
    Next cell

    ' Restore settings
    Application.Calculation = oldCalculation
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Not abortBatch And processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Initialize Cache if needed
    If Cache Is Nothing Then
        Set Cache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If Cache.Exists(text) Then
        CallQwenAPI = Cache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[错误: 未设置 API_KEY]"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: resolve, connect, send, receive (in milliseconds)
    ' 60s for receive to handle long LLM generation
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
                ' Store in Cache
                Cache(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbCritical
                CallQwenAPI = "[错误: 无返回内容]"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "[错误: 格式异常]"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[错误: " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "[错误: " & Err.Description & "]"
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Integer
    Dim res As String
    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)
        If a < 0 Then a = a + 65536 ' Handle signed integer wrap-around for Unicode

        Select Case a
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8: res = res & "\b"  ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' newline
            Case 13: res = res & "\r" ' carriage return
            Case 9: res = res & "\t"  ' tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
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

' Clear Cache utility
Public Sub ClearTranslationCache()
    If Not Cache Is Nothing Then
        Cache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub
