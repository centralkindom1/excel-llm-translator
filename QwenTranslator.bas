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

' Module level translation cache
Private TranslationCache As Object

' UDF for Excel: =QWEN_TRANSLATE(A1)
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

    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As Variant
    Dim bars As Variant
    Dim MyMenu As CommandBarControl
    Dim ClearCacheMenu As CommandBarControl

    ' Bar names where we want to add the menu
    bars = Array("Cell", "Row", "Column")

    ' Remove existing ones first to avoid duplicates
    Call RemoveFromContextMenu

    For Each bar In bars
        On Error Resume Next
        Set MyMenu = Application.CommandBars(bar).Controls.Add(Type:=1, temporary:=True) ' 1 = msoControlButton
        If Not MyMenu Is Nothing Then
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With
        End If

        Set ClearCacheMenu = Application.CommandBars(bar).Controls.Add(Type:=1, temporary:=True)
        If Not ClearCacheMenu Is Nothing Then
            With ClearCacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
        On Error GoTo 0
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim barName As Variant
    Dim bars As Variant
    Dim cb As CommandBar
    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each barName In bars
        ' Iterate all command bars to handle multiple context menus with same name
        For Each cb In Application.CommandBars
            If cb.Name = barName Then
                cb.Controls("Qwen 翻译").Delete
                cb.Controls("清空翻译缓存").Delete
            End If
        Next cb
    Next barName
    On Error GoTo 0
End Sub

' Clear cache utility
Public Sub ClearTranslationCache()
    Set TranslationCache = CreateObject("Scripting.Dictionary")
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells in the used range to avoid entire column/row selection issues
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格（仅处理有内容的区域），翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance & UI stability
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    skipErrors = False
    count = 0

    For Each cell In targetRange
        ' Only translate cells with text and not numeric or errors
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    count = count + 1
                    Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                    DoEvents

                    translatedText = CallQwenAPI(sourceText, True)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    ElseIf Not skipErrors Then
                        If MsgBox("翻译失败 (单元格 " & cell.Address & ")。是否跳过后续错误？", vbYesNo + vbCritical) = vbNo Then
                            GoTo ExitSub
                        Else
                            skipErrors = True
                        End If
                    End If
                End If
            End If
        End If
    Next cell

ExitSub:
    Application.Calculation = oldCalculation
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache first
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim errMsg As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        errMsg = "请在代码中设置您的 API_KEY"
        GoTo ReportError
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
                ' Save to cache
                TranslationCache.Item(text) = CallQwenAPI
            Else
                errMsg = "API 返回结果为空"
                GoTo ReportError
            End If
        Else
            errMsg = "API 返回格式异常: 找不到 choices 节点"
            GoTo ReportError
        End If
    Else
        errMsg = "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody)
        GoTo ReportError
    End If

    Exit Function

ReportError:
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = ""
    Exit Function

ErrorHandler:
    errMsg = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errMsg, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON with Unicode and Control character support
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long, a As Long
    Dim c As String, res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        If a < 0 Then a = a + 65536 ' Handle unsigned 16-bit

        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 47: res = res & "\/"  ' Forward slash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape all control characters and non-ASCII characters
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
    If str = "" Then
        StringToUTF8Bytes = mem_EmptyBytes()
        Exit Function
    End If

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0

    stream.Type = 1 ' adTypeBinary

    Dim varBytes As Variant
    varBytes = stream.Read

    If IsNull(varBytes) Then
        StringToUTF8Bytes = mem_EmptyBytes()
    Else
        Dim fullBytes() As Byte
        fullBytes = varBytes

        ' Strip UTF-8 BOM (EF BB BF) if present
        If UBound(fullBytes) >= 2 Then
            If fullBytes(0) = &HEF And fullBytes(1) = &HBB And fullBytes(2) = &HBF Then
                Dim strippedBytes() As Byte
                If UBound(fullBytes) = 2 Then
                    strippedBytes = mem_EmptyBytes()
                Else
                    ReDim strippedBytes(UBound(fullBytes) - 3)
                    Dim i As Long
                    For i = 0 To UBound(strippedBytes)
                        strippedBytes(i) = fullBytes(i + 3)
                    Next i
                End If
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = fullBytes
            End If
        Else
            StringToUTF8Bytes = fullBytes
        End If
    End If

    stream.Close
End Function

' Helper for empty byte array
Private Function mem_EmptyBytes() As Byte()
    Dim b() As Byte
    b = ""
    mem_EmptyBytes = b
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
