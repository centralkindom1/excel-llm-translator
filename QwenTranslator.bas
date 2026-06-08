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

' Module-level cache to reduce API calls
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
    Call RemoveFromContextMenu ' Ensure no duplicates

    Dim Bars As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Add to multiple context menus for better coverage
    Bars = Array("Cell", "Row", "Column")

    For Each BarName In Bars
        Set ContextMenu = Application.CommandBars(BarName)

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
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarName As Variant
    Dim i As Long
    On Error Resume Next
    For Each BarName In Array("Cell", "Row", "Column")
        With Application.CommandBars(BarName)
            ' Iterate backwards to safely delete
            For i = .Controls.Count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for formula use
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "#VALUE!"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    Call InitCache
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API (Silent Mode for UDF)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        TranslationCache.Item(strText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "#ERROR!"
    End If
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
    Dim calcMode As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process used range intersection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", 36) = 7 Then ' 36=vbYesNo+vbQuestion, 7=vbNo
            Exit Sub
        End If
    End If

    ' Performance optimization
    calcMode = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait
    Application.StatusBar = "准备翻译..."

    skipErrors = False
    count = 0

    Call InitCache

    For Each cell In selectedRange
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在处理第 " & count & " / " & total & " 个单元格..."
                DoEvents

                ' Check cache first
                If TranslationCache.Exists(sourceText) Then
                    translatedText = TranslationCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, skipErrors)
                    If translatedText <> "" Then
                        TranslationCache.Item(sourceText) = translatedText
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译失败，是否忽略后续错误并继续？", 36) = 6 Then ' 6=vbYes
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    ' Cleanup
    Application.Calculation = calcMode
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False
    MsgBox "翻译完成！已处理 " & count & " 个文本项。", 64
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
        If Not SilentMode Then MsgBox "请先在代码中设置您的 API_KEY", 16
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation or conversational filler. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts (Resolve, Connect, Send, Receive) in ms
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(responseText)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            End If
        End If

        If CallQwenAPI = "" Then
            If Not SilentMode Then MsgBox "API 返回格式异常或为空", 16
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & _
                   "Error: " & UTF8BytesToString(http.ResponseBody), 16
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "网络或系统错误: " & Err.Description, 16
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON (Robust version)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        ' Handle surrogates if any (VBA AscW returns signed 16-bit)
        If a < 0 Then a = a + 65536

        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control chars and non-ASCII chars
                Dim hexVal As String
                hexVal = Hex(a)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (using ADODB.Stream)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip BOM if present
    Dim bytes() As Byte
    bytes = stream.Read

    ' UTF-8 BOM is EF BB BF (3 bytes)
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim newBytes() As Byte
            Dim length As Long
            length = UBound(bytes) - 2
            If length > 0 Then
                ReDim newBytes(length - 1)
                Dim j As Long
                For j = 0 To length - 1
                    newBytes(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = newBytes
            Else
                StringToUTF8Bytes = Empty
            End If
            stream.Close
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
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
