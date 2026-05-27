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

' --- Context Menu Management ---

' Add to right-click menus (Cell, Row, Column)
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' Explicitly remove first to avoid duplicates
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Type:=1 is msoControlButton
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser icon
        End With
    Next BarName
End Sub

' Remove from right-click menus
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    On Error Resume Next
    BarNames = Array("Cell", "Row", "Column")
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
    On Error GoTo 0
End Sub

' --- Main Translation Routines ---

' User Defined Function (UDF) for cell formulas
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

    ' Try cache first
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache(strText)
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        TranslationCache(strText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "[翻译失败]"
    End If
End Function

' Batch translation for selection
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim processedCount As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Use Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", 4 + 32) = 7 Then ' vbYesNo + vbQuestion = 4+32, vbNo = 7
            Exit Sub
        End If
    End If

    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    Application.Cursor = 2 ' xlWait
    Application.StatusBar = "正在准备翻译..."
    Application.Calculation = -4135 ' xlManual

    count = 0
    processedCount = 0

    For Each cell In selectedRange
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & ")... " & sourceText

                ' Check cache
                If TranslationCache.Exists(sourceText) Then
                    translatedText = TranslationCache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    If translatedText <> "" Then
                        TranslationCache(sourceText) = translatedText
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                    processedCount = processedCount + 1
                End If

                ' Allow UI to refresh
                DoEvents
            End If
        End If
    Next cell

    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False
    Application.Calculation = -4105 ' xlAutomatic

    If processedCount > 0 Then
        MsgBox "翻译完成！已成功处理 " & processedCount & " 个单元格。", 64 ' vbInformation
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", 64
    End If
End Sub

' --- API Core ---

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Safety check for API Key
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请先在代码中设置您的 API_KEY", 16 ' vbCritical
        Exit Function
    End If

    ' Construct JSON payload
    ' System prompt provides the logic for bidirectional translation
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation or conversational filler. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: resolve, connect, send, receive (in ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send as UTF-8 bytes
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        ' Validate response structure
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            End If
        End If

        If CallQwenAPI = "" Then
            If Not SilentMode Then MsgBox "API 返回数据解析失败或内容为空", 48 ' vbExclamation
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (HTTP " & http.Status & ")" & Chr(13) & Chr(10) & _
                   UTF8BytesToString(http.ResponseBody), 16
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "通信错误: " & Err.Description, 16
    CallQwenAPI = ""
End Function

' --- Utilities ---

' Helper: Escape string for JSON (including Unicode)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        Select Case a
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 47: res = res & "\/" ' Forward slash
            Case 8:  res = res & "\b" ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9:  res = res & "\t" ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters to \uXXXX
                Dim hexVal As String
                ' Handle negative AscW for high Unicode points if any (VBA specific)
                Dim unsignedA As Long
                If a < 0 Then unsignedA = a + 65536 Else unsignedA = a
                hexVal = Hex(unsignedA)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & c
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
    ' Skip BOM (first 3 bytes: EF BB BF)
    stream.Position = 3
    StringToUTF8Bytes = stream.Read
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

' --- Auto Procedures ---

Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
