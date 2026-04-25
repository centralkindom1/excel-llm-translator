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

' Cache for translations to save API calls
Private TranslationCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Names of context menus to add the button to
    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Remove if already exists to avoid duplicates
        On Error Resume Next
        ContextMenu.Controls("Qwen 翻译").Delete
        ContextMenu.Controls("清空翻译缓存").Delete
        On Error GoTo 0

        ' Add Translation button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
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
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim totalCells As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the used range
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    totalCells = workRange.Cells.count
    If totalCells > 50 Then
        If MsgBox("您选择了 " & totalCells & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    total = totalCells

    For Each cell In workRange
        ' Basic safety check for cell value
        If Not IsError(cell.Value) Then
            ' Only translate cells with text and not numeric
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在处理 Qwen 翻译 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText)

                    ' Only update if we got a successful translation (not starting with Error)
                    If translatedText <> "" And Left(translatedText, 5) <> "Error" Then
                        cell.Value = translatedText
                    ElseIf translatedText <> "" Then
                        ' If it's an error, maybe user wants to stop?
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否继续后续翻译？", vbYesNo + vbExclamation) = vbNo Then
                            GoTo CleanUp
                        End If
                    End If
                End If

                ' Allow Excel to process UI updates
                DoEvents
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译处理完成！", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode is used for UDF to avoid intrusive message boxes
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    If text = "" Then
        CallQwenAPI = ""
        Exit Function
    End If

    ' Check Cache
    If Not TranslationCache Is Nothing Then
        If TranslationCache.Exists(text) Then
            CallQwenAPI = TranslationCache.Item(text)
            Exit Function
        End If
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API_KEY"
        Exit Function
    End If

    ' Prepare JSON payload
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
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
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        ' Safety check for API response structure
        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                If Not TranslationCache Is Nothing Then
                    TranslationCache.Item(text) = CallQwenAPI
                End If
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常 (Missing choices)", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles all control characters and non-ASCII characters using \uXXXX format
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle signed AscW result for Unicode characters > 32767
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b" ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9:  res = res & "\t" ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Handles UTF-8 BOM if present
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim binaryData() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read full binary data
    binaryData = stream.Read

    ' Check for UTF-8 BOM (EF BB BF) and strip it if it's there
    ' This ensures some APIs that are sensitive to BOM receive clean data
    If UBound(binaryData) >= 2 Then
        If binaryData(0) = &HEF And binaryData(1) = &HBB And binaryData(2) = &HBF Then
            Dim strippedData() As Byte
            Dim newSize As Long
            newSize = UBound(binaryData) - 3

            If newSize >= 0 Then
                ReDim strippedData(newSize)
                Dim i As Long
                For i = 0 To newSize
                    strippedData(i) = binaryData(i + 3)
                Next i
                StringToUTF8Bytes = strippedData
            Else
                StringToUTF8Bytes = ""
            End If
        Else
            StringToUTF8Bytes = binaryData
        End If
    Else
        StringToUTF8Bytes = binaryData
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
    stream.Close
End Function

' Clear the session-based translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = CreateObject("Scripting.Dictionary")
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Excel User Defined Function (UDF) for cell formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = "Error: Invalid input"
        Exit Function
    End If

    Dim strText As String
    strText = Trim(CStr(text))

    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Auto-run procedures
Sub Auto_Open()
    ' Initialize cache
    Set TranslationCache = CreateObject("Scripting.Dictionary")
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Set TranslationCache = Nothing
    Call RemoveFromContextMenu
End Sub
