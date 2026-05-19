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

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl
    Dim BarNames As Variant
    Dim i As Integer

    ' Bars to add the menu to
    BarNames = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For i = LBound(BarNames) To UBound(BarNames)
        Set ContextMenu = Application.CommandBars(BarNames(i))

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
            .FaceId = 1991 ' Clear icon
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

' Clear Cache
Public Sub ClearTranslationCache()
    Set Cache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim effectiveRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim prevCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    Set selectedRange = Selection
    ' Use Intersect with UsedRange to avoid processing millions of empty cells if a whole column is selected
    Set effectiveRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If effectiveRange Is Nothing Then
        MsgBox "选区内没有发现有效数据。", vbExclamation
        Exit Sub
    End If

    total = effectiveRange.Cells.count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization
    prevCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0

    For Each cell In effectiveRange
        ' Check if cell value is an error (like #N/A)
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            ' Only translate cells with non-empty text and not purely numeric
            If Len(sourceText) > 0 And IsNumeric(sourceText) = False Then
                count = count + 1
                Application.StatusBar = "正在处理第 " & count & " / " & total & " 个单元格..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" And Left(translatedText, 6) <> "Error:" Then
                    cell.Value = translatedText
                ElseIf Left(translatedText, 6) = "Error:" Then
                    If MsgBox("翻译出错: " & translatedText & Chr(10) & "是否继续剩余单元格？", vbYesNo + vbCritical) = vbNo Then
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.Calculation = prevCalculation
    Application.StatusBar = False

    If count > 0 Then
        MsgBox "处理完成！", vbInformation
    End If
End Sub

' UDF for use in formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As Variant
    If IsError(text) Then
        QWEN_TRANSLATE = text
        Exit Function
    End If

    Dim sText As String
    sText = Trim(CStr(text))

    If sText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    If IsNumeric(sText) Then
        QWEN_TRANSLATE = text
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(sText, True)
End Function

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Initialize Cache if needed
    If Cache Is Nothing Then
        Set Cache = CreateObject("Scripting.Dictionary")
    End If

    ' Check Cache
    If Cache.Exists(text) Then
        CallQwenAPI = Cache(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim jsonText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY missing"
        Exit Function
    End If

    ' Prepare JSON payload
    jsonText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & jsonText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    ' Set Timeouts: resolve, connect, send, receive (in ms)
    http.SetTimeouts 0, 60000, 30000, 120000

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
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                Cache(text) = CallQwenAPI
            Else
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid response format"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (Handles Unicode and control chars)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        If c < 0 Then c = c + 65536 ' Handle signed integer to unsigned

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 47: res = res & "\/" ' forward slash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' horizontal tab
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
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read all bytes
    Dim allBytes() As Byte
    allBytes = stream.Read

    ' Check for BOM (EF BB BF)
    If UBound(allBytes) >= 2 Then
        If allBytes(0) = &HEF And allBytes(1) = &HBB And allBytes(2) = &HBF Then
            ' Strip BOM
            If UBound(allBytes) = 2 Then
                ' Only BOM present
                StringToUTF8Bytes = ""
            Else
                Dim strippedBytes() As Byte
                Dim i As Long
                ReDim strippedBytes(UBound(allBytes) - 3)
                For i = 0 To UBound(strippedBytes)
                    strippedBytes(i) = allBytes(i + 3)
                Next i
                StringToUTF8Bytes = strippedBytes
            End If
        Else
            StringToUTF8Bytes = allBytes
        End If
    Else
        StringToUTF8Bytes = allBytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then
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
