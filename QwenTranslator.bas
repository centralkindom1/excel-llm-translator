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
Private TranslationCache As Object

' ==========================================================
' User Defined Function (UDF)
' ==========================================================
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

    ' Use cache if available
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API in silent mode (no message boxes)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        TranslationCache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' ==========================================================
' UI Integration
' ==========================================================

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim i As Long

    ' Ensure any old versions are removed first
    RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For i = LBound(BarNames) To UBound(BarNames)
        With Application.CommandBars(BarNames(i)).Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        With Application.CommandBars(BarNames(i)).Controls.Add(Type:=1, temporary:=True)
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim i As Long, j As Long

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(BarNames) To UBound(BarNames)
        For j = Application.CommandBars(BarNames(i)).Controls.Count To 1 Step -1
            If Application.CommandBars(BarNames(i)).Controls(j).Caption = "Qwen 翻译" Or _
               Application.CommandBars(BarNames(i)).Controls(j).Caption = "清空翻译缓存" Then
                Application.CommandBars(BarNames(i)).Controls(j).Delete
            End If
        Next j
    Next i
    On Error GoTo 0
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' ==========================================================
' Main Logic
' ==========================================================

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCount As Long
    Dim skipErrors As Boolean
    Dim calcSetting As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells within the used range of the active sheet
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    totalCount = selectedRange.Cells.Count

    If totalCount > 50 Then
        If MsgBox("您选择了 " & totalCount & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization: Turn off calculation
    calcSetting = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    processedCount = 0
    skipErrors = False

    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & processedCount & " / " & totalCount & ")..."
                DoEvents ' Keep UI responsive

                If TranslationCache.Exists(sourceText) Then
                    cell.Value = TranslationCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    If translatedText <> "" Then
                        cell.Value = translatedText
                        TranslationCache.Item(sourceText) = translatedText
                    Else
                        If Not skipErrors Then
                            If MsgBox("翻译过程中发生错误。是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                                skipErrors = True
                            Else
                                Exit For
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.Calculation = calcSetting
    Application.StatusBar = False

    If processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个包含文本的单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim utf8Payload() As Byte

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY missing"
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts 0, 60000, 30000, 120000 ' (Resolve, Connect, Send, Receive) in ms

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    utf8Payload = StringToUTF8Bytes(payload)
    http.Send utf8Payload

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(responseText)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode characters using \uXXXX and escapes control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim hexVal As String

    res = ""
    For i = 1 To Len(str)
        c = AscW(Mid(str, i, 1))
        ' Handle signed AscW for characters > 32767
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case Is < 32, Is > 127
                ' Escape as \uXXXX
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & Mid(str, i, 1)
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Strips the 3-byte BOM (EF BB BF) that ADODB.Stream might add
Private Function StringToUTF8Bytes(ByVal str As String) As Byte()
    Dim stream As Object
    Dim bytes() As Byte
    Dim result() As Byte
    Dim length As Long

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    bytes = stream.Read
    stream.Close

    ' Check for BOM (EF BB BF)
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            length = UBound(bytes) - 3 + 1
            If length > 0 Then
                ReDim result(length - 1)
                Dim i As Long
                For i = 0 To length - 1
                    result(i) = bytes(i + 3)
                Next i
                StringToUTF8Bytes = result
                Exit Function
            Else
                ' Only BOM present or empty string
                StringToUTF8Bytes = result ' empty array
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = bytes
End Function

' Helper: Convert UTF-8 Byte Array to String
' Correctly handles optional BOM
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
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
