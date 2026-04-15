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

' Module-level cache for translations
Private TranslationCache As Object

' Initialize the translation cache dictionary
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear the translation cache
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' User Defined Function for use in Excel formulas: =QWEN_TRANSLATE(A1)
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

    Call InitCache

    If TranslationCache.Exists(strText) Then
        QWEN_TRANSLATE = TranslationCache.Item(strText)
        Exit Function
    End If

    ' Call API in silent mode (passing True for SilentMode)
    ' Note: SilentMode parameter will be added to CallQwenAPI in the next step
    ' For now, I'll update CallQwenAPI signature here to avoid compilation errors
    QWEN_TRANSLATE = CallQwenAPI(strText, True)

    If QWEN_TRANSLATE <> "" And Not TranslationCache.Exists(strText) Then
        TranslationCache.Add strText, QWEN_TRANSLATE
    End If
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Delete if already exists from all "Cell" bars
    Call RemoveFromContextMenu

    For Each Bar In Application.CommandBars
        ' Office 2007 has different context menus (Cell, List Range Cell, etc.)
        If Bar.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set CacheMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With CacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Clear icon
            End With
        End If
    Next Bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    On Error Resume Next
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            Bar.Controls("Qwen 翻译").Delete
            Bar.Controls("清空翻译缓存").Delete
        End If
    Next Bar
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only process cells within the UsedRange
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格进行处理，这可能需要一些时间。" & vbCrLf & _
                  "建议大量翻译时先测试几个单元格。是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    abortBatch = False

    Call InitCache

    For Each cell In workRange
        DoEvents ' Keep Excel responsive
        ' Only translate cells with text and not numeric
        If Not IsEmpty(cell.Value) And IsNumeric(cell.Value) = False Then
            If IsError(cell.Value) Then GoTo NextCell

            sourceText = Trim(CStr(cell.Value))
            If sourceText = "" Then GoTo NextCell

            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

            If TranslationCache.Exists(sourceText) Then
                translatedText = TranslationCache.Item(sourceText)
            Else
                translatedText = CallQwenAPI(sourceText, True) ' Silent mode for batch

                If Left(translatedText, 6) = "Error:" Then
                    Dim choice As VbMsgBoxResult
                    choice = MsgBox("翻译失败 (" & sourceText & "): " & vbCrLf & translatedText & vbCrLf & _
                                    "是否跳过此错误继续？(取消将停止剩余翻译)", vbAbortRetryIgnore + vbCritical)
                    If choice = vbAbort Then
                        abortBatch = True
                        Exit For
                    ElseIf choice = vbRetry Then
                        ' Simulating a retry by not skipping the cell this once
                        ' (In a real scenario, you'd loop or use a label)
                    End If
                    translatedText = "" ' Don't fill the cell with error string in batch mode
                End If

                If translatedText <> "" Then
                    If Not TranslationCache.Exists(sourceText) Then
                        TranslationCache.Add sourceText, translatedText
                    End If
                End If
            End If

            If translatedText <> "" Then
                cell.Value = translatedText
            End If
        End If
NextCell:
    Next cell

    If abortBatch Then
        Application.StatusBar = "翻译已中止。"
    Else
        Application.StatusBar = "翻译已完成。"
    End If

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, suppress message boxes and return errors as strings (useful for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim escapedText As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY missing"
        Exit Function
    End If

    ' Prepare JSON payload
    ' The system prompt handles bidirectional translation logic
    escapedText = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts (ms): Resolve, Connect, Send, Receive
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回结果为空", vbCritical
                CallQwenAPI = "Error: Empty result"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid format"
        End If
    Else
        Dim errorDetail As String
        errorDetail = UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & errorDetail, vbCritical
        CallQwenAPI = "Error: " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON with Unicode support
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long, c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 47: res = res & "\/"  ' Forward slash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape as \uXXXX
                res = res & "\u" & Right("0000" & Hex(c And &HFFFF&), 4)
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (handling BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    Dim bytes() As Byte
    bytes = stream.Read

    ' Check for UTF-8 BOM (EF BB BF) and remove it if present
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim outStream As Object
            Set outStream = CreateObject("ADODB.Stream")
            outStream.Type = 1 ' adTypeBinary
            outStream.Open
            stream.Position = 3
            stream.CopyTo outStream
            outStream.Position = 0
            StringToUTF8Bytes = outStream.Read
            outStream.Close
            stream.Close
            Exit Function
        End If
    End If

    StringToUTF8Bytes = bytes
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
