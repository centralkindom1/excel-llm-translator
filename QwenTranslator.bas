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
Private mCache As Object

' Get or Create Cache
Private Function GetCache() As Object
    If mCache Is Nothing Then
        Set mCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = mCache
End Function

' Clear Cache Utility
Public Sub ClearTranslationCache()
    If Not mCache Is Nothing Then
        mCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    ' Remove first to avoid duplicates
    Call RemoveFromContextMenu

    Dim barNames As Variant
    barNames = Array("Cell", "Row", "Column")

    Dim barName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    For Each barName In barNames
        On Error Resume Next
        Set ContextMenu = Application.CommandBars(barName)
        If Not ContextMenu Is Nothing Then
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
                .FaceId = 1991 ' Eraser/Clear icon
            End With
        End If
        On Error GoTo 0
    Next barName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim barNames As Variant
    barNames = Array("Cell", "Row", "Column")

    Dim barName As Variant
    Dim ContextMenu As CommandBar
    Dim i As Long

    On Error Resume Next
    For Each barName In barNames
        Set ContextMenu = Application.CommandBars(barName)
        If Not ContextMenu Is Nothing Then
            ' Loop backwards to safely delete
            For i = ContextMenu.Controls.count To 1 Step -1
                If ContextMenu.Controls(i).Caption = "Qwen 翻译" Or _
                   ContextMenu.Controls(i).Caption = "清空翻译缓存" Then
                    ContextMenu.Controls(i).Delete
                End If
            Next i
        End If
    Next barName
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for Excel formulas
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
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(strText) Then
        QWEN_TRANSLATE = cache.Item(strText)
        Exit Function
    End If

    ' Call API (Silent Mode for UDF)
    Dim result As String
    result = CallQwenAPI(strText, True)

    If result <> "" Then
        cache.Item(strText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "翻译失败"
    End If
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCount As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells in used range to avoid long loops if entire column is selected
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    totalCount = selectedRange.Cells.count
    processedCount = 0
    skipErrors = False

    If totalCount > 50 Then
        If MsgBox("您选择了 " & totalCount & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    ' Optimization: disable calculation during batch
    Dim originalCalculation As Long
    originalCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    For Each cell In selectedRange
        If IsError(cell.Value) Then GoTo NextCell

        sourceText = Trim(CStr(cell.Value))
        ' Only translate cells with text and not purely numeric
        If sourceText <> "" And Not IsNumeric(sourceText) Then
            processedCount = processedCount + 1
            Application.StatusBar = "正在翻译 (" & processedCount & " / " & totalCount & "): " & Left(sourceText, 20) & "..."
            DoEvents

            ' Check Cache
            Dim cache As Object
            Set cache = GetCache()
            If cache.Exists(sourceText) Then
                translatedText = cache.Item(sourceText)
            Else
                translatedText = CallQwenAPI(sourceText, skipErrors)
                If translatedText <> "" Then
                    cache.Item(sourceText) = translatedText
                ElseIf Not skipErrors Then
                    If MsgBox("翻译出错，是否忽略后续错误继续执行？", vbYesNo + vbExclamation) = vbYes Then
                        skipErrors = True
                    Else
                        Exit For
                    End If
                End If
            End If

            If translatedText <> "" Then
                cell.Value = translatedText
            End If
        End If
NextCell:
    Next cell
    On Error GoTo 0

    Application.Calculation = originalCalculation
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, suppress Message Boxes and return error as string
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = ""
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt handles bidirectional translation
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts (resolve, connect, send, receive) in milliseconds
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "网络或系统错误: " & Err.Description, vbCritical
    End If
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle AscW returning negative values for large code points
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' tab
            Case 0 To 31, 127 To 65535
                ' Escape as \uXXXX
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

    ' Skip BOM (first 3 bytes) if it exists
    ' UTF-8 BOM is EF BB BF
    Dim bytes() As Byte
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            ' Strip BOM
            Dim stripped() As Byte
            ReDim stripped(UBound(bytes) - 3)
            Dim j As Long
            For j = 3 To UBound(bytes)
                stripped(j - 3) = bytes(j)
            Next j
            StringToUTF8Bytes = stripped
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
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

    ' Remove potential UTF-8 BOM if it somehow got through
    If Left(UTF8BytesToString, 1) = ChrW(&HFEFF) Then
        UTF8BytesToString = Mid(UTF8BytesToString, 2)
    End If
End Function

' Auto-run procedures
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
