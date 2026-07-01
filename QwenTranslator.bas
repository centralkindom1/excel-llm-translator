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

' ==========================================================
' User Defined Function (UDF)
' ==========================================================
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

    ' Call API in silent mode for UDF
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' ==========================================================
' Cache Management
' ==========================================================
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

Private Function GetFromCache(ByVal text As String) As String
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If TranslationCache.Exists(text) Then
        GetFromCache = TranslationCache(text)
    Else
        GetFromCache = ""
    End If
End Function

Private Sub SaveToCache(ByVal text As String, ByVal translatedText As String)
    If translatedText = "" Then Exit Sub
    If TranslationCache Is Nothing Then Set TranslationCache = CreateObject("Scripting.Dictionary")
    If Not TranslationCache.Exists(text) Then
        TranslationCache.Add text, translatedText
    End If
End Sub

' Add to right-click menu (Cell, Row, Column)
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Long

    ' Explicitly remove first to avoid duplicates
    Call RemoveFromContextMenu

    Names = Array("Cell", "Row", "Column")
    For i = LBound(Names) To UBound(Names)
        Set Bar = Application.CommandBars(Names(i))

        ' Add Translate button
        With Bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache button
        With Bar.Controls.Add(Type:=1, temporary:=True)
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Eraser/Clear icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim Names As Variant
    Dim i As Long, j As Long

    Names = Array("Cell", "Row", "Column")
    On Error Resume Next
    For i = LBound(Names) To UBound(Names)
        Set Bar = Application.CommandBars(Names(i))
        ' Loop backwards to safely delete multiple items
        For j = Bar.Controls.count To 1 Step -1
            If Bar.Controls(j).Caption = "Qwen 翻译" Or Bar.Controls(j).Caption = "清空翻译缓存" Then
                Bar.Controls(j).Delete
            End If
        Next j
    Next i
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCount As Long
    Dim oldCalculation As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the used range of the sheet
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    totalCount = workRange.Cells.count
    If totalCount > 50 Then
        If MsgBox("您选择了 " & totalCount & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Initialize UI and Settings
    On Error GoTo CleanUp
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    processedCount = 0
    skipErrors = False

    For Each cell In workRange
        ' Only translate cells with text, ignoring errors and numbers
        If Not IsError(cell.Value) Then
            If Trim(CStr(cell.Value)) <> "" And Not IsNumeric(cell.Value) Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在调用 Qwen 翻译 (" & processedCount & " / " & totalCount & ")..."

                sourceText = Trim(CStr(cell.Value))
                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" And Not translatedText Like "Error*" Then
                    cell.Value = translatedText
                ElseIf translatedText Like "Error*" And Not skipErrors Then
                    If MsgBox("翻译过程中遇到错误：" & translatedText & Chr(13) & Chr(10) & "是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                        skipErrors = True
                    Else
                        GoTo CleanUp
                    End If
                End If

                ' Keep Excel responsive
                DoEvents
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = oldCalculation
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If processedCount > 0 Then
        MsgBox "翻译完成！已处理 " & processedCount & " 个单元格。", vbInformation
    End If
    If Err.Number <> 0 Then
        MsgBox "发生非预期错误: " & Err.Description, vbCritical
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim result As String

    ' Check Cache
    result = GetFromCache(text)
    If result <> "" Then
        CallQwenAPI = result
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的有效 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API_KEY"
        Exit Function
    End If

    ' Prepare JSON payload manually
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Set timeouts: resolve, connect, send, receive (ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        ' Validate Qwen API structure
        If json.Exists("choices") Then
            If json("choices").count > 0 Then
                result = json("choices")(1)("message")("content")
                CallQwenAPI = result
                SaveToCache text, result
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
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
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON (handles Unicode and control chars)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long, c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle signed result from AscW
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\" ' backslash
            Case 8:  res = res & "\b" ' backspace
            Case 12: res = res & "\f" ' form feed
            Case 10: res = res & "\n" ' line feed
            Case 13: res = res & "\r" ' carriage return
            Case 9:  res = res & "\t" ' horizontal tab
            Case Is < 32, Is > 127
                ' Unicode escape
                Dim hexVal As String
                hexVal = Hex(c)
                res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                res = res & char
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (removes BOM)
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

    ' ADODB.Stream adds a 3-byte UTF-8 BOM (EF BB BF)
    ' DashScope might not like it in the payload, let's strip it if present
    If UBound(binaryData) >= 2 Then
        If binaryData(0) = &HEF And binaryData(1) = &HBB And binaryData(2) = &HBF Then
            Dim stripped() As Byte
            Dim newLen As Long
            newLen = UBound(binaryData) - 3
            If newLen >= 0 Then
                ReDim stripped(newLen)
                Dim j As Long
                For j = 0 To newLen
                    stripped(j) = binaryData(j + 3)
                Next j
                StringToUTF8Bytes = stripped
            Else
                StringToUTF8Bytes = binaryData ' Should not happen
            End If
        Else
            StringToUTF8Bytes = binaryData
        End If
    Else
        StringToUTF8Bytes = binaryData
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (handles BOM)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Or IsEmpty(bytes) Then Exit Function

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    ' ADODB.Stream handle UTF-8 BOM automatically when reading text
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
