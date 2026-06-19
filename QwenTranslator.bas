Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007 (Robust Version)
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

' Initialize Cache if not already done
Private Sub EnsureCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache utility
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim i As Integer

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column menus
    bars = Array("Cell", "Row", "Column")

    For i = LBound(bars) To UBound(bars)
        Set ContextMenu = Application.CommandBars(bars(i))

        ' Add Translate Item
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Item
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim i As Integer
    Dim ctrl As CommandBarControl

    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(bars) To UBound(bars)
        ' Use reverse loop to safely remove controls
        For Each ctrl In Application.CommandBars(bars(i)).Controls
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next ctrl
    Next i
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for formula use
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

    ' Call API in silent mode for UDF
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim prevCalc As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: Only work on cells within UsedRange to avoid processing empty columns
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workRange Is Nothing Then
        MsgBox "所选区域没有内容。", vbInformation
        Exit Sub
    End If

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance & UI settings
    On Error GoTo CleanUp
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    count = 0
    abortBatch = False

    For Each cell In workRange
        DoEvents ' Keep Excel responsive

        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                translatedText = CallQwenAPI(sourceText, False)

                If translatedText <> "" Then
                    cell.Value = translatedText
                Else
                    ' API Failure or User Abort from CallQwenAPI (if we implemented it)
                    If MsgBox("翻译出错或已停止。是否继续处理剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                        Exit For
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.Calculation = prevCalc
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个有效单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode = True: No message boxes (used by UDF)
' SilentMode = False: Show error message boxes
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object

    ' Check Cache
    Call EnsureCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[Error: Missing API Key]"
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt handles bidirectional logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts (Resolve, Connect, Send, Receive in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        ' Use ResponseBody + UTF8BytesToString to avoid ANSI/UTF-8 issues in Excel 2007
        responseText = UTF8BytesToString(http.ResponseBody)

        Set json = JsonConverter.ParseJson(responseText)

        ' Qwen API structure
        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to Cache
                TranslationCache.Item(text) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回的选择列表为空", vbExclamation
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: " & responseText, vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "网络或系统错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Robust JSON Escape
' Escapes control characters and Unicode
Private Function JsonEscape(ByVal text As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String

    res = ""
    For i = 1 To Len(text)
        c = Mid(text, i, 1)
        code = AscW(c)

        ' Handle surrogate pairs / Unicode > 32767
        If code < 0 Then code = code + 65536

        Select Case code
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Hex escape for control and non-ASCII chars
                res = res & "\u" & Right("0000" & Hex(code), 4)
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
    ' Skip BOM if present
    ' stream.Position = 3
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then Exit Function

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    ' Detection of UTF-8 BOM (EF BB BF)
    Dim result As String
    result = stream.ReadText

    ' Remove BOM if it exists
    If Len(result) >= 1 Then
        If AscW(Left(result, 1)) = &HFEFF Then
            result = Mid(result, 2)
        End If
    End If

    UTF8BytesToString = result
    stream.Close
End Function

' Auto-run procedures
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
