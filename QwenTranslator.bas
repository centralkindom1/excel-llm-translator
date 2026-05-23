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
Private pCache As Object

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl
    Dim BarNames As Variant
    Dim i As Integer

    ' Bars to add the menu to
    BarNames = Array("Cell", "Row", "Column")

    For i = LBound(BarNames) To UBound(BarNames)
        Set ContextMenu = Application.CommandBars(BarNames(i))

        ' Delete if already exists
        On Error Resume Next
        ContextMenu.Controls("Qwen 翻译").Delete
        ContextMenu.Controls("清空翻译缓存").Delete
        On Error GoTo 0

        ' Add Translate button
        ' Using Type:=1 (msoControlButton) to avoid reference issues
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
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
            .FaceId = 1991 ' Eraser/Clear icon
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

' Cache management
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

Private Function GetCache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
        pCache.CompareMode = 1 ' TextCompare (case-insensitive)
    End If
    Set GetCache = pCache
End Function

' User Defined Function for Excel Formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim strInput As String
    strInput = CStr(text)

    If Trim(strInput) = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(strInput, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim oldCalculation As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimization: only process cells in UsedRange to avoid iterating millions of empty cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "选中区域不包含有效数据。", vbExclamation
        Exit Sub
    End If

    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？" & vbCrLf & _
                  "(提示：按 Esc 键可尝试中断)", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Disable automatic calculations and screen updates for performance
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    Application.Cursor = xlWait

    count = 0
    abortBatch = False

    On Error GoTo BatchErrorHandler

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译 (" & count & " / " & total & ")... " & sourceText

                ' Call API (SilentMode=True to handle errors in batch)
                translatedText = CallQwenAPI(sourceText, True)

                If translatedText <> "" And Not translatedText Like "Error:*" Then
                    cell.Value = translatedText
                ElseIf translatedText Like "Error:*" Then
                    If MsgBox("单元格 " & cell.Address & " 翻译失败: " & translatedText & vbCrLf & "是否继续后续翻译？", vbYesNo + vbCritical) = vbNo Then
                        abortBatch = True
                        Exit For
                    End If
                End If
            End If
        End If

        ' Keep UI responsive
        If count Mod 5 = 0 Then DoEvents
    Next cell

CleanUp:
    Application.Calculation = oldCalculation
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False

    If Not abortBatch And count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
    Exit Sub

BatchErrorHandler:
    MsgBox "批处理过程中发生意外错误: " & Err.Description, vbCritical
    Resume CleanUp
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object
    Dim cache As Object
    Dim cleanText As String

    cleanText = Trim(text)
    If cleanText = "" Then Exit Function

    ' Check Cache
    Set cache = GetCache()
    If cache.Exists(cleanText) Then
        CallQwenAPI = cache(cleanText)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
        Exit Function
    End If

    ' Prepare JSON payload
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(cleanText) & _
              "}], ""temperature"": 0.3}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    http.SetTimeouts 5000, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                GetCache()(cleanText) = CallQwenAPI
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = "Error: Empty choices"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid JSON structure"
        End If
    Else
        Dim errDesc As String
        errDesc = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errDesc & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errDesc
    End If

    Exit Function

ErrorHandler:
    Dim sysErr As String
    sysErr = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox sysErr, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles Unicode characters and control characters for safety
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim a As Long
    Dim res As String

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        a = AscW(c)

        If a = 34 Then ' "
            res = res & "\"""
        ElseIf a = 92 Then ' \
            res = res & "\\"
        ElseIf a = 47 Then ' /
            res = res & "\/"
        ElseIf a = 8 Then ' \b
            res = res & "\b"
        ElseIf a = 12 Then ' \f
            res = res & "\f"
        ElseIf a = 10 Then ' \n
            res = res & "\n"
        ElseIf a = 13 Then ' \r
            res = res & "\r"
        ElseIf a = 9 Then ' \t
            res = res & "\t"
        ElseIf a < 32 Or a > 127 Then
            ' Escape control characters and non-ASCII characters
            Dim hexVal As String
            ' AscW returns signed integer, convert to unsigned if negative
            If a < 0 Then a = a + 65536
            hexVal = Hex(a)
            res = res & "\u" & String(4 - Len(hexVal), "0") & hexVal
        Else
            res = res & c
        End If
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Strips the UTF-8 BOM (Byte Order Mark) for better API compatibility
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str

    ' Skip the 3-byte BOM (EF BB BF)
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    If stream.Size > 3 Then
        stream.Position = 3
        StringToUTF8Bytes = stream.Read
    Else
        StringToUTF8Bytes = stream.Read
    End If
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
' Handles potential BOM in the response
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    Dim res As String

    On Error Resume Next
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    res = stream.ReadText
    stream.Close

    ' Strip BOM if present (ChrW(&HFEFF))
    If Len(res) > 0 Then
        If AscW(Left(res, 1)) = -257 Or AscW(Left(res, 1)) = 65279 Then ' UTF-16 BOM or UTF-8 BOM as Wide
            res = Mid(res, 2)
        End If
    End If

    UTF8BytesToString = res
    On Error GoTo 0
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
