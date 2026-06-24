Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
' 注意：请勿公开分享包含真实 API_KEY 的文件，以免造成额度损失。
' 警告：本仓库包含真实的 API_KEY 是应用户要求提供的，请在生产环境中使用您自己的 Key 并保持私有。
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level Cache
Private TranslationCache As Object

' Initialize Cache if needed
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear Cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空", vbInformation
End Sub

' User Defined Function for use in Excel formulas
' =QWEN_TRANSLATE(A1)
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

    ' Check Cache
    Dim cache As Object
    Set cache = GetCache()
    If cache.Exists(cleanText) Then
        QWEN_TRANSLATE = cache.Item(cleanText)
        Exit Function
    End If

    ' Call API (SilentMode = True to avoid message boxes in formulas)
    Dim result As String
    result = CallQwenAPI(cleanText, True)

    If result <> "" Then
        cache.Item(cleanText) = result
        QWEN_TRANSLATE = result
    Else
        QWEN_TRANSLATE = "翻译失败"
    End If
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Target standard cell context menus
    Dim Bars As Variant
    Bars = Array("Cell", "Row", "Column")

    ' First remove any existing ones
    Call RemoveFromContextMenu

    For Each BarName In Bars
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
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
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarName As Variant
    Dim Bars As Variant
    Dim i As Integer

    Bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In Bars
        ' Loop backwards to ensure all are removed if duplicates exist
        For i = Application.CommandBars(BarName).Controls.Count To 1 Step -1
            Dim ctrl As CommandBarControl
            Set ctrl = Application.CommandBars(BarName).Controls(i)
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next i
    Next BarName
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim processedCount As Long
    Dim totalCount As Long
    Dim startTime As Double
    Dim oldCalculation As Long
    Dim abortBatch As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then
        MsgBox "选中区域没有可翻译的内容", vbExclamation
        Exit Sub
    End If

    totalCount = targetRange.Cells.Count
    If totalCount > 50 Then
        If MsgBox("您选择了 " & totalCount & " 个单元格，批量翻译可能需要较长时间，是否继续？", _
                  vbYesNo + vbQuestion, "确认批量翻译") = vbNo Then
            Exit Sub
        End If
    End If

    ' Save current state
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    processedCount = 0
    abortBatch = False

    On Error GoTo CleanUp

    Dim cache As Object
    Set cache = GetCache()

    For Each cell In targetRange
        ' Only process non-empty, non-numeric, non-error cells
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                processedCount = processedCount + 1
                Application.StatusBar = "正在处理 Qwen 翻译: " & processedCount & " / " & totalCount

                ' Check cache first
                If cache.Exists(sourceText) Then
                    translatedText = cache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    If translatedText <> "" Then
                        cache.Item(sourceText) = translatedText
                    Else
                        ' If API failed and user wants to abort
                        If MsgBox("翻译中断 (单元格 " & cell.Address & ")。是否继续剩余部分的翻译？", _
                                  vbYesNo + vbCritical) = vbNo Then
                            abortBatch = True
                            Exit For
                        End If
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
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
        MsgBox "处理完成！" & vbCrLf & _
               "总计单元格: " & totalCount & vbCrLf & _
               "已翻译单元格: " & processedCount, vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        Exit Function
    End If

    ' Prepare JSON payload manually
    Dim escapedText As String
    escapedText = JsonEscape(text)

    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & escapedText & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set Timeouts: Resolve, Connect, Send, Receive (in milliseconds)
    ' 0 means use default or no timeout for Resolve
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

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") Then
            If json("choices").Count >= 1 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回 choices 为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        Select Case c
            Case 34: res = res & "\""" ' "
            Case 92: res = res & "\\"  ' \
            Case 47: res = res & "\/"  ' /
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape Unicode and control characters
                Dim hexVal As String
                ' Handle negative AscW for characters > 32767
                Dim unsignedC As Long
                If c < 0 Then unsignedC = c + 65536 Else unsignedC = c
                hexVal = Hex(unsignedC)
                res = res & "\u" & Right("0000" & hexVal, 4)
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

    ' Skip UTF-8 BOM (EF BB BF)
    If stream.Size >= 3 Then
        stream.Position = 3
        StringToUTF8Bytes = stream.Read
    Else
        stream.Position = 0
        StringToUTF8Bytes = stream.Read
    End If
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then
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

    Dim res As String
    res = stream.ReadText

    ' Detect and remove UTF-8 BOM if present (EF BB BF)
    If Len(res) >= 1 Then
        If AscW(Left(res, 1)) = &HFEFF Or AscW(Left(res, 1)) = &HFFFE Then
            res = Mid(res, 2)
        End If
    End If

    UTF8BytesToString = res
    stream.Close
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
