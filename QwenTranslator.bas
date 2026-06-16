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

' Get or initialize the cache
Private Function GetCache() As Object
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = TranslationCache
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Explicitly remove old ones first
    Call RemoveFromContextMenu

    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)

        ' Add Translate button
        Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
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
            .FaceId = 1991 ' Eraser/Refresh icon
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant
    Dim i As Long

    On Error Resume Next
    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)
        ' Search and delete from end to avoid index shifting issues
        for i = Bar.Controls.Count to 1 Step -1
            If Bar.Controls(i).Caption = "Qwen 翻译" Or Bar.Controls(i).Caption = "清空翻译缓存" Then
                Bar.Controls(i).Delete
            End If
        Next i
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for Excel formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal sourceRange As Range) As String
    If sourceRange.Cells.Count > 1 Then
        QWEN_TRANSLATE = "错误: 只能选择单个单元格"
        Exit Function
    End If

    Dim val As Variant
    val = sourceRange.Value

    If IsError(val) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    If Trim(CStr(val)) = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(CStr(val), SilentMode:=True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim processedCount As Long
    Dim total As Long
    Dim oldCalculation As Long
    Dim userAborted As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the used range
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    ' Performance optimization
    oldCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait

    count = 0
    processedCount = 0
    userAborted = False

    On Error GoTo CleanUp

    For Each cell In selectedRange
        ' Only translate cells with text, not numeric, and no error
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    translatedText = CallQwenAPI(sourceText, SilentMode:=False)

                    If translatedText <> "" Then
                        cell.Value = translatedText
                        processedCount = processedCount + 1
                    Else
                        ' If API failed and returned empty (and not silent, so user saw error)
                        ' we might want to ask if they want to continue
                        If MsgBox("翻译失败。是否继续处理剩余单元格？", vbYesNo + vbQuestion) = vbNo Then
                            userAborted = True
                            Exit For
                        End If
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.Calculation = oldCalculation
    Application.StatusBar = False

    If Not userAborted Then
        If processedCount > 0 Then
            MsgBox "翻译完成！已处理 " & processedCount & " 个单元格。", vbInformation
        End If
    Else
        MsgBox "用户已中止翻译。已处理 " & processedCount & " 个单元格。", vbWarning
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    text = Trim(text)
    If text = "" Then Exit Function

    ' Check Cache
    If GetCache().Exists(text) Then
        CallQwenAPI = GetCache().Item(text)
        Exit Function
    End If

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        Exit Function
    End If

    ' Prepare JSON payload manually to ensure correct structure
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: resolve, connect, send, receive (in milliseconds)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response using JsonConverter
        Set json = JsonConverter.ParseJson(response)

        ' Qwen API structure: json("choices")(1)("message")("content")
        If json.Exists("choices") And json("choices").Count > 0 Then
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to Cache
            GetCache().Item(text) = CallQwenAPI
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
' Handles control characters and non-ASCII characters using \uXXXX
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
            Case 34: res = res & "\""" ' double quote
            Case 92: res = res & "\\"  ' backslash
            Case 8:  res = res & "\b"  ' backspace
            Case 12: res = res & "\f"  ' form feed
            Case 10: res = res & "\n"  ' line feed
            Case 13: res = res & "\r"  ' carriage return
            Case 9:  res = res & "\t"  ' horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                Dim hexVal As String
                ' Handle negative AscW results for high Unicode
                Dim unsignedC As Long
                If c < 0 Then
                    unsignedC = c + 65536
                Else
                    unsignedC = c
                End If
                hexVal = Hex(unsignedC)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
' Strips the UTF-8 BOM that ADODB.Stream adds by default
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim data() As Byte

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip the 3-byte BOM (EF BB BF)
    If stream.Size >= 3 Then
        stream.Position = 3
        StringToUTF8Bytes = stream.Read
    Else
        StringToUTF8Bytes = stream.Read
    End If
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
' Handles optional UTF-8 BOM
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    Dim text As String

    On Error Resume Next
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    text = stream.ReadText
    stream.Close

    ' Strip UTF-8 BOM if present (EF BB BF)
    If Len(text) >= 1 Then
        If AscW(Left(text, 1)) = &HFEFF Or AscW(Left(text, 1)) = &HBBEF Then
            text = Mid(text, 2)
        End If
    End If

    UTF8BytesToString = text
End Function

' Auto-run procedures
Sub Auto_Open()
    Call AddToContextMenu
End Sub

Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
