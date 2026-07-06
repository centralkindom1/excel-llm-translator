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

' Session Cache
Private pCache As Object

' Get or Create Cache
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set Cache = pCache
End Property

' Clear Cache Tool
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant

    ' Explicitly remove first to avoid duplicates
    Call RemoveFromContextMenu

    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)

        ' Add Translate Button
        With Bar.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        With Bar.Controls.Add(Type:=1, temporary:=True)
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim Bar As CommandBar
    Dim BarName As Variant
    Dim i As Integer

    On Error Resume Next
    For Each BarName In Array("Cell", "Row", "Column")
        Set Bar = Application.CommandBars(BarName)
        ' Search and delete from end to beginning
        for i = Bar.Controls.Count to 1 Step -1
            If Bar.Controls(i).Caption = "Qwen 翻译" Or Bar.Controls(i).Caption = "清空翻译缓存" Then
                Bar.Controls(i).Delete
            End If
        Next i
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for worksheet formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal Target As Range) As String
    If Target.Cells.Count > 1 Then
        QWEN_TRANSLATE = "[错误: 请选择单个单元格]"
        Exit Function
    End If

    Dim txt As String
    txt = Trim(CStr(Target.Value))

    If txt = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If Cache.Exists(txt) Then
        QWEN_TRANSLATE = Cache(txt)
        Exit Function
    End If

    ' Call API in silent mode (no MsgBox)
    QWEN_TRANSLATE = CallQwenAPI(txt, True)

    ' Update Cache if success
    If QWEN_TRANSLATE <> "" And Left(QWEN_TRANSLATE, 4) <> "[错误" Then
        Cache(txt) = QWEN_TRANSLATE
    End If
End Function

' Main entry point for selection translation (Batch mode)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim apiErrorOccurred As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    Set selectedRange = Selection
    total = selectedRange.Cells.Count

    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp
    Application.Cursor = xlWait
    Application.Calculation = xlCalculationManual
    count = 0

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric or error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                If Cache.Exists(sourceText) Then
                    translatedText = Cache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    If translatedText <> "" Then
                        Cache(sourceText) = translatedText
                    Else
                        apiErrorOccurred = True
                    End If
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If

                If apiErrorOccurred Then
                    If MsgBox("API 请求失败，是否继续处理剩余单元格？", vbYesNo + vbExclamation) = vbNo Then
                        Exit For
                    End If
                    apiErrorOccurred = False ' Reset flag if user wants to continue
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.Calculation = xlCalculationAutomatic
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim tempOutput As String

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[错误: 未配置 API_KEY]"
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt handles bidirectional translation logic
    tempOutput = JsonEscape(text)
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & tempOutput & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        responseText = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(responseText)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                CallQwenAPI = "[错误: API choices 为空]"
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常: choices 缺失", vbCritical
            CallQwenAPI = "[错误: API 格式异常]"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[错误: HTTP " & http.Status & "]"
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = Err.Description
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & errDesc, vbCritical
    CallQwenAPI = "[错误: " & errDesc & "]"
End Function

' Helper: Escape string for JSON (Supports Unicode and Control Characters)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As Long
    Dim res As String
    Dim char As String

    res = ""
    For i = 1 To Len(str)
        char = Mid(str, i, 1)
        c = AscW(char)

        ' Handle surrogates or large values (VBA AscW returns signed integer)
        If c < 0 Then c = c + 65536

        Select Case c
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\" ' Backslash
            Case 8: res = res & "\b"  ' Backspace
            Case 12: res = res & "\f" ' Form feed
            Case 10: res = res & "\n" ' New line
            Case 13: res = res & "\r" ' Carriage return
            Case 9: res = res & "\t"  ' Horizontal tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters
                res = res & "\u" & Right("0000" & Hex(c), 4)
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
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (Includes BOM stripping)
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsEmpty(bytes) Then Exit Function

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write bytes
    stream.Position = 0
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"

    Dim result As String
    result = stream.ReadText
    stream.Close

    ' Strip UTF-8 BOM if present (EF BB BF)
    If Len(result) >= 1 Then
        If AscW(Left(result, 1)) = 65279 Then
            result = Mid(result, 2)
        End If
    End If

    UTF8BytesToString = result
End Function

' Auto-run procedures
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
