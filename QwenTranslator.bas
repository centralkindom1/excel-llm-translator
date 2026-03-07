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

' Initialize Cache
Private Sub InitCache()
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache
Public Sub ClearTranslationCache()
    If Not pCache Is Nothing Then
        pCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearMenu As CommandBarControl

    ' Remove existing first to avoid duplicates
    Call RemoveFromContextMenu

    ' Loop through all "Cell" bars (Normal, Page Break Preview, etc.)
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            ' Add Translate button
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set ClearMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With ClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991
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

' UDF for Excel Formulas
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim sText As String
    sText = Trim(CStr(text))

    If sText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Use Cache
    InitCache
    If pCache.Exists(sText) Then
        QWEN_TRANSLATE = pCache.Item(sText)
        Exit Function
    End If

    ' Call API in Silent Mode
    QWEN_TRANSLATE = CallQwenAPI(sText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process cells within the used range to avoid long loops
    Set selectedRange = Selection
    Set workingRange = Intersect(selectedRange, ActiveSheet.UsedRange)

    If workingRange Is Nothing Then Exit Sub

    total = workingRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    InitCache
    Application.Cursor = xlWait
    count = 0

    For Each cell In workingRange
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                ' Check cache first
                If pCache.Exists(sourceText) Then
                    translatedText = pCache.Item(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, False)
                    DoEvents ' Keep UI responsive
                End If

                If translatedText <> "" Then
                    cell.Value = translatedText
                End If
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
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
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API KEY"
        Exit Function
    End If

    ' Prepare JSON payload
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
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            CallQwenAPI = json("choices")(1)("message")("content")
            ' Save to cache
            InitCache
            pCache.Item(text) = CallQwenAPI
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid API Response"
        End If
    Else
        Dim errMsg As String
        errMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errMsg & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "Error: " & errMsg
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = Err.Description
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & errDesc, vbCritical
    CallQwenAPI = "Error: " & errDesc
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    ' Handle other control characters
    Dim i As Integer
    For i = 0 To 31
        If i <> 9 And i <> 10 And i <> 13 Then ' Skip Tab, LF, CR already handled
            res = Replace(res, Chr(i), "")
        End If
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
