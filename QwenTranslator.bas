Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' Compatible with VBA 6.0/7.0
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
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        On Error Resume Next
        Set pCache = CreateObject("Scripting.Dictionary")
        On Error GoTo 0
    End If
    Set Cache = pCache
End Property

' Clear Cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim Bar As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearMenu As CommandBarControl

    ' Remove existing menus first to avoid duplicates
    Call RemoveFromContextMenu

    ' Iterate through all "Cell" bars (handles different view modes like Page Break Preview)
    For Each Bar In Application.CommandBars
        If Bar.Name = "Cell" Then
            ' Add Translate button
            ' Type:=1 corresponds to msoControlButton (late binding)
            Set MyMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set ClearMenu = Bar.Controls.Add(Type:=1, temporary:=True)
            With ClearMenu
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

' UDF: User Defined Function for use in formulas
' Example usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    Dim strText As String

    ' Handle error values or empty input
    If IsError(text) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    strText = Trim(CStr(text))
    If strText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Check Cache
    If Not Cache Is Nothing Then
        If Cache.Exists(strText) Then
            QWEN_TRANSLATE = Cache(strText)
            Exit Function
        End If
    End If

    ' Call API (SilentMode:=True for UDF to avoid message boxes)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)

    ' Save to Cache if successful (don't cache errors)
    If Not Cache Is Nothing Then
        If QWEN_TRANSLATE <> "" And Not QWEN_TRANSLATE Like "Error:*" Then
            Cache(strText) = QWEN_TRANSLATE
        End If
    End If
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workingRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: only process cells within the used range to avoid hangs on large selections
    Set workingRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workingRange Is Nothing Then Exit Sub

    total = workingRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    skipErrors = False

    For Each cell In workingRange
        sourceText = Trim(CStr(cell.Value))

        ' Skip empty or numeric-only cells
        If sourceText <> "" And Not IsNumeric(sourceText) Then
            count = count + 1
            Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

            ' Check Cache
            If Not Cache Is Nothing And Cache.Exists(sourceText) Then
                translatedText = Cache(sourceText)
            Else
                translatedText = CallQwenAPI(sourceText, False)
                If Not Cache Is Nothing And translatedText <> "" And Not translatedText Like "Error:*" Then
                    Cache(sourceText) = translatedText
                End If
            End If

            ' Update cell if translation succeeded
            If translatedText <> "" Then
                If translatedText Like "Error:*" Then
                    ' On first error, ask user if they want to skip remaining errors
                    If Not skipErrors Then
                        If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否跳过后续错误继续执行？", vbYesNo + vbQuestion) = vbNo Then
                            GoTo Cleanup
                        Else
                            skipErrors = True
                        End If
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If
        DoEvents ' Keep Excel UI responsive
    Next cell

Cleanup:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！已尝试处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: if True, errors are returned as strings instead of shown in MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        CallQwenAPI = "Error: API_KEY 未设置"
        If Not SilentMode Then MsgBox CallQwenAPI, vbCritical
        Exit Function
    End If

    ' Prepare JSON payload
    ' System prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    ' Use late binding for WinHTTP
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' URL is already full path in the constant
    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' Send payload as UTF-8
    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        ' Extract content from choices(1).message.content
        If json.Exists("choices") Then
            CallQwenAPI = json("choices")(1)("message")("content")
        Else
            CallQwenAPI = "Error: API 返回格式异常"
        End If
    Else
        CallQwenAPI = "Error: HTTP " & http.Status & " - " & Left(UTF8BytesToString(http.ResponseBody), 100)
    End If

    ' Show error if not in silent mode
    If Not SilentMode And CallQwenAPI Like "Error:*" Then
        MsgBox CallQwenAPI, vbCritical
    End If

    Exit Function

ErrorHandler:
    CallQwenAPI = "Error: " & Err.Description
    If Not SilentMode Then MsgBox CallQwenAPI, vbCritical
End Function

' Helper: Escape string for JSON
' Handles special characters and control characters for Office 2007 compatibility
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim res As String

    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")

    ' Strip other non-printable characters (ASCII < 32)
    For i = 1 To 31
        If i <> 9 And i <> 10 And i <> 13 Then ' Keep tab, lf, cr which are already handled
            res = Replace(res, Chr(i), "")
        End If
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
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String using ADODB.Stream
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    On Error Resume Next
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
