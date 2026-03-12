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

' Session-based Translation Cache
Private pCache As Object

' Get or Create Cache Dictionary
Private Property Get Cache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set Cache = pCache
End Property

' User Defined Function (UDF) for Excel Formulas
' Use: =QWEN_TRANSLATE(A1)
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

    ' Check Cache
    If Cache.Exists(strText) Then
        QWEN_TRANSLATE = Cache.Item(strText)
        Exit Function
    End If

    ' Call API in Silent Mode
    Dim result As String
    result = CallQwenAPI(strText, True)

    ' Store in Cache if successful
    If Left(result, 6) <> "Error:" And Left(result, 6) <> "Error " Then
        Cache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Manual Cache Clear
Public Sub ClearTranslationCache()
    If Not pCache Is Nothing Then
        pCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim cb As CommandBar
    Dim MyMenu As CommandBarControl
    Dim MyClearMenu As CommandBarControl

    ' Iterate through all 'Cell' type command bars (Normal, Page Break Preview, etc.)
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            ' Remove existing
            On Error Resume Next
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清空翻译缓存").Delete
            On Error GoTo 0

            ' Add Translate button
            Set MyMenu = cb.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set MyClearMenu = cb.Controls.Add(Type:=1, temporary:=True)
            With MyClearMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser/Clear icon
            End With
        End If
    Next cb
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim cb As CommandBar
    For Each cb In Application.CommandBars
        If cb.Name = "Cell" Then
            On Error Resume Next
            cb.Controls("Qwen 翻译").Delete
            cb.Controls("清空翻译缓存").Delete
            On Error GoTo 0
        End If
    Next cb
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim abortOnError As Boolean
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize selection: only process cells within the UsedRange
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    Application.ScreenUpdating = False
    count = 0
    abortOnError = False
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with text and not numeric/error
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            count = count + 1
            If count Mod 5 = 0 Then
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep Excel responsive
            End If

            sourceText = Trim(CStr(cell.Value))

            ' Check Cache First
            If Cache.Exists(sourceText) Then
                translatedText = Cache.Item(sourceText)
            Else
                translatedText = CallQwenAPI(sourceText)
                ' Store in cache if successful
                If Left(translatedText, 6) <> "Error:" And Left(translatedText, 6) <> "Error " Then
                    Cache.Item(sourceText) = translatedText
                Else
                    ' Error handling for batch
                    If Not skipErrors Then
                        Dim choice As VbMsgBoxResult
                        choice = MsgBox("翻译单元格 " & cell.Address & " 时出错: " & translatedText & vbCrLf & _
                                        "是否忽略后续错误并继续？", vbYesNoCancel + vbExclamation, "翻译错误")
                        If choice = vbNo Then
                            ' Do nothing, will ask again next time
                        ElseIf choice = vbYes Then
                            skipErrors = True
                        Else
                            abortOnError = True
                            Exit For
                        End If
                    End If
                    translatedText = "" ' Reset so we don't overwrite cell with error
                End If
            End If

            If translatedText <> "" Then
                cell.Value = translatedText
            End If
        End If
    Next cell

    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    Application.StatusBar = False

    If abortOnError Then
        MsgBox "翻译已中止。已处理 " & count & " 个单元格。", vbExclamation
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, suppress Message Boxes (useful for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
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
        If json.Exists("choices") Then
            CallQwenAPI = json("choices")(1)("message")("content")
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid API Response"
        End If
    Else
        response = UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & response, vbCritical
        CallQwenAPI = "Error " & http.Status
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
' Handles special characters and control characters (ASCII < 32)
Private Function JsonEscape(ByVal str As String) As String
    Dim i As Long
    Dim c As String
    Dim code As Long
    Dim res As String

    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)
        Select Case code
            Case 34: res = res & "\"""
            Case 92: res = res & "\\"
            Case 8:  res = res & "\b"
            Case 12: res = res & "\f"
            Case 10: res = res & "\n"
            Case 13: res = res & "\r"
            Case 9:  res = res & "\t"
            Case 0 To 31
                res = res & "\u" & Right("0000" & Hex(code), 4)
            Case Else
                res = res & c
        End Select
    Next i
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (Skipping BOM)
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    ' Skip UTF-8 BOM (EF BB BF) if present
    If stream.Size >= 3 Then stream.Position = 3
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
