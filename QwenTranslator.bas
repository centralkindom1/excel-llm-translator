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

' Module-level Cache
Private pCache As Object

' Initialize or get cache
Private Function GetCache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = pCache
End Function

' Clear Translation Cache
Public Sub ClearTranslationCache()
    If Not pCache Is Nothing Then
        pCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' UDF: QWEN_TRANSLATE
' 可以直接在单元格公式中使用，如：=QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal text As Variant) As String
    If IsError(text) Then
        QWEN_TRANSLATE = ""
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

    ' Call API in silent mode (no MsgBox for UDF)
    Dim result As String
    result = CallQwenAPI(strText, True)

    ' Cache result if successful
    If result <> "" And InStr(result, "Error:") <> 1 Then
        cache.Item(strText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim bar As Object ' Use Object for late binding with CommandBars
    Dim MyMenu As Object
    Dim CacheMenu As Object

    ' Ensure we iterate through all "Cell" type bars (Normal, Page Break Preview, etc.)
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            ' Delete if already exists
            On Error Resume Next
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
            On Error GoTo 0

            ' Add Translate button
            ' msoControlButton = 1
            Set MyMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With MyMenu
                .Caption = "Qwen 翻译"
                .OnAction = "TranslateSelection"
                .FaceId = 316 ' Book icon
                .BeginGroup = True
            End With

            ' Add Clear Cache button
            Set CacheMenu = bar.Controls.Add(Type:=1, temporary:=True)
            With CacheMenu
                .Caption = "清空翻译缓存"
                .OnAction = "ClearTranslationCache"
                .FaceId = 1991 ' Eraser icon
            End With
        End If
    Next bar
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bar As Object
    For Each bar In Application.CommandBars
        If bar.Name = "Cell" Then
            On Error Resume Next
            bar.Controls("Qwen 翻译").Delete
            bar.Controls("清空翻译缓存").Delete
            On Error GoTo 0
        End If
    Next bar
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Intersect with UsedRange to avoid processing millions of empty cells
    Set selectedRange = Selection
    Set workRange = Intersect(selectedRange, selectedRange.Worksheet.UsedRange)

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

    Application.Cursor = xlWait
    Application.ScreenUpdating = False
    count = 0
    skipErrors = False

    For Each cell In workRange
        ' Skip empty cells, numeric values and error cells
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    ' Check cache first
                    Dim cache As Object
                    Set cache = GetCache()

                    If cache.Exists(sourceText) Then
                        translatedText = cache.Item(sourceText)
                    Else
                        ' Call API in silent mode to handle errors here
                        translatedText = CallQwenAPI(sourceText, True)

                        If InStr(translatedText, "Error:") = 1 Then
                            If Not skipErrors Then
                                Application.Cursor = xlDefault
                                If MsgBox("翻译出错: " & translatedText & vbCrLf & "是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                                    skipErrors = True
                                    Application.Cursor = xlWait
                                Else
                                    GoTo CleanUp
                                End If
                            End If
                            translatedText = "" ' Don't overwrite cell if error
                        Else
                            ' Success, add to cache
                            cache.Item(sourceText) = translatedText
                        End If
                    End If

                    If translatedText <> "" Then
                        cell.Value = translatedText
                    End If
                End If
            End If
        End If

        ' Allow Excel to process events occasionally
        If count Mod 10 = 0 Then DoEvents
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, returns error message as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "YOUR_API_KEY_HERE" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "Error: API_KEY not set"
        Exit Function
    End If

    ' Prepare JSON payload
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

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
            CallQwenAPI = "Error: Unexpected API response format"
        End If
    Else
        Dim errDetails As String
        errDetails = "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody)
        If Not SilentMode Then MsgBox errDetails, vbCritical
        CallQwenAPI = "Error: HTTP " & http.Status
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "Error: " & Err.Description
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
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
