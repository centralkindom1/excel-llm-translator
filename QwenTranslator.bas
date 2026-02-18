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

' Initialize or get cache
Private Function GetCache() As Object
    If pCache Is Nothing Then
        Set pCache = CreateObject("Scripting.Dictionary")
    End If
    Set GetCache = pCache
End Function

' Clear the translation cache
Public Sub ClearTranslationCache()
    Set pCache = Nothing
    MsgBox "翻译缓存已清除。", vbInformation
End Sub

' User Defined Function (UDF) for use in formulas
' Example: =QWEN_TRANSLATE(A1)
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

    ' Call API in silent mode (returns error msg as string if failed)
    QWEN_TRANSLATE = CallQwenAPI(strText, True)
End Function

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As Object ' CommandBar
    Dim MyBtn As Object ' CommandBarButton
    Dim ClearBtn As Object ' CommandBarButton

    ' Remove existing ones to avoid duplicates
    Call RemoveFromContextMenu

    On Error Resume Next
    Set ContextMenu = Application.CommandBars("Cell")

    ' Add Translate button
    Set MyBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type:=1 is msoControlButton
    If Not MyBtn Is Nothing Then
        With MyBtn
            .Caption = "Qwen 翻译选中单元格"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With
    End If

    ' Add Clear Cache button
    Set ClearBtn = ContextMenu.Controls.Add(Type:=1, temporary:=True)
    If Not ClearBtn Is Nothing Then
        With ClearBtn
            .Caption = "清除 Qwen 翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1089 ' Trash icon
        End With
    End If
    On Error GoTo 0
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    On Error Resume Next
    Application.CommandBars("Cell").Controls("Qwen 翻译选中单元格").Delete
    Application.CommandBars("Cell").Controls("清除 Qwen 翻译缓存").Delete
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long ' Changed to Long to avoid overflow
    Dim total As Long ' Changed to Long to avoid overflow
    Dim errorShown As Boolean
    Dim userAborted As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize by only processing used cells in selection
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    errorShown = False
    userAborted = False

    For Each cell In selectedRange
        ' Skip empty and numeric cells
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                ' Call API. If errorShown is true, use SilentMode to avoid multiple popups
                translatedText = CallQwenAPI(sourceText, errorShown)

                If Left(translatedText, 7) = "Error: " Then
                    If Not errorShown Then
                        If MsgBox("翻译过程中遇到错误：" & vbCrLf & translatedText & vbCrLf & vbCrLf & "是否继续尝试后续单元格？", vbYesNo + vbQuestion) = vbNo Then
                            userAborted = True
                            Exit For
                        End If
                        errorShown = True ' Only show the first error interactively
                    End If
                Else
                    cell.Value = translatedText
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False

    If userAborted Then
        MsgBox "操作已被用户中止。已完成 " & count & " 个单元格的处理。", vbExclamation
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
' SilentMode: If True, returns error message as string instead of showing MsgBox
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    Dim cache As Object
    Set cache = GetCache()

    ' Check Cache first
    If cache.Exists(text) Then
        CallQwenAPI = cache.Item(text)
        Exit Function
    End If

    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Prepare JSON payload manually to ensure correct structure
    ' System prompt handles bidirectional translation logic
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
            Dim result As String
            result = json("choices")(1)("message")("content")

            ' Add to cache
            cache.Item(text) = result
            CallQwenAPI = result
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = "Error: Invalid Response"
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
Private Function JsonEscape(ByVal strText As String) As String
    Dim res As String
    res = Replace(strText, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
Private Function StringToUTF8Bytes(ByVal strText As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText strText
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    StringToUTF8Bytes = stream.Read
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    Dim stream As Object
    On Error Resume Next ' In case bytes is empty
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
