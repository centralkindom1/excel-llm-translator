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

' Translation Cache (using Dictionary)
Private pTranslationCache As Object

' Get or Initialize Translation Cache
Private Property Get TranslationCache() As Object
    If pTranslationCache Is Nothing Then
        Set pTranslationCache = CreateObject("Scripting.Dictionary")
    End If
    Set TranslationCache = pTranslationCache
End Property

Public Sub ClearTranslationCache()
    If Not pTranslationCache Is Nothing Then
        pTranslationCache.RemoveAll
    End If
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim CacheMenu As CommandBarControl

    ' Explicitly remove existing ones first
    Call RemoveFromContextMenu

    ' Add to Cell, Row, and Column right-click menus
    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Button
        ' Type:=1 is msoControlButton
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set CacheMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With CacheMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
    On Error GoTo 0
End Sub

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim targetRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim apiErrorCount As Integer

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize: Only process the intersection of selection and used range
    Set targetRange = Intersect(Selection, ActiveSheet.UsedRange)
    If targetRange Is Nothing Then Exit Sub

    total = targetRange.Cells.count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个有效单元格，批量翻译可能需要一些时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Application.Cursor = xlWait
    count = 0
    apiErrorCount = 0

    For Each cell In targetRange
        ' Skip error values and empty/numeric cells
        If Not IsError(cell.Value) Then
            If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."

                sourceText = Trim(CStr(cell.Value))
                If sourceText <> "" Then
                    ' In batch mode, we allow some errors but keep track
                    translatedText = CallQwenAPI(sourceText, True)

                    If Left(translatedText, 1) = "[" And Right(translatedText, 1) = "]" Then
                        apiErrorCount = apiErrorCount + 1
                        If apiErrorCount > 3 Then
                            If MsgBox("API 连续出现多次错误，是否停止？" & Chr(13) & translatedText, vbYesNo + vbCritical) = vbYes Then
                                Exit For
                            End If
                            apiErrorCount = 0 ' Reset count if user wants to continue
                        End If
                    Else
                        cell.Value = translatedText
                    End If
                End If
            End If
        End If
        DoEvents ' Keep Excel responsive
    Next cell

    Application.Cursor = xlDefault
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "翻译完成！共处理了 " & count & " 个单元格。", vbInformation
    End If
End Sub

' User Defined Function for use in Excel cells
' =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal cellValue As Variant) As String
    If IsError(cellValue) Then
        QWEN_TRANSLATE = "[Error Value]"
        Exit Function
    End If

    Dim text As String
    text = Trim(CStr(cellValue))

    If text = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    QWEN_TRANSLATE = CallQwenAPI(text, True)
End Function

' API Call Logic
' SilentMode: if True, errors return as string instead of MsgBox (for UDF)
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' Check Cache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is set
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的 API_KEY", vbCritical
        CallQwenAPI = "[API KEY MISSING]"
        Exit Function
    End If

    ' Prepare JSON payload
    ' The system prompt handles bidirectional translation logic
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the following text. If it is Chinese, translate it to English. If it is English, translate it to Chinese. Only output the translated text without any explanation, prefixes, or quotes. ""}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (in milliseconds)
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

        ' Safety checks for JSON structure
        If Not json Is Nothing Then
            If json.Exists("choices") Then
                If json("choices").count > 0 Then
                    Dim content As String
                    content = json("choices")(1)("message")("content")
                    ' Store in cache
                    TranslationCache.Item(text) = content
                    CallQwenAPI = content
                    Exit Function
                End If
            End If
        End If

        If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
        CallQwenAPI = "[Format Error]"
    Else
        Dim errorMsg As String
        errorMsg = "API 请求失败 (Status: " & http.Status & ")"
        If Not SilentMode Then MsgBox errorMsg & Chr(13) & Chr(10) & UTF8BytesToString(http.ResponseBody), vbCritical
        CallQwenAPI = "[" & errorMsg & "]"
    End If

    Exit Function

ErrorHandler:
    Dim errDesc As String
    errDesc = "翻译过程中发生错误: " & Err.Description
    If Not SilentMode Then MsgBox errDesc, vbCritical
    CallQwenAPI = "[" & errDesc & "]"
End Function

' Helper: Escape string for JSON
' Handles control characters and Unicode characters using \uXXXX format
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
            ' Handle Unicode and control characters
            Dim hexVal As String
            ' In VBA, AscW returns a signed integer. We need unsigned for 0-65535.
            Dim unsignedA As Long
            If a < 0 Then
                unsignedA = a + 65536
            Else
                unsignedA = a
            End If
            hexVal = Hex(unsignedA)
            res = res & "\u" & Right("0000" & hexVal, 4)
        Else
            res = res & c
        End If
    Next i

    JsonEscape = """" & res & """"
End Function

' Helper: Convert String to UTF-8 Byte Array
Private Function StringToUTF8Bytes(ByVal str As String) As Variant
    Dim stream As Object
    Dim bytes() As Byte
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText str
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Read full bytes (includes UTF-8 BOM EF BB BF)
    bytes = stream.Read

    ' Strip UTF-8 BOM if present
    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim strippedBytes() As Byte
            Dim newLen As Long
            newLen = UBound(bytes) - 3
            If newLen >= 0 Then
                ReDim strippedBytes(newLen)
                Dim j As Long
                For j = 0 To newLen
                    strippedBytes(j) = bytes(j + 3)
                Next j
                StringToUTF8Bytes = strippedBytes
            Else
                StringToUTF8Bytes = bytes ' Should not happen if it's just BOM
            End If
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If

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
