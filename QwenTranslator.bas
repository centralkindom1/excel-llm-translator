Attribute VB_Name = "QwenTranslator"
' ==========================================================
' Qwen Translator for Excel 2007
' Implementation using Qwen Plus API (DashScope)
' ==========================================================

Option Explicit

' Configuration
Private Const API_KEY As String = "sk-61df8f385a7c44239dc5b5410f929cca"
Private Const BASE_URL As String = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
Private Const MODEL_NAME As String = "qwen-plus"

' Module-level cache to store translation results
Private TranslationCache As Object

' Initialize Cache if needed
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache Utility
Public Sub ClearTranslationCache()
    If Not TranslationCache Is Nothing Then
        TranslationCache.RemoveAll
        MsgBox "翻译缓存已清空。", vbInformation
    End If
End Sub

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim ClearMenu As CommandBarControl

    ' Explicitly remove existing menus first to avoid duplicates
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set ClearMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With ClearMenu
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
    On Error Resume Next
    BarNames = Array("Cell", "Row", "Column")
    For Each BarName In BarNames
        Application.CommandBars(BarName).Controls("Qwen 翻译").Delete
        Application.CommandBars(BarName).Controls("清空翻译缓存").Delete
    Next BarName
    On Error GoTo 0
End Sub

' User Defined Function (UDF) for cell formula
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

    Call InitCache

    ' Check Cache
    If TranslationCache.Exists(cleanText) Then
        QWEN_TRANSLATE = TranslationCache(cleanText)
        Exit Function
    End If

    ' Call API in silent mode (no message boxes for UDF)
    Dim result As String
    result = CallQwenAPI(cleanText, True)

    If result <> "" Then
        TranslationCache(cleanText) = result
    End If

    QWEN_TRANSLATE = result
End Function

' Selection translation with progress and error handling
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim prevCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Use intersection with UsedRange to avoid processing millions of empty cells if a whole column is selected
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个有效单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    Call InitCache

    ' Performance optimization
    prevCalculation = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    skipErrors = False
    count = 0

    For Each cell In selectedRange
        If Not IsEmpty(cell.Value) And Not IsError(cell.Value) And Not IsNumeric(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                ' Cache check
                If TranslationCache.Exists(sourceText) Then
                    cell.Value = TranslationCache(sourceText)
                Else
                    translatedText = CallQwenAPI(sourceText, skipErrors)
                    If translatedText <> "" Then
                        TranslationCache(sourceText) = translatedText
                        cell.Value = translatedText
                    ElseIf Not skipErrors Then
                        ' If API failed and not skipping, ask user
                        If MsgBox("单元格 " & cell.Address & " 翻译失败。是否忽略后续错误并继续？", vbYesNo + vbExclamation) = vbYes Then
                            skipErrors = True
                        Else
                            GoTo ExitSub
                        End If
                    End If
                End If
            End If
        End If
    Next cell

ExitSub:
    Application.Cursor = xlDefault
    Application.Calculation = prevCalculation
    Application.StatusBar = False
    If count > 0 Then
        MsgBox "处理完成！共处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    Dim http As Object
    Dim payload As String
    Dim response As String
    Dim json As Object

    ' Check if API KEY is valid
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "请在代码中设置您的有效 API_KEY", vbCritical
        CallQwenAPI = "Error: Missing API Key"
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

    http.Send StringToUTF8Bytes(payload)

    If http.Status = 200 Then
        response = UTF8BytesToString(http.ResponseBody)
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
            Else
                If Not SilentMode Then MsgBox "API 返回的选择列表为空", vbCritical
                CallQwenAPI = ""
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & vbCrLf & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "网络或系统错误: " & Err.Description, vbCritical
    End If
    CallQwenAPI = ""
End Function

' Robust JSON Escape for non-ASCII characters
Private Function JsonEscape(ByVal text As String) As String
    Dim i As Long
    Dim charCode As Long
    Dim char As String
    Dim result As String

    result = ""
    For i = 1 To Len(text)
        char = Mid(text, i, 1)
        charCode = AscW(char)

        Select Case charCode
            Case 34: result = result & "\""" ' Double quote
            Case 92: result = result & "\\"   ' Backslash
            Case 8:  result = result & "\b"   ' Backspace
            Case 12: result = result & "\f"   ' Form feed
            Case 10: result = result & "\n"   ' New line
            Case 13: result = result & "\r"   ' Carriage return
            Case 9:  result = result & "\t"   ' Tab
            Case 0 To 31, 127 To 65535
                ' Escape control characters and non-ASCII characters as \uXXXX
                Dim hexVal As String
                ' Handle negative values from AscW for characters > 32767
                Dim unsignedVal As Long
                If charCode < 0 Then
                    unsignedVal = charCode + 65536
                Else
                    unsignedVal = charCode
                End If
                hexVal = Hex(unsignedVal)
                result = result & "\u" & String(4 - Len(hexVal), "0") & hexVal
            Case Else
                result = result & char
        End Select
    Next i

    JsonEscape = """" & result & """"
End Function

' Helper: Convert String to UTF-8 Byte Array (ADODB.Stream)
Private Function StringToUTF8Bytes(ByVal text As String) As Variant
    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM if present (EF BB BF)
    Dim fullBytes As Variant
    fullBytes = stream.Read

    If Not IsEmpty(fullBytes) Then
        ' Check length to avoid out of bounds errors
        Dim length As Long
        length = UBound(fullBytes) - LBound(fullBytes) + 1

        If length >= 3 Then
            ' If it starts with BOM, strip it
            If fullBytes(0) = 239 And fullBytes(1) = 187 And fullBytes(2) = 191 Then
                Dim bodyStream As Object
                Set bodyStream = CreateObject("ADODB.Stream")
                bodyStream.Type = 1
                bodyStream.Open
                stream.Position = 3
                stream.CopyTo bodyStream
                bodyStream.Position = 0
                StringToUTF8Bytes = bodyStream.Read
                bodyStream.Close
                stream.Close
                Exit Function
            End If
        End If
    End If

    StringToUTF8Bytes = fullBytes
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String (ADODB.Stream)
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
    UTF8BytesToString = stream.ReadText
    stream.Close
End Function

' Auto-run procedures
Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
