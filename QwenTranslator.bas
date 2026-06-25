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

' --- Context Menu Management ---

' Add to right-click menu
Public Sub AddToContextMenu()
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl
    Dim bars As Variant
    Dim i As Integer

    ' Bars to add the menu to: Cell, Row, Column
    bars = Array("Cell", "Row", "Column")

    Call RemoveFromContextMenu

    For i = LBound(bars) To UBound(bars)
        Set ContextMenu = Application.CommandBars(bars(i))

        ' Add Translate Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' Type 1 = msoControlButton
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Button
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh icon
        End With
    Next i
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim bars As Variant
    Dim i As Integer
    Dim ctrl As CommandBarControl

    bars = Array("Cell", "Row", "Column")

    On Error Resume Next
    For i = LBound(bars) To UBound(bars)
        ' Use reverse loop to safely delete controls
        ' Note: CommandBar.Controls is a collection, we need to be careful with indices if we use them
        ' For Each is generally safe for simple deletions if we are careful,
        ' but a backward for loop is safer.
        Dim j As Integer
        For j = Application.CommandBars(bars(i)).Controls.Count To 1 Step -1
            Set ctrl = Application.CommandBars(bars(i)).Controls(j)
            If ctrl.Caption = "Qwen 翻译" Or ctrl.Caption = "清空翻译缓存" Then
                ctrl.Delete
            End If
        Next j
    Next i
    On Error GoTo 0
End Sub

Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' --- Translation Logic ---

' User Defined Function (UDF) for formula use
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

    ' Call API in silent mode (no message boxes)
    QWEN_TRANSLATE = CallQwenAPI(cleanText, True)
End Function

' Main entry point for selection translation
Public Sub TranslateSelection()
    Dim cell As Range
    Dim selectedRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean
    Dim oldCalculation As Long

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Optimize range to only process used cells
    Set selectedRange = Intersect(Selection, ActiveSheet.UsedRange)
    If selectedRange Is Nothing Then Exit Sub

    total = selectedRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp

    ' Performance Optimizations
    oldCalculation = Application.Calculation
    Application.Calculation = -4135 ' xlCalculationManual
    Application.Cursor = 2 ' xlWait

    count = 0
    skipErrors = False

    For Each cell In selectedRange
        ' Only translate cells with non-numeric text
        If Not IsEmpty(cell.Value) And Not IsNumeric(cell.Value) And Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))

            If sourceText <> "" Then
                count = count + 1
                Application.StatusBar = "正在调用 Qwen 翻译中 (" & count & " / " & total & ")..."
                DoEvents ' Keep UI responsive

                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    ' If API failed and not in silent mode, it likely already showed an error or user cancelled
                    ' In batch mode, we might want to ask if they want to skip further errors
                    If MsgBox("翻译中断。是否继续处理剩余单元格并忽略后续错误？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        GoTo CleanUp
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Calculation = oldCalculation
    Application.Cursor = -4143 ' xlDefault
    Application.StatusBar = False

    If Err.Number <> 0 Then
        MsgBox "发生错误: " & Err.Description, vbCritical
    ElseIf count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个文本单元格。", vbInformation
    End If
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    ' Check Cache first
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If

    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache(text)
        Exit Function
    End If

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

    ' Prepare JSON payload
    ' System prompt handles bidirectional logic: CN <-> EN
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": ""You are a professional translator. Translate the text. If Chinese, to English. If English, to Chinese. Only output the result without explanation.""}," & _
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
        ' Read ResponseBody directly to handle UTF-8 correctly
        response = UTF8BytesToString(http.ResponseBody)

        ' Parse JSON response
        Set json = JsonConverter.ParseJson(response)

        If json.Exists("choices") Then
            If json("choices").Count > 0 Then
                CallQwenAPI = json("choices")(1)("message")("content")
                ' Save to cache
                TranslationCache(text) = CallQwenAPI
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
            CallQwenAPI = ""
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败 (Status: " & http.Status & ")" & Chr(13) & Chr(10) & _
                   UTF8BytesToString(http.ResponseBody), vbCritical
        End If
        CallQwenAPI = ""
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "翻译过程中发生错误: " & Err.Description, vbCritical
    End If
    CallQwenAPI = ""
End Function

' Helper: Escape string for JSON
Private Function JsonEscape(ByVal str As String) As String
    Dim res As String
    Dim i As Long
    Dim c As String
    Dim code As Long

    res = ""
    For i = 1 To Len(str)
        c = Mid(str, i, 1)
        code = AscW(c)

        Select Case c
            Case """"
                res = res & "\"""
            Case "\"
                res = res & "\\"
            Case Chr(8)  ' Backspace
                res = res & "\b"
            Case Chr(12) ' Form feed
                res = res & "\f"
            Case Chr(10) ' Line feed
                res = res & "\n"
            Case Chr(13) ' Carriage return
                res = res & "\r"
            Case Chr(9)  ' Tab
                res = res & "\t"
            Case Else
                If code < 32 Or code > 127 Then
                    If code < 0 Then code = code + 65536
                    res = res & "\u" & Right("0000" & Hex(code), 4)
                Else
                    res = res & c
                End If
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

    ' Remove UTF-8 BOM if present
    Dim bytes() As Byte
    bytes = stream.Read

    Dim hasBOM As Boolean
    hasBOM = False
    If Not IsEmpty(bytes) Then
        If UBound(bytes) >= 2 Then
            If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
                hasBOM = True
            End If
        End If
    End If

    If hasBOM Then
        ' Strip BOM
        If UBound(bytes) = 2 Then
            ' Only BOM was present
            StringToUTF8Bytes = "" ' Or an empty byte array
        Else
            Dim stripped() As Byte
            ReDim stripped(UBound(bytes) - 3)
            Dim k As Long
            For k = 0 To UBound(stripped)
                stripped(k) = bytes(k + 3)
            Next k
            StringToUTF8Bytes = stripped
        End If
    Else
        StringToUTF8Bytes = bytes
    End If
    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String
Private Function UTF8BytesToString(ByVal bytes As Variant) As String
    If IsNull(bytes) Then Exit Function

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

' --- Workbook Events ---

Public Sub Auto_Open()
    Call AddToContextMenu
End Sub

Public Sub Auto_Close()
    Call RemoveFromContextMenu
End Sub
