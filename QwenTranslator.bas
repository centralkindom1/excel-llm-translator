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
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim ContextMenu As CommandBar
    Dim MyMenu As CommandBarControl

    ' Explicitly remove old items first
    Call RemoveFromContextMenu

    BarNames = Array("Cell", "Row", "Column")

    For Each BarName In BarNames
        Set ContextMenu = Application.CommandBars(BarName)

        ' Add Translate Item
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True) ' msoControlButton = 1
        With MyMenu
            .Caption = "Qwen 翻译"
            .OnAction = "TranslateSelection"
            .FaceId = 316 ' Book icon
            .BeginGroup = True
        End With

        ' Add Clear Cache Item
        Set MyMenu = ContextMenu.Controls.Add(Type:=1, temporary:=True)
        With MyMenu
            .Caption = "清空翻译缓存"
            .OnAction = "ClearTranslationCache"
            .FaceId = 1991 ' Refresh/Clear icon
        End With
    Next BarName
End Sub

' Remove from right-click menu
Public Sub RemoveFromContextMenu()
    Dim BarNames As Variant
    Dim BarName As Variant
    Dim i As Integer

    BarNames = Array("Cell", "Row", "Column")

    On Error Resume Next
    For Each BarName In BarNames
        With Application.CommandBars(BarName)
            ' Loop backwards to safely delete
            For i = .Controls.Count To 1 Step -1
                If .Controls(i).Caption = "Qwen 翻译" Or .Controls(i).Caption = "清空翻译缓存" Then
                    .Controls(i).Delete
                End If
            Next i
        End With
    Next BarName
    On Error GoTo 0
End Sub

' --- Translation Functions ---

' UDF: User Defined Function for formulas
' Usage: =QWEN_TRANSLATE(A1)
Public Function QWEN_TRANSLATE(ByVal Target As Variant) As String
    If IsError(Target) Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    Dim sourceText As String
    sourceText = Trim(CStr(Target))

    If sourceText = "" Then
        QWEN_TRANSLATE = ""
        Exit Function
    End If

    ' Call API with SilentMode=True to avoid popups in formulas
    QWEN_TRANSLATE = CallQwenAPI(sourceText, True)
End Function

' Main entry point for selection translation (Batch Mode)
Public Sub TranslateSelection()
    Dim cell As Range
    Dim workRange As Range
    Dim sourceText As String
    Dim translatedText As String
    Dim count As Long
    Dim total As Long
    Dim skipErrors As Boolean

    If Not TypeOf Selection Is Range Then Exit Sub

    ' Only process cells that are in the used range to avoid lag
    Set workRange = Intersect(Selection, ActiveSheet.UsedRange)
    If workRange Is Nothing Then Exit Sub

    total = workRange.Cells.Count
    If total > 50 Then
        If MsgBox("您选择了 " & total & " 个单元格，批量翻译可能需要较长时间，是否继续？", vbYesNo + vbQuestion) = vbNo Then
            Exit Sub
        End If
    End If

    On Error GoTo CleanUp
    Application.Cursor = xlWait
    Application.StatusBar = "正在准备翻译..."
    Application.Calculation = xlCalculationManual

    count = 0
    skipErrors = False

    For Each cell In workRange
        ' Skip if cell is empty or error
        If Not IsError(cell.Value) Then
            sourceText = Trim(CStr(cell.Value))
            If sourceText <> "" And Not IsNumeric(sourceText) Then
                count = count + 1
                Application.StatusBar = "正在翻译 (" & count & " / " & total & "): " & Left(sourceText, 20) & "..."
                DoEvents ' Keep Excel responsive

                translatedText = CallQwenAPI(sourceText, skipErrors)

                If translatedText <> "" Then
                    cell.Value = translatedText
                ElseIf Not skipErrors Then
                    ' If API failed and we are not skipping, ask user
                    If MsgBox("翻译出错。是否跳过后续错误继续执行？", vbYesNo + vbQuestion) = vbYes Then
                        skipErrors = True
                    Else
                        GoTo CleanUp
                    End If
                End If
            End If
        End If
    Next cell

CleanUp:
    Application.Cursor = xlDefault
    Application.StatusBar = False
    Application.Calculation = xlCalculationAutomatic
    If count > 0 Then
        MsgBox "翻译完成！已处理 " & count & " 个单元格。", vbInformation
    End If
End Sub

' --- Core API Logic ---

' Helper: Initialize Cache
Private Sub InitCache()
    If TranslationCache Is Nothing Then
        Set TranslationCache = CreateObject("Scripting.Dictionary")
    End If
End Sub

' Clear Cache Utility
Public Sub ClearTranslationCache()
    Set TranslationCache = Nothing
    MsgBox "翻译缓存已清空。", vbInformation
End Sub

' API Call Logic
Private Function CallQwenAPI(ByVal text As String, Optional ByVal SilentMode As Boolean = False) As String
    On Error GoTo ErrorHandler

    ' 1. Check Cache
    Call InitCache
    If TranslationCache.Exists(text) Then
        CallQwenAPI = TranslationCache.Item(text)
        Exit Function
    End If

    ' 2. Check API KEY
    If API_KEY = "" Or API_KEY = "sk-xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx" Then
        If Not SilentMode Then MsgBox "错误：API_KEY 未设置或无效。", vbCritical
        Exit Function
    End If

    Dim http As Object
    Dim payload As String
    Dim responseText As String
    Dim json As Object
    Dim systemPrompt As String

    systemPrompt = "You are a professional translator. Translate the following text. " & _
                   "If it is Chinese, translate it to English. If it is English, translate it to Chinese. " & _
                   "Only output the translated text without any explanation, prefixes, or quotes."

    ' 3. Construct JSON Payload
    ' We use a custom JsonEscape function that handles Unicode correctly
    payload = "{""model"": """ & MODEL_NAME & """, ""messages"": [" & _
              "{""role"": ""system"", ""content"": """ & systemPrompt & """}," & _
              "{""role"": ""user"", ""content"": " & JsonEscape(text) & "}" & _
              "]}"

    ' 4. Create Request
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Set timeouts: Resolve, Connect, Send, Receive (ms)
    http.SetTimeouts 0, 60000, 30000, 120000

    http.Open "POST", BASE_URL, False
    http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    http.SetRequestHeader "Authorization", "Bearer " & API_KEY

    ' 5. Send payload as UTF-8 bytes
    http.Send StringToUTF8Bytes(payload)

    ' 6. Handle Response
    If http.Status = 200 Then
        ' Use ResponseBody + UTF8BytesToString to handle UTF-8 correctly in Excel 2007
        responseText = UTF8BytesToString(http.ResponseBody)

        Set json = JsonConverter.ParseJson(responseText)

        If json.Exists("choices") Then
            Dim choices As Object
            Set choices = json("choices")
            If choices.Count > 0 Then
                Dim content As String
                content = choices(1)("message")("content")

                ' Store in cache and return
                TranslationCache.Item(text) = content
                CallQwenAPI = content
            End If
        Else
            If Not SilentMode Then MsgBox "API 返回格式异常", vbCritical
        End If
    Else
        If Not SilentMode Then
            MsgBox "API 请求失败" & vbCrLf & _
                   "状态码: " & http.Status & vbCrLf & _
                   "详情: " & UTF8BytesToString(http.ResponseBody), vbCritical
        End If
    End If

    Exit Function

ErrorHandler:
    If Not SilentMode Then
        MsgBox "网络或系统错误: " & Err.Description, vbCritical
    End If
    CallQwenAPI = ""
End Function

' --- Utility Helpers ---

' Helper: Escape string for JSON (Handles Unicode and control chars)
' Matches \uXXXX format for non-ASCII and control characters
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
            Case 34: res = res & "\""" ' Double quote
            Case 92: res = res & "\\"  ' Backslash
            Case 8:  res = res & "\b"  ' Backspace
            Case 12: res = res & "\f"  ' Form feed
            Case 10: res = res & "\n"  ' New line
            Case 13: res = res & "\r"  ' Carriage return
            Case 9:  res = res & "\t"  ' Tab
            Case 0 To 31, 127 To 65535
                ' Encode as \uXXXX
                Dim hexVal As String
                ' Handle negative AscW for high Unicode
                Dim unsignedC As Long
                unsignedC = c
                If unsignedC < 0 Then unsignedC = unsignedC + 65536

                hexVal = Hex(unsignedC)
                res = res & "\u" & Right("0000" & hexVal, 4)
            Case Else
                res = res & char
        End Select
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

    ' Skip BOM if present (EF BB BF)
    Dim bytes() As Byte
    bytes = stream.Read

    If UBound(bytes) >= 2 Then
        If bytes(0) = &HEF And bytes(1) = &HBB And bytes(2) = &HBF Then
            Dim newBytes() As Byte
            ReDim newBytes(UBound(bytes) - 3)
            Dim j As Long
            For j = 0 To UBound(newBytes)
                newBytes(j) = bytes(j + 3)
            Next j
            StringToUTF8Bytes = newBytes
        Else
            StringToUTF8Bytes = bytes
        End If
    Else
        StringToUTF8Bytes = bytes
    End If

    stream.Close
End Function

' Helper: Convert UTF-8 Byte Array to String using ADODB.Stream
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
    UTF8BytesToString = stream.ReadText
    stream.Close

    ' Strip BOM from result if present
    If Left(UTF8BytesToString, 1) = ChrW(&HFEFF) Then
        UTF8BytesToString = Mid(UTF8BytesToString, 2)
    End If
End Function

' --- Auto Events ---

' Called when the workbook/add-in is opened
Public Sub Auto_Open()
    On Error Resume Next
    Call AddToContextMenu
End Sub

' Called when the workbook/add-in is closed
Public Sub Auto_Close()
    On Error Resume Next
    Call RemoveFromContextMenu
End Sub
