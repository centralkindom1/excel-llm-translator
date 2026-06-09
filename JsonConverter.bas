Attribute VB_Name = "JsonConverter"
''
' VBA-JSON v2.3.1 (Modified for Qwen Excel Plugin)
'
' @class JsonConverter
' @author tim.hall.engr@gmail.com
' @license MIT (http://www.opensource.org/licenses/mit-license.php)
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

Option Explicit

Private json_Index As Long
Private json_Buffer As String
Private json_BufferLength As Long

' --- Public Methods ---

''
' Parse JSON string into Object (Dictionary or Collection)
' @param {String} json_String
' @return {Object} Dictionary or Collection
''
Public Function ParseJson(ByVal json_String As String) As Object
    json_Index = 1
    json_Buffer = json_String
    json_BufferLength = Len(json_Buffer)

    json_SkipWhitespace
    If json_Index > json_BufferLength Then
        Err.Raise 10001, "JsonConverter", "Empty JSON string"
    End If

    Select Case Mid(json_Buffer, json_Index, 1)
        Case "{"
            Set ParseJson = json_ParseObject()
        Case "["
            Set ParseJson = json_ParseArray()
        Case Else
            Err.Raise 10001, "JsonConverter", "Invalid JSON root (expected { or [)"
    End Select
End Function

' --- Private Methods ---

Private Function json_ParseObject() As Object
    Dim json_Key As String
    Dim json_Value As Variant
    Dim json_Dict As Object

    Set json_Dict = CreateObject("Scripting.Dictionary")
    json_Index = json_Index + 1
    json_SkipWhitespace

    If Mid(json_Buffer, json_Index, 1) = "}" Then
        json_Index = json_Index + 1
        Set json_ParseObject = json_Dict
        Exit Function
    End If

    Do
        json_SkipWhitespace
        If Mid(json_Buffer, json_Index, 1) <> """" Then
            Err.Raise 10001, "JsonConverter", "Expected '""' at index " & json_Index
        End If

        json_Key = json_ParseString()

        json_SkipWhitespace
        If Mid(json_Buffer, json_Index, 1) = ":" Then
            json_Index = json_Index + 1
        Else
            Err.Raise 10001, "JsonConverter", "Expected ':' at index " & json_Index
        End If

        json_SkipWhitespace
        json_Value = json_ParseValue()

        If IsObject(json_Value) Then
            Set json_Dict.Item(json_Key) = json_Value
        Else
            json_Dict.Item(json_Key) = json_Value
        End If

        json_SkipWhitespace
        Select Case Mid(json_Buffer, json_Index, 1)
            Case "}"
                json_Index = json_Index + 1
                Exit Do
            Case ","
                json_Index = json_Index + 1
            Case Else
                Err.Raise 10001, "JsonConverter", "Expected ',' or '}' at index " & json_Index
        End Select
    Loop

    Set json_ParseObject = json_Dict
End Function

Private Function json_ParseArray() As Collection
    Dim json_Value As Variant
    Dim coll As Collection
    Set coll = New Collection

    json_Index = json_Index + 1
    json_SkipWhitespace

    If Mid(json_Buffer, json_Index, 1) = "]" Then
        json_Index = json_Index + 1
        Set json_ParseArray = coll
        Exit Function
    End If

    Do
        json_SkipWhitespace
        json_Value = json_ParseValue()
        coll.Add json_Value

        json_SkipWhitespace
        Select Case Mid(json_Buffer, json_Index, 1)
            Case "]"
                json_Index = json_Index + 1
                Exit Do
            Case ","
                json_Index = json_Index + 1
            Case Else
                Err.Raise 10001, "JsonConverter", "Expected ',' or ']' at index " & json_Index
        End Select
    Loop

    Set json_ParseArray = coll
End Function

Private Function json_ParseValue() As Variant
    json_SkipWhitespace

    If json_Index > json_BufferLength Then
        Err.Raise 10001, "JsonConverter", "Unexpected end of JSON"
    End If

    Select Case Mid(json_Buffer, json_Index, 1)
        Case "{"
            Set json_ParseValue = json_ParseObject()
        Case "["
            Set json_ParseValue = json_ParseArray()
        Case """"
            json_ParseValue = json_ParseString()
        Case "t"
            If Mid(json_Buffer, json_Index, 4) = "true" Then
                json_ParseValue = True
                json_Index = json_Index + 4
            End If
        Case "f"
            If Mid(json_Buffer, json_Index, 5) = "false" Then
                json_ParseValue = False
                json_Index = json_Index + 5
            End If
        Case "n"
            If Mid(json_Buffer, json_Index, 4) = "null" Then
                json_ParseValue = Null
                json_Index = json_Index + 4
            End If
        Case Else
            Dim char As String
            char = Mid(json_Buffer, json_Index, 1)
            If char = "-" Or IsNumeric(char) Then
                json_ParseValue = json_ParseNumber()
            Else
                Err.Raise 10001, "JsonConverter", "Unexpected character '" & char & "' at index " & json_Index
            End If
    End Select
End Function

Private Function json_ParseString() As String
    Dim res As String
    Dim json_Char As String

    json_Index = json_Index + 1
    Do While json_Index <= json_BufferLength
        json_Char = Mid(json_Buffer, json_Index, 1)
        If json_Char = """" Then
            json_Index = json_Index + 1
            json_ParseString = res
            Exit Function
        ElseIf json_Char = "\" Then
            json_Index = json_Index + 1
            Select Case Mid(json_Buffer, json_Index, 1)
                Case """", "\", "/", "'"
                    res = res & Mid(json_Buffer, json_Index, 1)
                Case "b": res = res & Chr(8)
                Case "f": res = res & Chr(12)
                Case "n": res = res & Chr(10)
                Case "r": res = res & Chr(13)
                Case "t": res = res & Chr(9)
                Case "u"
                    Dim hexVal As String
                    hexVal = Mid(json_Buffer, json_Index + 1, 4)
                    res = res & ChrW(Val("&H" & hexVal))
                    json_Index = json_Index + 4
            End Select
        Else
            res = res & json_Char
        End If
        json_Index = json_Index + 1
    Loop
End Function

Private Function json_ParseNumber() As Variant
    Dim res As String
    Dim json_Char As String
    Do While json_Index <= json_BufferLength
        json_Char = Mid(json_Buffer, json_Index, 1)
        ' Basic number parsing including scientific notation
        If IsNumeric(json_Char) Or json_Char = "." Or json_Char = "-" Or json_Char = "+" Or json_Char = "e" Or json_Char = "E" Then
            res = res & json_Char
            json_Index = json_Index + 1
        Else
            Exit Do
        End If
    Loop
    json_ParseNumber = Val(res)
End Function

Private Sub json_SkipWhitespace()
    Do While json_Index <= json_BufferLength
        Select Case Mid(json_Buffer, json_Index, 1)
            Case " ", Chr(9), Chr(13), Chr(10) ' Space, Tab, CR, LF
                json_Index = json_Index + 1
            Case Else
                Exit Sub
        End Select
    Loop
End Sub
