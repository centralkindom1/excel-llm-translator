Attribute VB_Name = "JsonConverter"
''
' VBA-JSON v2.3.1 (Enhanced Version)
' Optimized for Excel 2007
'
' @class JsonConverter
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

Option Explicit

Private json_Index As Long
Private json_Buffer As String
Private json_BufferLength As Long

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
            Set ParseJson = json_ParseObject
        Case "["
            Set ParseJson = json_ParseArray
        Case Else
            Err.Raise 10001, "JsonConverter", json_BuildError("Expected '{' or '['")
    End Select
End Function

Private Function json_ParseObject() As Object
    Dim json_Key As String
    Dim json_Value As Variant

    Set json_ParseObject = CreateObject("Scripting.Dictionary")
    json_Index = json_Index + 1
    json_SkipWhitespace

    If Mid(json_Buffer, json_Index, 1) = "}" Then
        json_Index = json_Index + 1
        Exit Function
    End If

    Do
        json_SkipWhitespace
        If Mid(json_Buffer, json_Index, 1) <> """" Then
            Err.Raise 10001, "JsonConverter", json_BuildError("Expected '""'")
        End If

        json_Key = json_ParseString

        json_SkipWhitespace
        If Mid(json_Buffer, json_Index, 1) = ":" Then
            json_Index = json_Index + 1
        Else
            Err.Raise 10001, "JsonConverter", json_BuildError("Expected ':'")
        End If

        json_SkipWhitespace
        json_Assign json_ParseObject.Item(json_Key), json_ParseValue

        json_SkipWhitespace
        Select Case Mid(json_Buffer, json_Index, 1)
            Case "}"
                json_Index = json_Index + 1
                Exit Do
            Case ","
                json_Index = json_Index + 1
            Case Else
                Err.Raise 10001, "JsonConverter", json_BuildError("Expected ',' or '}'")
        End Select
    Loop
End Function

Private Function json_ParseArray() As Collection
    Dim json_Value As Variant
    Set json_ParseArray = New Collection
    json_Index = json_Index + 1
    json_SkipWhitespace

    If Mid(json_Buffer, json_Index, 1) = "]" Then
        json_Index = json_Index + 1
        Exit Function
    End If

    Do
        json_SkipWhitespace
        json_Assign json_Value, json_ParseValue
        json_ParseArray.Add json_Value

        json_SkipWhitespace
        Select Case Mid(json_Buffer, json_Index, 1)
            Case "]"
                json_Index = json_Index + 1
                Exit Do
            Case ","
                json_Index = json_Index + 1
            Case Else
                Err.Raise 10001, "JsonConverter", json_BuildError("Expected ',' or ']'")
        End Select
    Loop
End Function

Private Function json_ParseValue() As Variant
    json_SkipWhitespace
    If json_Index > json_BufferLength Then
        Err.Raise 10001, "JsonConverter", "Unexpected end of JSON"
    End If

    Select Case Mid(json_Buffer, json_Index, 1)
        Case "{"
            Set json_ParseValue = json_ParseObject
        Case "["
            Set json_ParseValue = json_ParseArray
        Case """"
            json_ParseValue = json_ParseString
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
            If Mid(json_Buffer, json_Index, 1) = "-" Or IsNumeric(Mid(json_Buffer, json_Index, 1)) Then
                json_ParseValue = json_ParseNumber
            Else
                Err.Raise 10001, "JsonConverter", json_BuildError("Unexpected character: " & Mid(json_Buffer, json_Index, 1))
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
            If json_Index > json_BufferLength Then Err.Raise 10001, "JsonConverter", "Unexpected end of JSON"

            Select Case Mid(json_Buffer, json_Index, 1)
                Case """", "\", "/"
                    res = res & Mid(json_Buffer, json_Index, 1)
                Case "b": res = res & Chr(8)
                Case "f": res = res & Chr(12)
                Case "n": res = res & Chr(10)
                Case "r": res = res & Chr(13)
                Case "t": res = res & Chr(9)
                Case "u"
                    If json_Index + 4 > json_BufferLength Then Err.Raise 10001, "JsonConverter", "Invalid Unicode escape"
                    res = res & ChrW(Val("&H" & Mid(json_Buffer, json_Index + 1, 4)))
                    json_Index = json_Index + 4
            End Select
        Else
            res = res & json_Char
        End If
        json_Index = json_Index + 1
    Loop
    Err.Raise 10001, "JsonConverter", "Unterminated string"
End Function

Private Function json_ParseNumber() As Variant
    Dim res As String
    Dim json_Char As String
    Do While json_Index <= json_BufferLength
        json_Char = Mid(json_Buffer, json_Index, 1)
        If IsNumeric(json_Char) Or json_Char = "." Or json_Char = "-" Or json_Char = "e" Or json_Char = "E" Or json_Char = "+" Then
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
            Case " ", Chr(9), Chr(13), Chr(10)
                json_Index = json_Index + 1
            Case Else
                Exit Sub
        End Select
    Loop
End Sub

Private Sub json_Assign(ByRef json_Target As Variant, ByVal json_Value As Variant)
    If IsObject(json_Value) Then
        Set json_Target = json_Value
    Else
        json_Target = json_Value
    End If
End Sub

Private Function json_BuildError(ByVal json_Message As String) As String
    Dim json_Start As Long
    Dim json_Stop As Long

    json_Start = IIf(json_Index - 20 < 1, 1, json_Index - 20)
    json_Stop = IIf(json_Index + 20 > json_BufferLength, json_BufferLength, json_Index + 20)

    json_BuildError = json_Message & " at index " & json_Index & ":" & Chr(13) & Chr(10) & _
                     "..." & Mid(json_Buffer, json_Start, json_Stop - json_Start + 1) & "..." & Chr(13) & Chr(10) & _
                     Space(IIf(json_Index - json_Start + 3 < 0, 0, json_Index - json_Start + 3)) & "^"
End Function
