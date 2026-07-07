Attribute VB_Name = "JsonConverter"
''
' VBA-JSON v2.3.1 (Robust Lite Version)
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
    Select Case Mid(json_Buffer, json_Index, 1)
        Case "{"
            Set ParseJson = json_ParseObject
        Case "["
            Set ParseJson = json_ParseArray
        Case Else
            Err.Raise 10001, "JsonConverter", json_BuildError("Invalid JSON")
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
        json_Assign json_Value, json_ParseValue

        If IsObject(json_Value) Then
            Set json_ParseObject.Item(json_Key) = json_Value
        Else
            json_ParseObject.Item(json_Key) = json_Value
        End If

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
            Select Case Mid(json_Buffer, json_Index, 1)
                Case """", "\", "/"
                    res = res & Mid(json_Buffer, json_Index, 1)
                Case "b": res = res & Chr(8)
                Case "f": res = res & Chr(12)
                Case "n": res = res & Chr(10)
                Case "r": res = res & Chr(13)
                Case "t": res = res & Chr(9)
                Case "u"
                    res = res & ChrW(Val("&H" & Mid(json_Buffer, json_Index + 1, 4)))
                    json_Index = json_Index + 4
            End Select
        Else
            res = res & json_Char
        End If
        json_Index = json_Index + 1
    Loop

    Err.Raise 10001, "JsonConverter", json_BuildError("Unterminated string")
End Function

Private Function json_ParseNumber() As Variant
    Dim res As String
    Dim json_Char As String
    Do While json_Index <= json_BufferLength
        json_Char = Mid(json_Buffer, json_Index, 1)
        If IsNumeric(json_Char) Or json_Char = "." Or json_Char = "-" Or json_Char = "e" Or json_Char = "E" Then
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

Private Sub json_Assign(ByRef json_Destination As Variant, ByVal json_Value As Variant)
    If IsObject(json_Value) Then
        Set json_Destination = json_Value
    Else
        json_Destination = json_Value
    End If
End Sub

Private Function json_BuildError(ByVal json_Message As String) As String
    Dim json_StartIndex As Long
    Dim json_StopIndex As Long

    If json_Index - 10 < 1 Then
        json_StartIndex = 1
    Else
        json_StartIndex = json_Index - 10
    End If

    If json_Index + 10 > json_BufferLength Then
        json_StopIndex = json_BufferLength
    Else
        json_StopIndex = json_Index + 10
    End If

    json_BuildError = "JSON Error: " & json_Message & " at index " & json_Index & ":" & Chr(13) & Chr(10) & _
                      Mid(json_Buffer, json_StartIndex, json_StopIndex - json_StartIndex + 1) & Chr(13) & Chr(10) & _
                      Space(json_Index - json_StartIndex) & "^"
End Function
