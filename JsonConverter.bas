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
            ' In this specific plugin, we expect an object from Qwen
            Err.Raise 10001, "JsonConverter", "Expected JSON object at start"
        Case Else
            Err.Raise 10001, "JsonConverter", "Invalid JSON"
    End Select
End Function

Public Function ConvertToJson(ByVal Value As Variant) As String
    Select Case VarType(Value)
        Case vbString
            ConvertToJson = """" & json_Escape(CStr(Value)) & """"
        Case vbBoolean
            ConvertToJson = IIf(Value, "true", "false")
        Case vbEmpty, vbNull
            ConvertToJson = "null"
        Case vbObject
            If TypeName(Value) = "Dictionary" Then
                ConvertToJson = json_DictionaryToJson(Value)
            ElseIf TypeName(Value) = "Collection" Then
                ConvertToJson = json_CollectionToJson(Value)
            Else
                ConvertToJson = """[Object]"""
            End If
        Case Else
            If IsNumeric(Value) Then
                ConvertToJson = Replace(Str(Value), " ", "")
            Else
                ConvertToJson = """" & json_Escape(CStr(Value)) & """"
            End If
    End Select
End Function

Private Function json_DictionaryToJson(ByVal Dict As Object) As String
    Dim res As String
    Dim Key As Variant
    res = "{"
    For Each Key In Dict.Keys
        If Len(res) > 1 Then res = res & ","
        res = res & """" & json_Escape(CStr(Key)) & """:" & ConvertToJson(Dict.Item(Key))
    Next Key
    res = res & "}"
    json_DictionaryToJson = res
End Function

Private Function json_CollectionToJson(ByVal Coll As Collection) As String
    Dim res As String
    Dim Item As Variant
    res = "["
    For Each Item In Coll
        If Len(res) > 1 Then res = res & ","
        res = res & ConvertToJson(Item)
    Next Item
    res = res & "]"
    json_CollectionToJson = res
End Function

Private Function json_Escape(ByVal str As String) As String
    Dim res As String
    res = Replace(str, "\", "\\")
    res = Replace(res, """", "\""")
    res = Replace(res, vbCr, "\r")
    res = Replace(res, vbLf, "\n")
    res = Replace(res, vbTab, "\t")
    json_Escape = res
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
        json_Key = json_ParseString

        json_SkipWhitespace
        If Mid(json_Buffer, json_Index, 1) = ":" Then
            json_Index = json_Index + 1
        Else
            Err.Raise 10001, "JsonConverter", "Expected ':'"
        End If

        json_SkipWhitespace
        json_Value = json_ParseValue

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
                Err.Raise 10001, "JsonConverter", "Expected ',' or '}'"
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
        json_Value = json_ParseValue
        json_ParseArray.Add json_Value

        json_SkipWhitespace
        Select Case Mid(json_Buffer, json_Index, 1)
            Case "]"
                json_Index = json_Index + 1
                Exit Do
            Case ","
                json_Index = json_Index + 1
            Case Else
                Err.Raise 10001, "JsonConverter", "Expected ',' or ']'"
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
                Err.Raise 10001, "JsonConverter", "Unexpected character: " & Mid(json_Buffer, json_Index, 1)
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
                Case "n": res = res & vbLf
                Case "r": res = res & vbCr
                Case "t": res = res & vbTab
                Case "u"
                    res = res & ChrW(Val("&H" & Mid(json_Buffer, json_Index + 1, 4)))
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
            Case " ", vbTab, vbCr, vbLf
                json_Index = json_Index + 1
            Case Else
                Exit Sub
        End Select
    Loop
End Sub
