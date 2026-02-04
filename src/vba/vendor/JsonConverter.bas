Attribute VB_Name = "JsonConverter"
Option Explicit

' Minimal JSON parser for objects/arrays/strings/numbers/booleans/null.
' Returns Dictionary for objects and Collection for arrays.

Public Function Json_Parse(ByVal jsonText As String) As Object
    Dim idx As Long
    idx = 1
    SkipWhitespace jsonText, idx
    Set Json_Parse = ParseValue(jsonText, idx)
End Function

Private Function ParseValue(ByVal s As String, ByRef i As Long) As Variant
    SkipWhitespace s, i
    If i > Len(s) Then Exit Function

    Select Case Mid$(s, i, 1)
        Case "{": Set ParseValue = ParseObject(s, i)
        Case "[": Set ParseValue = ParseArray(s, i)
        Case """": ParseValue = ParseString(s, i)
        Case "t", "f": ParseValue = ParseBoolean(s, i)
        Case "n": ParseValue = ParseNull(s, i)
        Case Else: ParseValue = ParseNumber(s, i)
    End Select
End Function

Private Function ParseObject(ByVal s As String, ByRef i As Long) As Object
    Dim dict As Object
    Dim key As String
    Set dict = CreateObject("Scripting.Dictionary")
    i = i + 1
    SkipWhitespace s, i
    If Mid$(s, i, 1) = "}" Then
        i = i + 1
        Set ParseObject = dict
        Exit Function
    End If

    Do
        SkipWhitespace s, i
        key = ParseString(s, i)
        SkipWhitespace s, i
        If Mid$(s, i, 1) <> ":" Then Err.Raise 5, , "Invalid JSON object"
        i = i + 1
        SkipWhitespace s, i

        Dim nextCh As String
        nextCh = Mid$(s, i, 1)
        If nextCh = "{" Or nextCh = "[" Then
            Set dict(key) = ParseValue(s, i)
        Else
            dict(key) = ParseValue(s, i)
        End If

        SkipWhitespace s, i
        Select Case Mid$(s, i, 1)
            Case "}": i = i + 1: Exit Do
            Case ",": i = i + 1
            Case Else: Err.Raise 5, , "Invalid JSON object"
        End Select
    Loop

    Set ParseObject = dict
End Function


Private Function ParseArray(ByVal s As String, ByRef i As Long) As Collection
    Dim col As New Collection
    i = i + 1
    SkipWhitespace s, i
    If Mid$(s, i, 1) = "]" Then
        i = i + 1
        Set ParseArray = col
        Exit Function
    End If

    Do
        col.Add ParseValue(s, i)
        SkipWhitespace s, i
        Select Case Mid$(s, i, 1)
            Case "]": i = i + 1: Exit Do
            Case ",": i = i + 1
            Case Else: Err.Raise 5, , "Invalid JSON array"
        End Select
    Loop

    Set ParseArray = col
End Function

Private Function ParseString(ByVal s As String, ByRef i As Long) As String
    Dim result As String
    Dim ch As String
    Dim esc As String
    i = i + 1
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If ch = """" Then
            i = i + 1
            Exit Do
        ElseIf ch = "\" Then
            i = i + 1
            esc = Mid$(s, i, 1)
            Select Case esc
                Case """": result = result & """"
                Case "\": result = result & "\"
                Case "/": result = result & "/"
                Case "b": result = result & Chr$(8)
                Case "f": result = result & Chr$(12)
                Case "n": result = result & vbLf
                Case "r": result = result & vbCr
                Case "t": result = result & vbTab
                Case Else: result = result & esc
            End Select
        Else
            result = result & ch
        End If
        i = i + 1
    Loop
    ParseString = result
End Function

Private Function ParseNumber(ByVal s As String, ByRef i As Long) As Variant
    Dim startPos As Long
    Dim ch As String
    startPos = i
    Do While i <= Len(s)
        ch = Mid$(s, i, 1)
        If InStr("0123456789+-.eE", ch) = 0 Then Exit Do
        i = i + 1
    Loop
    ParseNumber = CDbl(Mid$(s, startPos, i - startPos))
End Function

Private Function ParseBoolean(ByVal s As String, ByRef i As Long) As Boolean
    If Mid$(s, i, 4) = "true" Then
        i = i + 4
        ParseBoolean = True
    ElseIf Mid$(s, i, 5) = "false" Then
        i = i + 5
        ParseBoolean = False
    Else
        Err.Raise 5, , "Invalid JSON boolean"
    End If
End Function

Private Function ParseNull(ByVal s As String, ByRef i As Long) As Variant
    If Mid$(s, i, 4) = "null" Then
        i = i + 4
        ParseNull = Null
    Else
        Err.Raise 5, , "Invalid JSON null"
    End If
End Function

Private Sub SkipWhitespace(ByVal s As String, ByRef i As Long)
    Do While i <= Len(s)
        Select Case Mid$(s, i, 1)
            Case " ", vbTab, vbCr, vbLf
                i = i + 1
            Case Else
                Exit Do
        End Select
    Loop
End Sub
