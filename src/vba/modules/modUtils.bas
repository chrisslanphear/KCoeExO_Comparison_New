Attribute VB_Name = "modUtils"
Option Explicit

Public Function modUtils_NewRunId() As String
    modUtils_NewRunId = "RUN-" & Format(Now, "yyyymmdd-hhnnss") & "-" & Right$(CStr(Int((9999 * Rnd) + 1)), 4)
End Function

Public Function modUtils_NormalizeHeader(ByVal rawHeader As String) As String
    Dim s As String, i As Long, ch As String
    s = UCase$(Trim$(rawHeader))
    modUtils_NormalizeHeader = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Then
            modUtils_NormalizeHeader = modUtils_NormalizeHeader & ch
        End If
    Next i
End Function

Public Function modUtils_SafeString(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Then
        modUtils_SafeString = ""
    Else
        modUtils_SafeString = Trim$(CStr(v))
    End If
End Function

Public Function modUtils_EnsureArray(ByVal v As Variant) As Variant
    If IsArray(v) Then
        modUtils_EnsureArray = v
    Else
        Dim arr(1 To 1, 1 To 1) As Variant
        arr(1, 1) = v
        modUtils_EnsureArray = arr
    End If
End Function

Public Function modUtils_FileNameFromPath(ByVal path As String) As String
    Dim parts() As String
    parts = Split(path, "\")
    modUtils_FileNameFromPath = parts(UBound(parts))
End Function

Public Function modUtils_GetConfigRoot(ByVal runSpec As RunSpec) As String
    If Len(runSpec.ConfigRootPath) > 0 Then
        modUtils_GetConfigRoot = runSpec.ConfigRootPath
    Else
        If Len(ActiveWorkbook.Path) > 0 Then
            modUtils_GetConfigRoot = ActiveWorkbook.Path & "\config"
        Else
            modUtils_GetConfigRoot = ThisWorkbook.Path & "\config"
        End If
    End If
End Function

Public Function modUtils_HasArray(ByVal v As Variant) As Boolean
    On Error GoTo CleanFail
    If IsArray(v) Then
        If (UBound(v) - LBound(v) + 1) > 0 Then
            modUtils_HasArray = True
        End If
    End If
    Exit Function
CleanFail:
    modUtils_HasArray = False
End Function

Public Function modUtils_ListObjectExists(ByVal wb As Workbook, ByVal tableName As String) As Boolean
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If lo.Name = tableName Then
                modUtils_ListObjectExists = True
                Exit Function
            End If
        Next lo
    Next ws
End Function

Public Function modUtils_GetListObject(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If lo.Name = tableName Then
                Set modUtils_GetListObject = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Public Function modUtils_CollectionToArray(ByVal col As Collection) As Variant
    Dim arr() As Variant
    Dim i As Long
    If col Is Nothing Then Exit Function
    If col.Count = 0 Then Exit Function
    ReDim arr(1 To col.Count)
    For i = 1 To col.Count
        arr(i) = col(i)
    Next i
    modUtils_CollectionToArray = arr
End Function

Public Function modUtils_SplitCsvLine(ByVal line As String, ByVal delim As String) As Variant
    Dim result As Collection
    Set result = New Collection
    Dim i As Long, ch As String
    Dim current As String
    Dim inQuotes As Boolean

    For i = 1 To Len(line)
        ch = Mid$(line, i, 1)
        If ch = """" Then
            inQuotes = Not inQuotes
        ElseIf ch = delim And Not inQuotes Then
            result.Add current
            current = ""
        Else
            current = current & ch
        End If
    Next i
    result.Add current
    modUtils_SplitCsvLine = modUtils_CollectionToArray(result)
End Function

Public Function modUtils_DetectDelimiter(ByVal sampleLine As String) As String
    Dim commaCount As Long, tabCount As Long, i As Long, ch As String
    For i = 1 To Len(sampleLine)
        ch = Mid$(sampleLine, i, 1)
        If ch = "," Then commaCount = commaCount + 1
        If ch = vbTab Then tabCount = tabCount + 1
    Next i
    If tabCount > commaCount Then
        modUtils_DetectDelimiter = vbTab
    Else
        modUtils_DetectDelimiter = ","
    End If
End Function
