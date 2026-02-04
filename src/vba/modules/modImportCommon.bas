Attribute VB_Name = "modImportCommon"
Option Explicit

Public Function modImportCommon_FindHeaderRow(ByRef data As Variant, ByVal maxRows As Long, ByRef synonyms As Object) As Long
    Dim r As Long, c As Long, bestRow As Long, bestScore As Long, score As Long
    Dim cellVal As String
    Dim headerNorm As String
    Dim rowCount As Long, colCount As Long

    rowCount = UBound(data, 1)
    colCount = UBound(data, 2)
    If maxRows <= 0 Or maxRows > rowCount Then maxRows = rowCount

    bestRow = 1: bestScore = 0
    For r = 1 To maxRows
        score = 0
        For c = 1 To colCount
            cellVal = modUtils_SafeString(data(r, c))
            headerNorm = modUtils_NormalizeHeader(cellVal)
            If Len(headerNorm) > 0 Then
                If synonyms.Exists(headerNorm) Then score = score + 1
            End If
        Next c
        If score > bestScore Then
            bestScore = score
            bestRow = r
        End If
    Next r
    modImportCommon_FindHeaderRow = bestRow
End Function

Public Function modImportCommon_BuildHeaderMap(ByRef headers As Variant, ByRef globalSynonyms As Object, ByRef sourceSynonyms As Object) As Object
    Dim map As Object
    Dim i As Long
    Dim headerNorm As String
    Dim canonical As String
    Dim colCount As Long
    Dim is2D As Boolean

    Set map = CreateObject("Scripting.Dictionary")

    If Not IsArray(headers) Then
        Set modImportCommon_BuildHeaderMap = map
        Exit Function
    End If

    ' Determine whether headers is 2D or 1D without raising errors
    On Error Resume Next
    colCount = UBound(headers, 2)
    If Err.Number = 0 Then
        is2D = True
    Else
        Err.Clear
        colCount = UBound(headers, 1)
        is2D = False
    End If
    On Error GoTo 0

    If colCount <= 0 Then
        Set modImportCommon_BuildHeaderMap = map
        Exit Function
    End If

    For i = 1 To colCount
        If is2D Then
            headerNorm = modUtils_NormalizeHeader(CStr(headers(1, i)))
        Else
            headerNorm = modUtils_NormalizeHeader(CStr(headers(i)))
        End If

        If sourceSynonyms.Exists(headerNorm) Then
            canonical = sourceSynonyms(headerNorm)
        ElseIf globalSynonyms.Exists(headerNorm) Then
            canonical = globalSynonyms(headerNorm)
        Else
            canonical = headerNorm
        End If

        If Len(canonical) > 0 Then
            map(canonical) = i
        End If
    Next i

    Set modImportCommon_BuildHeaderMap = map
End Function
