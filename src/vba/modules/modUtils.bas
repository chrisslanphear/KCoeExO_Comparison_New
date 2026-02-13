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
    Dim addInConfigRoot As String
    Dim activeConfigRoot As String

    If Len(runSpec.ConfigRootPath) > 0 Then
        modUtils_GetConfigRoot = runSpec.ConfigRootPath
        Exit Function
    End If

    If Len(ThisWorkbook.Path) > 0 Then
        addInConfigRoot = ThisWorkbook.Path & "\config"
        If Dir(addInConfigRoot, vbDirectory) <> "" Then
            modUtils_GetConfigRoot = addInConfigRoot
            Exit Function
        End If
    End If

    If Len(ActiveWorkbook.Path) > 0 Then
        activeConfigRoot = ActiveWorkbook.Path & "\config"
        If Dir(activeConfigRoot, vbDirectory) <> "" Then
            modUtils_GetConfigRoot = activeConfigRoot
            Exit Function
        End If
    End If

    If Len(addInConfigRoot) > 0 Then
        modUtils_GetConfigRoot = addInConfigRoot
    ElseIf Len(ActiveWorkbook.Path) > 0 Then
        modUtils_GetConfigRoot = ActiveWorkbook.Path & "\config"
    Else
        modUtils_GetConfigRoot = ThisWorkbook.Path & "\config"
    End If
End Function

Public Function modUtils_BuildStableRowKey(ByVal sourceId As String, ByVal recordId As String, ByVal clientNameNorm As String, ByVal address1Norm As String, ByVal cityNorm As String, ByVal stateNorm As String, ByVal zip5 As String) As String
    Dim sourcePart As String
    sourcePart = modUtils_NormalizeSourceIdPart(sourceId)

    If Len(Trim$(recordId)) > 0 And Len(Trim$(sourceId)) > 0 Then
        modUtils_BuildStableRowKey = sourcePart & "|" & Trim$(recordId)
        Exit Function
    End If

    Dim fingerprint As String
    fingerprint = modUtils_BuildIdentityFingerprint(clientNameNorm, address1Norm, cityNorm, stateNorm, zip5)

    modUtils_BuildStableRowKey = sourcePart & "|GEN|" & modUtils_HashStableText(fingerprint)
End Function

Public Function modUtils_BuildIdentityFingerprint(ByVal clientNameNorm As String, ByVal address1Norm As String, ByVal cityNorm As String, ByVal stateNorm As String, ByVal zip5 As String) As String
    modUtils_BuildIdentityFingerprint = _
        UCase$(Trim$(clientNameNorm)) & "|" & _
        UCase$(Trim$(address1Norm)) & "|" & _
        UCase$(Trim$(cityNorm)) & "|" & _
        UCase$(Trim$(stateNorm)) & "|" & _
        UCase$(Trim$(zip5))
End Function

Public Function modUtils_BuildDisambiguatedStableRowKey(ByVal sourceId As String, ByVal recordId As String, ByVal identityFingerprint As String, Optional ByVal salt As Long = 0) As String
    Dim sourcePart As String
    sourcePart = modUtils_NormalizeSourceIdPart(sourceId)

    Dim baseKey As String
    If Len(Trim$(recordId)) > 0 Then
        baseKey = sourcePart & "|" & Trim$(recordId)
    Else
        baseKey = sourcePart & "|GEN"
    End If

    Dim hashInput As String
    hashInput = baseKey & "|" & UCase$(Trim$(identityFingerprint))
    If salt > 0 Then
        hashInput = hashInput & "|SALT=" & CStr(salt)
    End If

    modUtils_BuildDisambiguatedStableRowKey = baseKey & "|DUP|" & modUtils_HashStableText(hashInput)
End Function

Public Function modUtils_HashStableText(ByVal raw As String) As String
    Const HASH_SEED As Double = 5381#
    Const HASH_MULTIPLIER As Double = 33#
    Const HASH_MODULUS As Double = 2147483647#

    Dim hashValue As Double
    hashValue = HASH_SEED

    Dim i As Long
    For i = 1 To Len(raw)
        Dim codePoint As Long
        codePoint = AscW(Mid$(raw, i, 1))
        If codePoint < 0 Then codePoint = codePoint + 65536
        hashValue = (hashValue * HASH_MULTIPLIER) + codePoint
        hashValue = hashValue - (HASH_MODULUS * Int(hashValue / HASH_MODULUS))
    Next i

    modUtils_HashStableText = Right$("00000000" & Hex$(CLng(hashValue)), 8)
End Function

Private Function modUtils_NormalizeSourceIdPart(ByVal sourceId As String) As String
    modUtils_NormalizeSourceIdPart = UCase$(Trim$(sourceId))
    If Len(modUtils_NormalizeSourceIdPart) = 0 Then
        modUtils_NormalizeSourceIdPart = "UNKNOWN"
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

Public Function modUtils_DetectDelimiterFromLines(ByRef lines() As String) As String
    Dim delims(1 To 4) As String
    delims(1) = ","
    delims(2) = vbTab
    delims(3) = "|"
    delims(4) = ";"

    Dim bestDelim As String
    Dim bestAvg As Double
    Dim bestRange As Double
    Dim i As Long, r As Long
    Dim maxLines As Long
    Dim lineParts As Variant
    Dim cols As Long
    Dim totalCols As Long, countLines As Long
    Dim minCols As Long, maxCols As Long

    maxLines = 10
    If UBound(lines) + 1 < maxLines Then maxLines = UBound(lines) + 1

    bestDelim = ","
    bestAvg = 0
    bestRange = 9999

    For i = 1 To 4
        totalCols = 0
        countLines = 0
        minCols = 9999
        maxCols = 0

        For r = 0 To maxLines - 1
            If Len(lines(r)) > 0 Then
                lineParts = modUtils_SplitCsvLine(lines(r), delims(i))
                If IsArray(lineParts) Then
                    cols = UBound(lineParts)
                Else
                    cols = 1
                End If
                totalCols = totalCols + cols
                countLines = countLines + 1
                If cols < minCols Then minCols = cols
                If cols > maxCols Then maxCols = cols
            End If
        Next r

        If countLines > 0 Then
            Dim avgCols As Double
            Dim rangeCols As Double
            avgCols = totalCols / countLines
            rangeCols = maxCols - minCols

            If avgCols > bestAvg Then
                bestAvg = avgCols
                bestRange = rangeCols
                bestDelim = delims(i)
            ElseIf avgCols = bestAvg Then
                If rangeCols < bestRange Then
                    bestRange = rangeCols
                    bestDelim = delims(i)
                End If
            End If
        End If
    Next i

    modUtils_DetectDelimiterFromLines = bestDelim
End Function
