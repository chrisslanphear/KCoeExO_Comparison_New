Attribute VB_Name = "modImporterCsv"
Option Explicit

Public Function modImporterCsv_Load(ByVal filePath As String, ByVal headerRowSetting As Variant, ByVal headerSearchMax As Long, ByVal delimiterSetting As String, Optional ByVal runId As String = "", Optional ByVal logContext As String = "") As Variant
    Dim fso As Object, ts As Object
    Dim content As String
    Dim r As Long, c As Long
    Dim data() As Variant
    Dim delim As String
    Dim rows As Collection
    Dim warnings As Collection
    Dim maxCols As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(filePath, 1, False)
    content = ts.ReadAll
    ts.Close

    content = StripUtf8Bom(content)

    If delimiterSetting = "AUTO" Or Len(delimiterSetting) = 0 Then
        delim = DetectDelimiterFromHeader(content)
    ElseIf UCase$(delimiterSetting) = "TAB" Then
        delim = vbTab
    Else
        delim = delimiterSetting
    End If

    Set warnings = New Collection
    Set rows = ParseCsvRows(content, delim, warnings, maxCols)
    If rows Is Nothing Or rows.Count = 0 Then
        ReDim data(1 To 1, 1 To 1)
        data(1, 1) = ""
        modImporterCsv_Load = data
        Exit Function
    End If

    LogRowWidthWarnings rows, warnings

    ReDim data(1 To rows.Count, 1 To maxCols)

    For r = 1 To rows.Count
        Dim rowArr As Variant
        rowArr = rows(r)
        If IsArray(rowArr) Then
            For c = 1 To UBound(rowArr)
                data(r, c) = rowArr(c)
            Next c
        End If
    Next r

    If warnings.Count > 0 Then
        Dim i As Long
        Dim maxDetailLogs As Long
        Dim componentName As String
        maxDetailLogs = 25
        componentName = BuildComponentName(logContext)
        For i = 1 To warnings.Count
            If i <= maxDetailLogs Then
                modLogger_Log LogWarn, componentName, CStr(warnings(i)), "", runId
            End If
        Next i
        If warnings.Count > maxDetailLogs Then
            modLogger_Log LogWarn, componentName, "Additional CSV recovery warnings were suppressed.", "SuppressedCount=" & CStr(warnings.Count - maxDetailLogs), runId
        End If
        modLogger_Log LogWarn, componentName, "CSV import completed with recovered malformed rows.", "RecoveryCount=" & CStr(warnings.Count), runId
    End If

    modImporterCsv_Load = data
End Function

Private Function ParseCsvRows(ByVal content As String, ByVal delim As String, ByRef warnings As Collection, ByRef maxCols As Long) As Collection
    Dim rows As Collection
    Dim fields As Collection
    Dim currentField As String
    Dim inQuotes As Boolean
    Dim i As Long
    Dim ch As String
    Dim nextCh As String
    Dim rowNumber As Long
    Dim delimChar As String

    Set rows = New Collection
    Set fields = New Collection
    rowNumber = 1
    maxCols = 1

    If Len(delim) = 0 Then
        delimChar = ","
    Else
        delimChar = Left$(delim, 1)
    End If

    For i = 1 To Len(content)
        ch = Mid$(content, i, 1)
        If i < Len(content) Then
            nextCh = Mid$(content, i + 1, 1)
        Else
            nextCh = vbNullString
        End If

        If inQuotes Then
            If ch = """" Then
                If nextCh = """" Then
                    currentField = currentField & """"
                    i = i + 1
                Else
                    inQuotes = False
                End If
            Else
                currentField = currentField & ch
            End If
        Else
            If ch = """" Then
                If Len(currentField) = 0 Then
                    inQuotes = True
                Else
                    currentField = currentField & ch
                    warnings.Add "Row " & CStr(rowNumber) & ": unexpected quote in unquoted field. Treated as literal."
                End If
            ElseIf ch = delimChar Then
                fields.Add currentField
                currentField = vbNullString
            ElseIf ch = vbCr Or ch = vbLf Then
                fields.Add currentField
                currentField = vbNullString
                FinalizeRow rows, fields, maxCols
                rowNumber = rowNumber + 1
                If ch = vbCr And nextCh = vbLf Then i = i + 1
            Else
                currentField = currentField & ch
            End If
        End If
    Next i

    If inQuotes Then
        warnings.Add "Row " & CStr(rowNumber) & ": unbalanced quotes at end-of-file. Row recovered."
    End If

    If Len(currentField) > 0 Or fields.Count > 0 Then
        fields.Add currentField
        FinalizeRow rows, fields, maxCols
    End If

    Set ParseCsvRows = rows
End Function

Private Sub FinalizeRow(ByRef rows As Collection, ByRef fields As Collection, ByRef maxCols As Long)
    Dim rowArr() As Variant
    Dim i As Long
    Dim hasValue As Boolean

    ReDim rowArr(1 To fields.Count)
    For i = 1 To fields.Count
        rowArr(i) = fields(i)
        If Len(Trim$(CStr(fields(i)))) > 0 Then hasValue = True
    Next i

    If hasValue Then
        If fields.Count > maxCols Then maxCols = fields.Count
        rows.Add rowArr
    End If

    Set fields = New Collection
End Sub

Private Function DetectDelimiterFromHeader(ByVal content As String) As String
    Dim header As String
    Dim i As Long
    Dim ch As String
    Dim inQuotes As Boolean

    header = vbNullString
    For i = 1 To Len(content)
        ch = Mid$(content, i, 1)
        If ch = """" Then
            inQuotes = Not inQuotes
            header = header & ch
        ElseIf (ch = vbCr Or ch = vbLf) And Not inQuotes Then
            Exit For
        Else
            header = header & ch
        End If
    Next i

    Dim commaCount As Long, tabCount As Long, pipeCount As Long, semiCount As Long
    For i = 1 To Len(header)
        ch = Mid$(header, i, 1)
        If ch = "," Then commaCount = commaCount + 1
        If ch = vbTab Then tabCount = tabCount + 1
        If ch = "|" Then pipeCount = pipeCount + 1
        If ch = ";" Then semiCount = semiCount + 1
    Next i

    DetectDelimiterFromHeader = ","
    If tabCount > commaCount And tabCount >= pipeCount And tabCount >= semiCount Then
        DetectDelimiterFromHeader = vbTab
    ElseIf pipeCount > commaCount And pipeCount >= tabCount And pipeCount >= semiCount Then
        DetectDelimiterFromHeader = "|"
    ElseIf semiCount > commaCount And semiCount >= tabCount And semiCount >= pipeCount Then
        DetectDelimiterFromHeader = ";"
    End If
End Function

Private Function StripUtf8Bom(ByVal content As String) As String
    If Len(content) > 0 Then
        If AscW(Left$(content, 1)) = &HFEFF Then
            StripUtf8Bom = Mid$(content, 2)
            Exit Function
        End If
    End If
    StripUtf8Bom = content
End Function

Private Sub LogRowWidthWarnings(ByRef rows As Collection, ByRef warnings As Collection)
    Dim headerCols As Long
    Dim i As Long
    Dim rowArr As Variant

    If rows.Count = 0 Then Exit Sub
    rowArr = rows(1)
    If Not IsArray(rowArr) Then Exit Sub
    headerCols = UBound(rowArr)

    For i = 2 To rows.Count
        rowArr = rows(i)
        If IsArray(rowArr) Then
            If UBound(rowArr) <> headerCols Then
                warnings.Add "Row " & CStr(i) & ": column count differs from header. Expected " & CStr(headerCols) & ", found " & CStr(UBound(rowArr)) & ". Row recovered."
            End If
        End If
    Next i
End Sub

Private Function BuildComponentName(ByVal logContext As String) As String
    If Len(Trim$(logContext)) > 0 Then
        BuildComponentName = "ImporterCsv." & Trim$(logContext)
    Else
        BuildComponentName = "ImporterCsv"
    End If
End Function
