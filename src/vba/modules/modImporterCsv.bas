Attribute VB_Name = "modImporterCsv"
Option Explicit

Public Function modImporterCsv_Load(ByVal filePath As String, ByVal headerRowSetting As Variant, ByVal headerSearchMax As Long, ByVal delimiterSetting As String) As Variant
    Dim fso As Object, ts As Object
    Dim content As String, lines() As String
    Dim r As Long, c As Long
    Dim data() As Variant
    Dim delim As String
    Dim lineParts As Variant
    Dim maxCols As Long

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(filePath, 1, False)
    content = ts.ReadAll
    ts.Close

    lines = Split(content, vbCrLf)
    If UBound(lines) = 0 Then lines = Split(content, vbLf)

    If delimiterSetting = "AUTO" Or Len(delimiterSetting) = 0 Then
        delim = modUtils_DetectDelimiterFromLines(lines)
    ElseIf UCase$(delimiterSetting) = "TAB" Then
        delim = vbTab
    Else
        delim = delimiterSetting
    End If

    ' First pass: detect maximum columns
    maxCols = 1
    For r = 0 To UBound(lines)
        If Len(lines(r)) > 0 Then
            lineParts = modUtils_SplitCsvLine(lines(r), delim)
            If IsArray(lineParts) Then
                If UBound(lineParts) > maxCols Then maxCols = UBound(lineParts)
            End If
        End If
    Next r

    ReDim data(1 To UBound(lines) + 1, 1 To maxCols)

    ' Second pass: load data
    For r = 0 To UBound(lines)
        If Len(lines(r)) > 0 Then
            lineParts = modUtils_SplitCsvLine(lines(r), delim)
            If IsArray(lineParts) Then
                For c = 1 To UBound(lineParts)
                    data(r + 1, c) = lineParts(c)
                Next c
            End If
        End If
    Next r

    modImporterCsv_Load = data
End Function
