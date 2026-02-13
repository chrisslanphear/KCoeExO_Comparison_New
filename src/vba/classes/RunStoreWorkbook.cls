VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RunStoreWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function AppendRun(ByVal summary As RunSummary) As String
    Dim RunId As String
    RunId = summary.RunId
    If Len(RunId) = 0 Then RunId = modUtils_NewRunId()

    summary.RunId = RunId
    If summary.RunTimestamp = 0 Then summary.RunTimestamp = Now

    modWorkbookContract_EnsureTables

    Dim headers As Variant
    headers = modWorkbookContract_GetRunHistoryHeaders()
    Dim rowArr(1 To 1, 1 To 14) As Variant
    rowArr(1, 1) = summary.RunId
    rowArr(1, 2) = summary.RunTimestamp
    rowArr(1, 3) = summary.InternalTableName
    rowArr(1, 4) = summary.InternalFileName
    rowArr(1, 5) = summary.InternalFileTimestamp
    rowArr(1, 6) = summary.ExternalSourceId
    rowArr(1, 7) = summary.ExternalFileName
    rowArr(1, 8) = summary.InternalCount
    rowArr(1, 9) = summary.ExternalCount
    rowArr(1, 10) = summary.MatchedCount
    rowArr(1, 11) = summary.AmbiguousCount
    rowArr(1, 12) = summary.NoMatchCount
    rowArr(1, 13) = summary.DurationSeconds
    rowArr(1, 14) = summary.Mode

    modWorkbookContract_AppendRow "tbl_RunHistory", rowArr
    AppendRun = RunId
End Function

Public Sub AppendMatchResults(ByVal RunId As String, ByRef results() As MatchResult, ByRef internalRecords() As ClientRecord, ByRef externalRecords() As ClientRecord)
    modWorkbookContract_EnsureTables

    Dim i As Long, outRow As Long
    Dim arr() As Variant
    Dim rowCount As Long
    rowCount = UBound(results) - LBound(results) + 1
    If rowCount <= 0 Then Exit Sub

    ReDim arr(1 To rowCount, 1 To 24)

    For i = LBound(results) To UBound(results)
        outRow = i - LBound(results) + 1
        arr(outRow, 1) = RunId

        arr(outRow, 2) = results(i).InternalSourceId
        arr(outRow, 3) = results(i).InternalRecordId
        arr(outRow, 4) = results(i).InternalStableRowKey
        FillClientForResult internalRecords, results(i).InternalStableRowKey, results(i).InternalRecordId, arr, outRow, 5

        arr(outRow, 11) = results(i).ExternalSourceId
        arr(outRow, 12) = results(i).ExternalRecordId
        arr(outRow, 13) = results(i).ExternalStableRowKey
        FillClientForResult externalRecords, results(i).ExternalStableRowKey, results(i).ExternalRecordId, arr, outRow, 14

        arr(outRow, 20) = results(i).MatchReason
        arr(outRow, 21) = results(i).MatchScore
        arr(outRow, 22) = results(i).KeysUsed
        arr(outRow, 23) = results(i).IsPrimaryMatch
        arr(outRow, 24) = results(i).Notes
    Next i

    modWorkbookContract_AppendRow "tbl_MatchResults", arr
End Sub

Public Sub UpsertBaseline(ByRef items As Variant)
    modWorkbookContract_EnsureTables
    If Not modUtils_HasArray(items) Then Exit Sub
    modWorkbookContract_UpsertBaseline items
End Sub

Public Function LoadBaseline() As Variant
    modWorkbookContract_EnsureTables
    LoadBaseline = modWorkbookContract_ReadTableData("tbl_Baseline")
End Function

Private Sub FillClientForResult(ByRef records() As ClientRecord, ByVal stableRowKey As String, ByVal recordId As String, ByRef arr() As Variant, ByVal rowIdx As Long, ByVal colStart As Long)
    Dim i As Long
    If Len(stableRowKey) > 0 Then
        For i = LBound(records) To UBound(records)
            If records(i).StableRowKey = stableRowKey Then
                arr(rowIdx, colStart) = records(i).ClientNameRaw
                arr(rowIdx, colStart + 1) = records(i).Address1Raw
                arr(rowIdx, colStart + 2) = records(i).CityRaw
                arr(rowIdx, colStart + 3) = records(i).StateRaw
                arr(rowIdx, colStart + 4) = records(i).Zip5
                arr(rowIdx, colStart + 5) = records(i).TaxIdMasked
                Exit Sub
            End If
        Next i
    End If

    For i = LBound(records) To UBound(records)
        If records(i).RecordId = recordId Then
            arr(rowIdx, colStart) = records(i).ClientNameRaw
            arr(rowIdx, colStart + 1) = records(i).Address1Raw
            arr(rowIdx, colStart + 2) = records(i).CityRaw
            arr(rowIdx, colStart + 3) = records(i).StateRaw
            arr(rowIdx, colStart + 4) = records(i).Zip5
            arr(rowIdx, colStart + 5) = records(i).TaxIdMasked
            Exit Sub
        End If
    Next i
End Sub
