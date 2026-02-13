Attribute VB_Name = "modWorkbookContract"
Option Explicit

Public Sub modWorkbookContract_EnsureTables()
    EnsureTable "tbl_MatchResults", modWorkbookContract_GetMatchResultsHeaders()
    EnsureTable "tbl_RunHistory", modWorkbookContract_GetRunHistoryHeaders()
    EnsureTable "tbl_Baseline", modWorkbookContract_GetBaselineHeaders()
    EnsureTable "tbl_Log", modWorkbookContract_GetLogHeaders()
End Sub

Public Function modWorkbookContract_GetMatchResultsHeaders() As Variant
    modWorkbookContract_GetMatchResultsHeaders = Array( _
        "RunId", _
        "InternalSourceId", "InternalRecordId", "InternalStableRowKey", "InternalName", "InternalAddress", "InternalCity", "InternalState", "InternalZip5", "InternalTaxIdMasked", _
        "ExternalSourceId", "ExternalRecordId", "ExternalStableRowKey", "ExternalName", "ExternalAddress", "ExternalCity", "ExternalState", "ExternalZip5", "ExternalTaxIdMasked", _
        "MatchReason", "MatchScore", "KeysUsed", "IsPrimaryMatch", "Notes")
End Function

Public Function modWorkbookContract_GetRunHistoryHeaders() As Variant
    modWorkbookContract_GetRunHistoryHeaders = Array( _
        "RunId", "RunTimestamp", "InternalTableName", "InternalFileName", "InternalFileTimestamp", _
        "ExternalSourceId", "ExternalFileName", _
        "InternalCount", "ExternalCount", "MatchedCount", "AmbiguousCount", "NoMatchCount", "DurationSeconds", "Mode", _
        "ReviewRequired", "ReviewFlagCount", "ReviewFlagSummary")
End Function

Public Function modWorkbookContract_GetBaselineHeaders() As Variant
    modWorkbookContract_GetBaselineHeaders = Array( _
        "InternalCombinedKey", "ExternalSourceId", "LastRunId", "LastRunTimestamp", _
        "LastMatchStatus", "LastMatchReason", "LastMatchScore")
End Function

Public Function modWorkbookContract_GetLogHeaders() As Variant
    modWorkbookContract_GetLogHeaders = Array( _
        "Timestamp", "Level", "Component", "Message", "Details", "RunId")
End Function

Public Sub modWorkbookContract_AppendRow(ByVal tableName As String, ByRef rowArr As Variant)
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, tableName)
    If lo Is Nothing Then Exit Sub
    Dim rowsToAdd As Long, i As Long
    rowsToAdd = UBound(rowArr, 1)
    For i = 1 To rowsToAdd
        lo.ListRows.Add
    Next i
    Dim startRow As Long
    startRow = lo.DataBodyRange.Rows.Count - rowsToAdd + 1
    lo.DataBodyRange.Rows(startRow).Resize(rowsToAdd, UBound(rowArr, 2)).Value2 = rowArr
End Sub

Public Function modWorkbookContract_ReadTableData(ByVal tableName As String) As Variant
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, tableName)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    modWorkbookContract_ReadTableData = lo.DataBodyRange.Value2
End Function

Public Sub modWorkbookContract_UpsertBaseline(ByRef items As Variant)
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, "tbl_Baseline")
    If lo Is Nothing Then Exit Sub

    Dim existing As Object
    Set existing = CreateObject("Scripting.Dictionary")
    Dim data As Variant
    data = modWorkbookContract_ReadTableData("tbl_Baseline")
    If modUtils_HasArray(data) Then
        Dim r As Long
        For r = 1 To UBound(data, 1)
            existing(data(r, 1) & "|" & data(r, 2)) = r
        Next r
    End If

    Dim i As Long, key As String
    For i = LBound(items) To UBound(items)
        key = items(i, 1) & "|" & items(i, 2)
        Dim rowArr(1 To 1, 1 To 7) As Variant
        Dim c As Long
        For c = 1 To 7
            rowArr(1, c) = items(i, c)
        Next c
        If existing.Exists(key) Then
            Dim rowIdx As Long
            rowIdx = existing(key) + lo.HeaderRowRange.Row
            lo.Parent.Range(lo.Parent.Cells(rowIdx, lo.Range.Column), lo.Parent.Cells(rowIdx, lo.Range.Column + UBound(items, 2) - 1)).Value2 = rowArr
        Else
            Dim newRow As ListRow
            Set newRow = lo.ListRows.Add
            newRow.Range.Resize(1, UBound(items, 2)).Value2 = rowArr
        End If
    Next i
End Sub

Private Sub EnsureTable(ByVal tableName As String, ByVal headers As Variant)
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, tableName)
    If lo Is Nothing Then
        Dim ws As Worksheet
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = tableName
        ws.Range("A1").Resize(1, UBound(headers) + 1).Value = headers
        Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(1, UBound(headers) + 1), , xlYes)
        lo.Name = tableName
    Else
        EnsureHeaders lo, headers
    End If
End Sub

Private Sub EnsureHeaders(ByVal lo As ListObject, ByVal headers As Variant)
    Dim i As Long
    Dim requiredCols As Long
    requiredCols = UBound(headers) + 1

    If lo.HeaderRowRange.Columns.Count < requiredCols Then
        lo.Resize lo.Range.Resize(lo.Range.Rows.Count, requiredCols)
    End If

    For i = 1 To UBound(headers) + 1
        If lo.HeaderRowRange.Cells(1, i).Value2 <> headers(i - 1) Then
            lo.HeaderRowRange.Cells(1, i).Value2 = headers(i - 1)
        End If
    Next i
End Sub
