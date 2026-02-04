Attribute VB_Name = "modEntryPoints"
Option Explicit

Public Sub LaunchClientMatcher()
    On Error GoTo HandleError

    Dim tableName As String
    tableName = InputBox("Enter internal table name (ListObject):", "ClientMatcher", GetDefaultInternalTable())
    If Len(tableName) = 0 Then Exit Sub

    Dim sourceId As String
    sourceId = InputBox("Enter external SourceId (e.g., SourceA):", "ClientMatcher")
    If Len(sourceId) = 0 Then Exit Sub

    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select external file"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub

    Dim filePath As String
    filePath = fd.SelectedItems(1)

    Dim mode As String
    mode = UCase$(InputBox("Match mode (EXACT or FUZZY):", "ClientMatcher", "EXACT"))
    If mode <> "FUZZY" Then mode = "EXACT"

    Dim spec As RunSpec
    Set spec = New RunSpec
    spec.InternalTableName = tableName
    spec.ExternalSourceId = sourceId
    spec.ExternalFilePath = filePath
    spec.Mode = mode

    Dim summary As RunSummary
    Set summary = RunAndWriteOutputs(spec)

    MsgBox "Run complete: " & summary.RunId, vbInformation, "ClientMatcher"
    Exit Sub

HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Launch"
End Sub

Public Sub InitializeWorkbook()
    On Error GoTo HandleError
    modWorkbookContract_EnsureTables
    MsgBox "ClientMatcher tables ready.", vbInformation, "ClientMatcher"
    Exit Sub
HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Initialize"
End Sub

Private Function GetDefaultInternalTable() As String
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ActiveWorkbook.Worksheets
        For Each lo In ws.ListObjects
            GetDefaultInternalTable = lo.Name
            Exit Function
        Next lo
    Next ws
End Function
