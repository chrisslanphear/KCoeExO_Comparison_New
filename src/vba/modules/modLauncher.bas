Attribute VB_Name = "modLauncher"
Option Explicit

Private Const LAUNCHER_SHEET As String = "ClientMatcher_Launcher"

Public Sub modLauncher_Show()
    modLauncher_BuildSheet
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)
    ws.Activate
End Sub

Public Sub modLauncher_BuildSheet()
    Dim ws As Worksheet
    If Not SheetExists(LAUNCHER_SHEET) Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = LAUNCHER_SHEET
    Else
        Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)
    End If

    ws.Cells.Clear
    ws.Range("A1").Value2 = "ClientMatcher Launcher"
    ws.Range("A2").Value2 = "1) Select internal table and source. 2) Choose file. 3) Run."

    ws.Range("A4").Value2 = "Internal Table"
    ws.Range("A5").Value2 = "SourceId"
    ws.Range("A6").Value2 = "External File"
    ws.Range("A7").Value2 = "Mode"

    ws.Range("B4").Value2 = ""
    ws.Range("B5").Value2 = ""
    ws.Range("B6").Value2 = ""
    ws.Range("B7").Value2 = "EXACT"

    ws.Range("D6").Value2 = "Browse..."
    ws.Range("D8").Value2 = "Run"

    ws.Range("A9").Value2 = "Status"
    ws.Range("B9").Value2 = "Ready"

    ws.Columns("A:D").ColumnWidth = 28
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Font.Italic = True
    ws.Range("A4:A7").Font.Bold = True
    ws.Range("A9").Font.Bold = True

    ApplyDropdowns ws
    AddButtons ws
End Sub

Public Sub modLauncher_SelectFile()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select external file"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub
    ActiveWorkbook.Worksheets(LAUNCHER_SHEET).Range("B6").Value2 = fd.SelectedItems(1)
End Sub

Public Sub modLauncher_Run()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)

    Dim spec As RunSpec
    Set spec = New RunSpec
    spec.InternalTableName = Trim$(CStr(ws.Range("B4").Value2))
    spec.ExternalSourceId = Trim$(CStr(ws.Range("B5").Value2))
    spec.ExternalFilePath = Trim$(CStr(ws.Range("B6").Value2))
    spec.Mode = Trim$(CStr(ws.Range("B7").Value2))

    ws.Range("B9").Value2 = "Running..."
    Dim summary As RunSummary
    Set summary = RunAndWriteOutputs(spec)
    If Len(summary.RunId) > 0 Then
        ws.Range("B9").Value2 = "Complete: " & summary.RunId
    Else
        ws.Range("B9").Value2 = "Stopped. See log."
    End If
End Sub

Private Sub ApplyDropdowns(ByRef ws As Worksheet)
    Dim tables As Variant
    tables = GetInternalTableNames()
    SetValidationList ws.Range("B4"), tables, "Please select an internal table."

    Dim sources As Variant
    sources = GetSourceIds()
    SetValidationList ws.Range("B5"), sources, "Please select a SourceId."

    SetValidationList ws.Range("B7"), Array("EXACT", "FUZZY"), "Choose EXACT or FUZZY."
End Sub

Private Sub SetValidationList(ByRef target As Range, ByVal items As Variant, ByVal msg As String)
    On Error Resume Next
    target.Validation.Delete
    On Error GoTo 0

    Dim listText As String
    listText = Join(items, ",")
    If Len(listText) = 0 Then Exit Sub

    target.Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=listText
    target.Validation.IgnoreBlank = True
    target.Validation.InCellDropdown = True
    target.Validation.ErrorTitle = "ClientMatcher"
    target.Validation.ErrorMessage = msg
End Sub

Private Function GetInternalTableNames() As Variant
    Dim names() As String
    Dim count As Long
    Dim ws As Worksheet, lo As ListObject
    count = 0
    For Each ws In ActiveWorkbook.Worksheets
        For Each lo In ws.ListObjects
            count = count + 1
            ReDim Preserve names(1 To count)
            names(count) = lo.Name
        Next lo
    Next ws
    If count = 0 Then
        GetInternalTableNames = Array("")
    Else
        GetInternalTableNames = names
    End If
End Function

Private Function GetSourceIds() As Variant
    Dim rootPath As String
    rootPath = modUtils_GetConfigRoot(New RunSpec)
    Dim ids As Variant
    ids = modConfig_ListSourceIds(rootPath)
    If IsEmpty(ids) Then
        GetSourceIds = Array("")
    Else
        GetSourceIds = ids
    End If
End Function

Private Sub AddButtons(ByRef ws As Worksheet)
    Dim btn As Shape
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name Like "cm_*" Then shp.Delete
    Next shp

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D6").Left, ws.Range("D6").Top, 90, 22)
    btn.Name = "cm_browse"
    btn.TextFrame2.TextRange.Text = "Browse..."
    btn.OnAction = "modLauncher_SelectFile"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D8").Left, ws.Range("D8").Top, 90, 26)
    btn.Name = "cm_run"
    btn.TextFrame2.TextRange.Text = "Run"
    btn.OnAction = "modLauncher_Run"
End Sub

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Name = sheetName Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function
