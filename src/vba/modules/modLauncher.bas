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
    ws.Range("A1").Value2 = "ClientMatcher"
    ws.Range("A2").Value2 = "Independence Matching Launcher"
    ws.Range("H2").Value2 = modVersion_GetVersionLabel()

    ws.Range("A4").Value2 = "Internal Data"
    ws.Range("A6").Value2 = "Internal File (Monthly)"
    ws.Range("A7").Value2 = "Internal Table"

    ws.Range("A10").Value2 = "External Data"
    ws.Range("A12").Value2 = "Source *"
    ws.Range("A13").Value2 = "External File *"
    ws.Range("A14").Value2 = "Mode *"

    ws.Range("A17").Value2 = "Run Status"
    ws.Range("B17").Value2 = "Ready"
    ws.Range("A19").Value2 = "Run Review"
    ws.Range("A20").Value2 = "Last Run Id"
    ws.Range("A21").Value2 = "Review Required"
    ws.Range("A22").Value2 = "Review Summary"

    ws.Range("B6").Value2 = ""
    ws.Range("B7").Value2 = ""
    ws.Range("B12").Value2 = ""
    ws.Range("B13").Value2 = ""
    ws.Range("B14").Value2 = "EXACT"
    ws.Range("B20").Value2 = "(none)"
    ws.Range("B21").Value2 = "No"
    ws.Range("B22").Value2 = ""

    ws.Range("E6").Value2 = "Browse..."
    ws.Range("E7").Value2 = "Load"
    ws.Range("E13").Value2 = "Browse..."
    ws.Range("E17").Value2 = "Run"

    ws.Range("D6").Value2 = "CSV (or XLSX) with ClientName, Address1, City, State, Zip"
    ws.Range("D12").Value2 = "Choose the ExO source for this file"
    ws.Range("D13").Value2 = "CSV (or XLSX) from the external organization"

    ws.Range("G4").Value2 = "Help & Examples"
    ws.Range("G6").Value2 = "1) Browse and load the monthly internal file."
    ws.Range("G7").Value2 = "2) Select the external source and file."
    ws.Range("G8").Value2 = "3) Click Run to generate matches."
    ws.Range("G10").Value2 = "If required headers are missing, the run stops and logs a warning."
    ws.Range("G12").Value2 = "If Review Required = Yes, open the log table and filter by RunId."
    ws.Range("G13").Value2 = "Troubleshooting guide: docs/TROUBLESHOOTING.md"

    ws.Columns("A:H").ColumnWidth = 18
    ws.Columns("B").ColumnWidth = 38
    ws.Columns("D").ColumnWidth = 48
    ws.Columns("G").ColumnWidth = 42

    ws.Rows("6:7").RowHeight = 24
    ws.Rows("12:14").RowHeight = 24
    ws.Rows("17").RowHeight = 24
    ws.Rows("20:21").RowHeight = 22
    ws.Rows("22").RowHeight = 40

    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 16
    ws.Range("A2").Font.Color = RGB(80, 80, 80)
    ws.Range("H2").Font.Color = RGB(120, 120, 120)
    ws.Range("H2").Font.Size = 9
    ws.Range("H2").HorizontalAlignment = xlRight

    ws.Range("A4").Font.Bold = True
    ws.Range("A10").Font.Bold = True
    ws.Range("A17").Font.Bold = True
    ws.Range("A19").Font.Bold = True

    ws.Range("A4:B4").Interior.Color = RGB(232, 236, 244)
    ws.Range("A10:B10").Interior.Color = RGB(232, 236, 244)
    ws.Range("A17:B17").Interior.Color = RGB(232, 236, 244)
    ws.Range("A19:B19").Interior.Color = RGB(232, 236, 244)

    ws.Range("A6:A7").Font.Bold = True
    ws.Range("A12:A14").Font.Bold = True
    ws.Range("A12:A14").Font.Color = RGB(170, 30, 30)
    ws.Range("A20:A22").Font.Bold = True
    ws.Range("B22").WrapText = True

    ws.Range("D6:D13").Font.Color = RGB(90, 90, 90)
    ws.Range("D6:D13").Font.Size = 9

    ws.Range("G4").Font.Bold = True
    ws.Range("G4").Font.Color = RGB(60, 60, 60)
    ws.Range("G6:G13").Font.Color = RGB(90, 90, 90)
    ws.Range("G6:G13").Font.Size = 9

    ApplyDropdowns ws
    AddButtons ws
    PopulateLastRunState ws
End Sub

Public Sub modLauncher_SelectInternalFile()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select internal file (CSV or XLSX)"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub
    ActiveWorkbook.Worksheets(LAUNCHER_SHEET).Range("B6").Value2 = fd.SelectedItems(1)
End Sub

Public Sub modLauncher_SelectExternalFile()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select external file (CSV or XLSX)"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub
    ActiveWorkbook.Worksheets(LAUNCHER_SHEET).Range("B13").Value2 = fd.SelectedItems(1)
End Sub

Public Sub modLauncher_LoadInternal()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)

    Dim filePath As String
    filePath = Trim$(CStr(ws.Range("B6").Value2))
    Dim configRoot As String
    configRoot = modUtils_GetConfigRoot(New RunSpec)

    Dim tableName As String, fileName As String, userMsg As String
    Dim fileTs As Date
    ws.Range("B17").Value2 = "Loading internal data..."
    If modInternalImport_LoadInternalFile(filePath, configRoot, tableName, fileName, fileTs, userMsg) Then
        ws.Range("B7").Value2 = tableName
        ws.Range("B17").Value2 = "Internal data loaded: " & fileName
    Else
        ws.Range("B17").Value2 = "Internal load failed."
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        modLogger_Log LogWarn, "InternalImport", userMsg, "File=" & filePath
    End If
End Sub

Public Sub modLauncher_Run()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)

    Dim spec As RunSpec
    Set spec = New RunSpec
    spec.InternalTableName = Trim$(CStr(ws.Range("B7").Value2))
    spec.InternalFilePath = Trim$(CStr(ws.Range("B6").Value2))
    If Len(spec.InternalFilePath) > 0 Then spec.InternalFileTimestamp = FileDateTime(spec.InternalFilePath)
    spec.ExternalSourceId = ExtractSourceId(Trim$(CStr(ws.Range("B12").Value2)))
    spec.ExternalFilePath = Trim$(CStr(ws.Range("B13").Value2))
    spec.Mode = Trim$(CStr(ws.Range("B14").Value2))

    If Len(spec.InternalTableName) = 0 Then
        MsgBox "Please load internal data before running.", vbExclamation, "ClientMatcher"
        Exit Sub
    End If
    If Len(spec.ExternalSourceId) = 0 Then
        MsgBox "Please select an external source.", vbExclamation, "ClientMatcher"
        Exit Sub
    End If
    If Len(spec.ExternalFilePath) = 0 Then
        MsgBox "Please select an external file.", vbExclamation, "ClientMatcher"
        Exit Sub
    End If

    ws.Range("B17").Value2 = "Running..."
    Dim summary As RunSummary
    Set summary = RunAndWriteOutputs(spec)
    If Len(summary.RunId) > 0 Then
        UpdateRunStateCells ws, summary
        If summary.ReviewRequired Then
            ws.Range("B17").Value2 = "Complete (Review Required): " & summary.RunId
        Else
            ws.Range("B17").Value2 = "Complete: " & summary.RunId
        End If
    Else
        ws.Range("B17").Value2 = "Stopped. See log."
    End If
End Sub

Private Sub ApplyDropdowns(ByRef ws As Worksheet)
    Dim sources As Variant
    sources = GetSourceLabels()
    SetValidationList ws.Range("B12"), sources, "Please select a SourceId."

    SetValidationList ws.Range("B14"), Array("EXACT", "FUZZY"), "Choose EXACT or FUZZY."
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

Private Function GetSourceLabels() As Variant
    Dim rootPath As String
    rootPath = modUtils_GetConfigRoot(New RunSpec)
    Dim labels As Variant
    labels = modConfig_ListSourceDisplayLabels(rootPath)
    If IsEmpty(labels) Then
        GetSourceLabels = Array("")
    Else
        GetSourceLabels = labels
    End If
End Function

Private Function ExtractSourceId(ByVal label As String) As String
    Dim pos As Long
    pos = InStr(label, " - ")
    If pos > 0 Then
        ExtractSourceId = Left$(label, pos - 1)
    Else
        ExtractSourceId = label
    End If
End Function

Private Sub AddButtons(ByRef ws As Worksheet)
    Dim btn As Shape
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name Like "cm_*" Then shp.Delete
    Next shp

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E6").Left, ws.Range("E6").Top, 90, 20)
    btn.Name = "cm_browse_internal"
    btn.TextFrame2.TextRange.Text = "Browse..."
    btn.OnAction = "modLauncher_SelectInternalFile"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E7").Left, ws.Range("E7").Top, 90, 20)
    btn.Name = "cm_load_internal"
    btn.TextFrame2.TextRange.Text = "Load"
    btn.OnAction = "modLauncher_LoadInternal"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E13").Left, ws.Range("E13").Top, 90, 20)
    btn.Name = "cm_browse_external"
    btn.TextFrame2.TextRange.Text = "Browse..."
    btn.OnAction = "modLauncher_SelectExternalFile"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("E17").Left, ws.Range("E17").Top, 90, 22)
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

Private Sub UpdateRunStateCells(ByRef ws As Worksheet, ByRef summary As RunSummary)
    ws.Range("B20").Value2 = summary.RunId
    If summary.ReviewRequired Then
        ws.Range("B21").Value2 = "Yes"
    Else
        ws.Range("B21").Value2 = "No"
    End If
    ws.Range("B22").Value2 = summary.ReviewFlagSummary
End Sub

Private Sub PopulateLastRunState(ByRef ws As Worksheet)
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, "tbl_RunHistory")
    If lo Is Nothing Or lo.DataBodyRange Is Nothing Then Exit Sub

    Dim rowIdx As Long
    rowIdx = lo.DataBodyRange.Rows.Count

    Dim runIdCol As Long
    Dim reviewRequiredCol As Long
    Dim reviewSummaryCol As Long
    runIdCol = GetColumnIndex(lo, "RunId")
    reviewRequiredCol = GetColumnIndex(lo, "ReviewRequired")
    reviewSummaryCol = GetColumnIndex(lo, "ReviewFlagSummary")
    If runIdCol = 0 Then Exit Sub

    ws.Range("B20").Value2 = CStr(lo.DataBodyRange.Cells(rowIdx, runIdCol).Value2)
    If reviewRequiredCol > 0 Then
        If UCase$(Trim$(CStr(lo.DataBodyRange.Cells(rowIdx, reviewRequiredCol).Value2))) = "TRUE" Then
            ws.Range("B21").Value2 = "Yes"
        Else
            ws.Range("B21").Value2 = "No"
        End If
    Else
        ws.Range("B21").Value2 = "No"
    End If
    If reviewSummaryCol > 0 Then
        ws.Range("B22").Value2 = CStr(lo.DataBodyRange.Cells(rowIdx, reviewSummaryCol).Value2)
    End If
End Sub

Private Function GetColumnIndex(ByRef lo As ListObject, ByVal columnName As String) As Long
    Dim i As Long
    For i = 1 To lo.HeaderRowRange.Columns.Count
        If CStr(lo.HeaderRowRange.Cells(1, i).Value2) = columnName Then
            GetColumnIndex = i
            Exit Function
        End If
    Next i
End Function
