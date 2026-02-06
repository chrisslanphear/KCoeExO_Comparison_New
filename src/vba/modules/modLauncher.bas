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

    ws.Range("A4").Value2 = "Internal File"
    ws.Range("A5").Value2 = "Internal Table"
    ws.Range("A6").Value2 = "External Source"
    ws.Range("A7").Value2 = "External File"
    ws.Range("A8").Value2 = "Mode"

    ws.Range("B4").Value2 = ""
    ws.Range("B5").Value2 = ""
    ws.Range("B6").Value2 = ""
    ws.Range("B7").Value2 = ""
    ws.Range("B8").Value2 = "EXACT"

    ws.Range("D4").Value2 = "Browse..."
    ws.Range("D5").Value2 = "Load"
    ws.Range("D7").Value2 = "Browse..."
    ws.Range("D9").Value2 = "Run"

    ws.Range("A10").Value2 = "Status"
    ws.Range("B10").Value2 = "Ready"

    ws.Columns("A:D").ColumnWidth = 28
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A2").Font.Italic = True
    ws.Range("A4:A8").Font.Bold = True
    ws.Range("A10").Font.Bold = True

    ApplyDropdowns ws
    AddButtons ws
End Sub

Public Sub modLauncher_SelectInternalFile()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select internal file (CSV or XLSX)"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub
    ActiveWorkbook.Worksheets(LAUNCHER_SHEET).Range("B4").Value2 = fd.SelectedItems(1)
End Sub

Public Sub modLauncher_SelectExternalFile()
    Dim fd As FileDialog
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    fd.Title = "Select external file (CSV or XLSX)"
    fd.AllowMultiSelect = False
    If fd.Show <> -1 Then Exit Sub
    ActiveWorkbook.Worksheets(LAUNCHER_SHEET).Range("B7").Value2 = fd.SelectedItems(1)
End Sub

Public Sub modLauncher_LoadInternal()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)

    Dim filePath As String
    filePath = Trim$(CStr(ws.Range("B4").Value2))
    Dim configRoot As String
    configRoot = modUtils_GetConfigRoot(New RunSpec)

    Dim tableName As String, fileName As String, userMsg As String
    Dim fileTs As Date
    ws.Range("B10").Value2 = "Loading internal data..."
    If modInternalImport_LoadInternalFile(filePath, configRoot, tableName, fileName, fileTs, userMsg) Then
        ws.Range("B5").Value2 = tableName
        ws.Range("B10").Value2 = "Internal data loaded: " & fileName
    Else
        ws.Range("B10").Value2 = "Internal load failed."
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        modLogger_Log LogWarn, "InternalImport", userMsg, "File=" & filePath
    End If
End Sub

Public Sub modLauncher_Run()
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Worksheets(LAUNCHER_SHEET)

    Dim spec As RunSpec
    Set spec = New RunSpec
    spec.InternalTableName = Trim$(CStr(ws.Range("B5").Value2))
    spec.InternalFilePath = Trim$(CStr(ws.Range("B4").Value2))
    If Len(spec.InternalFilePath) > 0 Then spec.InternalFileTimestamp = FileDateTime(spec.InternalFilePath)
    spec.ExternalSourceId = Trim$(CStr(ws.Range("B6").Value2))
    spec.ExternalFilePath = Trim$(CStr(ws.Range("B7").Value2))
    spec.Mode = Trim$(CStr(ws.Range("B8").Value2))

    If Len(spec.InternalTableName) = 0 Then
        MsgBox "Please load internal data before running.", vbExclamation, "ClientMatcher"
        Exit Sub
    End If

    ws.Range("B10").Value2 = "Running..."
    Dim summary As RunSummary
    Set summary = RunAndWriteOutputs(spec)
    If Len(summary.RunId) > 0 Then
        ws.Range("B10").Value2 = "Complete: " & summary.RunId
    Else
        ws.Range("B10").Value2 = "Stopped. See log."
    End If
End Sub

Private Sub ApplyDropdowns(ByRef ws As Worksheet)
    Dim sources As Variant
    sources = GetSourceIds()
    SetValidationList ws.Range("B6"), sources, "Please select a SourceId."

    SetValidationList ws.Range("B8"), Array("EXACT", "FUZZY"), "Choose EXACT or FUZZY."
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

Private Sub AddButtons(ByRef ws As Worksheet)
    Dim btn As Shape
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Name Like "cm_*" Then shp.Delete
    Next shp

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D4").Left, ws.Range("D4").Top, 90, 22)
    btn.Name = "cm_browse_internal"
    btn.TextFrame2.TextRange.Text = "Browse..."
    btn.OnAction = "modLauncher_SelectInternalFile"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D5").Left, ws.Range("D5").Top, 90, 22)
    btn.Name = "cm_load_internal"
    btn.TextFrame2.TextRange.Text = "Load"
    btn.OnAction = "modLauncher_LoadInternal"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D7").Left, ws.Range("D7").Top, 90, 22)
    btn.Name = "cm_browse_external"
    btn.TextFrame2.TextRange.Text = "Browse..."
    btn.OnAction = "modLauncher_SelectExternalFile"

    Set btn = ws.Shapes.AddShape(msoShapeRoundedRectangle, ws.Range("D9").Left, ws.Range("D9").Top, 90, 26)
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
