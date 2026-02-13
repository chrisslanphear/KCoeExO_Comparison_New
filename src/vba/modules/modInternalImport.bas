Attribute VB_Name = "modInternalImport"
Option Explicit

Private Const INTERNAL_SHEET As String = "ClientMatcher_Internal"
Private Const INTERNAL_TABLE As String = "tbl_InternalImported"

Public Function modInternalImport_LoadInternalFile(ByVal filePath As String, ByVal configRoot As String, ByRef internalTableName As String, ByRef internalFileName As String, ByRef internalFileTimestamp As Date, ByRef userMsg As String) As Boolean
    userMsg = ""
    If Len(Trim$(filePath)) = 0 Then
        userMsg = "Please select an internal file."
        Exit Function
    End If
    If Dir(filePath) = "" Then
        userMsg = "Internal file not found. Please choose a valid file."
        Exit Function
    End If

    Dim ext As String
    ext = LCase$(Right$(filePath, 5))

    Dim data As Variant
    If Right$(filePath, 4) = ".csv" Then
        data = modImporterCsv_Load(filePath, "AUTO", 10, "AUTO", "", "InternalImport")
    ElseIf ext = ".xlsx" Then
        data = modImporterXlsx_Load(filePath, "FIRST", "")
    Else
        userMsg = "Internal file must be CSV or XLSX."
        Exit Function
    End If

    Dim globalSynonyms As Object
    Set globalSynonyms = modConfig_LoadHeaderSynonyms(configRoot)

    Dim headerRow As Long
    headerRow = modImportCommon_FindHeaderRow(data, 10, globalSynonyms)

    Dim headers As Variant
    headers = Application.Index(data, headerRow, 0)

    Dim headerMap As Object
    Set headerMap = modImportCommon_BuildHeaderMap(headers, globalSynonyms, CreateObject("Scripting.Dictionary"))

    Dim missing As String
    If Not modValidation_CheckInternalRequiredStrict(headerMap, missing) Then
        userMsg = "Internal file is missing required columns: " & missing
        Exit Function
    End If

    Dim body As Variant
    body = SliceData(data, headerRow + 1)

    Dim outHeaders As Variant
    outHeaders = Array("ClientName", "Address1", "City", "State", "Zip", "RecordId")
    Dim rowCount As Long, colCount As Long, r As Long
    rowCount = UBound(body, 1)
    colCount = UBound(outHeaders) + 1

    Dim outData() As Variant
    ReDim outData(1 To rowCount, 1 To colCount)
    For r = 1 To rowCount
        outData(r, 1) = GetValueByHeader(body, r, headerMap, "CLIENTNAME", "")
        outData(r, 2) = GetValueByHeader(body, r, headerMap, "ADDRESS1", "")
        outData(r, 3) = GetValueByHeader(body, r, headerMap, "CITY", "")
        outData(r, 4) = GetValueByHeader(body, r, headerMap, "STATE", "")
        outData(r, 5) = GetValueByHeader(body, r, headerMap, "ZIP", "")
        outData(r, 6) = GetValueByHeader(body, r, headerMap, "RECORDID", CStr(r))
    Next r

    WriteInternalTable outHeaders, outData

    internalTableName = INTERNAL_TABLE
    internalFileName = modUtils_FileNameFromPath(filePath)
    internalFileTimestamp = FileDateTime(filePath)
    modInternalImport_LoadInternalFile = True
End Function

Private Sub WriteInternalTable(ByVal headers As Variant, ByRef data As Variant)
    Dim ws As Worksheet
    If Not SheetExists(INTERNAL_SHEET) Then
        Set ws = ActiveWorkbook.Worksheets.Add(After:=ActiveWorkbook.Worksheets(ActiveWorkbook.Worksheets.Count))
        ws.Name = INTERNAL_SHEET
    Else
        Set ws = ActiveWorkbook.Worksheets(INTERNAL_SHEET)
        ws.Cells.Clear
    End If

    ws.Range("A1").Resize(1, UBound(headers) + 1).Value2 = headers
    ws.Range("A2").Resize(UBound(data, 1), UBound(data, 2)).Value2 = data

    Dim lo As ListObject
    For Each lo In ws.ListObjects
        If lo.Name = INTERNAL_TABLE Then
            lo.Delete
            Exit For
        End If
    Next lo
    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").Resize(UBound(data, 1) + 1, UBound(data, 2)), , xlYes)
    lo.Name = INTERNAL_TABLE
End Sub

Private Function SliceData(ByRef data As Variant, ByVal startRow As Long) As Variant
    Dim rowCount As Long, colCount As Long
    rowCount = UBound(data, 1) - startRow + 1
    If rowCount <= 0 Then Err.Raise 5, , "No data rows found after header."
    colCount = UBound(data, 2)
    Dim arr() As Variant
    Dim r As Long, c As Long
    ReDim arr(1 To rowCount, 1 To colCount)
    For r = 1 To rowCount
        For c = 1 To colCount
            arr(r, c) = data(startRow + r - 1, c)
        Next c
    Next r
    SliceData = arr
End Function

Private Function GetValueByHeader(ByRef data As Variant, ByVal rowIdx As Long, ByRef headerMap As Object, ByVal canonical As String, Optional ByVal defaultValue As String = "") As String
    If headerMap.Exists(canonical) Then
        GetValueByHeader = modUtils_SafeString(data(rowIdx, headerMap(canonical)))
    Else
        GetValueByHeader = defaultValue
    End If
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    For Each ws In ActiveWorkbook.Worksheets
        If ws.Name = sheetName Then
            SheetExists = True
            Exit Function
        End If
    Next ws
End Function
