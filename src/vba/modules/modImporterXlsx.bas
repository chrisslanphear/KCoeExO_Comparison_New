Attribute VB_Name = "modImporterXlsx"
Option Explicit

Public Function modImporterXlsx_Load(ByVal filePath As String, ByVal sheetSelector As String, ByVal sheetName As String) As Variant
    Dim wb As Workbook, ws As Worksheet
    Dim data As Variant
    Application.ScreenUpdating = False
    Set wb = Workbooks.Open(filePath, ReadOnly:=True)
    If sheetSelector = "BY_NAME" And Len(sheetName) > 0 Then
        Set ws = wb.Worksheets(sheetName)
    Else
        Set ws = wb.Worksheets(1)
    End If
    data = ws.UsedRange.Value2
    wb.Close False
    Application.ScreenUpdating = True
    modImporterXlsx_Load = data
End Function
