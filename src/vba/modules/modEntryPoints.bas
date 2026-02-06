Attribute VB_Name = "modEntryPoints"
Option Explicit

Public Sub LaunchClientMatcher()
    On Error GoTo HandleError
    modLauncher_Show
    Exit Sub
HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Launch"
End Sub

Public Sub InitializeWorkbook()
    On Error GoTo HandleError
    modWorkbookContract_EnsureTables
    modLauncher_BuildSheet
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
