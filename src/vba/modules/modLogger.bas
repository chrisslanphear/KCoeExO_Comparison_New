Attribute VB_Name = "modLogger"
Option Explicit

Public Enum LogLevel
    LogInfo = 1
    LogWarn = 2
    LogError = 3
End Enum

Public Sub modLogger_Log(ByVal level As LogLevel, ByVal component As String, ByVal message As String, Optional ByVal details As String = "", Optional ByVal runId As String = "")
    On Error Resume Next
    modWorkbookContract_EnsureTables
    Dim rowArr(1 To 1, 1 To 6) As Variant
    rowArr(1, 1) = Now
    rowArr(1, 2) = modLogger_LevelText(level)
    rowArr(1, 3) = component
    rowArr(1, 4) = message
    rowArr(1, 5) = details
    rowArr(1, 6) = runId
    modWorkbookContract_AppendRow "tbl_Log", rowArr
End Sub

Public Sub modLogger_HandleError(ByVal errNumber As Long, ByVal errDescription As String, ByVal component As String, Optional ByVal runId As String = "")
    Dim friendly As String
    friendly = "ClientMatcher ran into a problem. Check the log for details."
    MsgBox friendly, vbExclamation, "ClientMatcher"
    modLogger_Log LogError, component, errDescription, CStr(errNumber), runId
End Sub

Private Function modLogger_LevelText(ByVal level As LogLevel) As String
    Select Case level
        Case LogInfo: modLogger_LevelText = "INFO"
        Case LogWarn: modLogger_LevelText = "WARN"
        Case LogError: modLogger_LevelText = "ERROR"
        Case Else: modLogger_LevelText = "INFO"
    End Select
End Function
