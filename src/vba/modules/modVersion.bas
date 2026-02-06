Attribute VB_Name = "modVersion"
Option Explicit

Public Const CLIENTMATCHER_VERSION As String = "0.3.0"

Public Function modVersion_GetVersionLabel() As String
    modVersion_GetVersionLabel = "Version " & CLIENTMATCHER_VERSION
End Function
