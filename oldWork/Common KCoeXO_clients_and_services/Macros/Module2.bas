Attribute VB_Name = "Module2"
Option Explicit

' Central password for sheet protection
' ?? Change this to whatever you want BEFORE deploying to others.
Public Const APP_PWD As String = "ChangeMe123"

' Protect key sheets so users can't edit structure/formulas,
' but macros can still write to them.
Public Sub ProtectCoreSheets()
    Dim ws As Worksheet
    Dim coreSheets As Variant
    Dim i As Long
    
    ' List of sheets you want locked down for users.
    ' Macros will still be able to edit them because of UserInterfaceOnly:=True.
    coreSheets = Array("Results", "Baseline", "Run_History", "Instructions")
    
    For i = LBound(coreSheets) To UBound(coreSheets)
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(coreSheets(i))
        On Error GoTo 0
        
        If Not ws Is Nothing Then
            ' Unprotect first in case protection settings changed
            On Error Resume Next
            ws.Unprotect Password:=APP_PWD
            On Error GoTo 0
            
            ' Re-protect for users, but allow macros to change things
            ws.Protect _
                Password:=APP_PWD, _
                UserInterfaceOnly:=True, _
                AllowFiltering:=True, _
                AllowSorting:=True
        End If
        
        Set ws = Nothing
    Next i
End Sub

' Helper: temporarily unprotect those same sheets (for admin use only)
Public Sub UnprotectCoreSheets()
    Dim ws As Worksheet
    Dim coreSheets As Variant
    Dim i As Long
    
    coreSheets = Array("Results", "Baseline", "Run_History", "Instructions")
    
    For i = LBound(coreSheets) To UBound(coreSheets)
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(coreSheets(i))
        If Not ws Is Nothing Then
            ws.Unprotect Password:=APP_PWD
        End If
        On Error GoTo 0
        Set ws = Nothing
    Next i
End Sub


