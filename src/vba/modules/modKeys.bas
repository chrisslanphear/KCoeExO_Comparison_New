Attribute VB_Name = "modKeys"
Option Explicit

Public Function modKeys_BuildNameKey(ByVal nameNorm As String) As String
    modKeys_BuildNameKey = Replace(nameNorm, " ", "")
End Function

Public Function modKeys_BuildAddrKey(ByVal addrNorm As String, ByVal cityNorm As String, ByVal stateNorm As String, ByVal zip5 As String) As String
    Dim s As String
    s = Replace(addrNorm, " ", "")
    s = s & "|" & Replace(cityNorm, " ", "")
    s = s & "|" & Replace(stateNorm, " ", "")
    s = s & "|" & zip5
    modKeys_BuildAddrKey = s
End Function

Public Function modKeys_BuildCombinedKey(ByVal nameKey As String, ByVal addrKey As String, ByVal zip5 As String) As String
    modKeys_BuildCombinedKey = nameKey & "||" & addrKey & "||" & zip5
End Function
