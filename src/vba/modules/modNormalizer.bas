Attribute VB_Name = "modNormalizer"
Option Explicit

Public Function modNormalizer_NormalizeCompanyName(ByVal raw As String) As String
    Dim s As String
    s = UCase$(Trim$(raw))
    s = Replace(s, ",", " ")
    s = Replace(s, ".", " ")
    s = Replace(s, "&", " AND ")
    s = modNormalizer_CollapseSpaces(s)
    modNormalizer_NormalizeCompanyName = s
End Function

Public Function modNormalizer_NormalizeAddress(ByVal raw As String) As String
    Dim s As String
    s = UCase$(Trim$(raw))
    s = Replace(s, ".", " ")
    s = Replace(s, ",", " ")
    s = modNormalizer_CollapseSpaces(s)
    modNormalizer_NormalizeAddress = s
End Function

Public Function modNormalizer_NormalizeCity(ByVal raw As String) As String
    modNormalizer_NormalizeCity = modNormalizer_CollapseSpaces(UCase$(Trim$(raw)))
End Function

Public Function modNormalizer_NormalizeState(ByVal raw As String) As String
    modNormalizer_NormalizeState = modNormalizer_CollapseSpaces(UCase$(Trim$(raw)))
End Function

Public Function modNormalizer_ZipTo5(ByVal raw As String) As String
    Dim s As String, i As Long, ch As String
    s = ""
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch >= "0" And ch <= "9" Then s = s & ch
        If Len(s) = 5 Then Exit For
    Next i
    modNormalizer_ZipTo5 = s
End Function

Public Function modNormalizer_MaskTaxId(ByVal raw As String) As String
    Dim digits As String, i As Long, ch As String
    digits = ""
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch >= "0" And ch <= "9" Then digits = digits & ch
    Next i
    If Len(digits) < 4 Then
        modNormalizer_MaskTaxId = ""
    Else
        modNormalizer_MaskTaxId = "XXX-XX-" & Right$(digits, 4)
    End If
End Function

Public Function modNormalizer_TaxIdLast4(ByVal raw As String) As String
    Dim digits As String, i As Long, ch As String
    digits = ""
    For i = 1 To Len(raw)
        ch = Mid$(raw, i, 1)
        If ch >= "0" And ch <= "9" Then digits = digits & ch
    Next i
    If Len(digits) >= 4 Then
        modNormalizer_TaxIdLast4 = Right$(digits, 4)
    Else
        modNormalizer_TaxIdLast4 = ""
    End If
End Function

Private Function modNormalizer_CollapseSpaces(ByVal s As String) As String
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    modNormalizer_CollapseSpaces = s
End Function
