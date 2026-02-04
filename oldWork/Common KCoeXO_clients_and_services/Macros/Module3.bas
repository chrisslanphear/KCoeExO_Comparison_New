Attribute VB_Name = "Module3"
Option Explicit

' ========== BASIC TEXT HELPERS ==========
Private Function UpperTrim(ByVal s As String) As String
    UpperTrim = UCase$(Trim$(s))
End Function

Private Function CollapseWhitespace(ByVal s As String) As String
    Dim i As Long, ch As String, prevSpace As Boolean
    s = Trim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = " " Or ch = vbTab Then
            If Not prevSpace Then
                CollapseWhitespace = CollapseWhitespace & " "
                prevSpace = True
            End If
        Else
            CollapseWhitespace = CollapseWhitespace & ch
            prevSpace = False
        End If
    Next i
    CollapseWhitespace = Trim$(CollapseWhitespace)
End Function

Private Function ReplaceAmpersand(ByVal s As String) As String
    ' Convert & to AND (with spaces so tokens don't collide)
    s = Replace(s, "&", " AND ")
    ReplaceAmpersand = CollapseWhitespace(s)
End Function

Private Function StripParentheticals(ByVal s As String) As String
    ' Remove ...(...)... segments (e.g., "(GoalVest Advisory)")
    Dim out As String, i As Long, level As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "(" Then
            level = level + 1
        ElseIf ch = ")" Then
            If level > 0 Then level = level - 1
        ElseIf level = 0 Then
            out = out & ch
        End If
    Next i
    StripParentheticals = CollapseWhitespace(out)
End Function

Private Function StripTrailingDescriptor(ByVal s As String) As String
    ' Remove trailing descriptors after " - " such as "- Corporate", "- Individual"
    Dim pos As Long
    pos = InStr(1, s, " - ")
    If pos > 0 Then s = Left$(s, pos - 1)
    StripTrailingDescriptor = CollapseWhitespace(s)
End Function

Private Function RemoveTrailingLegalSuffixes(ByVal s As String) As String
    ' Remove common suffixes at the end only (INC, LLC, CO, COMPANY, LTD, LP, LLP, PLC, etc.)
    Dim parts() As String, last As Long, tok As String, changed As Boolean
    s = CollapseWhitespace(s)
    parts = Split(s, " ")
    last = UBound(parts)
    Do While last >= 0
        tok = parts(last)
        Select Case tok
            Case "INC", "INC.", "INCORPORATED", _
                 "LLC", "L.L.C.", "PLLC", _
                 "CORP", "CORP.", "CORPORATION", _
                 "COMPANY", "CO", "CO.", _
                 "LTD", "LTD.", _
                 "LP", "LLP", _
                 "PLC", "PLC.", _
                 "PC", "P.C."
                parts(last) = ""
                changed = True
                last = last - 1
            Case Else
                Exit Do
        End Select
    Loop
    If changed Then s = CollapseWhitespace(Join(parts, " "))
    RemoveTrailingLegalSuffixes = s
End Function

Private Function DePunctKeepAlnumSpaces(ByVal s As String) As String
    ' Keep A–Z, 0–9, and spaces; drop other punctuation
    Dim i As Long, ch As String, out As String
    s = Trim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = " " Then
            out = out & ch
        End If
    Next i
    DePunctKeepAlnumSpaces = CollapseWhitespace(out)
End Function

' ========== NAME / HOUSEHOLD NORMALIZATION ==========
Public Function NormalizeCompanyName(ByVal raw As String) As String
    Dim s As String
    s = UpperTrim(raw)
    s = ReplaceAmpersand(s)
    s = StripParentheticals(s)
    s = StripTrailingDescriptor(s)          ' removes " - Corporate", " - Individual", etc.
    s = NormalizeTrustTokens(s)
    s = RemoveTrailingLegalSuffixes(s)      ' removes trailing INC/LLC/etc. if present
    s = DePunctKeepAlnumSpaces(s)           ' remove commas/periods; keep letters/digits/spaces
    NormalizeCompanyName = s
End Function

Private Function NormalizeTrustTokens(ByVal s As String) As String
    ' Normalize common trust tokens to a single form "TRUST 1", "TRUST 2", etc.
    s = Replace(s, " TR NO ", " TRUST ")
    s = Replace(s, " TRUST NO ", " TRUST ")
    s = Replace(s, " TRUST #", " TRUST ")
    s = Replace(s, " TTEE ", " TRUSTEE ")  ' optional
    NormalizeTrustTokens = CollapseWhitespace(s)
End Function

Public Function NormalizeHouseholdName(ByVal raw As String) As String
    ' For person/household rows: drop middle initials, commas, etc.
    Dim s As String, parts() As String, out As String, i As Long
    s = NormalizeCompanyName(raw)           ' reuse same pipeline first
    parts = Split(s, " ")
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) = 1 Then
            ' Drop single-letter middle initials
        Else
            out = out & parts(i) & " "
        End If
    Next i
    NormalizeHouseholdName = CollapseWhitespace(out)
End Function

' ========== ADDRESS NORMALIZATION ==========
Private Function NormalizePOBox(ByVal s As String) As String
    ' Normalize common PO Box variants to "PO BOX"
    s = Replace(s, "P.O. BOX", "PO BOX")
    s = Replace(s, "P O BOX", "PO BOX")
    s = Replace(s, "P.O BOX", "PO BOX")
    s = Replace(s, "PO. BOX", "PO BOX")
    s = Replace(s, "POBOX", "PO BOX")
    s = Replace(s, "P.O.BOX", "PO BOX")
    NormalizePOBox = s
End Function

Private Function RemoveAttn(ByVal s As String) As String
    ' Remove "ATTN:" or "ATTENTION:" blocks anywhere in the address
    Dim pos As Long
    s = Replace(s, "ATTENTION:", "ATTN:")
    pos = InStr(1, s, "ATTN:")
    If pos > 0 Then
        ' Remove "ATTN: ..." up to next comma or end of string
        Dim beforePart As String, afterPart As String, commaPos As Long
        beforePart = Trim$(Left$(s, pos - 1))
        commaPos = InStr(pos, s, ",")
        If commaPos > 0 Then
            afterPart = Mid$(s, commaPos + 1)
        Else
            afterPart = ""
        End If
        s = CollapseWhitespace(beforePart & " " & afterPart)
    End If
    RemoveAttn = s
End Function

Public Function NormalizeAddress(ByVal raw As String) As String
    Dim s As String
    s = UpperTrim(raw)
    s = ReplaceAmpersand(s)
    s = NormalizePOBox(s)
    s = RemoveAttn(s)
    s = DePunctKeepAlnumSpaces(s)   ' keep A–Z, 0–9, spaces
    NormalizeAddress = s
End Function

' ========== ZIP NORMALIZATION ==========
Public Function ZipTo5(ByVal v As Variant) As String
    Dim s As String
    s = Trim$(CStr(v))
    s = Replace(s, " ", "")          ' optional hardening
    s = Replace(s, "-", "")
    If Len(s) >= 5 Then
        ZipTo5 = Left$(s, 5)
    Else
        ZipTo5 = s
    End If
End Function

' ========== KEYS ==========
Public Function BuildNameKey(ByVal nameOrHousehold As String) As String
    ' Use company/household normalization to build name key
    BuildNameKey = NormalizeCompanyName(nameOrHousehold)
End Function

Public Function BuildAddrKey(ByVal address As String, ByVal zipVal As Variant) As String
    BuildAddrKey = NormalizeAddress(address) & "|" & ZipTo5(zipVal)
End Function

Public Function BuildCombinedKey(ByVal nameOrHousehold As String, _
                                 ByVal address As String, _
                                 ByVal zipVal As Variant) As String
    BuildCombinedKey = BuildNameKey(nameOrHousehold) & "|" & BuildAddrKey(address, zipVal)
End Function

' ---------- SIMPLE LEVENSHTEIN & SIMILARITY ----------
Private Function Min3(a As Long, b As Long, c As Long) As Long
    If a < b Then
        If a < c Then Min3 = a Else Min3 = c
    Else
        If b < c Then Min3 = b Else Min3 = c
    End If
End Function

Public Function LevenshteinDistance(ByVal s As String, ByVal t As String) As Long
    Dim d() As Long, i As Long, j As Long
    Dim n As Long, m As Long, cost As Long

    n = Len(s): m = Len(t)
    If n = 0 Then LevenshteinDistance = m: Exit Function
    If m = 0 Then LevenshteinDistance = n: Exit Function

    ReDim d(0 To n, 0 To m)
    For i = 0 To n: d(i, 0) = i: Next i
    For j = 0 To m: d(0, j) = j: Next j

    For i = 1 To n
        For j = 1 To m
            If Mid$(s, i, 1) = Mid$(t, j, 1) Then cost = 0 Else cost = 1
            d(i, j) = Min3(d(i - 1, j) + 1, d(i, j - 1) + 1, d(i - 1, j - 1) + cost)
        Next j
    Next i
    LevenshteinDistance = d(n, m)
End Function

Public Function SimilarityRatio(ByVal a As String, ByVal b As String) As Double
    Dim la As Long, lb As Long, dist As Long, denom As Long
    a = CollapseWhitespace(DePunctKeepAlnumSpaces(UpperTrim(a)))
    b = CollapseWhitespace(DePunctKeepAlnumSpaces(UpperTrim(b)))

    la = Len(a): lb = Len(b)
    If la = 0 And lb = 0 Then SimilarityRatio = 1: Exit Function
    dist = LevenshteinDistance(a, b)
    denom = la + lb
    If denom = 0 Then
        SimilarityRatio = 0
    Else
        SimilarityRatio = 1 - (2# * dist / denom)    ' 0..1
    End If
End Function

Public Function FuzzyEqual(ByVal a As String, ByVal b As String, Optional ByVal threshold As Double = 0.85) As Boolean
    FuzzyEqual = (SimilarityRatio(a, b) >= threshold)
End Function

