Attribute VB_Name = "modMatcher"
Option Explicit

Private Const THRESHOLD_FUZZY As Double = 0.85

Public Function modMatcher_Match(ByRef internalRecords() As ClientRecord, ByRef externalRecords() As ClientRecord, ByVal mode As String, ByRef summary As RunSummary) As MatchResult()
    Dim results As Collection
    Set results = New Collection

    Dim combinedIndex As Object, nameZipIndex As Object, nameStateIndex As Object, blockIndex As Object
    Set combinedIndex = BuildIndex(externalRecords, "COMBINED")
    Set nameZipIndex = BuildIndex(externalRecords, "NAMEZIP")
    Set nameStateIndex = BuildIndex(externalRecords, "NAMESTATE")
    Set blockIndex = BuildIndex(externalRecords, "BLOCK")

    Dim i As Long
    For i = LBound(internalRecords) To UBound(internalRecords)
        Dim mr As MatchResult
        Set mr = New MatchResult
        mr.InternalSourceId = internalRecords(i).SourceId
        mr.InternalRecordId = internalRecords(i).RecordId
        mr.InternalStableRowKey = internalRecords(i).StableRowKey

        Dim matched As Boolean
        matched = TryExactMatch(internalRecords(i), externalRecords, combinedIndex, "EXACT_COMBINEDKEY", mr, summary)
        If Not matched Then matched = TryExactMatch(internalRecords(i), externalRecords, nameZipIndex, "EXACT_NAME_ZIP", mr, summary, True)
        If Not matched Then matched = TryExactMatch(internalRecords(i), externalRecords, nameStateIndex, "EXACT_NAME_STATE", mr, summary, True)

        If Not matched And UCase$(mode) = "FUZZY" Then
            matched = TryFuzzyMatch(internalRecords(i), externalRecords, blockIndex, mr, summary)
        End If

        If Not matched Then
            mr.MatchReason = "NO_MATCH"
            summary.NoMatchCount = summary.NoMatchCount + 1
        End If

        results.Add mr
    Next i

    modMatcher_Match = CollectionToMatchResultArray(results)
End Function

Private Function TryExactMatch(ByRef internalRecord As ClientRecord, ByRef externalRecords() As ClientRecord, ByRef index As Object, ByVal reason As String, ByRef mr As MatchResult, ByRef summary As RunSummary, Optional ByVal isSecondary As Boolean = False) As Boolean
    Dim key As String
    If reason = "EXACT_COMBINEDKEY" Then key = internalRecord.CombinedKey
    If reason = "EXACT_NAME_ZIP" Then key = internalRecord.NameKey & "|" & internalRecord.Zip5
    If reason = "EXACT_NAME_STATE" Then key = internalRecord.NameKey & "|" & internalRecord.StateNorm

    If Len(key) = 0 Then Exit Function
    If Not index.Exists(key) Then Exit Function

    Dim candidates As Collection
    Set candidates = index(key)
    If candidates.Count = 1 Then
        Dim idx As Long
        idx = candidates(1)
        mr.ExternalSourceId = externalRecords(idx).SourceId
        mr.ExternalRecordId = externalRecords(idx).RecordId
        mr.ExternalStableRowKey = externalRecords(idx).StableRowKey
        mr.MatchReason = reason
        mr.MatchScore = 1#
        mr.KeysUsed = key
        mr.IsPrimaryMatch = True
        summary.MatchedCount = summary.MatchedCount + 1
        TryExactMatch = True
    Else
        mr.MatchReason = "AMBIGUOUS_MULTIPLE_CANDIDATES"
        mr.MatchScore = 0.5
        mr.KeysUsed = key
        mr.Notes = "Multiple candidates for exact key"
        mr.IsPrimaryMatch = False
        summary.AmbiguousCount = summary.AmbiguousCount + 1
        TryExactMatch = True
    End If
End Function

Private Function TryFuzzyMatch(ByRef internalRecord As ClientRecord, ByRef externalRecords() As ClientRecord, ByRef blockIndex As Object, ByRef mr As MatchResult, ByRef summary As RunSummary) As Boolean
    Dim blockKey As String
    If Len(internalRecord.Zip5) > 0 Then
        blockKey = "Z|" & internalRecord.Zip5
    ElseIf Len(internalRecord.StateNorm) > 0 Then
        blockKey = "S|" & internalRecord.StateNorm
    Else
        blockKey = "N|" & Left$(internalRecord.NameKey, 3)
    End If

    If Not blockIndex.Exists(blockKey) Then Exit Function
    Dim candidates As Collection
    Set candidates = blockIndex(blockKey)

    Dim bestIdx As Long, bestScore As Double, i As Long
    bestScore = 0#
    For i = 1 To candidates.Count
        Dim idx As Long
        idx = candidates(i)
        Dim nameScore As Double, addrScore As Double, score As Double
        nameScore = Similarity(internalRecord.ClientNameNorm, externalRecords(idx).ClientNameNorm)
        addrScore = Similarity(internalRecord.Address1Norm, externalRecords(idx).Address1Norm)
        score = (nameScore + addrScore) / 2
        If score > bestScore Then
            bestScore = score
            bestIdx = idx
        End If
    Next i

    If bestScore >= THRESHOLD_FUZZY Then
        mr.ExternalSourceId = externalRecords(bestIdx).SourceId
        mr.ExternalRecordId = externalRecords(bestIdx).RecordId
        mr.ExternalStableRowKey = externalRecords(bestIdx).StableRowKey
        mr.MatchReason = "FUZZY_BLOCKED_NAME_ADDR"
        mr.MatchScore = bestScore
        mr.KeysUsed = blockKey
        mr.IsPrimaryMatch = True
        summary.MatchedCount = summary.MatchedCount + 1

        If Len(internalRecord.TaxIdLast4) > 0 And internalRecord.TaxIdLast4 = externalRecords(bestIdx).TaxIdLast4 Then
            mr.MatchReason = "WEAK_TAXID_LAST4_PLUS_NAME"
            mr.Notes = "TaxId last4 used as tie-breaker"
        End If
        TryFuzzyMatch = True
    End If
End Function

Private Function BuildIndex(ByRef records() As ClientRecord, ByVal indexType As String) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    Dim i As Long
    For i = LBound(records) To UBound(records)
        Dim key As String
        Select Case indexType
            Case "COMBINED": key = records(i).CombinedKey
            Case "NAMEZIP": key = records(i).NameKey & "|" & records(i).Zip5
            Case "NAMESTATE": key = records(i).NameKey & "|" & records(i).StateNorm
            Case "BLOCK"
                If Len(records(i).Zip5) > 0 Then
                    key = "Z|" & records(i).Zip5
                ElseIf Len(records(i).StateNorm) > 0 Then
                    key = "S|" & records(i).StateNorm
                Else
                    key = "N|" & Left$(records(i).NameKey, 3)
                End If
        End Select
        If Len(key) > 0 Then
            If Not dict.Exists(key) Then Set dict(key) = New Collection
            dict(key).Add i
        End If
    Next i
    Set BuildIndex = dict
End Function

Private Function Similarity(ByVal a As String, ByVal b As String) As Double
    Dim dist As Long
    If Len(a) = 0 And Len(b) = 0 Then
        Similarity = 1#
        Exit Function
    End If
    dist = LevenshteinDistance(a, b)
    Similarity = 1# - (dist / Application.WorksheetFunction.Max(Len(a), Len(b)))
End Function

Private Function LevenshteinDistance(ByVal s As String, ByVal t As String) As Long
    Dim d() As Long
    Dim i As Long, j As Long, cost As Long
    Dim n As Long, m As Long
    n = Len(s)
    m = Len(t)
    ReDim d(0 To n, 0 To m)
    For i = 0 To n: d(i, 0) = i: Next i
    For j = 0 To m: d(0, j) = j: Next j
    For i = 1 To n
        For j = 1 To m
            If Mid$(s, i, 1) = Mid$(t, j, 1) Then cost = 0 Else cost = 1
            d(i, j) = Application.WorksheetFunction.Min( _
                d(i - 1, j) + 1, _
                d(i, j - 1) + 1, _
                d(i - 1, j - 1) + cost)
        Next j
    Next i
    LevenshteinDistance = d(n, m)
End Function

Private Function CollectionToMatchResultArray(ByVal col As Collection) As MatchResult()
    Dim arr() As MatchResult
    Dim i As Long
    ReDim arr(1 To col.Count)
    For i = 1 To col.Count
        Set arr(i) = col(i)
    Next i
    CollectionToMatchResultArray = arr
End Function
