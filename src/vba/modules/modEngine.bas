Attribute VB_Name = "modEngine"
Option Explicit

Public Function RunAndWriteOutputs(ByVal runSpec As RunSpec) As RunSummary
    Dim summary As RunSummary
    Set summary = New RunSummary
    summary.RunTimestamp = Now
    Dim runLogId As String
    runLogId = modUtils_NewRunId()
    summary.RunId = runLogId
    Dim startTime As Double
    startTime = Timer

    On Error GoTo HandleError

    If Len(Trim$(runSpec.Mode)) = 0 Then runSpec.Mode = "EXACT"

    Dim userMsg As String
    If Not modValidation_ValidateRunSpec(runSpec, userMsg) Then
        modLogger_Log LogWarn, "Validation", userMsg, "RunSpec", runLogId
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        summary.RunId = ""
        Set RunAndWriteOutputs = summary
        Exit Function
    End If

    Dim configRoot As String
    configRoot = modUtils_GetConfigRoot(runSpec)

    If Dir(configRoot & "\header_synonyms.json") = "" Then
        userMsg = "Config folder not found next to the workbook. Please place the 'config' folder beside the workbook and try again."
        modLogger_Log LogWarn, "Validation", userMsg, "ConfigRoot=" & configRoot, runLogId
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        summary.RunId = ""
        Set RunAndWriteOutputs = summary
        Exit Function
    End If

    If Dir(configRoot & "\sources\" & runSpec.ExternalSourceId & ".json") = "" Then
        userMsg = "Source config not found for " & runSpec.ExternalSourceId & ". Please check the config/sources folder."
        modLogger_Log LogWarn, "Validation", userMsg, "SourceId=" & runSpec.ExternalSourceId, runLogId
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        summary.RunId = ""
        Set RunAndWriteOutputs = summary
        Exit Function
    End If

    Dim globalSynonyms As Object
    Set globalSynonyms = modConfig_LoadHeaderSynonyms(configRoot)

    Dim sourceConfig As Object
    Set sourceConfig = modConfig_LoadSourceConfig(configRoot, runSpec.ExternalSourceId)

    Dim externalData As Variant
    externalData = LoadExternalData(runSpec, sourceConfig, runLogId)

    Dim reviewFlags As Collection
    Set reviewFlags = New Collection

    Dim internalRecords() As ClientRecord
    Dim internalHeaderMap As Object
    internalRecords = LoadInternalRecords(runSpec.InternalTableName, globalSynonyms, internalHeaderMap, runLogId, reviewFlags)

    Dim externalRecords() As ClientRecord
    Dim externalHeaderRow As Long
    Dim externalHeaderMap As Object
    Set externalHeaderMap = BuildHeaderMapForData(externalData, sourceConfig, globalSynonyms, externalHeaderRow)

    Dim missingRequired As String
    If Not modValidation_CheckRequiredExternalFields(externalHeaderMap, sourceConfig, missingRequired) Then
        userMsg = "The external file is missing required columns: " & missingRequired & vbCrLf & _
                  "Please update the file or the source config and try again."
        modLogger_Log LogWarn, "Validation", userMsg, "SourceId=" & runSpec.ExternalSourceId, runLogId
        MsgBox userMsg, vbExclamation, "ClientMatcher"
        summary.RunId = ""
        Set RunAndWriteOutputs = summary
        Exit Function
    End If

    externalRecords = BuildRecordsFromDataWithMap(externalData, sourceConfig, externalHeaderMap, externalHeaderRow, runSpec.ExternalSourceId, "EXTERNAL", runLogId, reviewFlags)

    summary.InternalTableName = runSpec.InternalTableName
    summary.InternalFileName = modUtils_FileNameFromPath(runSpec.InternalFilePath)
    If runSpec.InternalFileTimestamp <> 0 Then summary.InternalFileTimestamp = runSpec.InternalFileTimestamp
    summary.ExternalSourceId = runSpec.ExternalSourceId
    summary.ExternalFileName = modUtils_FileNameFromPath(runSpec.ExternalFilePath)
    summary.InternalCount = UBound(internalRecords) - LBound(internalRecords) + 1
    summary.ExternalCount = UBound(externalRecords) - LBound(externalRecords) + 1
    summary.Mode = runSpec.Mode

    Dim results() As MatchResult
    results = modMatcher_Match(internalRecords, externalRecords, runSpec.Mode, summary)

    PopulateReviewFields summary, reviewFlags
    summary.DurationSeconds = Round(Timer - startTime, 2)

    Dim store As RunStoreWorkbook
    Set store = New RunStoreWorkbook
    summary.RunId = store.AppendRun(summary)
    store.AppendMatchResults summary.RunId, results, internalRecords, externalRecords
    store.UpsertBaseline BuildBaselineItems(results, internalRecords, summary)

    Set RunAndWriteOutputs = summary
    Exit Function

HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Engine", runLogId
    summary.RunId = ""
    Set RunAndWriteOutputs = summary
End Function

Private Function LoadExternalData(ByVal runSpec As RunSpec, ByRef sourceConfig As Object, ByVal runId As String) As Variant
    Dim fileSpec As Object
    Set fileSpec = modConfig_GetObject(sourceConfig, "FileSpec")

    Dim fileType As String
    fileType = UCase$(modConfig_GetString(fileSpec, "FileType"))

    If fileType = "CSV" Then
        Dim headerRowSetting As Variant, headerSearchMax As Long, delim As String
        headerRowSetting = modConfig_GetValue(fileSpec, "HeaderRow", "AUTO")
        headerSearchMax = CLng(modConfig_GetValue(fileSpec, "HeaderSearchMaxRows", 10))
        delim = UCase$(modConfig_GetString(modConfig_GetObject(fileSpec, "CSV"), "Delimiter", "AUTO"))
        LoadExternalData = modImporterCsv_Load(runSpec.ExternalFilePath, headerRowSetting, headerSearchMax, delim, runId, "ExternalImport")
    Else
        Dim xlsxSpec As Object
        Set xlsxSpec = modConfig_GetObject(fileSpec, "XLSX")
        Dim sheetSelector As String, sheetName As String
        sheetSelector = UCase$(modConfig_GetString(xlsxSpec, "SheetSelector", "FIRST"))
        sheetName = modConfig_GetString(xlsxSpec, "SheetName", "")
        LoadExternalData = modImporterXlsx_Load(runSpec.ExternalFilePath, sheetSelector, sheetName)
    End If
End Function

Private Function LoadInternalRecords(ByVal tableName As String, ByRef globalSynonyms As Object, ByRef headerMap As Object, ByVal runId As String, ByRef reviewFlags As Collection) As ClientRecord()
    Dim lo As ListObject
    Set lo = modUtils_GetListObject(ActiveWorkbook, tableName)
    If lo Is Nothing Then Err.Raise 5, , "Internal table not found: " & tableName
    Dim data As Variant
    If lo.DataBodyRange Is Nothing Then Err.Raise 5, , "Internal table has no rows: " & tableName
    data = lo.DataBodyRange.Value2

    Dim headers As Variant
    headers = lo.HeaderRowRange.Value2

    Set headerMap = modImportCommon_BuildHeaderMap(headers, globalSynonyms, CreateObject("Scripting.Dictionary"))
    Dim warnings As Collection
    Set warnings = New Collection
    modValidation_CheckInternalWarnings headerMap, warnings
    If warnings.Count > 0 Then
        Dim i As Long
        For i = 1 To warnings.Count
            modLogger_Log LogWarn, "Validation", CStr(warnings(i)), "InternalTable=" & tableName, runId
        Next i
    End If

    LoadInternalRecords = BuildRecordsFromTableData(data, headerMap, "INTERNAL", "INTERNAL", runId, reviewFlags)
End Function

Private Function BuildHeaderMapForData(ByRef data As Variant, ByRef sourceConfig As Object, ByRef globalSynonyms As Object, ByRef headerRow As Long) As Object
    Dim headerRowSetting As Variant
    Dim headerSearchMax As Long
    Dim fileSpec As Object
    Set fileSpec = modConfig_GetObject(sourceConfig, "FileSpec")
    headerRowSetting = modConfig_GetValue(fileSpec, "HeaderRow", "AUTO")
    headerSearchMax = CLng(modConfig_GetValue(fileSpec, "HeaderSearchMaxRows", 10))

    Dim sourceSynonyms As Object
    Set sourceSynonyms = BuildSourceSynonyms(sourceConfig)

    If CStr(headerRowSetting) = "AUTO" Then
        headerRow = modImportCommon_FindHeaderRow(data, headerSearchMax, MergeSynonyms(globalSynonyms, sourceSynonyms))
    Else
        headerRow = CLng(headerRowSetting)
    End If

    Dim headers As Variant
    headers = Application.Index(data, headerRow, 0)

    Dim headerMap As Object
    Set headerMap = modImportCommon_BuildHeaderMap(headers, globalSynonyms, sourceSynonyms)
    Set BuildHeaderMapForData = headerMap
End Function

Private Function BuildRecordsFromDataWithMap(ByRef data As Variant, ByRef sourceConfig As Object, ByRef headerMap As Object, ByVal headerRow As Long, ByVal sourceId As String, ByVal sourceType As String, ByVal runId As String, ByRef reviewFlags As Collection) As ClientRecord()
    Dim records() As ClientRecord
    Dim body As Variant
    body = SliceData(data, headerRow + 1)
    records = BuildRecordsFromTableData(body, headerMap, sourceId, sourceType, runId, reviewFlags)

    ApplyFieldOverrides records, sourceConfig
    BuildRecordsFromDataWithMap = records
End Function

Private Function BuildRecordsFromTableData(ByRef data As Variant, ByRef headerMap As Object, ByVal sourceId As String, ByVal sourceType As String, ByVal runId As String, ByRef reviewFlags As Collection) As ClientRecord()
    Dim rowCount As Long, i As Long
    rowCount = UBound(data, 1)
    Dim records() As ClientRecord
    Dim stableKeyIndex As Object
    Dim sourceRecordFingerprintIndex As Object
    Set stableKeyIndex = CreateObject("Scripting.Dictionary")
    Set sourceRecordFingerprintIndex = CreateObject("Scripting.Dictionary")
    ReDim records(1 To rowCount) As ClientRecord

    For i = 1 To rowCount
        Dim rec As ClientRecord
        Set rec = New ClientRecord
        rec.SourceId = sourceId
        rec.SourceType = sourceType
        Dim rawRecordId As String
        rawRecordId = GetValueByHeader(data, i, headerMap, "RECORDID", "")
        rec.RecordId = rawRecordId
        If Len(rec.RecordId) = 0 Then rec.RecordId = "ROW-" & CStr(i)
        rec.ClientNameRaw = GetValueByHeader(data, i, headerMap, "CLIENTNAME", "")
        rec.Address1Raw = GetValueByHeader(data, i, headerMap, "ADDRESS1", "")
        Dim addr2Raw As String
        addr2Raw = GetValueByHeader(data, i, headerMap, "ADDRESS2", "")
        If Len(Trim$(rec.Address1Raw)) = 0 And Len(Trim$(addr2Raw)) > 0 Then
            rec.Address1Raw = addr2Raw
        End If
        rec.CityRaw = GetValueByHeader(data, i, headerMap, "CITY", "")
        rec.StateRaw = GetValueByHeader(data, i, headerMap, "STATE", "")
        rec.ZipRaw = GetValueByHeader(data, i, headerMap, "ZIP", "")
        Dim taxRaw As String
        taxRaw = GetValueByHeader(data, i, headerMap, "TAXID", "")

        rec.ClientNameNorm = modNormalizer_NormalizeCompanyName(rec.ClientNameRaw)
        rec.Address1Norm = modNormalizer_NormalizeAddress(rec.Address1Raw)
        rec.CityNorm = modNormalizer_NormalizeCity(rec.CityRaw)
        rec.StateNorm = modNormalizer_NormalizeState(rec.StateRaw)
        rec.Zip5 = modNormalizer_ZipTo5(rec.ZipRaw)
        rec.TaxIdMasked = modNormalizer_MaskTaxId(taxRaw)
        rec.TaxIdLast4 = modNormalizer_TaxIdLast4(taxRaw)

        rec.NameKey = modKeys_BuildNameKey(rec.ClientNameNorm)
        rec.AddrKey = modKeys_BuildAddrKey(rec.Address1Norm, rec.CityNorm, rec.StateNorm, rec.Zip5)
        rec.CombinedKey = modKeys_BuildCombinedKey(rec.NameKey, rec.AddrKey, rec.Zip5)

        Dim fingerprint As String
        fingerprint = modUtils_BuildIdentityFingerprint(rec.ClientNameNorm, rec.Address1Norm, rec.CityNorm, rec.StateNorm, rec.Zip5)

        Dim stableKeyCandidate As String
        stableKeyCandidate = modUtils_BuildStableRowKey(rec.SourceId, rawRecordId, rec.ClientNameNorm, rec.Address1Norm, rec.CityNorm, rec.StateNorm, rec.Zip5)

        If Len(Trim$(rec.SourceId)) > 0 And Len(Trim$(rawRecordId)) > 0 Then
            Dim sourceRecordKey As String
            sourceRecordKey = UCase$(Trim$(rec.SourceId)) & "|" & Trim$(rawRecordId)
            If sourceRecordFingerprintIndex.Exists(sourceRecordKey) Then
                If CStr(sourceRecordFingerprintIndex(sourceRecordKey)) <> fingerprint Then
                    stableKeyCandidate = modUtils_BuildDisambiguatedStableRowKey(rec.SourceId, rawRecordId, fingerprint)
                    modLogger_Log LogWarn, "Identity", "Duplicate SourceId+RecordId detected; disambiguated stable key generated.", _
                        "SourceRecordKey=" & sourceRecordKey & "; Row=" & CStr(i) & "; NewStableRowKey=" & stableKeyCandidate, runId
                    AddReviewFlag reviewFlags, "Identity collision for " & sourceRecordKey & "; disambiguated stable key assigned."
                End If
            Else
                sourceRecordFingerprintIndex(sourceRecordKey) = fingerprint
            End If
        End If

        Dim salt As Long
        salt = 0
        Do While stableKeyIndex.Exists(stableKeyCandidate) And CStr(stableKeyIndex(stableKeyCandidate)) <> fingerprint
            salt = salt + 1
            stableKeyCandidate = modUtils_BuildDisambiguatedStableRowKey(rec.SourceId, rawRecordId, fingerprint, salt)
        Loop

        If salt > 0 Then
            modLogger_Log LogWarn, "Identity", "StableRowKey hash collision resolved with salted disambiguation.", _
                "Source=" & sourceId & "; Row=" & CStr(i) & "; StableRowKey=" & stableKeyCandidate & "; Salt=" & CStr(salt), runId
            AddReviewFlag reviewFlags, "StableRowKey hash collision in source " & sourceId & "; salted key assigned."
        End If

        rec.StableRowKey = stableKeyCandidate
        If Not stableKeyIndex.Exists(rec.StableRowKey) Then
            stableKeyIndex(rec.StableRowKey) = fingerprint
        End If

        Set records(i) = rec
    Next i

    BuildRecordsFromTableData = records
End Function

Private Function GetValueByHeader(ByRef data As Variant, ByVal rowIdx As Long, ByRef headerMap As Object, ByVal canonical As String, Optional ByVal defaultValue As String = "") As String
    If headerMap.Exists(canonical) Then
        GetValueByHeader = modUtils_SafeString(data(rowIdx, headerMap(canonical)))
    Else
        GetValueByHeader = defaultValue
    End If
End Function

Private Function BuildSourceSynonyms(ByRef sourceConfig As Object) As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim colMap As Object
    Set colMap = modConfig_GetObject(sourceConfig, "ColumnMapping")
    If Not colMap Is Nothing Then
        Dim field As Variant
        For Each field In colMap.Keys
            Dim mapObj As Object
            Set mapObj = colMap(field)
            Dim headers As Collection
            Set headers = modConfig_GetCollection(mapObj, "SourceHeaders")
            If Not headers Is Nothing Then
                Dim i As Long
                For i = 1 To headers.Count
                    dict(modUtils_NormalizeHeader(CStr(headers(i)))) = modUtils_NormalizeHeader(CStr(field))
                Next i
            End If
        Next field
    End If

    Set BuildSourceSynonyms = dict
End Function

Private Function MergeSynonyms(ByRef globalSynonyms As Object, ByRef sourceSynonyms As Object) As Object
    Dim merged As Object
    Set merged = CreateObject("Scripting.Dictionary")
    Dim key As Variant
    For Each key In globalSynonyms.Keys
        merged(key) = globalSynonyms(key)
    Next key
    For Each key In sourceSynonyms.Keys
        merged(key) = sourceSynonyms(key)
    Next key
    Set MergeSynonyms = merged
End Function

Private Sub ApplyFieldOverrides(ByRef records() As ClientRecord, ByRef sourceConfig As Object)
    Dim preprocess As Object
    Set preprocess = modConfig_GetObject(sourceConfig, "Preprocess")
    If preprocess Is Nothing Then Exit Sub
    Dim overrides As Object
    Set overrides = modConfig_GetObject(preprocess, "FieldOverrides")
    If overrides Is Nothing Then Exit Sub

    Dim serviceType As String, sourceSystem As String
    serviceType = modConfig_GetString(overrides, "ServiceType", "")
    sourceSystem = modConfig_GetString(overrides, "SourceSystem", "")

    Dim i As Long
    For i = LBound(records) To UBound(records)
        If Len(serviceType) > 0 Then records(i).ServiceType = serviceType
        If Len(sourceSystem) > 0 Then records(i).SourceSystem = sourceSystem
    Next i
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

Private Function BuildBaselineItems(ByRef results() As MatchResult, ByRef internalRecords() As ClientRecord, ByRef summary As RunSummary) As Variant
    Dim arr() As Variant
    Dim i As Long
    ReDim arr(1 To UBound(results), 1 To 7)
    For i = LBound(results) To UBound(results)
        Dim internalKey As String
        internalKey = FindInternalCombinedKey(internalRecords, results(i).InternalStableRowKey, results(i).InternalRecordId, summary.RunId)
        arr(i, 1) = internalKey
        arr(i, 2) = results(i).ExternalSourceId
        arr(i, 3) = summary.RunId
        arr(i, 4) = summary.RunTimestamp
        arr(i, 5) = BaselineStatusFromReason(results(i).MatchReason)
        arr(i, 6) = results(i).MatchReason
        arr(i, 7) = results(i).MatchScore
    Next i
    BuildBaselineItems = arr
End Function

Private Function FindInternalCombinedKey(ByRef records() As ClientRecord, ByVal stableRowKey As String, ByVal recordId As String, ByVal runId As String) As String
    Dim i As Long
    If Len(stableRowKey) > 0 Then
        For i = LBound(records) To UBound(records)
            If records(i).StableRowKey = stableRowKey Then
                FindInternalCombinedKey = records(i).CombinedKey
                Exit Function
            End If
        Next i
        modLogger_Log LogWarn, "Identity", "StableRowKey was not found while building baseline row.", "StableRowKey=" & stableRowKey & "; RecordId=" & recordId, runId
        Exit Function
    End If

    modLogger_Log LogWarn, "Identity", "StableRowKey missing while building baseline row; fallback to RecordId lookup was used.", "RecordId=" & recordId, runId
    For i = LBound(records) To UBound(records)
        If records(i).RecordId = recordId Then
            FindInternalCombinedKey = records(i).CombinedKey
            Exit Function
        End If
    Next i
End Function

Private Sub AddReviewFlag(ByRef reviewFlags As Collection, ByVal flagMessage As String)
    If reviewFlags Is Nothing Then Exit Sub
    reviewFlags.Add flagMessage
End Sub

Private Sub PopulateReviewFields(ByRef summary As RunSummary, ByRef reviewFlags As Collection)
    summary.ReviewRequired = False
    summary.ReviewFlagCount = 0
    summary.ReviewFlagSummary = ""

    If reviewFlags Is Nothing Then Exit Sub
    If reviewFlags.Count = 0 Then Exit Sub

    summary.ReviewRequired = True
    summary.ReviewFlagCount = reviewFlags.Count
    summary.ReviewFlagSummary = BuildReviewFlagSummary(reviewFlags, 3)
End Sub

Private Function BuildReviewFlagSummary(ByRef reviewFlags As Collection, ByVal maxItems As Long) As String
    If reviewFlags Is Nothing Then Exit Function
    If reviewFlags.Count = 0 Then Exit Function

    Dim i As Long
    Dim cap As Long
    cap = reviewFlags.Count
    If cap > maxItems Then cap = maxItems

    Dim parts() As String
    ReDim parts(1 To cap)
    For i = 1 To cap
        parts(i) = CStr(reviewFlags(i))
    Next i

    BuildReviewFlagSummary = Join(parts, " | ")
    If reviewFlags.Count > cap Then
        BuildReviewFlagSummary = BuildReviewFlagSummary & " | +" & CStr(reviewFlags.Count - cap) & " more review flag(s)"
    End If
End Function

Private Function BaselineStatusFromReason(ByVal reason As String) As String
    Select Case reason
        Case "EXACT_COMBINEDKEY", "EXACT_NAME_ZIP", "EXACT_NAME_STATE", "FUZZY_BLOCKED_NAME_ADDR", "WEAK_TAXID_LAST4_PLUS_NAME"
            BaselineStatusFromReason = "MATCHED"
        Case "AMBIGUOUS_MULTIPLE_CANDIDATES"
            BaselineStatusFromReason = "AMBIGUOUS"
        Case Else
            BaselineStatusFromReason = "NOT_MATCHED"
    End Select
End Function
