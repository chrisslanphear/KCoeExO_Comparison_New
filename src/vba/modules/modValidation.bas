Attribute VB_Name = "modValidation"
Option Explicit

Public Function modValidation_ValidateRunSpec(ByVal runSpec As RunSpec, ByRef userMessage As String) As Boolean
    userMessage = ""

    If Len(Trim$(runSpec.InternalTableName)) = 0 Then
        userMessage = "Please provide the internal table name before running."
        Exit Function
    End If

    If Len(Trim$(runSpec.ExternalSourceId)) = 0 Then
        userMessage = "Please provide a SourceId before running."
        Exit Function
    End If

    If Len(Trim$(runSpec.ExternalFilePath)) = 0 Then
        userMessage = "Please select an external file before running."
        Exit Function
    End If

    If Dir(runSpec.ExternalFilePath) = "" Then
        userMessage = "The selected external file cannot be found. Please choose a valid file."
        Exit Function
    End If

    modValidation_ValidateRunSpec = True
End Function

Public Function modValidation_CheckRequiredExternalFields(ByRef headerMap As Object, ByRef sourceConfig As Object, ByRef missingList As String) As Boolean
    Dim colMap As Object
    Set colMap = modConfig_GetObject(sourceConfig, "ColumnMapping")
    If colMap Is Nothing Then
        modValidation_CheckRequiredExternalFields = True
        Exit Function
    End If

    Dim missing As Collection
    Set missing = New Collection
    Dim field As Variant
    For Each field In colMap.Keys
        Dim mapObj As Object
        Set mapObj = colMap(field)
        Dim requiredValue As Variant
        requiredValue = modConfig_GetValue(mapObj, "Required", False)
        If CBool(requiredValue) Then
            Dim canonical As String
            canonical = modUtils_NormalizeHeader(CStr(field))
            If Not headerMap.Exists(canonical) Then
                missing.Add CStr(field)
            End If
        End If
    Next field

    If missing.Count > 0 Then
        missingList = JoinCollection(missing, ", ")
        modValidation_CheckRequiredExternalFields = False
    Else
        modValidation_CheckRequiredExternalFields = True
    End If
End Function

Public Sub modValidation_CheckInternalWarnings(ByRef headerMap As Object, ByRef warnings As Collection)
    If warnings Is Nothing Then Set warnings = New Collection
    If Not headerMap.Exists("CLIENTNAME") Then warnings.Add "Internal table is missing Client Name."
    If Not headerMap.Exists("ADDRESS1") Then warnings.Add "Internal table is missing Address."
    If Not headerMap.Exists("CITY") Then warnings.Add "Internal table is missing City."
    If Not headerMap.Exists("STATE") Then warnings.Add "Internal table is missing State."
    If Not headerMap.Exists("ZIP") Then warnings.Add "Internal table is missing Zip."
End Sub

Public Function modValidation_CheckInternalRequiredStrict(ByRef headerMap As Object, ByRef missingList As String) As Boolean
    Dim missing As Collection
    Set missing = New Collection
    If Not headerMap.Exists("CLIENTNAME") Then missing.Add "ClientName"
    If Not headerMap.Exists("ADDRESS1") Then missing.Add "Address1"
    If Not headerMap.Exists("CITY") Then missing.Add "City"
    If Not headerMap.Exists("STATE") Then missing.Add "State"
    If Not headerMap.Exists("ZIP") Then missing.Add "Zip"

    If missing.Count > 0 Then
        missingList = JoinCollection(missing, ", ")
        modValidation_CheckInternalRequiredStrict = False
    Else
        modValidation_CheckInternalRequiredStrict = True
    End If
End Function

Private Function JoinCollection(ByRef col As Collection, ByVal sep As String) As String
    Dim i As Long
    Dim parts() As String
    ReDim parts(1 To col.Count)
    For i = 1 To col.Count
        parts(i) = CStr(col(i))
    Next i
    JoinCollection = Join(parts, sep)
End Function
