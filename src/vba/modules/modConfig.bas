Attribute VB_Name = "modConfig"
Option Explicit

Public Function modConfig_LoadJsonFile(ByVal path As String) As Variant
    Dim fso As Object, ts As Object, content As String
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.OpenTextFile(path, 1, False)
    content = ts.ReadAll
    ts.Close
    Set modConfig_LoadJsonFile = Json_Parse(content)
End Function

Public Function modConfig_LoadHeaderSynonyms(ByVal rootPath As String) As Object
    Dim path As String
    Dim json As Variant
    Dim dict As Object
    Dim key As Variant
    path = rootPath & "\header_synonyms.json"
    Set dict = CreateObject("Scripting.Dictionary")
    Set json = modConfig_LoadJsonFile(path)
    If TypeName(json) = "Dictionary" Then
        For Each key In json.Keys
            dict(modUtils_NormalizeHeader(CStr(key))) = modUtils_NormalizeHeader(CStr(json(key)))
        Next key
    End If
    Set modConfig_LoadHeaderSynonyms = dict
End Function

Public Function modConfig_LoadSourceConfig(ByVal rootPath As String, ByVal SourceId As String) As Object
    Dim path As String
    path = rootPath & "\sources\" & SourceId & ".json"
    Set modConfig_LoadSourceConfig = modConfig_LoadJsonFile(path)
End Function

Public Function modConfig_GetValue(ByVal obj As Variant, ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    If TypeName(obj) = "Dictionary" Then
        If obj.Exists(key) Then
            If IsObject(obj(key)) Then
                Set modConfig_GetValue = obj(key)
            Else
                modConfig_GetValue = obj(key)
            End If
        Else
            modConfig_GetValue = defaultValue
        End If
    Else
        modConfig_GetValue = defaultValue
    End If
End Function

Public Function modConfig_GetString(ByVal obj As Variant, ByVal key As String, Optional ByVal defaultValue As String = "") As String
    Dim v As Variant
    v = modConfig_GetValue(obj, key, defaultValue)
    modConfig_GetString = CStr(v)
End Function

Public Function modConfig_GetObject(ByVal obj As Variant, ByVal key As String) As Object
    If TypeName(obj) = "Dictionary" Then
        If obj.Exists(key) Then
            If IsObject(obj(key)) Then
                Set modConfig_GetObject = obj(key)
            End If
        End If
    End If
End Function

Public Function modConfig_GetCollection(ByVal obj As Variant, ByVal key As String) As Collection
    If TypeName(obj) = "Dictionary" Then
        If obj.Exists(key) Then
            If IsObject(obj(key)) Then
                Set modConfig_GetCollection = obj(key)
            End If
        End If
    End If
End Function

Public Function modConfig_ListSourceIds(ByVal rootPath As String) As Variant
    Dim fso As Object, folder As Object, file As Object
    Dim ids() As String
    Dim count As Long

    If Len(rootPath) = 0 Then Exit Function
    If Dir(rootPath & "\sources", vbDirectory) = "" Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(rootPath & "\sources")
    count = 0
    For Each file In folder.Files
        If LCase$(Right$(file.Name, 5)) = ".json" Then
            count = count + 1
            ReDim Preserve ids(1 To count)
            ids(count) = Left$(file.Name, Len(file.Name) - 5)
        End If
    Next file

    If count > 0 Then modConfig_ListSourceIds = ids
End Function

Public Function modConfig_ListSourceDisplayLabels(ByVal rootPath As String) As Variant
    Dim fso As Object, folder As Object, file As Object
    Dim labels() As String
    Dim count As Long

    If Len(rootPath) = 0 Then Exit Function
    If Dir(rootPath & "\sources", vbDirectory) = "" Then Exit Function

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(rootPath & "\sources")
    count = 0
    For Each file In folder.Files
        If LCase$(Right$(file.Name, 5)) = ".json" Then
            Dim sourceId As String
            sourceId = Left$(file.Name, Len(file.Name) - 5)
            Dim cfg As Object
            Set cfg = modConfig_LoadSourceConfig(rootPath, sourceId)
            Dim label As String
            label = BuildSourceLabel(sourceId, cfg)
            count = count + 1
            ReDim Preserve labels(1 To count)
            labels(count) = label
        End If
    Next file

    If count > 0 Then modConfig_ListSourceDisplayLabels = labels
End Function

Private Function BuildSourceLabel(ByVal sourceId As String, ByRef cfg As Object) As String
    Dim displayName As String
    displayName = modConfig_GetString(cfg, "DisplayName", "")

    Dim fileSpec As Object
    Set fileSpec = modConfig_GetObject(cfg, "FileSpec")
    Dim fileType As String
    fileType = UCase$(modConfig_GetString(fileSpec, "FileType", ""))

    Dim requiredHeaders As String
    requiredHeaders = BuildRequiredHeaderList(cfg)

    Dim label As String
    label = sourceId
    If Len(displayName) > 0 Then label = label & " - " & displayName
    If Len(fileType) > 0 Then label = label & " (" & fileType & ": " & requiredHeaders & ")"
    BuildSourceLabel = label
End Function

Private Function BuildRequiredHeaderList(ByRef cfg As Object) As String
    Dim colMap As Object
    Set colMap = modConfig_GetObject(cfg, "ColumnMapping")
    If colMap Is Nothing Then
        BuildRequiredHeaderList = "headers"
        Exit Function
    End If

    Dim parts As Collection
    Set parts = New Collection
    Dim field As Variant
    For Each field In colMap.Keys
        Dim mapObj As Object
        Set mapObj = colMap(field)
        Dim requiredValue As Variant
        requiredValue = modConfig_GetValue(mapObj, "Required", False)
        If CBool(requiredValue) Then
            Dim headers As Collection
            Set headers = modConfig_GetCollection(mapObj, "SourceHeaders")
            If Not headers Is Nothing And headers.Count > 0 Then
                parts.Add CStr(headers(1))
            Else
                parts.Add CStr(field)
            End If
        End If
    Next field

    If parts.Count = 0 Then
        BuildRequiredHeaderList = "headers"
    Else
        Dim arr() As String
        Dim i As Long
        ReDim arr(1 To parts.Count)
        For i = 1 To parts.Count
            arr(i) = parts(i)
        Next i
        BuildRequiredHeaderList = Join(arr, ", ")
    End If
End Function
