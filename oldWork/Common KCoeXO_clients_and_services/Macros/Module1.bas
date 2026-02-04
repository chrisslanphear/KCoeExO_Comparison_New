Attribute VB_Name = "Module1"
Option Explicit

' =========================
' LOAD PRM (formerly RA) DATA
' =========================
Public Sub LoadPRMData()
    Dim fName As Variant
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim wsPRM As Worksheet
    Dim loPRM As ListObject
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long, c As Long
    
    ' Performance-related variables
    Dim calcMode As XlCalculation
    Dim evts As Boolean
    Dim scrUp As Boolean
    
    ' Mapping from our internal field names to source column numbers
    Dim colClientName As Long
    Dim colAddress As Long
    Dim colAddress2 As Long
    Dim colCity As Long
    Dim colState As Long
    Dim colZip As Long
    Dim colClientID As Long
    Dim colRelStart As Long
    
    Dim normHeader As String
    
    ' Dest table column indices
    Dim destRow As ListRow
    Dim destColClientName As Long
    Dim destColAddress As Long
    Dim destColCity As Long
    Dim destColState As Long
    Dim destColZip As Long
    Dim destColClientID As Long
    Dim destColRelStart As Long
    Dim destColSourceSystem As Long
    Dim destColServiceType As Long
    Dim destColNameKey As Long
    Dim destColAddrKey As Long
    Dim destColCombinedKey As Long
    
    Dim addr As String
    
    ' ---- SPEED UP: snapshot app state and turn heavy stuff off ----
    calcMode = Application.Calculation
    evts = Application.EnableEvents
    scrUp = Application.ScreenUpdating
    
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ' ----------------------------------------------------------------
    
    ' Let user choose the XO source file (CSV or Excel)
    fName = Application.GetOpenFilename( _
                FileFilter:="Excel or CSV Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
                Title:="Select PRM client data file")
    
    If fName = False Then
        ' User cancelled – just restore app state and exit
        GoTo Cleanup
    End If
    
    ' Open the selected file
    Set wbSrc = Workbooks.Open(fName)
    
    ' For simplicity: use the first sheet
    Set wsSrc = wbSrc.Worksheets(1)
    
    ' Identify last used row/column in source
    With wsSrc.UsedRange
        lastRow = .Rows(.Rows.Count).Row
        lastCol = .Columns(.Columns.Count).Column
    End With
    
    ' Get PRM sheet and table in this workbook
    Set wsPRM = ThisWorkbook.Worksheets("PRM_Clients")
    Set loPRM = wsPRM.ListObjects("tbl_PRM")
    
    
    ' --- Map headers from source to our internal fields ---
    colClientName = 0
    colAddress = 0
    colAddress2 = 0
    colCity = 0
    colState = 0
    colZip = 0
    colClientID = 0
    colRelStart = 0
    
    For c = 1 To lastCol
        normHeader = NormalizeHeader(wsSrc.Cells(1, c).Value)
        
        Select Case normHeader
            ' Client Name
            Case "CLIENTNAME", "CLIENT", "CUSTOMERNAME", "NAME", "COMPANY", "COMPANYNAME"
                If colClientName = 0 Then colClientName = c
            
            ' Address line 1
            Case "ADDRESS", "ADDR", "ADDR1", "ADDRESS1", "ADDRESSLINE1", "STREET", "STREETADDRESS"
                If colAddress = 0 Then colAddress = c
            
            ' Address line 2 (optional – will be appended)
            Case "ADDRESS2", "ADDR2", "ADDRESSLINE2"
                If colAddress2 = 0 Then colAddress2 = c
            
            ' City
            Case "CITY", "TOWN"
                If colCity = 0 Then colCity = c
            
            ' State
            Case "STATE", "ST"
                If colState = 0 Then colState = c
            
            ' ZIP / Postal Code
            Case "ZIP", "ZIPCODE", "POSTALCODE", "POSTCODE", "ZIPCODE"
                If colZip = 0 Then colZip = c
            
            ' Client ID
            Case "CLIENTID", "ID", "CUSTOMERID", "ACCOUNTID"
                If colClientID = 0 Then colClientID = c
            
            ' Relationship / Start Date
            Case "RELATIONSHIPSTART", "STARTDATE", "OPENDATE", "RELSTART", "CREATEDATE"
                If colRelStart = 0 Then colRelStart = c
        End Select
    Next c
    
    ' Clear existing PRM data (but keep header + formulas)
    If loPRM.ListRows.Count > 0 Then
        loPRM.DataBodyRange.Delete
    End If
    
    ' Cache destination column indices in the PRM table
    With loPRM
        destColClientName = .ListColumns("Client Name").Index
        destColAddress = .ListColumns("Address").Index
        destColCity = .ListColumns("City").Index
        destColState = .ListColumns("State").Index
        destColZip = .ListColumns("ZIP").Index
        destColClientID = .ListColumns("Client ID").Index
        destColRelStart = .ListColumns("Relationship Start").Index
        destColSourceSystem = .ListColumns("Source System").Index
        destColServiceType = .ListColumns("Service Type").Index
        destColNameKey = .ListColumns("Name_Key").Index
        destColAddrKey = .ListColumns("Addr_Key").Index
        destColCombinedKey = .ListColumns("Combined_Key").Index
    End With
    
    ' --- Import rows from source into tbl_PRM ---
    For r = 2 To lastRow
        ' Skip completely blank rows
        If Application.WorksheetFunction.CountA(wsSrc.Rows(r)) = 0 Then
            GoTo NextPRMRow
        End If
        
        Set destRow = loPRM.ListRows.Add
        
        With destRow.Range
            ' --- capture raw fields first ---
            Dim rawName As String, rawAddr As String, rawZip As Variant
            rawName = vbNullString
            rawAddr = vbNullString
            rawZip = vbNullString

            ' Client Name
            If colClientName > 0 Then
                rawName = wsSrc.Cells(r, colClientName).Value
                .Cells(1, destColClientName).Value = rawName
            End If

            ' Address (Address1 + optional Address2)
            If colAddress > 0 Then
                rawAddr = wsSrc.Cells(r, colAddress).Value
                If colAddress2 > 0 Then
                    If Trim$(wsSrc.Cells(r, colAddress2).Value) <> "" Then
                        rawAddr = rawAddr & ", " & wsSrc.Cells(r, colAddress2).Value
                    End If
                End If
                .Cells(1, destColAddress).Value = rawAddr
            End If

            ' City
            If colCity > 0 Then .Cells(1, destColCity).Value = wsSrc.Cells(r, colCity).Value

            ' State
            If colState > 0 Then .Cells(1, destColState).Value = wsSrc.Cells(r, colState).Value

            ' ZIP
            If colZip > 0 Then
                rawZip = wsSrc.Cells(r, colZip).Value
                .Cells(1, destColZip).Value = rawZip
            End If

            ' Client ID
            If colClientID > 0 Then .Cells(1, destColClientID).Value = wsSrc.Cells(r, colClientID).Value

            ' Relationship Start
            If colRelStart > 0 Then .Cells(1, destColRelStart).Value = wsSrc.Cells(r, colRelStart).Value

            ' Defaults
            .Cells(1, destColSourceSystem).Value = "PRM"
            .Cells(1, destColServiceType).Value = "Risk Management"

            ' --- NEW: normalized keys (drive matches across systems) ---
            If destColNameKey > 0 Then .Cells(1, destColNameKey).Value = BuildNameKey(rawName)
            If destColAddrKey > 0 Then .Cells(1, destColAddrKey).Value = BuildAddrKey(rawAddr, rawZip)
            If destColCombinedKey > 0 Then .Cells(1, destColCombinedKey).Value = BuildCombinedKey(rawName, rawAddr, rawZip)
        End With
        
NextPRMRow:
    Next r
    
    ' Close source workbook without saving
    wbSrc.Close SaveChanges:=False
    
    MsgBox "PRM data load complete.", vbInformation

Cleanup:
    ' Restore application state
    Application.Calculation = calcMode
    Application.EnableEvents = evts
    Application.ScreenUpdating = scrUp
End Sub
' =========================
' LOAD PWM (formerly PTI) DATA
' =========================
Public Sub LoadPWMData()
    Dim fName As Variant
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim wsPWM As Worksheet
    Dim loPWM As ListObject
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long, c As Long
    
    ' Performance-related variables
    Dim calcMode As XlCalculation
    Dim evts As Boolean
    Dim scrUp As Boolean
    
    ' Mapping from our internal field names to source column numbers
    Dim colClientName As Long
    Dim colAddress As Long
    Dim colAddress2 As Long
    Dim colCity As Long
    Dim colState As Long
    Dim colZip As Long
    Dim colClientID As Long
    Dim colRelStart As Long
    
    Dim normHeader As String
    
    ' Dest table column indices
    Dim destRow As ListRow
    Dim destColClientName As Long
    Dim destColAddress As Long
    Dim destColCity As Long
    Dim destColState As Long
    Dim destColZip As Long
    Dim destColClientID As Long
    Dim destColRelStart As Long
    Dim destColSourceSystem As Long
    Dim destColServiceType As Long
    Dim destColNameKey As Long
    Dim destColAddrKey As Long
    Dim destColCombinedKey As Long
    
    Dim addr As String
    
    ' ---- SPEED UP: snapshot app state and turn heavy stuff off ----
    calcMode = Application.Calculation
    evts = Application.EnableEvents
    scrUp = Application.ScreenUpdating
    
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ' ----------------------------------------------------------------
    
    ' Let user choose the XO source file (CSV or Excel)
    fName = Application.GetOpenFilename( _
                FileFilter:="Excel or CSV Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
                Title:="Select PWM client data file")
    
    If fName = False Then
        GoTo Cleanup
    End If
    
    ' Open the selected file
    Set wbSrc = Workbooks.Open(fName)
    Set wsSrc = wbSrc.Worksheets(1)
    
    ' Identify last used row/column in source
    With wsSrc.UsedRange
        lastRow = .Rows(.Rows.Count).Row
        lastCol = .Columns(.Columns.Count).Column
    End With
    
    ' Get PWM sheet and table in this workbook
    Set wsPWM = ThisWorkbook.Worksheets("PWM_CLients")
    Set loPWM = wsPWM.ListObjects("tbl_PWM")
    
    ' --- Map headers from source to our internal fields ---
    colClientName = 0
    colAddress = 0
    colAddress2 = 0
    colCity = 0
    colState = 0
    colZip = 0
    colClientID = 0
    colRelStart = 0
    
    For c = 1 To lastCol
        normHeader = NormalizeHeader(wsSrc.Cells(1, c).Value)
        
        Select Case normHeader
            ' Client Name
            Case "CLIENTNAME", "CLIENT", "CUSTOMERNAME", "NAME", "COMPANY", "COMPANYNAME"
                If colClientName = 0 Then colClientName = c
            
            ' Address line 1
            Case "ADDRESS", "ADDR", "ADDR1", "ADDRESS1", "ADDRESSLINE1", "STREET", "STREETADDRESS"
                If colAddress = 0 Then colAddress = c
            
            ' Address line 2 (optional – will be appended)
            Case "ADDRESS2", "ADDR2", "ADDRESSLINE2"
                If colAddress2 = 0 Then colAddress2 = c
            
            ' City
            Case "CITY", "TOWN"
                If colCity = 0 Then colCity = c
            
            ' State
            Case "STATE", "ST"
                If colState = 0 Then colState = c
            
            ' ZIP / Postal Code
            Case "ZIP", "ZIPCODE", "POSTALCODE", "POSTCODE", "ZIPCODE"
                If colZip = 0 Then colZip = c
            
            ' Client ID
            Case "CLIENTID", "ID", "CUSTOMERID", "ACCOUNTID"
                If colClientID = 0 Then colClientID = c
            
            ' Relationship / Start Date
            Case "RELATIONSHIPSTART", "STARTDATE", "OPENDATE", "RELSTART", "CREATEDATE"
                If colRelStart = 0 Then colRelStart = c
        End Select
    Next c
    
    ' Clear existing PWM data (but keep header + formulas)
    If loPWM.ListRows.Count > 0 Then
        loPWM.DataBodyRange.Delete
    End If
    
    ' Cache destination column indices in the PWM table
    With loPWM
        destColClientName = .ListColumns("Client Name").Index
        destColAddress = .ListColumns("Address").Index
        destColCity = .ListColumns("City").Index
        destColState = .ListColumns("State").Index
        destColZip = .ListColumns("ZIP").Index
        destColClientID = .ListColumns("Client ID").Index
        destColRelStart = .ListColumns("Relationship Start").Index
        destColSourceSystem = .ListColumns("Source System").Index
        destColServiceType = .ListColumns("Service Type").Index
        destColNameKey = .ListColumns("Name_Key").Index
        destColAddrKey = .ListColumns("Addr_Key").Index
        destColCombinedKey = .ListColumns("Combined_Key").Index
    End With
    
    ' --- Import rows from source into tbl_PWM ---
    For r = 2 To lastRow
        If Application.WorksheetFunction.CountA(wsSrc.Rows(r)) = 0 Then
            GoTo NextPWMRow
        End If
        
        Set destRow = loPWM.ListRows.Add
        
        With destRow.Range
            ' --- capture raw fields first ---
            Dim rawName As String, rawAddr As String, rawZip As Variant
            rawName = vbNullString
            rawAddr = vbNullString
            rawZip = vbNullString

            ' Client Name
            If colClientName > 0 Then
                rawName = wsSrc.Cells(r, colClientName).Value
                .Cells(1, destColClientName).Value = rawName
            End If

            ' Address (Address1 + optional Address2)
            If colAddress > 0 Then
                rawAddr = wsSrc.Cells(r, colAddress).Value
                If colAddress2 > 0 Then
                    If Trim$(wsSrc.Cells(r, colAddress2).Value) <> "" Then
                        rawAddr = rawAddr & ", " & wsSrc.Cells(r, colAddress2).Value
                    End If
                End If
                .Cells(1, destColAddress).Value = rawAddr
            End If

            ' City
            If colCity > 0 Then .Cells(1, destColCity).Value = wsSrc.Cells(r, colCity).Value

            ' State
            If colState > 0 Then .Cells(1, destColState).Value = wsSrc.Cells(r, colState).Value

            ' ZIP
            If colZip > 0 Then
                rawZip = wsSrc.Cells(r, colZip).Value
                .Cells(1, destColZip).Value = rawZip
            End If

            ' Client ID
            If colClientID > 0 Then .Cells(1, destColClientID).Value = wsSrc.Cells(r, colClientID).Value

            ' Relationship Start
            If colRelStart > 0 Then .Cells(1, destColRelStart).Value = wsSrc.Cells(r, colRelStart).Value

            ' Defaults
            .Cells(1, destColSourceSystem).Value = "PWM"
            .Cells(1, destColServiceType).Value = "Wealth Management"

            ' --- NEW: normalized keys (drive matches across systems) ---
            If destColNameKey > 0 Then .Cells(1, destColNameKey).Value = BuildNameKey(rawName)
            If destColAddrKey > 0 Then .Cells(1, destColAddrKey).Value = BuildAddrKey(rawAddr, rawZip)
            If destColCombinedKey > 0 Then .Cells(1, destColCombinedKey).Value = BuildCombinedKey(rawName, rawAddr, rawZip)
        End With
        
NextPWMRow:
    Next r
    
    wbSrc.Close SaveChanges:=False
    
    MsgBox "PWM data load complete.", vbInformation

Cleanup:
    Application.Calculation = calcMode
    Application.EnableEvents = evts
    Application.ScreenUpdating = scrUp
End Sub
' =========================
' LOAD PTC DATA (unchanged)
' =========================
Public Sub LoadPTCData()
    Dim fName As Variant
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim wsPTC As Worksheet
    Dim loPTC As ListObject
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long, c As Long
    
    ' Performance-related variables
    Dim calcMode As XlCalculation
    Dim evts As Boolean
    Dim scrUp As Boolean
    
    ' Mapping from our internal field names to source column numbers
    Dim colClientName As Long
    Dim colAddress As Long
    Dim colAddress2 As Long
    Dim colCity As Long
    Dim colState As Long
    Dim colZip As Long
    Dim colClientID As Long
    Dim colRelStart As Long
    
    Dim normHeader As String
    
    ' Dest table column indices
    Dim destRow As ListRow
    Dim destColClientName As Long
    Dim destColAddress As Long
    Dim destColCity As Long
    Dim destColState As Long
    Dim destColZip As Long
    Dim destColClientID As Long
    Dim destColRelStart As Long
    Dim destColSourceSystem As Long
    Dim destColServiceType As Long
    Dim destColNameKey As Long
    Dim destColAddrKey As Long
    Dim destColCombinedKey As Long
    
    Dim addr As String
    
    ' ---- SPEED UP: snapshot app state and turn heavy stuff off ----
    calcMode = Application.Calculation
    evts = Application.EnableEvents
    scrUp = Application.ScreenUpdating
    
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    ' ----------------------------------------------------------------
    
    ' Let user choose the XO source file (CSV or Excel)
    fName = Application.GetOpenFilename( _
                FileFilter:="Excel or CSV Files (*.xlsx;*.xls;*.csv),*.xlsx;*.xls;*.csv", _
                Title:="Select PTC client data file")
    
    If fName = False Then
        GoTo Cleanup
    End If
    
    ' Open the selected file
    Set wbSrc = Workbooks.Open(fName)
    Set wsSrc = wbSrc.Worksheets(1)
    
    ' Identify last used row/column in source
    With wsSrc.UsedRange
        lastRow = .Rows(.Rows.Count).Row
        lastCol = .Columns(.Columns.Count).Column
    End With
    
    ' Get PTC sheet and table in this workbook
    Set wsPTC = ThisWorkbook.Worksheets("PTC_Clients")
    Set loPTC = wsPTC.ListObjects("tbl_PTC")
    
    ' --- Map headers from source to our internal fields ---
    colClientName = 0
    colAddress = 0
    colAddress2 = 0
    colCity = 0
    colState = 0
    colZip = 0
    colClientID = 0
    colRelStart = 0
    
    For c = 1 To lastCol
        normHeader = NormalizeHeader(wsSrc.Cells(1, c).Value)
        
        Select Case normHeader
            ' Client Name
            Case "CLIENTNAME", "CLIENT", "CUSTOMERNAME", "NAME", "COMPANY", "COMPANYNAME"
                If colClientName = 0 Then colClientName = c
            
            ' Address line 1
            Case "ADDRESS", "ADDR", "ADDR1", "ADDRESS1", "ADDRESSLINE1", "STREET", "STREETADDRESS"
                If colAddress = 0 Then colAddress = c
            
            ' Address line 2 (optional – will be appended)
            Case "ADDRESS2", "ADDR2", "ADDRESSLINE2"
                If colAddress2 = 0 Then colAddress2 = c
            
            ' City
            Case "CITY", "TOWN"
                If colCity = 0 Then colCity = c
            
            ' State
            Case "STATE", "ST"
                If colState = 0 Then colState = c
            
            ' ZIP / Postal Code
            Case "ZIP", "ZIPCODE", "POSTALCODE", "POSTCODE", "ZIPCODE"
                If colZip = 0 Then colZip = c
            
            ' Client ID
            Case "CLIENTID", "ID", "CUSTOMERID", "ACCOUNTID"
                If colClientID = 0 Then colClientID = c
            
            ' Relationship / Start Date
            Case "RELATIONSHIPSTART", "STARTDATE", "OPENDATE", "RELSTART", "CREATEDATE"
                If colRelStart = 0 Then colRelStart = c
        End Select
    Next c
    
    ' Clear existing PTC data (but keep header + formulas)
    If loPTC.ListRows.Count > 0 Then
        loPTC.DataBodyRange.Delete
    End If
    
    ' Cache destination column indices in the PTC table
    With loPTC
        destColClientName = .ListColumns("Client Name").Index
        destColAddress = .ListColumns("Address").Index
        destColCity = .ListColumns("City").Index
        destColState = .ListColumns("State").Index
        destColZip = .ListColumns("ZIP").Index
        destColClientID = .ListColumns("Client ID").Index
        destColRelStart = .ListColumns("Relationship Start").Index
        destColSourceSystem = .ListColumns("Source System").Index
        destColServiceType = .ListColumns("Service Type").Index
        destColNameKey = .ListColumns("Name_Key").Index
        destColAddrKey = .ListColumns("Addr_Key").Index
        destColCombinedKey = .ListColumns("Combined_Key").Index
    End With
    
    ' --- Import rows from source into tbl_PTC ---
    For r = 2 To lastRow
        If Application.WorksheetFunction.CountA(wsSrc.Rows(r)) = 0 Then
            GoTo NextPTCRow
        End If
        
        Set destRow = loPTC.ListRows.Add
        
        With destRow.Range
            ' --- capture raw fields first ---
            Dim rawName As String, rawAddr As String, rawZip As Variant
            rawName = vbNullString
            rawAddr = vbNullString
            rawZip = vbNullString

            ' Client Name
            If colClientName > 0 Then
                rawName = wsSrc.Cells(r, colClientName).Value
                .Cells(1, destColClientName).Value = rawName
            End If

            ' Address (Address1 + optional Address2)
            If colAddress > 0 Then
                rawAddr = wsSrc.Cells(r, colAddress).Value
                If colAddress2 > 0 Then
                    If Trim$(wsSrc.Cells(r, colAddress2).Value) <> "" Then
                        rawAddr = rawAddr & ", " & wsSrc.Cells(r, colAddress2).Value
                    End If
                End If
                .Cells(1, destColAddress).Value = rawAddr
            End If

            ' City
            If colCity > 0 Then .Cells(1, destColCity).Value = wsSrc.Cells(r, colCity).Value

            ' State
            If colState > 0 Then .Cells(1, destColState).Value = wsSrc.Cells(r, colState).Value

            ' ZIP
            If colZip > 0 Then
                rawZip = wsSrc.Cells(r, colZip).Value
                .Cells(1, destColZip).Value = rawZip
            End If

            ' Client ID
            If colClientID > 0 Then .Cells(1, destColClientID).Value = wsSrc.Cells(r, colClientID).Value

            ' Relationship Start
            If colRelStart > 0 Then .Cells(1, destColRelStart).Value = wsSrc.Cells(r, colRelStart).Value

            ' Defaults
            .Cells(1, destColSourceSystem).Value = "PTC"
            .Cells(1, destColServiceType).Value = "Consulting"

            ' --- NEW: normalized keys (drive matches across systems) ---
            If destColNameKey > 0 Then .Cells(1, destColNameKey).Value = BuildNameKey(rawName)
            If destColAddrKey > 0 Then .Cells(1, destColAddrKey).Value = BuildAddrKey(rawAddr, rawZip)
            If destColCombinedKey > 0 Then .Cells(1, destColCombinedKey).Value = BuildCombinedKey(rawName, rawAddr, rawZip)
        End With
        
NextPTCRow:
    Next r
    
    wbSrc.Close SaveChanges:=False
    
    MsgBox "PTC data load complete.", vbInformation

Cleanup:
    Application.Calculation = calcMode
    Application.EnableEvents = evts
    Application.ScreenUpdating = scrUp
End Sub
' =========================
' HEADER NORMALIZER
' =========================
Private Function NormalizeHeader(ByVal headerText As String) As String
    Dim s As String
    Dim i As Long
    Dim ch As String
    s = UCase$(Trim$(headerText))
    
    ' Keep only letters and numbers
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Z0-9]" Then
            NormalizeHeader = NormalizeHeader & ch
        End If
    Next i
End Function

' =========================
' RESULTS RESIZE + SHOW
' =========================
Public Sub ResizeResultsToKCoe()
    Dim wsKCoe As Worksheet
    Dim wsRes As Worksheet
    Dim loKCoe As ListObject
    Dim loRes As ListObject
    Dim srcRows As Long
    Dim headerCell As Range
    Dim lastCell As Range
    Dim rowsToKeep As Long
    Dim dbr As Range          ' Data body range of Results
    Dim firstRow As Range
    Dim wasProtected As Boolean
    
    ' Adjust these names only if you ever rename sheets/tables
    Set wsKCoe = ThisWorkbook.Worksheets("Kcoe_Clients")
    Set wsRes = ThisWorkbook.Worksheets("Results")
    Set loKCoe = wsKCoe.ListObjects("tbl_KCoe")
    Set loRes = wsRes.ListObjects("tbl_Results")
    
    ' Remember if the sheet was protected
    wasProtected = wsRes.ProtectContents
    
    ' Temporarily unprotect Results so we can resize the table
    If wasProtected Then
        On Error Resume Next
        wsRes.Unprotect Password:=APP_PWD   ' APP_PWD is your central password constant
        On Error GoTo 0
    End If
    
    ' How many data rows are in KCOE_Clients?
    srcRows = loKCoe.ListRows.Count

    ' Always keep at least 1 data row in Results (even if source is empty)
    rowsToKeep = IIf(srcRows > 0, srcRows, 1)

    ' Header cell of the Results table (top-left)
    Set headerCell = loRes.HeaderRowRange.Cells(1)

    ' Determine the bottom-right cell of the resized Results table
    Set lastCell = headerCell.Offset(rowsToKeep, loRes.ListColumns.Count - 1)

    ' Resize the Results table to match the number of KCOE rows
    loRes.Resize wsRes.Range(headerCell, lastCell)

    ' If there are no source rows, clear the lone data row and exit
    If srcRows = 0 Then
        If Not loRes.DataBodyRange Is Nothing Then
            loRes.DataBodyRange.ClearContents
        End If
        
        ' Re-protect if it was protected before
        If wasProtected Then
            wsRes.Protect _
                Password:=APP_PWD, _
                UserInterfaceOnly:=True, _
                AllowFiltering:=True, _
                AllowSorting:=True
        End If
        Exit Sub
    End If

    ' Fill formulas down: copy formulas from the first data row
    Set dbr = loRes.DataBodyRange
    If dbr Is Nothing Then
        ' Re-protect if it was protected before
        If wasProtected Then
            wsRes.Protect _
                Password:=APP_PWD, _
                UserInterfaceOnly:=True, _
                AllowFiltering:=True, _
                AllowSorting:=True
        End If
        Exit Sub
    End If

    Set firstRow = dbr.Rows(1)

    ' Copy the formulas from the first row to all data rows
    firstRow.Copy
    dbr.PasteSpecial xlPasteFormulas
    Application.CutCopyMode = False
    
    ' Re-protect Results sheet if it started protected
    If wasProtected Then
        wsRes.Protect _
            Password:=APP_PWD, _
            UserInterfaceOnly:=True, _
            AllowFiltering:=True, _
            AllowSorting:=True
    End If
End Sub
Public Sub ShowResultsTool()
    Application.ScreenUpdating = False

    ' <-- Add this line to keep KCoe keys in sync automatically
    NormalizeKCoeKeys

    ' First, resize/populate the Results table to match KCOE
    ResizeResultsToKCoe

    ' Then unhide and activate the Results sheet
    With ThisWorkbook.Worksheets("Results")
        .Visible = xlSheetVisible
        .Activate
    End With

    Application.ScreenUpdating = True
End Sub

' =========================
' BUILD INSTRUCTIONS SHEET
' =========================
Public Sub BuildInstructionsSheet()
    Dim ws As Worksheet
    Dim sh As Shape
    Dim shp As Shape
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Instructions")
    On Error GoTo 0
    
    If ws Is Nothing Then
        MsgBox "Sheet 'Instructions' not found.", vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    ' Clear existing content & shapes
    ws.Cells.Clear
    For Each shp In ws.Shapes
        shp.Delete
    Next shp
    
    ' Basic layout
    ws.Columns("A:D").ColumnWidth = 35
    ws.Columns("E:G").ColumnWidth = 18
    ws.Rows("1:1").RowHeight = 30
    ws.Rows("3:7").RowHeight = 24
    
    ' Title
    With ws.Range("A1:D1")
        .Merge
        .Value = "KCoe / XO Overlap Checker"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Bold = True
        .Font.Size = 16
        .Interior.Color = RGB(221, 235, 247) ' light blue
    End With
    
    ' Quick steps box (A3:D7)
    With ws.Range("A3:D7")
        .Merge
        .Value = "Quick Steps:" & vbLf & _
                 "1. Load PWM, PRM, and PTC data using the buttons on the right." & vbLf & _
                 "2. Click 'Show Results' to update the Results tab." & vbLf & _
                 "3. Review overlaps and NEW items on the Results tab." & vbLf & _
                 "4. Click 'Log This Run' to save a history snapshot, then 'Update Baseline'."
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlTop
        .WrapText = True
        .Font.Bold = True
        .Interior.Color = RGB(242, 242, 242) ' light gray
        .BorderAround Weight:=xlThin
    End With
    
    ' ---------- Text sections ----------
    
    ' Section: What this workbook does
    ws.Range("A9").Value = "What this workbook does"
    With ws.Range("A9")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A10").Value = _
        "• Matches KCoe attest clients to XO client lists (PWM, PRM, PTC)." & vbLf & _
        "• Flags overlapping clients so independence safeguards can be documented." & vbLf & _
        "• Tracks which overlaps are NEW compared to a cumulative baseline." & vbLf & _
        "• Logs a history of each run so you can see what overlaps existed month-by-month."
    ws.Range("A10").WrapText = True
    
    ' Section: 1) Load XO client data
    ws.Range("A14").Value = "1) Load XO client data"
    With ws.Range("A14")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A15").Value = _
        "For each XO you have data for:" & vbLf & _
        "• Click 'Load PWM Data' and choose the Pinion Wealth Management client file." & vbLf & _
        "• Click 'Load PRM Data' and choose the Pinion Risk Management client file." & vbLf & _
        "• Click 'Load PTC Data' and choose the Pinion Technology Core client file." & vbLf & _
        "" & vbLf & _
        "Notes:" & vbLf & _
        "• The tool reads common headers like Company, Client, Name, Address, Zip." & vbLf & _
        "• If a column is missing (for example, Client ID), the tool still works with the other fields."
    ws.Range("A15").WrapText = True
    
    ' Section: 2) Show results
    ws.Range("A22").Value = "2) Show results"
    With ws.Range("A22")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A23").Value = _
        "• After loading XO data, click 'Show Results'." & vbLf & _
        "• The tool recalculates the Results tab and takes you there automatically." & vbLf & _
        "• Each row on Results is one KCoe client with overlap information."
    ws.Range("A23").WrapText = True
    
    ' Section: 3) Log the run and update the baseline
    ws.Range("A28").Value = "3) Log the run and update the baseline"
    With ws.Range("A28")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A29").Value = _
        "• After reviewing the Results tab, click 'Log This Run' to append overlapping clients to the Run_History log." & vbLf & _
        "• Then click 'Update Baseline' to fold all current overlaps into the Baseline tab." & vbLf & _
        "• On the next run, only overlaps that did not exist in the Baseline will be flagged as NEW."
    ws.Range("A29").WrapText = True
    
    ' Section: 4) Review overlaps
    ws.Range("A35").Value = "4) Review overlaps"
    With ws.Range("A35")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A36").Value = _
        "On the Results tab:" & vbLf & _
        "• 'Any XO Overlap' – filter to Yes to see all overlapping clients." & vbLf & _
        "• 'RA/PTI/PTC Overlap' – shows which XO(s) have that client (names may be mapped to PWM/PRM/PTC)." & vbLf & _
        "• 'RA/PTI/PTC Service' – shows the type of service from that XO." & vbLf & _
        "• 'New Overlap?' – shows NEW if the overlap did not exist in the Baseline prior to this run."
    ws.Range("A36").WrapText = True
    
    ' Section: How the Baseline works
    ws.Range("A42").Value = "How the Baseline works"
    With ws.Range("A42")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A43").Value = _
        "• The Baseline tab is a cumulative list of all overlaps that have occurred so far." & vbLf & _
        "• Each time you click 'Update Baseline', any current overlaps are added or updated in the Baseline." & vbLf & _
        "• 'New Overlap?' compares the current run to the Baseline and flags overlaps that are appearing for the first time." & vbLf & _
        "• Normal users should not edit the Baseline tab manually."
    ws.Range("A43").WrapText = True
    
    ' Section: What you don’t need to touch
    ws.Range("A50").Value = "What you don’t need to touch"
    With ws.Range("A50")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A51").Value = _
        "• Do not edit formulas on Kcoe_Clients, PWM_CLients, PRM_Clients, PTC_Clients, or Results." & vbLf & _
        "• Do not edit the Baseline or Run_History tabs; they are managed by the tool." & vbLf & _
        "• If something looks wrong, contact the workbook owner."
    ws.Range("A51").WrapText = True
    
    ' Section: Typical monthly workflow
    ws.Range("A57").Value = "Typical monthly workflow"
    With ws.Range("A57")
        .Font.Bold = True
        .Font.Size = 12
    End With
    
    ws.Range("A58").Value = _
        "1. Open the workbook and enable macros." & vbLf & _
        "2. Click 'Load PWM Data', 'Load PRM Data', and 'Load PTC Data' and choose the latest files." & vbLf & _
        "3. Click 'Show Results' and review overlaps and NEW items." & vbLf & _
        "4. Click 'Log This Run' to record the overlapping clients for this run." & vbLf & _
        "5. Click 'Update Baseline' so future runs only flag truly new overlaps." & vbLf & _
        "6. (Power users only) Use 'Reset All Data' if you need to completely clear and reload all data."
    ws.Range("A58").WrapText = True
    
    ' Make it look like a panel
    ws.Rows("9:65").RowHeight = 18
    
    ' ---------- Buttons ----------
    Dim btnTop As Single, btnLeft As Single, btnWidth As Single, btnHeight As Single
    btnTop = ws.Range("E3").Top + 2
    btnLeft = ws.Range("E3").Left + 5
    btnWidth = 130
    btnHeight = 22
    
    ' Helper to style blue buttons
    Dim blueFill As Long
    blueFill = RGB(91, 155, 213)
    
    ' Load PWM Data button
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop, btnWidth, btnHeight)
    With sh
        .Name = "btnLoadPWM"
        .TextFrame.Characters.Text = "Load PWM Data"
        .OnAction = "LoadPWMData"
        .Fill.ForeColor.RGB = blueFill
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Load PRM Data button
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + (btnHeight + 4), btnWidth, btnHeight)
    With sh
        .Name = "btnLoadPRM"
        .TextFrame.Characters.Text = "Load PRM Data"
        .OnAction = "LoadPRMData"
        .Fill.ForeColor.RGB = blueFill
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Load PTC Data button
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 2 * (btnHeight + 4), btnWidth, btnHeight)
    With sh
        .Name = "btnLoadPTC"
        .TextFrame.Characters.Text = "Load PTC Data"
        .OnAction = "LoadPTCData"
        .Fill.ForeColor.RGB = blueFill
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Show Results button (green)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 3 * (btnHeight + 6), btnWidth + 20, btnHeight + 4)
    With sh
        .Name = "btnShowResults"
        .TextFrame.Characters.Text = "Show Results"
        .OnAction = "ShowResultsTool"
        .Fill.ForeColor.RGB = RGB(0, 176, 80) ' green-ish
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Log This Run button (purple)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 4 * (btnHeight + 8), btnWidth + 20, btnHeight + 4)
    With sh
        .Name = "btnLogRun"
        .TextFrame.Characters.Text = "Log This Run"
        .OnAction = "LogCurrentRunToHistory"
        .Fill.ForeColor.RGB = RGB(112, 48, 160) ' purple-ish
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Update Baseline button (orange)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 5 * (btnHeight + 8), btnWidth + 20, btnHeight + 4)
    With sh
        .Name = "btnUpdateBaseline"
        .TextFrame.Characters.Text = "Update Baseline"
        .OnAction = "UpdateBaselineFromCurrentRun"
        .Fill.ForeColor.RGB = RGB(237, 125, 49) ' orange
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Reset All Data button (red, power user)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 6 * (btnHeight + 8), btnWidth + 20, btnHeight + 4)
    With sh
        .Name = "btnResetData"
        .TextFrame.Characters.Text = "Reset All Data"
        .OnAction = "ClearAllClientData"
        .Fill.ForeColor.RGB = RGB(192, 0, 0) ' red
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Normalize KCoe Keys button (blue)
    Set sh = ws.Shapes.AddShape(msoShapeRoundedRectangle, btnLeft, btnTop + 7 * (btnHeight + 8), btnWidth + 20, btnHeight + 4)
    With sh
        .Name = "btnNormalizeKCoe"
        .TextFrame.Characters.Text = "Normalize KCoe Keys"
        .OnAction = "NormalizeKCoeKeys"
        .Fill.ForeColor.RGB = RGB(68, 114, 196) ' blue
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
    End With
    
    ' Turn off gridlines for a cleaner look (for the active window)
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    
    Application.ScreenUpdating = True
    
    MsgBox "Instructions sheet has been rebuilt.", vbInformation
End Sub

' =========================
' CLEAR TABLE CONSTANTS / RESET
' =========================
Private Sub ClearTableConstants(lo As ListObject)
    Dim cell As Range
    
    If lo Is Nothing Then Exit Sub
    If lo.DataBodyRange Is Nothing Then Exit Sub
    
    For Each cell In lo.DataBodyRange.Cells
        If Not cell.HasFormula Then
            cell.ClearContents
        End If
    Next cell
End Sub
Public Sub ClearAllClientData()
    Dim wsK As Worksheet
    Dim wsPWM As Worksheet
    Dim wsPRM As Worksheet
    Dim wsPTC As Worksheet
    Dim wsBase As Worksheet
    Dim wsRes As Worksheet
    
    Dim lo As ListObject
    Dim loRes As ListObject
    Dim headerCell As Range
    Dim lastCell As Range
    Dim calcMode As XlCalculation
    
    Dim protK As Boolean
    Dim protPWM As Boolean
    Dim protPRM As Boolean
    Dim protPTC As Boolean
    Dim protBase As Boolean
    Dim protRes As Boolean
    
    On Error GoTo Cleanup
    
    ' Remember current calc mode and turn off to speed up
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    ' --- Get all sheets ---
    Set wsK = ThisWorkbook.Worksheets("Kcoe_Clients")
    Set wsPWM = ThisWorkbook.Worksheets("PWM_CLients")
    Set wsPRM = ThisWorkbook.Worksheets("PRM_Clients")
    Set wsPTC = ThisWorkbook.Worksheets("PTC_Clients")
    Set wsBase = ThisWorkbook.Worksheets("Baseline")
    Set wsRes = ThisWorkbook.Worksheets("Results")
    
    ' --- Remember protection state ---
    protK = wsK.ProtectContents
    protPWM = wsPWM.ProtectContents
    protPRM = wsPRM.ProtectContents
    protPTC = wsPTC.ProtectContents
    protBase = wsBase.ProtectContents
    protRes = wsRes.ProtectContents
    
    ' --- Temporarily unprotect sheets so table operations are allowed ---
    On Error Resume Next
    If protK Then wsK.Unprotect Password:=APP_PWD
    If protPWM Then wsPWM.Unprotect Password:=APP_PWD
    If protPRM Then wsPRM.Unprotect Password:=APP_PWD
    If protPTC Then wsPTC.Unprotect Password:=APP_PWD
    If protBase Then wsBase.Unprotect Password:=APP_PWD
    If protRes Then wsRes.Unprotect Password:=APP_PWD
    On Error GoTo Cleanup
    
    ' --- Clear KCoe client data (values only) ---
    Set lo = wsK.ListObjects("tbl_KCoe")
    ClearTableConstants lo
    
    ' --- Clear PWM client data (values only) ---
    Set lo = wsPWM.ListObjects("tbl_PWM")
    ClearTableConstants lo
    
    ' --- Clear PRM client data (values only) ---
    Set lo = wsPRM.ListObjects("tbl_PRM")
    ClearTableConstants lo
    
    ' --- Clear PTC client data (values only) ---
    Set lo = wsPTC.ListObjects("tbl_PTC")
    ClearTableConstants lo
    
    ' --- Clear Baseline snapshot (values only) ---
    Set lo = wsBase.ListObjects("tbl_Baseline")
    If Not lo.DataBodyRange Is Nothing Then
        lo.DataBodyRange.ClearContents
    End If
    
    ' --- Reset the Results table so it looks "fresh" ---
    Set loRes = wsRes.ListObjects("tbl_Results")
    
    ' Resize Results so it has ONLY 1 data row under the header
    Set headerCell = loRes.HeaderRowRange.Cells(1)
    Set lastCell = headerCell.Offset(1, loRes.ListColumns.Count - 1)
    loRes.Resize wsRes.Range(headerCell, lastCell)
    
    ' Clear any filters on Results
    On Error Resume Next
    If Not loRes.AutoFilter Is Nothing Then
        loRes.AutoFilter.ShowAllData
    End If
    On Error GoTo Cleanup
    
    ' Restore calc mode and force a full recalc so flags clear
    Application.Calculation = calcMode
    Application.CalculateFull
    Application.ScreenUpdating = True
    
    ' Re-protect sheets that started protected
Cleanup:
    On Error Resume Next
    If protK Then wsK.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    If protPWM Then wsPWM.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    If protPRM Then wsPRM.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    If protPTC Then wsPTC.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    If protBase Then wsBase.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    If protRes Then wsRes.Protect _
        Password:=APP_PWD, UserInterfaceOnly:=True, _
        AllowFiltering:=True, AllowSorting:=True
    
    On Error GoTo 0
    
    Application.ScreenUpdating = True
    Application.Calculation = calcMode
    
    If Err.Number = 0 Then
        MsgBox "All client data and baseline values cleared. Workbook is reset.", vbInformation
    Else
        MsgBox "Error clearing client data: " & Err.Description, vbExclamation
    End If
End Sub
' =========================
' BASELINE UPDATE (SAME LOGIC, NOW HANDLES PROTECTED SHEET)
' =========================
Public Sub UpdateBaselineFromCurrentRun()
    Dim wsK As Worksheet, wsB As Worksheet
    Dim loK As ListObject, loB As ListObject
    Dim kColK As Long, raColK As Long, ptcColK As Long, ptiColK As Long
    Dim kColB As Long, raColB As Long, ptcColB As Long, ptiColB As Long
    Dim lr As ListRow
    Dim dataRow As Range
    Dim combinedKey As String
    Dim raVal As String, ptcVal As String, ptiVal As String
    Dim keyRange As Range, found As Range
    Dim baseRow As Range
    Dim addedCount As Long, updatedCount As Long
    Dim calcMode As XlCalculation
    Dim baseWasProtected As Boolean
    
    On Error GoTo ErrHandler
    
    ' Assumes:
    '   Sheet "Kcoe_Clients" with table "tbl_KCoe"
    '   Sheet "Baseline" with table "tbl_Baseline"
    '   Both tables have columns: Combined_Key, RA_Overlap, PTC_Overlap, PTI_Overlap
    
    Set wsK = ThisWorkbook.Worksheets("Kcoe_Clients")
    Set wsB = ThisWorkbook.Worksheets("Baseline")
    
    Set loK = wsK.ListObjects("tbl_KCoe")
    Set loB = wsB.ListObjects("tbl_Baseline")
    
    ' --- Handle protection on Baseline sheet ---
    baseWasProtected = wsB.ProtectContents
    If baseWasProtected Then
        On Error Resume Next
        wsB.Unprotect Password:=APP_PWD
        On Error GoTo ErrHandler
    End If
    
    ' Get column indices in KCoe table
    With loK
        kColK = .ListColumns("Combined_Key").Index
        raColK = .ListColumns("RA_Overlap").Index
        ptcColK = .ListColumns("PTC_Overlap").Index
        ptiColK = .ListColumns("PTI_Overlap").Index
    End With
    
    ' Get column indices in Baseline table
    With loB
        kColB = .ListColumns("Combined_Key").Index
        raColB = .ListColumns("RA_Overlap").Index
        ptcColB = .ListColumns("PTC_Overlap").Index
        ptiColB = .ListColumns("PTI_Overlap").Index
    End With
    
    ' Range of baseline keys (may be empty)
    If Not loB.DataBodyRange Is Nothing Then
        Set keyRange = loB.ListColumns("Combined_Key").DataBodyRange
    Else
        Set keyRange = Nothing
    End If
    
    ' Speed things up
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    addedCount = 0
    updatedCount = 0
    
    ' Loop all KCoe rows
    For Each lr In loK.ListRows
        Set dataRow = lr.Range
        
        combinedKey = CStr(dataRow.Cells(1, kColK).Value)
        If combinedKey <> "" Then
            
            raVal = CStr(dataRow.Cells(1, raColK).Value)
            ptcVal = CStr(dataRow.Cells(1, ptcColK).Value)
            ptiVal = CStr(dataRow.Cells(1, ptiColK).Value)
            
            ' Only care about rows that actually overlap with at least one XO
            If (raVal = "Yes") Or (ptcVal = "Yes") Or (ptiVal = "Yes") Then
                
                ' Look for this Combined_Key in baseline
                Set found = Nothing
                If Not keyRange Is Nothing Then
                    Set found = keyRange.Find(What:=combinedKey, LookIn:=xlValues, LookAt:=xlWhole)
                End If
                
                If found Is Nothing Then
                    ' -------- New baseline row --------
                    Dim newRow As ListRow
                    Set newRow = loB.ListRows.Add
                    With newRow.Range
                        .Cells(1, kColB).Value = combinedKey
                        If raVal = "Yes" Then .Cells(1, raColB).Value = "Yes"
                        If ptcVal = "Yes" Then .Cells(1, ptcColB).Value = "Yes"
                        If ptiVal = "Yes" Then .Cells(1, ptiColB).Value = "Yes"
                    End With
                    addedCount = addedCount + 1
                    
                    ' Baseline has grown; refresh keyRange
                    Set keyRange = loB.ListColumns("Combined_Key").DataBodyRange
                Else
                    ' -------- Update existing baseline row (cumulative) --------
                    Dim rowIndex As Long
                    rowIndex = found.Row - loB.DataBodyRange.Row + 1
                    Set baseRow = loB.DataBodyRange.Rows(rowIndex)
                    
                    Dim changed As Boolean
                    changed = False
                    
                    If raVal = "Yes" And baseRow.Cells(1, raColB).Value <> "Yes" Then
                        baseRow.Cells(1, raColB).Value = "Yes"
                        changed = True
                    End If
                    
                    If ptcVal = "Yes" And baseRow.Cells(1, ptcColB).Value <> "Yes" Then
                        baseRow.Cells(1, ptcColB).Value = "Yes"
                        changed = True
                    End If
                    
                    If ptiVal = "Yes" And baseRow.Cells(1, ptiColB).Value <> "Yes" Then
                        baseRow.Cells(1, ptiColB).Value = "Yes"
                        changed = True
                    End If
                    
                    If changed Then
                        updatedCount = updatedCount + 1
                    End If
                End If
            End If
        End If
    Next lr
    
CleanExit:
    ' Restore settings
    Application.Calculation = calcMode
    Application.CalculateFull
    Application.ScreenUpdating = True
    
    ' Re-protect Baseline if it started protected
    If baseWasProtected Then
        On Error Resume Next
        wsB.Protect _
            Password:=APP_PWD, _
            UserInterfaceOnly:=True, _
            AllowFiltering:=True, _
            AllowSorting:=True
        On Error GoTo 0
    End If
    
    MsgBox "Baseline updated." & vbCrLf & _
           "New rows added: " & addedCount & vbCrLf & _
           "Existing rows updated: " & updatedCount, _
           vbInformation
    Exit Sub

ErrHandler:
    ' Try to restore calc/screen and protection as best we can
    On Error Resume Next
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    
    If baseWasProtected Then
        wsB.Protect _
            Password:=APP_PWD, _
            UserInterfaceOnly:=True, _
            AllowFiltering:=True, _
            AllowSorting:=True
    End If
    
    MsgBox "Error updating baseline: " & Err.Description, vbExclamation
End Sub
' =========================
' RUN HISTORY LOG (UPDATED FOR PWM / PRM HEADERS + SHEET PROTECTION)
' =========================
Public Sub LogCurrentRunToHistory()
    Dim wsRes As Worksheet, wsHist As Worksheet
    Dim loRes As ListObject, loHist As ListObject
    Dim runTime As Date
    Dim lr As ListRow
    Dim srcRow As Range
    Dim newRow As ListRow
    Dim anyOverlap As String
    Dim addedCount As Long
    Dim calcMode As XlCalculation
    
    Dim idxClientName As Long
    Dim idxZip As Long
    Dim idxCity As Long
    Dim idxState As Long
    Dim idxClientID As Long
    Dim idxPWMOverlap As Long
    Dim idxPWMService As Long
    Dim idxPTCOverlap As Long
    Dim idxPTCService As Long
    Dim idxPRMOverlap As Long
    Dim idxPRMService As Long
    Dim idxAnyXO As Long
    Dim idxNewOverlap As Long
    
    Dim histWasProtected As Boolean
    
    On Error GoTo ErrHandler
    
    Set wsRes = ThisWorkbook.Worksheets("Results")
    Set loRes = wsRes.ListObjects("tbl_Results")
    
    ' If Results has no data rows, bail out
    If loRes.ListRows.Count = 0 Then
        MsgBox "No results to log. Run 'Show Results' first.", vbInformation
        Exit Sub
    End If
    
    ' Get column indices by header name in Results
    With loRes
        idxClientName = .ListColumns("Client Name").Index
        idxZip = .ListColumns("Zip").Index
        idxCity = .ListColumns("City").Index
        idxState = .ListColumns("State").Index
        idxClientID = .ListColumns("Kcoe Client ID").Index
        
        idxPWMOverlap = .ListColumns("PWM Overlap").Index
        idxPWMService = .ListColumns("PWM Service").Index
        idxPTCOverlap = .ListColumns("PTC Overlap").Index
        idxPTCService = .ListColumns("PTC Service").Index
        idxPRMOverlap = .ListColumns("PRM Overlap").Index
        idxPRMService = .ListColumns("PRM Service").Index
        
        idxAnyXO = .ListColumns("Any XO Overlap").Index
        idxNewOverlap = .ListColumns("New Overlap?").Index
    End With
    
    ' Ensure Run_History sheet exists
    On Error Resume Next
    Set wsHist = ThisWorkbook.Worksheets("Run_History")
    On Error GoTo ErrHandler
    
    If wsHist Is Nothing Then
        Set wsHist = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsHist.Name = "Run_History"
    End If
    
    ' Ensure tbl_RunHistory exists with headers
    On Error Resume Next
    Set loHist = wsHist.ListObjects("tbl_RunHistory")
    On Error GoTo ErrHandler
    
    If loHist Is Nothing Then
        ' Create headers
        wsHist.Range("A1").Value = "Run_Timestamp"
        wsHist.Range("B1").Value = "Client ID"
        wsHist.Range("C1").Value = "Client Name"
        wsHist.Range("D1").Value = "City"
        wsHist.Range("E1").Value = "State"
        wsHist.Range("F1").Value = "ZIP"
        wsHist.Range("G1").Value = "PWM Overlap"
        wsHist.Range("H1").Value = "PWM Service"
        wsHist.Range("I1").Value = "PTC Overlap"
        wsHist.Range("J1").Value = "PTC Service"
        wsHist.Range("K1").Value = "PRM Overlap"
        wsHist.Range("L1").Value = "PRM Service"
        wsHist.Range("M1").Value = "Any XO Overlap"
        wsHist.Range("N1").Value = "New Overlap?"
        
        Set loHist = wsHist.ListObjects.Add( _
            SourceType:=xlSrcRange, _
            Source:=wsHist.Range("A1:N1"), _
            XlListObjectHasHeaders:=xlYes)
        loHist.Name = "tbl_RunHistory"
    End If
    
    ' --- Handle protection on Run_History ---
    histWasProtected = wsHist.ProtectContents
    If histWasProtected Then
        On Error Resume Next
        wsHist.Unprotect Password:=APP_PWD
        On Error GoTo ErrHandler
    End If
    
    ' Log timestamp once for this run
    runTime = Now
    
    ' Speed things up
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False
    
    addedCount = 0
    
    ' Loop Results rows and log only overlapping clients
    For Each lr In loRes.ListRows
        Set srcRow = lr.Range
        
        anyOverlap = CStr(srcRow.Cells(1, idxAnyXO).Value)
        
        ' Only log rows with Any XO Overlap = "Yes"
        If UCase(anyOverlap) = "YES" Then
            Set newRow = loHist.ListRows.Add
            With newRow.Range
                .Cells(1, 1).Value = runTime                                      ' Run_Timestamp
                .Cells(1, 2).Value = srcRow.Cells(1, idxClientID).Value          ' Client ID
                .Cells(1, 3).Value = srcRow.Cells(1, idxClientName).Value        ' Client Name
                .Cells(1, 4).Value = srcRow.Cells(1, idxCity).Value              ' City
                .Cells(1, 5).Value = srcRow.Cells(1, idxState).Value             ' State
                .Cells(1, 6).Value = srcRow.Cells(1, idxZip).Value               ' ZIP
                
                .Cells(1, 7).Value = srcRow.Cells(1, idxPWMOverlap).Value        ' PWM Overlap
                .Cells(1, 8).Value = srcRow.Cells(1, idxPWMService).Value        ' PWM Service
                .Cells(1, 9).Value = srcRow.Cells(1, idxPTCOverlap).Value        ' PTC Overlap
                .Cells(1, 10).Value = srcRow.Cells(1, idxPTCService).Value       ' PTC Service
                .Cells(1, 11).Value = srcRow.Cells(1, idxPRMOverlap).Value       ' PRM Overlap
                .Cells(1, 12).Value = srcRow.Cells(1, idxPRMService).Value       ' PRM Service
                
                .Cells(1, 13).Value = srcRow.Cells(1, idxAnyXO).Value            ' Any XO Overlap
                .Cells(1, 14).Value = srcRow.Cells(1, idxNewOverlap).Value       ' New Overlap?
            End With
            addedCount = addedCount + 1
        End If
    Next lr
    
    ' Restore calc + screen
    Application.Calculation = calcMode
    Application.CalculateFull
    Application.ScreenUpdating = True
    
    ' Re-protect Run_History if it started protected
    If histWasProtected Then
        wsHist.Protect _
            Password:=APP_PWD, _
            UserInterfaceOnly:=True, _
            AllowFiltering:=True, _
            AllowSorting:=True
    End If
    
    If addedCount = 0 Then
        MsgBox "No overlapping clients to log for this run.", vbInformation
    Else
        MsgBox "Run logged to history." & vbCrLf & _
               "Rows added: " & addedCount, vbInformation
    End If
    
    Exit Sub

ErrHandler:
    ' Try to restore calc + screen
    On Error Resume Next
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    
    ' If it was protected before, try to re-protect
    If histWasProtected Then
        wsHist.Protect _
            Password:=APP_PWD, _
            UserInterfaceOnly:=True, _
            AllowFiltering:=True, _
            AllowSorting:=True
    End If
    
    MsgBox "Error logging run history: " & Err.Description, vbExclamation
End Sub

Public Sub ResetXODataMonthly()
    Dim wsPWM As Worksheet, wsPRM As Worksheet, wsPTC As Worksheet
    Dim lo As ListObject
    Dim calcMode As XlCalculation
    Dim protPWM As Boolean, protPRM As Boolean, protPTC As Boolean

    On Error GoTo Cleanup
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    Set wsPWM = ThisWorkbook.Worksheets("PWM_CLients")
    Set wsPRM = ThisWorkbook.Worksheets("PRM_Clients")
    Set wsPTC = ThisWorkbook.Worksheets("PTC_Clients")

    protPWM = wsPWM.ProtectContents
    protPRM = wsPRM.ProtectContents
    protPTC = wsPTC.ProtectContents

    On Error Resume Next
    If protPWM Then wsPWM.Unprotect Password:=APP_PWD
    If protPRM Then wsPRM.Unprotect Password:=APP_PWD
    If protPTC Then wsPTC.Unprotect Password:=APP_PWD
    On Error GoTo Cleanup

    ' Clear values in PWM
    Set lo = wsPWM.ListObjects("tbl_PWM")
    ClearTableConstants lo

    ' Clear values in PRM
    Set lo = wsPRM.ListObjects("tbl_PRM")
    ClearTableConstants lo

    ' Clear values in PTC
    Set lo = wsPTC.ListObjects("tbl_PTC")
    ClearTableConstants lo

Cleanup:
    On Error Resume Next
    If protPWM Then wsPWM.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
    If protPRM Then wsPRM.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
    If protPTC Then wsPTC.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
    On Error GoTo 0

    Application.ScreenUpdating = True
    Application.Calculation = calcMode

    If Err.Number = 0 Then
        MsgBox "Monthly XO reset complete (PWM/PRM/PTC cleared). Baseline, Results, and KCoe preserved.", vbInformation
    Else
        MsgBox "Monthly XO reset encountered an error: " & Err.Description, vbExclamation
    End If
End Sub

Public Sub NormalizeKCoeKeys()
    Dim wsK As Worksheet
    Dim loK As ListObject
    Dim r As ListRow
    Dim calcMode As XlCalculation
    Dim wasProtected As Boolean

    Dim idxClientName As Long, idxCity As Long, idxState As Long, idxZip As Long
    Dim idxNameKey As Long, idxAddrKey As Long, idxCombinedKey As Long

    On Error GoTo ErrHandler

    Set wsK = ThisWorkbook.Worksheets("Kcoe_Clients")
    Set loK = wsK.ListObjects("tbl_KCoe")

    ' --- Column indexes (by header name) ---
    idxClientName = loK.ListColumns("Client Name").Index
    idxCity = loK.ListColumns("City").Index
    idxState = loK.ListColumns("State").Index
    idxZip = loK.ListColumns("Zip").Index

    idxNameKey = loK.ListColumns("Name_Key").Index
    idxAddrKey = loK.ListColumns("Addr_Key").Index
    idxCombinedKey = loK.ListColumns("Combined_Key").Index

    ' --- Speed up ---
    calcMode = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.ScreenUpdating = False

    ' --- Unprotect if needed ---
    wasProtected = wsK.ProtectContents
    If wasProtected Then
        On Error Resume Next
        wsK.Unprotect Password:=APP_PWD
        On Error GoTo ErrHandler
    End If

    ' --- Process each KCoe row ---
    Dim rawName As String, rawCity As String, rawState As String, rawZip As Variant
    Dim nameKey As String, addrKey As String

    For Each r In loK.ListRows
        With r.Range
            rawName = CStr(.Cells(1, idxClientName).Value)
            rawCity = CStr(.Cells(1, idxCity).Value)
            rawState = CStr(.Cells(1, idxState).Value)
            rawZip = .Cells(1, idxZip).Value

            ' Name_Key: match Module 3 logic
            nameKey = NormalizeCompanyName(rawName)
            .Cells(1, idxNameKey).Value = nameKey

            ' Addr_Key:
            '  - If Zip present, use ZIP?5 (aligns with cross-system matching)
            '  - Else, fallback to CITY|STATE (upper/trim) to mirror your existing intent
            If Len(Trim$(CStr(rawZip))) > 0 Then
                addrKey = ZipTo5(rawZip)
            Else
                addrKey = UCase$(Trim$(rawCity)) & "|" & UCase$(Trim$(rawState))
            End If
            .Cells(1, idxAddrKey).Value = addrKey

            ' Combined_Key
            .Cells(1, idxCombinedKey).Value = nameKey & "|" & addrKey
        End With
    Next r

CleanExit:
    ' Restore calc/screen and protection
    Application.Calculation = calcMode
    Application.ScreenUpdating = True

    If wasProtected Then
        On Error Resume Next
        wsK.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
        On Error GoTo 0
    End If

    If Err.Number = 0 Then
        MsgBox "KCoe keys normalized (Name_Key, Addr_Key, Combined_Key) using Module 3 logic.", vbInformation
    Else
        MsgBox "NormalizeKCoeKeys finished with warnings: " & Err.Description, vbExclamation
    End If
    Exit Sub

ErrHandler:
    ' Best-effort restore
    On Error Resume Next
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    If wasProtected Then wsK.Protect Password:=APP_PWD, UserInterfaceOnly:=True, AllowFiltering:=True, AllowSorting:=True
    On Error GoTo 0

    MsgBox "Error in NormalizeKCoeKeys: " & Err.Description, vbExclamation
End Sub
