Attribute VB_Name = "modEntryPoints"
Option Explicit

Private Const MENU_TAG_CLIENTMATCHER As String = "ClientMatcher.Menu"
Private Const SHORTCUT_LAUNCH As String = "^+m"

Public Sub Auto_Open()
    On Error Resume Next
    RegisterClientMatcherMenu
    Application.OnKey SHORTCUT_LAUNCH, "'" & ThisWorkbook.Name & "'!ClientMatcher_OpenLauncher"
    On Error GoTo 0
End Sub

Public Sub Auto_Close()
    On Error Resume Next
    RemoveClientMatcherMenu
    Application.OnKey SHORTCUT_LAUNCH
    On Error GoTo 0
End Sub

Public Sub ClientMatcher_OpenLauncher()
    LaunchClientMatcher
End Sub

Public Sub ClientMatcher_InitializeAndOpen()
    InitializeWorkbook
    LaunchClientMatcher
End Sub

Public Sub LaunchClientMatcher()
    On Error GoTo HandleError
    modWorkbookContract_EnsureTables
    modLauncher_Show
    Exit Sub
HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Launch"
End Sub

Public Sub InitializeWorkbook()
    On Error GoTo HandleError
    modWorkbookContract_EnsureTables
    modLauncher_BuildSheet
    MsgBox "ClientMatcher tables ready.", vbInformation, "ClientMatcher"
    Exit Sub
HandleError:
    modLogger_HandleError Err.Number, Err.Description, "Initialize"
End Sub

Private Function GetDefaultInternalTable() As String
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ActiveWorkbook.Worksheets
        For Each lo In ws.ListObjects
            GetDefaultInternalTable = lo.Name
            Exit Function
        Next lo
    Next ws
End Function

Private Sub RegisterClientMatcherMenu()
    Dim menuBar As CommandBar
    Set menuBar = Application.CommandBars("Worksheet Menu Bar")
    If menuBar Is Nothing Then Exit Sub

    Dim existing As CommandBarControl
    Set existing = FindMenuControlByTag(menuBar, MENU_TAG_CLIENTMATCHER)
    If Not existing Is Nothing Then existing.Delete

    Dim popup As CommandBarControl
    Set popup = menuBar.Controls.Add(Type:=msoControlPopup, Temporary:=True)
    popup.Tag = MENU_TAG_CLIENTMATCHER
    popup.Caption = "ClientMatcher"

    Dim openBtn As CommandBarControl
    Set openBtn = popup.Controls.Add(Type:=msoControlButton, Temporary:=True)
    openBtn.Caption = "Open Launcher"
    openBtn.OnAction = "'" & ThisWorkbook.Name & "'!ClientMatcher_OpenLauncher"

    Dim initOpenBtn As CommandBarControl
    Set initOpenBtn = popup.Controls.Add(Type:=msoControlButton, Temporary:=True)
    initOpenBtn.Caption = "Initialize + Open Launcher"
    initOpenBtn.OnAction = "'" & ThisWorkbook.Name & "'!ClientMatcher_InitializeAndOpen"
End Sub

Private Sub RemoveClientMatcherMenu()
    Dim menuBar As CommandBar
    Set menuBar = Application.CommandBars("Worksheet Menu Bar")
    If menuBar Is Nothing Then Exit Sub

    Dim existing As CommandBarControl
    Set existing = FindMenuControlByTag(menuBar, MENU_TAG_CLIENTMATCHER)
    If Not existing Is Nothing Then existing.Delete
End Sub

Private Function FindMenuControlByTag(ByVal menuBar As CommandBar, ByVal targetTag As String) As CommandBarControl
    Dim ctrl As CommandBarControl
    For Each ctrl In menuBar.Controls
        If ctrl.Tag = targetTag Then
            Set FindMenuControlByTag = ctrl
            Exit Function
        End If
    Next ctrl
End Function
