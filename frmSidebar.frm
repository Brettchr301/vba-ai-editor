VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmSidebar
   Caption         =   "VBA AI Editor"
   ClientHeight    =   10800
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "frmSidebar.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   0   'Manual
End
Attribute VB_Name = "frmSidebar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'===============================================================================
' Form:      frmSidebar
' Purpose:   Right-docked modeless sidebar with tabs for Copilot, Files, Deploy.
'
' NOTE: This .frm file defines the code-behind. The actual controls must be
'       created programmatically at runtime since .frx binary data can't be
'       generated from text. Use InitializeControls to build the UI.
'===============================================================================
Option Explicit

Private Const SIDEBAR_WIDTH As Long = 320

' Control references (created at runtime)
Private WithEvents m_TabStrip As MSForms.TabStrip
Attribute m_TabStrip.VB_VarHelpID = -1
Private m_Pages() As MSForms.Frame  ' 3 page frames

' Copilot tab controls
Private m_txtPrompt As MSForms.TextBox
Private m_btnSend As MSForms.CommandButton
Private m_txtResponse As MSForms.TextBox
Private m_btnInsert As MSForms.CommandButton
Private m_btnGenerate As MSForms.CommandButton
Private m_lblStatus As MSForms.Label

' Files tab controls
Private m_lstFiles As MSForms.ListBox
Private m_txtPath As MSForms.TextBox
Private m_btnNavUp As MSForms.CommandButton
Private m_btnFileOpen As MSForms.CommandButton
Private m_btnFileNew As MSForms.CommandButton
Private m_btnFileDelete As MSForms.CommandButton
Private m_btnFileRename As MSForms.CommandButton
Private m_btnFileDiff As MSForms.CommandButton

' Deploy tab controls
Private m_lstModules As MSForms.ListBox
Private m_btnDeploy As MSForms.CommandButton
Private m_btnBackup As MSForms.CommandButton
Private m_btnRefreshModules As MSForms.CommandButton
Private m_txtDeployLog As MSForms.TextBox
Private m_btnParse As MSForms.CommandButton

' ---------------------------------------------------------------------------
' Form Initialize - Position and create controls
' ---------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error Resume Next

    ' Position at right edge of Excel window
    Me.StartUpPosition = 0
    Me.Width = SIDEBAR_WIDTH
    Me.Height = Application.Height - 80

    Dim xlRight As Single
    xlRight = Application.Left + Application.Width
    Me.Left = xlRight - SIDEBAR_WIDTH - 15
    Me.Top = Application.Top + 60

    ' Build UI controls programmatically
    InitializeControls
End Sub

' ---------------------------------------------------------------------------
' Create all controls programmatically
' ---------------------------------------------------------------------------
Private Sub InitializeControls()
    On Error Resume Next

    Dim yPos As Single
    Dim ctlWidth As Single
    ctlWidth = Me.InsideWidth - 20

    ' === TAB STRIP ===
    Set m_TabStrip = Me.Controls.Add("Forms.TabStrip.1", "tabMain")
    With m_TabStrip
        .Left = 5
        .Top = 5
        .Width = ctlWidth + 10
        .Height = 24
        .Tabs.Clear
        .Tabs.Add "Copilot"
        .Tabs.Add "Files"
        .Tabs.Add "Deploy"
        .Value = 0
    End With

    ' === PAGE FRAMES (one per tab) ===
    ReDim m_Pages(0 To 2)
    Dim i As Long
    For i = 0 To 2
        Set m_Pages(i) = Me.Controls.Add("Forms.Frame.1", "framePage" & i)
        With m_Pages(i)
            .Left = 5
            .Top = 32
            .Width = ctlWidth + 10
            .Height = Me.InsideHeight - 40
            .BorderStyle = fmBorderStyleNone
            .Caption = ""
            .Visible = (i = 0)
        End With
    Next i

    ' === COPILOT TAB (Page 0) ===
    BuildCopilotTab m_Pages(0), ctlWidth

    ' === FILES TAB (Page 1) ===
    BuildFilesTab m_Pages(1), ctlWidth

    ' === DEPLOY TAB (Page 2) ===
    BuildDeployTab m_Pages(2), ctlWidth
End Sub

' ---------------------------------------------------------------------------
' Build Copilot tab controls
' ---------------------------------------------------------------------------
Private Sub BuildCopilotTab(ByVal frame As MSForms.Frame, ByVal ctlWidth As Single)
    Dim yPos As Single
    yPos = 5

    ' Status label
    Set m_lblStatus = frame.Controls.Add("Forms.Label.1", "lblStatus")
    With m_lblStatus
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 16
        .Caption = "Ready - Type a prompt below"
        .Font.Size = 8
        .ForeColor = RGB(100, 100, 100)
    End With
    yPos = yPos + 20

    ' Prompt label
    Dim lbl As MSForms.Label
    Set lbl = frame.Controls.Add("Forms.Label.1", "lblPrompt")
    With lbl
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 14
        .Caption = "Prompt:"
        .Font.Bold = True
    End With
    yPos = yPos + 16

    ' Prompt textbox
    Set m_txtPrompt = frame.Controls.Add("Forms.TextBox.1", "txtPrompt")
    With m_txtPrompt
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 100
        .MultiLine = True
        .ScrollBars = fmScrollBarsVertical
        .WordWrap = True
        .EnterKeyBehavior = True
        .Font.Name = "Segoe UI"
        .Font.Size = 9
    End With
    yPos = yPos + 105

    ' Send button
    Set m_btnSend = frame.Controls.Add("Forms.CommandButton.1", "btnSend")
    With m_btnSend
        .Left = 5: .Top = yPos: .Width = ctlWidth / 2 - 5: .Height = 26
        .Caption = "Send to Copilot"
        .Font.Bold = True
        .BackColor = RGB(0, 120, 215)
        .ForeColor = RGB(255, 255, 255)
    End With

    ' Generate button
    Set m_btnGenerate = frame.Controls.Add("Forms.CommandButton.1", "btnGenerate")
    With m_btnGenerate
        .Left = ctlWidth / 2 + 5: .Top = yPos: .Width = ctlWidth / 2 - 5: .Height = 26
        .Caption = "Generate VBA"
        .Font.Bold = True
    End With
    yPos = yPos + 32

    ' Response label
    Set lbl = frame.Controls.Add("Forms.Label.1", "lblResponse")
    With lbl
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 14
        .Caption = "Response:"
        .Font.Bold = True
    End With
    yPos = yPos + 16

    ' Response textbox
    Set m_txtResponse = frame.Controls.Add("Forms.TextBox.1", "txtResponse")
    With m_txtResponse
        .Left = 5: .Top = yPos: .Width = ctlWidth
        .Height = frame.Height - yPos - 40
        .MultiLine = True
        .ScrollBars = fmScrollBarsVertical
        .WordWrap = True
        .Locked = True
        .BackColor = RGB(245, 245, 245)
        .Font.Name = "Consolas"
        .Font.Size = 9
    End With

    ' Insert button
    yPos = frame.Height - 32
    Set m_btnInsert = frame.Controls.Add("Forms.CommandButton.1", "btnInsert")
    With m_btnInsert
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 26
        .Caption = "Insert Code into Editor"
    End With
End Sub

' ---------------------------------------------------------------------------
' Build Files tab controls
' ---------------------------------------------------------------------------
Private Sub BuildFilesTab(ByVal frame As MSForms.Frame, ByVal ctlWidth As Single)
    Dim yPos As Single
    yPos = 5

    ' Path textbox
    Set m_txtPath = frame.Controls.Add("Forms.TextBox.1", "txtPath")
    With m_txtPath
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 20
        .Font.Size = 8
        .BackColor = RGB(240, 240, 240)
    End With
    yPos = yPos + 24

    ' Navigation buttons
    Dim btnW As Single
    btnW = ctlWidth / 4 - 3

    Set m_btnNavUp = frame.Controls.Add("Forms.CommandButton.1", "btnNavUp")
    With m_btnNavUp
        .Left = 5: .Top = yPos: .Width = btnW: .Height = 22
        .Caption = "Up"
    End With

    Set m_btnFileOpen = frame.Controls.Add("Forms.CommandButton.1", "btnFileOpen")
    With m_btnFileOpen
        .Left = btnW + 8: .Top = yPos: .Width = btnW: .Height = 22
        .Caption = "Open"
    End With

    Set m_btnFileNew = frame.Controls.Add("Forms.CommandButton.1", "btnFileNew")
    With m_btnFileNew
        .Left = 2 * btnW + 11: .Top = yPos: .Width = btnW: .Height = 22
        .Caption = "New"
    End With

    Set m_btnFileDelete = frame.Controls.Add("Forms.CommandButton.1", "btnFileDelete")
    With m_btnFileDelete
        .Left = 3 * btnW + 14: .Top = yPos: .Width = btnW: .Height = 22
        .Caption = "Delete"
    End With
    yPos = yPos + 26

    ' Second row: Rename, Diff
    Set m_btnFileRename = frame.Controls.Add("Forms.CommandButton.1", "btnFileRename")
    With m_btnFileRename
        .Left = 5: .Top = yPos: .Width = ctlWidth / 2 - 5: .Height = 22
        .Caption = "Rename"
    End With

    Set m_btnFileDiff = frame.Controls.Add("Forms.CommandButton.1", "btnFileDiff")
    With m_btnFileDiff
        .Left = ctlWidth / 2 + 5: .Top = yPos: .Width = ctlWidth / 2 - 5: .Height = 22
        .Caption = "Diff Files"
    End With
    yPos = yPos + 28

    ' File list
    Set m_lstFiles = frame.Controls.Add("Forms.ListBox.1", "lstFiles")
    With m_lstFiles
        .Left = 5: .Top = yPos: .Width = ctlWidth
        .Height = frame.Height - yPos - 10
        .Font.Name = "Consolas"
        .Font.Size = 9
    End With
End Sub

' ---------------------------------------------------------------------------
' Build Deploy tab controls
' ---------------------------------------------------------------------------
Private Sub BuildDeployTab(ByVal frame As MSForms.Frame, ByVal ctlWidth As Single)
    Dim yPos As Single
    yPos = 5

    ' Module list label
    Dim lbl As MSForms.Label
    Set lbl = frame.Controls.Add("Forms.Label.1", "lblModules")
    With lbl
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 14
        .Caption = "VBA Modules in Active Workbook:"
        .Font.Bold = True
    End With
    yPos = yPos + 16

    ' Module list
    Set m_lstModules = frame.Controls.Add("Forms.ListBox.1", "lstModules")
    With m_lstModules
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 200
        .Font.Name = "Consolas"
        .Font.Size = 9
    End With
    yPos = yPos + 205

    ' Buttons
    Set m_btnRefreshModules = frame.Controls.Add("Forms.CommandButton.1", "btnRefresh")
    With m_btnRefreshModules
        .Left = 5: .Top = yPos: .Width = ctlWidth / 3 - 5: .Height = 26
        .Caption = "Refresh"
    End With

    Set m_btnParse = frame.Controls.Add("Forms.CommandButton.1", "btnParse")
    With m_btnParse
        .Left = ctlWidth / 3 + 5: .Top = yPos: .Width = ctlWidth / 3 - 5: .Height = 26
        .Caption = "Parse"
    End With

    Set m_btnDeploy = frame.Controls.Add("Forms.CommandButton.1", "btnDeploy")
    With m_btnDeploy
        .Left = 2 * ctlWidth / 3 + 5: .Top = yPos: .Width = ctlWidth / 3 - 5: .Height = 26
        .Caption = "Deploy"
        .Font.Bold = True
        .BackColor = RGB(0, 150, 0)
        .ForeColor = RGB(255, 255, 255)
    End With
    yPos = yPos + 30

    Set m_btnBackup = frame.Controls.Add("Forms.CommandButton.1", "btnBackup")
    With m_btnBackup
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 24
        .Caption = "Backup Selected Module"
    End With
    yPos = yPos + 28

    ' Deploy log
    Set lbl = frame.Controls.Add("Forms.Label.1", "lblLog")
    With lbl
        .Left = 5: .Top = yPos: .Width = ctlWidth: .Height = 14
        .Caption = "Deploy Log:"
        .Font.Bold = True
    End With
    yPos = yPos + 16

    Set m_txtDeployLog = frame.Controls.Add("Forms.TextBox.1", "txtDeployLog")
    With m_txtDeployLog
        .Left = 5: .Top = yPos: .Width = ctlWidth
        .Height = frame.Height - yPos - 10
        .MultiLine = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True
        .BackColor = RGB(20, 20, 20)
        .ForeColor = RGB(0, 255, 0)
        .Font.Name = "Consolas"
        .Font.Size = 8
    End With
End Sub

' ---------------------------------------------------------------------------
' Tab switching
' ---------------------------------------------------------------------------
Private Sub m_TabStrip_Change()
    Dim i As Long
    For i = 0 To 2
        m_Pages(i).Visible = (i = m_TabStrip.Value)
    Next i

    ' Refresh content when switching tabs
    Select Case m_TabStrip.Value
        Case 1: RefreshFileList
        Case 2: RefreshModuleList
    End Select
End Sub

' ---------------------------------------------------------------------------
' Copilot tab button handlers
' ---------------------------------------------------------------------------
Private Sub btnSend_Click()
    If m_txtPrompt Is Nothing Then Exit Sub
    Dim sPrompt As String
    sPrompt = m_txtPrompt.Value
    If Len(Trim$(sPrompt)) = 0 Then Exit Sub

    m_lblStatus.Caption = "Sending to Copilot..."
    m_lblStatus.ForeColor = RGB(0, 100, 200)
    DoEvents

    Dim sResponse As String
    sResponse = modCopilotBridge.SendPromptToCopilot(sPrompt)

    m_txtResponse.Value = sResponse
    m_lblStatus.Caption = "Response received (" & Len(sResponse) & " chars)"
    m_lblStatus.ForeColor = RGB(0, 128, 0)
End Sub

Private Sub btnGenerate_Click()
    If m_txtPrompt Is Nothing Then Exit Sub
    Dim sDesc As String
    sDesc = m_txtPrompt.Value
    If Len(Trim$(sDesc)) = 0 Then
        MsgBox "Type a description of the VBA code you want.", vbInformation
        Exit Sub
    End If

    m_lblStatus.Caption = "Generating VBA code..."
    DoEvents

    modCopilotBridge.GenerateVBACode sDesc

    m_txtResponse.Value = modCopilotBridge.LastResponse
    m_lblStatus.Caption = "Code generated - loaded in editor"
    m_lblStatus.ForeColor = RGB(0, 128, 0)
End Sub

Private Sub btnInsert_Click()
    modCopilotBridge.InsertResponseInEditor
End Sub

' ---------------------------------------------------------------------------
' Files tab button handlers
' ---------------------------------------------------------------------------
Private Sub btnNavUp_Click()
    Dim sPath As String
    sPath = modFileManager.CurrentPath
    If Len(sPath) > 0 Then
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        Dim sParent As String
        sParent = fso.GetParentFolderName(sPath)
        If Len(sParent) > 0 Then
            modFileManager.NavigateTo sParent
            RefreshFileList
        End If
    End If
End Sub

Private Sub btnFileOpen_Click()
    If m_lstFiles Is Nothing Then Exit Sub
    If m_lstFiles.ListIndex < 0 Then Exit Sub

    Dim sSelected As String
    sSelected = m_lstFiles.Value
    ' Extract path from the list (stored as hidden data)
    modEditor.OpenFileDialog
End Sub

Private Sub btnFileNew_Click()
    modFileManager.CreateNewFile
    RefreshFileList
End Sub

Private Sub btnFileDelete_Click()
    If m_lstFiles Is Nothing Then Exit Sub
    If m_lstFiles.ListIndex >= 0 Then
        modFileManager.DeleteSelected m_lstFiles.ListIndex + 3  ' Adjust for header rows
        RefreshFileList
    End If
End Sub

Private Sub btnFileRename_Click()
    If m_lstFiles Is Nothing Then Exit Sub
    If m_lstFiles.ListIndex >= 0 Then
        modFileManager.RenameSelected m_lstFiles.ListIndex + 3
        RefreshFileList
    End If
End Sub

Private Sub btnFileDiff_Click()
    modFileDiff.DiffFileDialog ThisWorkbook
End Sub

' ---------------------------------------------------------------------------
' Deploy tab button handlers
' ---------------------------------------------------------------------------
Private Sub btnRefresh_Click()
    RefreshModuleList
End Sub

Private Sub btnParse_Click()
    LogDeploy "Running parser..."
    modEditor.RunParserOnActiveFile
    LogDeploy "Parse complete."
End Sub

Private Sub btnDeploy_Click()
    LogDeploy "Starting deployment..."
    Dim sFile As String
    sFile = modEditor.ActiveFilePath
    If Len(sFile) = 0 Then
        LogDeploy "ERROR: No file open in editor."
        Exit Sub
    End If
    modDeployment.DeployFromEditor sFile, modEditor.GetOpenFiles
    LogDeploy "Deployment finished."
    RefreshModuleList
End Sub

Private Sub btnBackup_Click()
    If m_lstModules Is Nothing Then Exit Sub
    If m_lstModules.ListIndex < 0 Then
        MsgBox "Select a module first.", vbInformation
        Exit Sub
    End If
    Dim sModName As String
    sModName = m_lstModules.Value
    ' Extract just the module name (before the type info)
    Dim nSpace As Long
    nSpace = InStr(sModName, " ")
    If nSpace > 0 Then sModName = Left$(sModName, nSpace - 1)

    ' Read and load into editor
    Dim sCode As String
    sCode = modDeployment.ReadModuleCode(sModName)
    If Len(sCode) > 0 Then
        modEditor.LoadFromString sCode, sModName & ".bas"
        LogDeploy "Module '" & sModName & "' loaded into editor."
    Else
        LogDeploy "Module '" & sModName & "' is empty or unreadable."
    End If
End Sub

' ---------------------------------------------------------------------------
' Refresh helpers
' ---------------------------------------------------------------------------
Private Sub RefreshFileList()
    On Error Resume Next
    If m_lstFiles Is Nothing Then Exit Sub
    If m_txtPath Is Nothing Then Exit Sub

    m_txtPath.Value = modFileManager.CurrentPath
    m_lstFiles.Clear

    ' Read from the Files sheet
    Dim ws As Worksheet
    Set ws = modFileManager.FileSheet
    If ws Is Nothing Then Exit Sub

    Dim lRow As Long
    For lRow = 3 To 500  ' Max 500 entries
        Dim sName As String
        sName = CStr(ws.Cells(lRow, 1).Value)
        If Len(sName) = 0 Then Exit For
        m_lstFiles.AddItem sName
    Next lRow
End Sub

Private Sub RefreshModuleList()
    On Error Resume Next
    If m_lstModules Is Nothing Then Exit Sub

    m_lstModules.Clear

    Dim modules As Collection
    Set modules = modDeployment.ListModules()

    Dim v As Variant
    For Each v In modules
        Dim sEntry As String
        sEntry = v(0) & "  [" & v(1) & ", " & v(2) & " lines]"
        m_lstModules.AddItem sEntry
    Next v

    If modules.Count = 0 Then
        m_lstModules.AddItem "(No modules found - check VBProject access)"
    End If
End Sub

Private Sub LogDeploy(ByVal sMsg As String)
    On Error Resume Next
    If m_txtDeployLog Is Nothing Then Exit Sub
    m_txtDeployLog.Value = m_txtDeployLog.Value & _
        Format$(Now, "hh:mm:ss") & " " & sMsg & vbCrLf
End Sub

' ---------------------------------------------------------------------------
' Form resize (keep sidebar docked)
' ---------------------------------------------------------------------------
Private Sub UserForm_Activate()
    RefreshFileList
End Sub
