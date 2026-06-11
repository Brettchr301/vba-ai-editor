Attribute VB_Name = "modMain"
'===============================================================================
' Module:    modMain
' Purpose:   Entry points, initialization/teardown, keyboard shortcuts,
'            and global coordination for the VBA AI Editor add-in.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modMain"

' ---------------------------------------------------------------------------
' Module state
' ---------------------------------------------------------------------------
Private m_Sidebar As frmSidebar
Private m_Initialized As Boolean

' ---------------------------------------------------------------------------
' Main entry point - call to start the editor
' ---------------------------------------------------------------------------
Public Sub StartVBAIEditor()
    On Error GoTo ErrHandler

    If m_Initialized Then
        MsgBox "VBA AI Editor is already running.", vbInformation
        Exit Sub
    End If

    Application.StatusBar = "Initializing VBA AI Editor..."

    ' Initialize parser
    modParser.InitParser

    ' Initialize undo/redo
    modUndoRedo.InitUndoRedo

    ' Initialize editor (creates sheets)
    modEditor.InitEditor ThisWorkbook

    ' Initialize file manager
    modFileManager.InitFileManager ThisWorkbook

    ' Register keyboard shortcuts
    RegisterShortcuts

    m_Initialized = True
    Application.StatusBar = "VBA AI Editor ready."

    ' Show sidebar
    ToggleSidebar

    ' Navigate editor sheet
    On Error Resume Next
    ThisWorkbook.Sheets("Editor").Activate
    On Error GoTo 0

    Application.StatusBar = False
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "Startup error: " & Err.Description, vbCritical, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Shutdown the editor
' ---------------------------------------------------------------------------
Public Sub StopVBAIEditor()
    On Error Resume Next

    ' Unregister shortcuts
    UnregisterShortcuts

    ' Close sidebar
    If Not m_Sidebar Is Nothing Then
        Unload m_Sidebar
        Set m_Sidebar = Nothing
    End If

    m_Initialized = False
    Application.StatusBar = False
End Sub

' ---------------------------------------------------------------------------
' Toggle sidebar visibility
' ---------------------------------------------------------------------------
Public Sub ToggleSidebar()
    On Error GoTo ErrHandler

    If m_Sidebar Is Nothing Then
        Set m_Sidebar = New frmSidebar
        m_Sidebar.Show vbModeless
    Else
        If m_Sidebar.Visible Then
            m_Sidebar.Hide
        Else
            m_Sidebar.Show vbModeless
        End If
    End If

    Exit Sub
ErrHandler:
    ' Sidebar may have been destroyed - recreate
    Set m_Sidebar = Nothing
    Set m_Sidebar = New frmSidebar
    m_Sidebar.Show vbModeless
End Sub

' ---------------------------------------------------------------------------
' Register keyboard shortcuts
' ---------------------------------------------------------------------------
Private Sub RegisterShortcuts()
    On Error Resume Next

    ' Ctrl+Shift+E: Toggle sidebar
    Application.OnKey "^+e", "modMain.ToggleSidebar"

    ' Ctrl+Shift+P: Run parser
    Application.OnKey "^+p", "modMain.QuickParse"

    ' Ctrl+Shift+D: Deploy
    Application.OnKey "^+d", "modMain.QuickDeploy"

    ' Ctrl+Shift+O: Open file
    Application.OnKey "^+o", "modMain.QuickOpen"

    ' Ctrl+Shift+S: Save file
    Application.OnKey "^+s", "modMain.QuickSave"

    ' Ctrl+Z: Undo (within editor sheet)
    Application.OnKey "^z", "modMain.SmartUndo"

    ' Ctrl+Y: Redo (within editor sheet)
    Application.OnKey "^y", "modMain.SmartRedo"

    ' Ctrl+Shift+G: Generate VBA via Copilot
    Application.OnKey "^+g", "modMain.QuickGenerate"
End Sub

' ---------------------------------------------------------------------------
' Unregister keyboard shortcuts (restore defaults)
' ---------------------------------------------------------------------------
Private Sub UnregisterShortcuts()
    On Error Resume Next
    Application.OnKey "^+e"
    Application.OnKey "^+p"
    Application.OnKey "^+d"
    Application.OnKey "^+o"
    Application.OnKey "^+s"
    Application.OnKey "^z"
    Application.OnKey "^y"
    Application.OnKey "^+g"
End Sub

' ---------------------------------------------------------------------------
' Quick action handlers (called by shortcuts)
' ---------------------------------------------------------------------------
Public Sub QuickParse()
    If Not m_Initialized Then StartVBAIEditor
    modEditor.RunParserOnActiveFile
End Sub

Public Sub QuickDeploy()
    If Not m_Initialized Then StartVBAIEditor
    Dim sFile As String
    sFile = modEditor.ActiveFilePath
    If Len(sFile) > 0 Then
        modDeployment.DeployFromEditor sFile, modEditor.GetOpenFiles
    Else
        MsgBox "No file open to deploy.", vbInformation
    End If
End Sub

Public Sub QuickOpen()
    If Not m_Initialized Then StartVBAIEditor
    modEditor.OpenFileDialog
End Sub

Public Sub QuickSave()
    If Not m_Initialized Then Exit Sub
    modEditor.SaveActiveFile
End Sub

Public Sub QuickGenerate()
    If Not m_Initialized Then StartVBAIEditor
    modCopilotBridge.GenerateVBACode
End Sub

Public Sub SmartUndo()
    ' Only intercept on Editor sheet
    On Error Resume Next
    If ActiveSheet.Name = "Editor" Then
        If ActiveCell.Row >= 4 Then  ' ROW_CODE_START
            modUndoRedo.Undo ActiveSheet
            Exit Sub
        End If
    End If
    ' Fall through to default Excel undo
    Application.Undo
End Sub

Public Sub SmartRedo()
    On Error Resume Next
    If ActiveSheet.Name = "Editor" Then
        If ActiveCell.Row >= 4 Then
            modUndoRedo.Redo ActiveSheet
            Exit Sub
        End If
    End If
    Application.Repeat
End Sub

' ---------------------------------------------------------------------------
' Worksheet event handlers (wired from ThisWorkbook or sheet code-behind)
' ---------------------------------------------------------------------------
Public Sub HandleEditorSelectionChange(ByVal Target As Range)
    On Error Resume Next
    If Not m_Initialized Then Exit Sub

    ' Toolbar clicks (Row 1)
    If Target.Row = 1 Then
        modEditor.HandleToolbarClick Target.Column
        Exit Sub
    End If

    ' Tab clicks (Row 2)
    If Target.Row = 2 Then
        modEditor.HandleTabClick Target.Column
        Exit Sub
    End If

    ' Code area - snapshot for undo
    If Target.Row >= 4 And Target.Column = 3 Then
        modUndoRedo.SnapshotBeforeEdit Target.Address, CStr(Target.Value)
    End If
End Sub

Public Sub HandleEditorChange(ByVal Target As Range)
    On Error Resume Next
    If Not m_Initialized Then Exit Sub
    If modUndoRedo.IsPerformingUndoRedo Then Exit Sub

    ' Code area changes
    If Target.Row >= 4 And Target.Column = 3 Then
        ' Record for undo
        modUndoRedo.RecordEdit Target.Address, CStr(Target.Value)

        ' Re-highlight the changed line
        Dim sLine As String
        sLine = CStr(Target.Value)
        If Len(sLine) > 0 And Len(sLine) <= 255 Then
            Dim state As clsEditorState
            ' Check if active file is VBA
            Dim sPath As String
            sPath = modEditor.ActiveFilePath
            If Len(sPath) > 0 Then
                Dim sExt As String
                sExt = LCase$(Mid$(sPath, InStrRev(sPath, ".") + 1))
                If sExt = "bas" Or sExt = "cls" Or sExt = "frm" Then
                    modEditor.HighlightSingleLine ActiveSheet, Target.Row, sLine
                End If
            End If
        End If

        ' Update line number if missing
        If Len(CStr(Target.Offset(0, -2).Value)) = 0 Then
            Target.Offset(0, -2).Value = Target.Row - 3
        End If
    End If
End Sub

Public Sub HandleFilesDoubleClick(ByVal Target As Range)
    On Error Resume Next
    If Not m_Initialized Then Exit Sub
    modFileManager.HandleFileDoubleClick Target.Row
End Sub

' ---------------------------------------------------------------------------
' Quick diff from editor
' ---------------------------------------------------------------------------
Public Sub QuickDiff()
    modFileDiff.DiffFileDialog ThisWorkbook
End Sub

' ---------------------------------------------------------------------------
' Show help/about
' ---------------------------------------------------------------------------
Public Sub ShowAbout()
    MsgBox "VBA AI Editor v1.0" & vbCrLf & vbCrLf & _
           "Self-contained VBA IDE inside Excel." & vbCrLf & _
           "Uses built-in Copilot for AI code generation." & vbCrLf & vbCrLf & _
           "Keyboard Shortcuts:" & vbCrLf & _
           "  Ctrl+Shift+E  Toggle sidebar" & vbCrLf & _
           "  Ctrl+Shift+P  Run parser/linter" & vbCrLf & _
           "  Ctrl+Shift+D  Deploy to VBA module" & vbCrLf & _
           "  Ctrl+Shift+O  Open file" & vbCrLf & _
           "  Ctrl+Shift+S  Save file" & vbCrLf & _
           "  Ctrl+Shift+G  Generate VBA via Copilot" & vbCrLf & _
           "  Ctrl+Z / Ctrl+Y  Undo/Redo in editor", _
           vbInformation, "About VBA AI Editor"
End Sub

' ---------------------------------------------------------------------------
' Properties
' ---------------------------------------------------------------------------
Public Property Get IsInitialized() As Boolean
    IsInitialized = m_Initialized
End Property
