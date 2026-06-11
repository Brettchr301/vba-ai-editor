Attribute VB_Name = "modFileManager"
'===============================================================================
' Module:    modFileManager
' Purpose:   FileSystemObject-based directory browser, file CRUD, text I/O.
'            Renders directory tree on the "Files" sheet.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modFileManager"
Private Const FILES_SHEET As String = "Files"

' Column layout for Files sheet
Private Const FCOL_NAME As Long = 1      ' Display name with indentation
Private Const FCOL_PATH As Long = 2      ' Full path (hidden)
Private Const FCOL_SIZE As Long = 3      ' File size
Private Const FCOL_DATE As Long = 4      ' Modified date
Private Const FCOL_TYPE As Long = 5      ' File type/extension
Private Const FCOL_DEPTH As Long = 6     ' Nesting depth (hidden)
Private Const FCOL_ISFOLDER As Long = 7  ' Boolean flag (hidden)

Private Const FROW_HEADER As Long = 2
Private Const FROW_PATH_BAR As Long = 1
Private Const FROW_START As Long = 3

' Supported text file extensions
Private Const TEXT_EXTENSIONS As String = _
    ".bas,.cls,.frm,.py,.js,.ts,.sql,.csv,.txt,.json,.xml,.html,.css,.md," & _
    ".bat,.ps1,.sh,.vbs,.ini,.cfg,.log,.yaml,.yml,.toml,.env,.gitignore"

' ---------------------------------------------------------------------------
' Module state
' ---------------------------------------------------------------------------
Private m_CurrentPath As String
Private m_FileSheet As Worksheet
Private m_FSO As Object

' ---------------------------------------------------------------------------
' Initialize file manager
' ---------------------------------------------------------------------------
Public Sub InitFileManager(ByVal wb As Workbook, Optional ByVal sStartPath As String = "")
    On Error GoTo ErrHandler

    Set m_FSO = CreateObject("Scripting.FileSystemObject")

    ' Get or create Files sheet
    On Error Resume Next
    Set m_FileSheet = wb.Sheets(FILES_SHEET)
    On Error GoTo ErrHandler
    If m_FileSheet Is Nothing Then
        Set m_FileSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        m_FileSheet.Name = FILES_SHEET
    End If

    SetupFilesSheet

    If Len(sStartPath) = 0 Then
        sStartPath = Environ$("USERPROFILE") & "\Documents"
    End If

    NavigateTo sStartPath

    Exit Sub
ErrHandler:
    MsgBox "File manager init error: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Setup the Files sheet layout
' ---------------------------------------------------------------------------
Private Sub SetupFilesSheet()
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = m_FileSheet

    ' Path bar
    ws.Cells(FROW_PATH_BAR, 1).Value = "Path:"
    With ws.Range(ws.Cells(FROW_PATH_BAR, 1), ws.Cells(FROW_PATH_BAR, 7))
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With

    ' Headers
    ws.Cells(FROW_HEADER, FCOL_NAME).Value = "Name"
    ws.Cells(FROW_HEADER, FCOL_SIZE).Value = "Size"
    ws.Cells(FROW_HEADER, FCOL_DATE).Value = "Modified"
    ws.Cells(FROW_HEADER, FCOL_TYPE).Value = "Type"
    With ws.Range(ws.Cells(FROW_HEADER, 1), ws.Cells(FROW_HEADER, 7))
        .Font.Bold = True
        .Interior.Color = RGB(230, 230, 230)
    End With

    ' Column widths
    ws.Columns(FCOL_NAME).ColumnWidth = 50
    ws.Columns(FCOL_PATH).ColumnWidth = 0.5  ' Hidden
    ws.Columns(FCOL_SIZE).ColumnWidth = 12
    ws.Columns(FCOL_DATE).ColumnWidth = 18
    ws.Columns(FCOL_TYPE).ColumnWidth = 10
    ws.Columns(FCOL_DEPTH).ColumnWidth = 0.5   ' Hidden
    ws.Columns(FCOL_ISFOLDER).ColumnWidth = 0.5 ' Hidden

    ws.Columns(FCOL_PATH).Hidden = True
    ws.Columns(FCOL_DEPTH).Hidden = True
    ws.Columns(FCOL_ISFOLDER).Hidden = True
End Sub

' ---------------------------------------------------------------------------
' Navigate to a directory and list its contents
' ---------------------------------------------------------------------------
Public Sub NavigateTo(ByVal sPath As String)
    On Error GoTo ErrHandler
    If m_FSO Is Nothing Then Set m_FSO = CreateObject("Scripting.FileSystemObject")
    If Not m_FSO.FolderExists(sPath) Then
        MsgBox "Folder not found: " & sPath, vbExclamation
        Exit Sub
    End If

    m_CurrentPath = sPath

    Application.ScreenUpdating = False

    ' Update path bar
    m_FileSheet.Cells(FROW_PATH_BAR, 2).Value = sPath

    ' Clear listing
    Dim lastRow As Long
    lastRow = m_FileSheet.Cells(m_FileSheet.Rows.Count, FCOL_NAME).End(xlUp).Row
    If lastRow >= FROW_START Then
        m_FileSheet.Range(m_FileSheet.Cells(FROW_START, 1), _
                          m_FileSheet.Cells(lastRow, FCOL_ISFOLDER)).ClearContents
        m_FileSheet.Range(m_FileSheet.Cells(FROW_START, 1), _
                          m_FileSheet.Cells(lastRow, FCOL_ISFOLDER)).Interior.ColorIndex = xlNone
    End If

    Dim lRow As Long
    lRow = FROW_START

    ' Add parent directory link
    If Len(m_FSO.GetParentFolderName(sPath)) > 0 Then
        m_FileSheet.Cells(lRow, FCOL_NAME).Value = "[..] Parent Directory"
        m_FileSheet.Cells(lRow, FCOL_PATH).Value = m_FSO.GetParentFolderName(sPath)
        m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value = "1"
        m_FileSheet.Cells(lRow, FCOL_DEPTH).Value = 0
        m_FileSheet.Cells(lRow, FCOL_NAME).Font.Color = RGB(0, 100, 200)
        lRow = lRow + 1
    End If

    ' List folders first
    Dim folder As Object
    Dim subfolder As Object
    Set folder = m_FSO.GetFolder(sPath)

    On Error Resume Next
    For Each subfolder In folder.SubFolders
        If Err.Number <> 0 Then
            Err.Clear
            GoTo NextSubFolder
        End If
        m_FileSheet.Cells(lRow, FCOL_NAME).Value = "[+] " & subfolder.Name & "\"
        m_FileSheet.Cells(lRow, FCOL_PATH).Value = subfolder.Path
        m_FileSheet.Cells(lRow, FCOL_SIZE).Value = "<DIR>"
        m_FileSheet.Cells(lRow, FCOL_DATE).Value = Format$(subfolder.DateLastModified, "yyyy-mm-dd hh:mm")
        m_FileSheet.Cells(lRow, FCOL_TYPE).Value = "Folder"
        m_FileSheet.Cells(lRow, FCOL_DEPTH).Value = 0
        m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value = "1"
        m_FileSheet.Cells(lRow, FCOL_NAME).Font.Color = RGB(0, 100, 200)
        m_FileSheet.Cells(lRow, FCOL_NAME).Font.Bold = True
        lRow = lRow + 1
NextSubFolder:
    Next subfolder
    On Error GoTo ErrHandler

    ' List files
    Dim file As Object
    For Each file In folder.Files
        m_FileSheet.Cells(lRow, FCOL_NAME).Value = "    " & file.Name
        m_FileSheet.Cells(lRow, FCOL_PATH).Value = file.Path
        m_FileSheet.Cells(lRow, FCOL_SIZE).Value = FormatFileSize(file.Size)
        m_FileSheet.Cells(lRow, FCOL_DATE).Value = Format$(file.DateLastModified, "yyyy-mm-dd hh:mm")
        Dim sExt As String
        sExt = LCase$(m_FSO.GetExtensionName(file.Name))
        m_FileSheet.Cells(lRow, FCOL_TYPE).Value = sExt
        m_FileSheet.Cells(lRow, FCOL_DEPTH).Value = 0
        m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value = "0"
        m_FileSheet.Cells(lRow, FCOL_NAME).Font.Color = RGB(0, 0, 0)
        m_FileSheet.Cells(lRow, FCOL_NAME).Font.Bold = False

        ' Color code by type
        If IsTextFile(sExt) Then
            m_FileSheet.Cells(lRow, FCOL_TYPE).Font.Color = RGB(0, 128, 0)
        End If

        lRow = lRow + 1
    Next file

    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Error navigating: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Handle double-click on Files sheet (navigate or open)
' ---------------------------------------------------------------------------
Public Sub HandleFileDoubleClick(ByVal lRow As Long)
    On Error GoTo ErrHandler
    If m_FileSheet Is Nothing Then Exit Sub
    If lRow < FROW_START Then Exit Sub

    Dim sPath As String
    sPath = CStr(m_FileSheet.Cells(lRow, FCOL_PATH).Value)
    If Len(sPath) = 0 Then Exit Sub

    Dim bIsFolder As String
    bIsFolder = CStr(m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value)

    If bIsFolder = "1" Then
        NavigateTo sPath
    Else
        ' Check if it's a text file we can open
        Dim sExt As String
        sExt = LCase$(m_FSO.GetExtensionName(sPath))
        If IsTextFile(sExt) Then
            modEditor.OpenFile sPath
        Else
            MsgBox "Cannot open binary file: " & m_FSO.GetFileName(sPath), vbInformation
        End If
    End If

    Exit Sub
ErrHandler:
    MsgBox "Error: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' File CRUD operations
' ---------------------------------------------------------------------------
Public Sub CreateNewFile(Optional ByVal sName As String = "")
    On Error GoTo ErrHandler
    If Len(m_CurrentPath) = 0 Then Exit Sub

    If Len(sName) = 0 Then
        sName = InputBox("Enter new file name:", "Create File", "NewModule.bas")
        If Len(sName) = 0 Then Exit Sub
    End If

    Dim sFullPath As String
    sFullPath = m_CurrentPath & "\" & sName

    If m_FSO.FileExists(sFullPath) Then
        MsgBox "File already exists: " & sName, vbExclamation
        Exit Sub
    End If

    ' Create empty file
    Dim nFile As Integer
    nFile = FreeFile
    Open sFullPath For Output As #nFile
    Close #nFile

    NavigateTo m_CurrentPath  ' Refresh
    Exit Sub
ErrHandler:
    MsgBox "Error creating file: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

Public Sub CreateNewFolder(Optional ByVal sName As String = "")
    On Error GoTo ErrHandler
    If Len(m_CurrentPath) = 0 Then Exit Sub

    If Len(sName) = 0 Then
        sName = InputBox("Enter new folder name:", "Create Folder", "NewFolder")
        If Len(sName) = 0 Then Exit Sub
    End If

    Dim sFullPath As String
    sFullPath = m_CurrentPath & "\" & sName

    If m_FSO.FolderExists(sFullPath) Then
        MsgBox "Folder already exists: " & sName, vbExclamation
        Exit Sub
    End If

    m_FSO.CreateFolder sFullPath
    NavigateTo m_CurrentPath
    Exit Sub
ErrHandler:
    MsgBox "Error creating folder: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

Public Sub DeleteSelected(ByVal lRow As Long)
    On Error GoTo ErrHandler
    If m_FileSheet Is Nothing Then Exit Sub

    Dim sPath As String
    sPath = CStr(m_FileSheet.Cells(lRow, FCOL_PATH).Value)
    If Len(sPath) = 0 Then Exit Sub

    Dim sName As String
    sName = m_FSO.GetFileName(sPath)

    Dim ans As VbMsgBoxResult
    ans = MsgBox("Delete '" & sName & "'?" & vbCrLf & sPath, _
                  vbYesNo + vbQuestion + vbDefaultButton2, "Confirm Delete")
    If ans <> vbYes Then Exit Sub

    If CStr(m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value) = "1" Then
        m_FSO.DeleteFolder sPath, True
    Else
        m_FSO.DeleteFile sPath, True
    End If

    NavigateTo m_CurrentPath
    Exit Sub
ErrHandler:
    MsgBox "Error deleting: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

Public Sub RenameSelected(ByVal lRow As Long)
    On Error GoTo ErrHandler
    If m_FileSheet Is Nothing Then Exit Sub

    Dim sPath As String
    sPath = CStr(m_FileSheet.Cells(lRow, FCOL_PATH).Value)
    If Len(sPath) = 0 Then Exit Sub

    Dim sOldName As String
    sOldName = m_FSO.GetFileName(sPath)

    Dim sNewName As String
    sNewName = InputBox("Enter new name:", "Rename", sOldName)
    If Len(sNewName) = 0 Or sNewName = sOldName Then Exit Sub

    Dim sParent As String
    sParent = m_FSO.GetParentFolderName(sPath)
    Dim sNewPath As String
    sNewPath = sParent & "\" & sNewName

    If CStr(m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value) = "1" Then
        m_FSO.MoveFolder sPath, sNewPath
    Else
        m_FSO.MoveFile sPath, sNewPath
    End If

    NavigateTo m_CurrentPath
    Exit Sub
ErrHandler:
    MsgBox "Error renaming: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

Public Sub CopySelected(ByVal lRow As Long)
    On Error GoTo ErrHandler
    If m_FileSheet Is Nothing Then Exit Sub

    Dim sPath As String
    sPath = CStr(m_FileSheet.Cells(lRow, FCOL_PATH).Value)
    If Len(sPath) = 0 Then Exit Sub

    Dim sName As String
    sName = m_FSO.GetFileName(sPath)

    Dim sNewName As String
    sNewName = InputBox("Copy as:", "Copy File", "Copy_of_" & sName)
    If Len(sNewName) = 0 Then Exit Sub

    Dim sNewPath As String
    sNewPath = m_FSO.GetParentFolderName(sPath) & "\" & sNewName

    If CStr(m_FileSheet.Cells(lRow, FCOL_ISFOLDER).Value) = "1" Then
        m_FSO.CopyFolder sPath, sNewPath
    Else
        m_FSO.CopyFile sPath, sNewPath
    End If

    NavigateTo m_CurrentPath
    Exit Sub
ErrHandler:
    MsgBox "Error copying: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Get selected file path from Files sheet
' ---------------------------------------------------------------------------
Public Function GetSelectedFilePath() As String
    On Error Resume Next
    If m_FileSheet Is Nothing Then Exit Function
    Dim lRow As Long
    lRow = m_FileSheet.Cells(m_FileSheet.Rows.Count, 1).End(xlUp).Row
    ' Use active cell row
    If Not ActiveCell Is Nothing Then
        If ActiveCell.Parent.Name = FILES_SHEET Then
            lRow = ActiveCell.Row
        End If
    End If
    If lRow >= FROW_START Then
        GetSelectedFilePath = CStr(m_FileSheet.Cells(lRow, FCOL_PATH).Value)
    End If
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
Private Function FormatFileSize(ByVal lSize As Long) As String
    If lSize < 1024 Then
        FormatFileSize = lSize & " B"
    ElseIf lSize < 1048576 Then
        FormatFileSize = Format$(lSize / 1024, "#,##0.0") & " KB"
    Else
        FormatFileSize = Format$(lSize / 1048576, "#,##0.0") & " MB"
    End If
End Function

Private Function IsTextFile(ByVal sExt As String) As Boolean
    If Len(sExt) = 0 Then Exit Function
    If Left$(sExt, 1) <> "." Then sExt = "." & sExt
    IsTextFile = (InStr(1, TEXT_EXTENSIONS, LCase$(sExt), vbTextCompare) > 0)
End Function

Public Property Get CurrentPath() As String
    CurrentPath = m_CurrentPath
End Property

Public Property Get FileSheet() As Worksheet
    Set FileSheet = m_FileSheet
End Property
