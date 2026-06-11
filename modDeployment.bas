Attribute VB_Name = "modDeployment"
'===============================================================================
' Module:    modDeployment
' Purpose:   VBProject code injection with backup, validation gate, and
'            post-deploy verification. Deploys validated code from the editor
'            into actual VBA modules.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modDeployment"
Private Const BACKUP_SHEET As String = "Backups"

' VBComponent type constants
Private Const vbext_ct_StdModule As Long = 1
Private Const vbext_ct_ClassModule As Long = 2
Private Const vbext_ct_MSForm As Long = 3
Private Const vbext_ct_Document As Long = 100

' ---------------------------------------------------------------------------
' Check if VBProject access is available
' ---------------------------------------------------------------------------
Public Function CanAccessVBProject() As Boolean
    On Error Resume Next
    Dim test As Long
    test = ThisWorkbook.VBProject.VBComponents.Count
    CanAccessVBProject = (Err.Number = 0)
    On Error GoTo 0
End Function

' ---------------------------------------------------------------------------
' Main deployment entry point (called from editor)
' ---------------------------------------------------------------------------
Public Sub DeployFromEditor(ByVal sFilePath As String, ByVal openFiles As Object)
    On Error GoTo ErrHandler

    ' Check access
    If Not CanAccessVBProject() Then
        MsgBox "Cannot access VBA Project." & vbCrLf & vbCrLf & _
               "Enable in: File > Options > Trust Center > Trust Center Settings > " & _
               "Macro Settings > 'Trust access to the VBA project object model'", _
               vbExclamation, "Deploy Blocked"
        Exit Sub
    End If

    ' Get the code content
    If Not openFiles.Exists(sFilePath) Then
        MsgBox "File not found in editor state.", vbExclamation
        Exit Sub
    End If

    Dim state As clsEditorState
    Set state = openFiles(sFilePath)
    Dim sCode As String
    sCode = state.ToSt

    If Len(Trim$(sCode)) = 0 Then
        MsgBox "No code to deploy.", vbInformation
        Exit Sub
    End If

    ' Run parser validation first
    Dim vLines() As String
    vLines = state.GetLines

    modParser.InitParser
    Dim errors As Collection
    Set errors = modParser.Analyze(vLines)

    ' Check for hard errors
    Dim nErrors As Long
    Dim pe As clsParserError
    Dim v As Variant
    For Each v In errors
        Set pe = v
        If pe.Severity = sevError Then nErrors = nErrors + 1
    Next v

    If nErrors > 0 Then
        Dim ans As VbMsgBoxResult
        ans = MsgBox(nErrors & " error(s) found by parser." & vbCrLf & _
                      "Deploy anyway? (Not recommended)", _
                      vbYesNo + vbExclamation + vbDefaultButton2, "Parser Errors")
        If ans <> vbYes Then Exit Sub
    End If

    ' Determine module name and type
    Dim sModuleName As String
    sModuleName = state.FileName
    ' Strip extension
    Dim nDot As Long
    nDot = InStrRev(sModuleName, ".")
    If nDot > 0 Then sModuleName = Left$(sModuleName, nDot - 1)

    ' Check for Attribute VB_Name in code
    Dim sAttrName As String
    sAttrName = ExtractAttributeName(sCode)
    If Len(sAttrName) > 0 Then sModuleName = sAttrName

    Dim lModuleType As Long
    lModuleType = DetectModuleType(sCode, state.FileType)

    ' Ask user to confirm
    Dim sTypeDesc As String
    Select Case lModuleType
        Case vbext_ct_StdModule:  sTypeDesc = "Standard Module"
        Case vbext_ct_ClassModule: sTypeDesc = "Class Module"
        Case Else:                 sTypeDesc = "Standard Module"
    End Select

    ans = MsgBox("Deploy '" & sModuleName & "' as " & sTypeDesc & "?" & vbCrLf & _
                  vbCrLf & "Lines: " & state.LineCount, _
                  vbYesNo + vbQuestion, "Confirm Deploy")
    If ans <> vbYes Then Exit Sub

    ' Choose target workbook
    Dim targetWb As Workbook
    Set targetWb = ChooseTargetWorkbook()
    If targetWb Is Nothing Then Exit Sub

    ' Backup existing module if it exists
    BackupModule targetWb, sModuleName

    ' Deploy
    Dim bSuccess As Boolean
    bSuccess = InjectModule(targetWb, sModuleName, sCode, lModuleType)

    If bSuccess Then
        ' Post-deploy verification
        Dim sVerify As String
        sVerify = VerifyModule(targetWb, sModuleName)
        MsgBox "Deploy successful!" & vbCrLf & vbCrLf & sVerify, vbInformation, "Deployed"
    Else
        MsgBox "Deploy failed. Check the error log.", vbExclamation, "Deploy Error"
    End If

    Exit Sub
ErrHandler:
    MsgBox "Deploy error: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Inject code into a VBA module
' ---------------------------------------------------------------------------
Private Function InjectModule(ByVal wb As Workbook, ByVal sModuleName As String, _
                               ByVal sCode As String, ByVal lType As Long) As Boolean
    On Error GoTo ErrHandler

    Dim vbProj As Object
    Set vbProj = wb.VBProject

    ' Strip Attribute lines from code (they cause issues with AddFromString)
    sCode = StripAttributeLines(sCode)

    ' Check if module exists
    Dim comp As Object
    Dim bExists As Boolean
    On Error Resume Next
    Set comp = vbProj.VBComponents(sModuleName)
    bExists = (Not comp Is Nothing)
    On Error GoTo ErrHandler

    If bExists Then
        ' Check if it's a document module (can't delete, can only clear)
        If comp.Type = vbext_ct_Document Then
            ' Clear and rewrite
            Dim cm As Object
            Set cm = comp.CodeModule
            If cm.CountOfLines > 0 Then
                cm.DeleteLines 1, cm.CountOfLines
            End If
            If Len(Trim$(sCode)) > 0 Then
                cm.AddFromString sCode
            End If
        Else
            ' Delete and recreate
            vbProj.VBComponents.Remove comp
            Set comp = vbProj.VBComponents.Add(lType)
            comp.Name = sModuleName
            comp.CodeModule.AddFromString sCode
        End If
    Else
        ' Create new
        Set comp = vbProj.VBComponents.Add(lType)
        comp.Name = sModuleName
        comp.CodeModule.AddFromString sCode
    End If

    InjectModule = True
    Exit Function

ErrHandler:
    MsgBox "Injection error: " & Err.Description, vbExclamation, MODULE_NAME
    InjectModule = False
End Function

' ---------------------------------------------------------------------------
' Backup existing module code before overwriting
' ---------------------------------------------------------------------------
Private Sub BackupModule(ByVal wb As Workbook, ByVal sModuleName As String)
    On Error Resume Next

    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(sModuleName)
    If comp Is Nothing Then Exit Sub

    Dim cm As Object
    Set cm = comp.CodeModule
    If cm.CountOfLines = 0 Then Exit Sub

    Dim sCode As String
    sCode = cm.Lines(1, cm.CountOfLines)

    ' Save to Backups sheet
    Dim wbEditor As Workbook
    Set wbEditor = ThisWorkbook

    Dim ws As Worksheet
    Set ws = Nothing
    Set ws = wbEditor.Sheets(BACKUP_SHEET)
    If ws Is Nothing Then
        Set ws = wbEditor.Sheets.Add(After:=wbEditor.Sheets(wbEditor.Sheets.Count))
        ws.Name = BACKUP_SHEET
        ws.Visible = xlSheetVeryHidden
        ' Headers
        ws.Cells(1, 1).Value = "Module"
        ws.Cells(1, 2).Value = "Timestamp"
        ws.Cells(1, 3).Value = "Lines"
        ws.Cells(1, 4).Value = "Code"
        ws.Cells(1, 1).Font.Bold = True
    End If

    Dim lRow As Long
    lRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1

    ws.Cells(lRow, 1).Value = sModuleName
    ws.Cells(lRow, 2).Value = Format$(Now, "yyyy-mm-dd hh:mm:ss")
    ws.Cells(lRow, 3).Value = cm.CountOfLines
    ws.Cells(lRow, 4).Value = sCode

    ' Also try to save to filesystem
    On Error Resume Next
    Dim sBackupDir As String
    sBackupDir = ThisWorkbook.Path & "\backups"
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(sBackupDir) Then fso.CreateFolder sBackupDir

    Dim sBackupPath As String
    sBackupPath = sBackupDir & "\" & sModuleName & "_" & _
                  Format$(Now, "yyyymmdd_hhmmss") & ".bas"
    Dim nFile As Integer
    nFile = FreeFile
    Open sBackupPath For Output As #nFile
    Print #nFile, sCode
    Close #nFile
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------------
' Post-deploy verification
' ---------------------------------------------------------------------------
Private Function VerifyModule(ByVal wb As Workbook, ByVal sModuleName As String) As String
    On Error GoTo ErrHandler

    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(sModuleName)

    If comp Is Nothing Then
        VerifyModule = "FAILED: Module not found after deploy"
        Exit Function
    End If

    Dim cm As Object
    Set cm = comp.CodeModule
    Dim sResult As String

    sResult = "Module: " & sModuleName & vbCrLf
    sResult = sResult & "Type: " & GetTypeDesc(comp.Type) & vbCrLf
    sResult = sResult & "Lines: " & cm.CountOfLines & vbCrLf

    ' Try to enumerate procedures
    Dim procCount As Long
    procCount = 0
    Dim lLine As Long
    lLine = 1
    Do While lLine <= cm.CountOfLines
        Dim sProcName As String
        On Error Resume Next
        sProcName = cm.ProcOfLine(lLine, 0)  ' vbext_pk_Proc = 0
        On Error GoTo ErrHandler
        If Len(sProcName) > 0 Then
            procCount = procCount + 1
            Dim procLines As Long
            procLines = cm.ProcCountLines(sProcName, 0)
            lLine = lLine + procLines
        Else
            lLine = lLine + 1
        End If
    Loop

    sResult = sResult & "Procedures found: " & procCount

    VerifyModule = sResult
    Exit Function

ErrHandler:
    VerifyModule = "Verification error: " & Err.Description
End Function

' ---------------------------------------------------------------------------
' Let user choose target workbook for deployment
' ---------------------------------------------------------------------------
Private Function ChooseTargetWorkbook() As Workbook
    On Error GoTo ErrHandler

    If Application.Workbooks.Count <= 1 Then
        ' Only the add-in workbook is open - ask to create new
        Dim ans As VbMsgBoxResult
        ans = MsgBox("No target workbook is open." & vbCrLf & _
                      "Create a new workbook for deployment?", _
                      vbYesNo + vbQuestion, "Target Workbook")
        If ans = vbYes Then
            Set ChooseTargetWorkbook = Application.Workbooks.Add
        End If
        Exit Function
    End If

    ' Build list of open workbooks
    Dim wbList As String
    Dim i As Long
    For i = 1 To Application.Workbooks.Count
        If Application.Workbooks(i).Name <> ThisWorkbook.Name Then
            wbList = wbList & i & ". " & Application.Workbooks(i).Name & vbCrLf
        End If
    Next i

    Dim sChoice As String
    sChoice = InputBox("Choose target workbook:" & vbCrLf & vbCrLf & wbList, _
                        "Deploy Target", "1")
    If Len(sChoice) = 0 Then Exit Function

    Dim idx As Long
    idx = CLng(sChoice)
    If idx >= 1 And idx <= Application.Workbooks.Count Then
        Set ChooseTargetWorkbook = Application.Workbooks(idx)
    End If

    Exit Function
ErrHandler:
    Set ChooseTargetWorkbook = Nothing
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
Private Function DetectModuleType(ByVal sCode As String, ByVal sExt As String) As Long
    ' Check extension first
    If sExt = "cls" Then
        DetectModuleType = vbext_ct_ClassModule
        Exit Function
    End If

    ' Check code content
    If InStr(1, sCode, "Implements ", vbTextCompare) > 0 Or _
       InStr(1, sCode, "Property Get ", vbTextCompare) > 0 Or _
       InStr(1, sCode, "VB_Creatable", vbTextCompare) > 0 Or _
       InStr(1, sCode, "VB_PredeclaredId", vbTextCompare) > 0 Then
        DetectModuleType = vbext_ct_ClassModule
    Else
        DetectModuleType = vbext_ct_StdModule
    End If
End Function

Private Function ExtractAttributeName(ByVal sCode As String) As String
    Dim nPos As Long
    nPos = InStr(1, sCode, "Attribute VB_Name = """, vbTextCompare)
    If nPos > 0 Then
        Dim nStart As Long
        nStart = nPos + Len("Attribute VB_Name = """)
        Dim nEnd As Long
        nEnd = InStr(nStart, sCode, """")
        If nEnd > nStart Then
            ExtractAttributeName = Mid$(sCode, nStart, nEnd - nStart)
        End If
    End If
End Function

Private Function StripAttributeLines(ByVal sCode As String) As String
    Dim vLines() As String
    vLines = Split(sCode, vbCrLf)
    If UBound(vLines) < 0 Then
        vLines = Split(sCode, vbLf)
    End If

    Dim result As String
    Dim i As Long
    For i = LBound(vLines) To UBound(vLines)
        Dim sLine As String
        sLine = Trim$(vLines(i))
        If Left$(UCase$(sLine), 10) <> "ATTRIBUTE " Then
            If Len(result) > 0 Then result = result & vbCrLf
            result = result & vLines(i)
        End If
    Next i

    ' Also strip VERSION/BEGIN/END header block from .cls files
    If Left$(Trim$(result), 7) = "VERSION" Then
        Dim nEndBlock As Long
        nEndBlock = InStr(result, "END" & vbCrLf)
        If nEndBlock > 0 And nEndBlock < 200 Then
            result = Mid$(result, nEndBlock + Len("END" & vbCrLf))
        End If
    End If

    StripAttributeLines = result
End Function

Private Function GetTypeDesc(ByVal lType As Long) As String
    Select Case lType
        Case vbext_ct_StdModule:   GetTypeDesc = "Standard Module"
        Case vbext_ct_ClassModule: GetTypeDesc = "Class Module"
        Case vbext_ct_MSForm:      GetTypeDesc = "UserForm"
        Case vbext_ct_Document:    GetTypeDesc = "Document Module"
        Case Else:                  GetTypeDesc = "Unknown (" & lType & ")"
    End Select
End Function

' ---------------------------------------------------------------------------
' List all VBA modules in a workbook (for sidebar display)
' ---------------------------------------------------------------------------
Public Function ListModules(Optional ByVal wb As Workbook = Nothing) As Collection
    On Error GoTo ErrHandler
    Dim result As New Collection

    If wb Is Nothing Then Set wb = ActiveWorkbook
    If wb Is Nothing Then Set ListModules = result: Exit Function

    If Not CanAccessVBProject() Then
        Set ListModules = result
        Exit Function
    End If

    Dim comp As Object
    For Each comp In wb.VBProject.VBComponents
        result.Add Array(comp.Name, GetTypeDesc(comp.Type), _
                          comp.CodeModule.CountOfLines)
    Next comp

    Set ListModules = result
    Exit Function

ErrHandler:
    Set ListModules = New Collection
End Function

' ---------------------------------------------------------------------------
' Read module source code from a workbook
' ---------------------------------------------------------------------------
Public Function ReadModuleCode(ByVal sModuleName As String, _
                                Optional ByVal wb As Workbook = Nothing) As String
    On Error GoTo ErrHandler
    If wb Is Nothing Then Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Function

    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(sModuleName)
    If comp Is Nothing Then Exit Function

    Dim cm As Object
    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then
        ReadModuleCode = cm.Lines(1, cm.CountOfLines)
    End If

    Exit Function
ErrHandler:
    ReadModuleCode = ""
End Function
