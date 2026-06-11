' ============================================================================
' INSTALL.vbs - VBA AI Editor Installer
'
' Run this script to create the .xlam add-in from the source files.
' Right-click > Run with cscript, or: cscript INSTALL.vbs
'
' What it does:
' 1. Creates a new Excel workbook
' 2. Imports all .bas, .cls, .frm modules
' 3. Creates the required sheets
' 4. Saves as .xlam add-in
' ============================================================================

Option Explicit

Dim xl, wb, fso, scriptDir, addInPath
Dim vbProj

Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
addInPath = scriptDir & "\VBAIEditor.xlam"

WScript.Echo "VBA AI Editor Installer"
WScript.Echo "======================="
WScript.Echo ""
WScript.Echo "Source directory: " & scriptDir
WScript.Echo "Output: " & addInPath
WScript.Echo ""

' Check for existing
If fso.FileExists(addInPath) Then
    WScript.Echo "WARNING: " & addInPath & " already exists."
    WScript.Echo "It will be overwritten."
    WScript.Echo ""
End If

' Start Excel
WScript.Echo "Starting Excel..."
Set xl = CreateObject("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False

' Create new workbook
Set wb = xl.Workbooks.Add
Set vbProj = wb.VBProject

' Check VBProject access
On Error Resume Next
Dim testCount
testCount = vbProj.VBComponents.Count
If Err.Number <> 0 Then
    WScript.Echo ""
    WScript.Echo "ERROR: Cannot access VBA Project."
    WScript.Echo "Enable in Excel: File > Options > Trust Center > Trust Center Settings >"
    WScript.Echo "Macro Settings > 'Trust access to the VBA project object model'"
    WScript.Echo ""
    wb.Close False
    xl.Quit
    WScript.Quit 1
End If
On Error GoTo 0

' Import standard modules
WScript.Echo "Importing modules..."
Dim modules, modName
modules = Array("modMain", "modWin32API", "modCopilotBridge", "modParser", _
                "modParserRules", "modFileManager", "modFileDiff", "modEditor", _
                "modEditorThemes", "modDeployment", "modUndoRedo")

Dim m
For Each m In modules
    Dim basPath
    basPath = scriptDir & "\" & m & ".bas"
    If fso.FileExists(basPath) Then
        vbProj.VBComponents.Import basPath
        WScript.Echo "  + " & m & ".bas"
    Else
        WScript.Echo "  ! MISSING: " & m & ".bas"
    End If
Next

' Import class modules
Dim classes
classes = Array("clsToken", "clsParserError", "clsBlockStack", _
                "clsFileNode", "clsUndoAction", "clsEditorState")

For Each m In classes
    Dim clsPath
    clsPath = scriptDir & "\" & m & ".cls"
    If fso.FileExists(clsPath) Then
        vbProj.VBComponents.Import clsPath
        WScript.Echo "  + " & m & ".cls"
    Else
        WScript.Echo "  ! MISSING: " & m & ".cls"
    End If
Next

' Import UserForms
Dim forms
forms = Array("frmSidebar", "frmFileDialog")

For Each m In forms
    Dim frmPath
    frmPath = scriptDir & "\" & m & ".frm"
    If fso.FileExists(frmPath) Then
        vbProj.VBComponents.Import frmPath
        WScript.Echo "  + " & m & ".frm"
    Else
        WScript.Echo "  ! MISSING: " & m & ".frm"
    End If
Next

' Write ThisWorkbook code
WScript.Echo "Writing ThisWorkbook code..."
Dim twbCode
twbCode = "Option Explicit" & vbCrLf & _
          "" & vbCrLf & _
          "Private Sub Workbook_Open()" & vbCrLf & _
          "    Application.OnTime Now + TimeValue(""00:00:02""), ""modMain.StartVBAIEditor""" & vbCrLf & _
          "End Sub" & vbCrLf & _
          "" & vbCrLf & _
          "Private Sub Workbook_BeforeClose(Cancel As Boolean)" & vbCrLf & _
          "    On Error Resume Next" & vbCrLf & _
          "    modMain.StopVBAIEditor" & vbCrLf & _
          "End Sub" & vbCrLf & _
          "" & vbCrLf & _
          "Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)" & vbCrLf & _
          "    On Error Resume Next" & vbCrLf & _
          "    If Sh.Name = ""Editor"" Then modMain.HandleEditorSelectionChange Target" & vbCrLf & _
          "End Sub" & vbCrLf & _
          "" & vbCrLf & _
          "Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)" & vbCrLf & _
          "    On Error Resume Next" & vbCrLf & _
          "    If Sh.Name = ""Editor"" Then modMain.HandleEditorChange Target" & vbCrLf & _
          "End Sub" & vbCrLf & _
          "" & vbCrLf & _
          "Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)" & vbCrLf & _
          "    On Error Resume Next" & vbCrLf & _
          "    If Sh.Name = ""Files"" Then" & vbCrLf & _
          "        Cancel = True" & vbCrLf & _
          "        modMain.HandleFilesDoubleClick Target" & vbCrLf & _
          "    End If" & vbCrLf & _
          "End Sub"

Dim twbModule
Set twbModule = vbProj.VBComponents("ThisWorkbook")
twbModule.CodeModule.AddFromString twbCode

' Create sheets
WScript.Echo "Creating sheets..."
Dim sheetNames
sheetNames = Array("Editor", "Compiler Output", "Files", "Diff", "Backups", "_Config", "_State")

Dim sn
For Each sn In sheetNames
    Dim ws
    Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
    ws.Name = CStr(sn)
    WScript.Echo "  + Sheet: " & sn
    ' Hide internal sheets
    If Left(CStr(sn), 1) = "_" Or CStr(sn) = "Backups" Then
        ws.Visible = -1  ' xlSheetVeryHidden = -1 doesn't work in VBScript
    End If
Next

' Delete default Sheet1
On Error Resume Next
xl.DisplayAlerts = False
wb.Sheets("Sheet1").Delete
On Error GoTo 0

' Save as .xlam
WScript.Echo ""
WScript.Echo "Saving as .xlam..."
wb.SaveAs addInPath, 55  ' xlOpenXMLAddIn = 55
wb.Close False

xl.Quit
Set xl = Nothing

WScript.Echo ""
WScript.Echo "SUCCESS! Add-in created at:"
WScript.Echo "  " & addInPath
WScript.Echo ""
WScript.Echo "To install:"
WScript.Echo "  1. Open Excel"
WScript.Echo "  2. File > Options > Add-ins"
WScript.Echo "  3. Manage: Excel Add-ins > Go"
WScript.Echo "  4. Browse > Select VBAIEditor.xlam"
WScript.Echo "  5. Check the box and click OK"
WScript.Echo ""
WScript.Echo "Or just double-click the .xlam file."
WScript.Echo ""
WScript.Echo "Keyboard shortcuts (after loading):"
WScript.Echo "  Ctrl+Shift+E  Toggle sidebar"
WScript.Echo "  Ctrl+Shift+P  Run parser"
WScript.Echo "  Ctrl+Shift+D  Deploy code"
WScript.Echo "  Ctrl+Shift+O  Open file"
WScript.Echo "  Ctrl+Shift+S  Save file"
WScript.Echo "  Ctrl+Shift+G  Generate VBA via Copilot"
