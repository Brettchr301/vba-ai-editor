' ============================================================================
' CreateEditorWorkbook.vbs
' Creates a ready-to-use VBAIEditor.xlsm with the module already imported
' and ThisWorkbook code wired up for auto-start.
'
' Run: double-click this file, or: cscript CreateEditorWorkbook.vbs
' ============================================================================
Option Explicit

Dim fso, xl, wb, vbProj, scriptDir, basPath, xlsmPath

Set fso = CreateObject("Scripting.FileSystemObject")
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
basPath = scriptDir & "\VBAIEditor.bas"
xlsmPath = scriptDir & "\VBAIEditor.xlsm"

WScript.Echo "VBA AI Editor - Workbook Creator"
WScript.Echo "================================"
WScript.Echo ""

' Check source file exists
If Not fso.FileExists(basPath) Then
    WScript.Echo "ERROR: VBAIEditor.bas not found at:"
    WScript.Echo "  " & basPath
    WScript.Echo ""
    WScript.Echo "Make sure this script is in the same folder as VBAIEditor.bas"
    WScript.Quit 1
End If

' Check for existing output
If fso.FileExists(xlsmPath) Then
    WScript.Echo "WARNING: " & xlsmPath & " already exists."
    WScript.Echo "It will be overwritten."
    WScript.Echo ""
End If

' Start Excel
WScript.Echo "Starting Excel..."
Set xl = CreateObject("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False

' Create new workbook
WScript.Echo "Creating workbook..."
Set wb = xl.Workbooks.Add
Set vbProj = wb.VBProject

' Check VBProject access
On Error Resume Next
Dim testCount
testCount = vbProj.VBComponents.Count
If Err.Number <> 0 Then
    WScript.Echo ""
    WScript.Echo "ERROR: Cannot access VBA Project."
    WScript.Echo ""
    WScript.Echo "Fix this ONCE in Excel, then re-run this script:"
    WScript.Echo "  1. Open Excel"
    WScript.Echo "  2. File > Options > Trust Center"
    WScript.Echo "  3. Trust Center Settings > Macro Settings"
    WScript.Echo "  4. Check 'Trust access to the VBA project object model'"
    WScript.Echo "  5. Click OK, close Excel, re-run this script"
    WScript.Echo ""
    wb.Close False
    xl.Quit
    WScript.Quit 1
End If
On Error GoTo 0

' Import the module - try Import first, fall back to AddFromString
WScript.Echo "Importing VBAIEditor.bas (" & fso.GetFile(basPath).Size & " bytes)..."

On Error Resume Next
vbProj.VBComponents.Import basPath
If Err.Number <> 0 Then
    WScript.Echo "  Import method failed (" & Err.Description & "), using AddFromString..."
    Err.Clear

    ' Read the .bas file content, skip the Attribute VB_Name line
    Dim basTS, basContent, basLines, cleanContent, bLine
    Set basTS = fso.OpenTextFile(basPath, 1)
    basContent = basTS.ReadAll
    basTS.Close

    ' Strip Attribute lines
    basLines = Split(basContent, vbCrLf)
    cleanContent = ""
    Dim skipLine
    For Each bLine In basLines
        skipLine = False
        If Left(UCase(LTrim(bLine)), 10) = "ATTRIBUTE " Then skipLine = True
        If Not skipLine Then
            If Len(cleanContent) > 0 Then cleanContent = cleanContent & vbCrLf
            cleanContent = cleanContent & bLine
        End If
    Next

    ' Create a new standard module and add the code
    Dim newMod
    Set newMod = vbProj.VBComponents.Add(1) ' 1 = vbext_ct_StdModule
    If Err.Number <> 0 Then
        WScript.Echo "ERROR: Cannot add module - " & Err.Description
        wb.Close False
        xl.Quit
        WScript.Quit 1
    End If
    newMod.Name = "VBAIEditor"
    If Err.Number <> 0 Then
        WScript.Echo "  Warning: Could not rename module - " & Err.Description
        Err.Clear
    End If
    newMod.CodeModule.AddFromString cleanContent
    If Err.Number <> 0 Then
        WScript.Echo "ERROR: AddFromString failed - " & Err.Description
        wb.Close False
        xl.Quit
        WScript.Quit 1
    End If
End If
On Error GoTo 0
WScript.Echo "  + VBAIEditor module imported (" & vbProj.VBComponents.Count & " components)"

' Write ThisWorkbook auto-start code
WScript.Echo "Writing ThisWorkbook auto-start code..."
Dim twbModule
Set twbModule = vbProj.VBComponents("ThisWorkbook")

Dim twbCode
twbCode = "Option Explicit" & vbCrLf & _
    "" & vbCrLf & _
    "Private Sub Workbook_Open()" & vbCrLf & _
    "    ' Auto-start the VBA AI Editor 2 seconds after workbook opens" & vbCrLf & _
    "    Application.OnTime Now + TimeValue(""00:00:02""), ""VBAIEditor.StartVBAIEditor""" & vbCrLf & _
    "End Sub" & vbCrLf & _
    "" & vbCrLf & _
    "Private Sub Workbook_BeforeClose(Cancel As Boolean)" & vbCrLf & _
    "    On Error Resume Next" & vbCrLf & _
    "    VBAIEditor.StopVBAIEditor" & vbCrLf & _
    "End Sub" & vbCrLf & _
    "" & vbCrLf & _
    "Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)" & vbCrLf & _
    "    On Error Resume Next" & vbCrLf & _
    "    If Sh.Name = ""Editor"" And Target.Row = 1 Then" & vbCrLf & _
    "        Select Case Target.Column" & vbCrLf & _
    "            Case 3: VBAIEditor.CommandPrompt" & vbCrLf & _
    "            Case 4: VBAIEditor.OpenFileInEditor" & vbCrLf & _
    "            Case 5: VBAIEditor.RunParser" & vbCrLf & _
    "            Case 6: VBAIEditor.DeployCode" & vbCrLf & _
    "            Case 7: VBAIEditor.BrowseFiles" & vbCrLf & _
    "            Case 8: VBAIEditor.AskCopilot" & vbCrLf & _
    "            Case 9: VBAIEditor.TestParser" & vbCrLf & _
    "        End Select" & vbCrLf & _
    "    End If" & vbCrLf & _
    "End Sub"

twbModule.CodeModule.AddFromString twbCode
WScript.Echo "  + ThisWorkbook code written (auto-start + toolbar clicks)"

' Rename Sheet1 to something useful
On Error Resume Next
wb.Sheets("Sheet1").Name = "Workspace"
On Error GoTo 0

' Save as .xlsm (macro-enabled workbook)
WScript.Echo ""
WScript.Echo "Saving as .xlsm..."
wb.SaveAs xlsmPath, 52  ' xlOpenXMLWorkbookMacroEnabled = 52
wb.Close False

xl.Quit
Set xl = Nothing

WScript.Echo ""
WScript.Echo "=============================================="
WScript.Echo " SUCCESS!"
WScript.Echo "=============================================="
WScript.Echo ""
WScript.Echo "Created: " & xlsmPath
WScript.Echo ""
WScript.Echo "TO USE:"
WScript.Echo "  1. Double-click VBAIEditor.xlsm to open it"
WScript.Echo "  2. Click 'Enable Macros' when prompted"
WScript.Echo "  3. Editor starts automatically in 2 seconds"
WScript.Echo ""
WScript.Echo "SHORTCUTS:"
WScript.Echo "  Ctrl+Shift+C = Command Prompt (full control)"
WScript.Echo "  Ctrl+Shift+P = Parse/Lint code"
WScript.Echo "  Ctrl+Shift+D = Deploy to VBA module"
WScript.Echo "  Ctrl+Shift+O = Open file in editor"
WScript.Echo "  Ctrl+Shift+S = Save file"
WScript.Echo "  Ctrl+Shift+E = Browse files"
WScript.Echo "  Ctrl+Shift+G = Ask Copilot"
WScript.Echo "  Ctrl+Shift+F = Diff two files"
WScript.Echo "  Ctrl+Shift+T = Run test suite"
WScript.Echo ""
WScript.Echo "COMMAND PROMPT COMMANDS (Ctrl+Shift+C):"
WScript.Echo "  list modules / read module X / new module X"
WScript.Echo "  edit module X / delete module X"
WScript.Echo "  list sheets / activate X / new sheet X"
WScript.Echo "  export pdf / export pdf all"
WScript.Echo "  dir C:\path / find C:\path *.bas"
WScript.Echo "  open wb C:\path\file.xlsm"
WScript.Echo "  list workbooks / run MacroName / test"
WScript.Echo ""
WScript.Echo "To copy to your work computer:"
WScript.Echo "  Just copy VBAIEditor.xlsm - it's fully self-contained."
