# build_xlsm.ps1 - Creates VBAIEditor.xlsm from scratch
$ErrorActionPreference = 'Stop'

$basPath = Join-Path $PSScriptRoot 'VBAIEditor.bas'
$xlsmPath = Join-Path $PSScriptRoot 'VBAIEditor.xlsm'

# Read and clean the .bas file
$lines = Get-Content $basPath
$clean = @()
foreach ($line in $lines) {
    if ($line.TrimStart() -notmatch '^Attribute ') {
        $clean += $line
    }
}
# Remove trailing empty lines
while ($clean.Count -gt 0 -and $clean[-1].Trim() -eq '') {
    $clean = $clean[0..($clean.Count - 2)]
}
$allCode = $clean -join "`r`n"
Write-Host "Code: $($clean.Count) lines, $($allCode.Length) chars"

# Start Excel
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false

# Create new workbook
$wb = $xl.Workbooks.Add()
Write-Host "Created workbook"

# Add module and code
$mod = $wb.VBProject.VBComponents.Add(1)
$mod.Name = 'VBAIEditor'
$mod.CodeModule.AddFromString($allCode)
Write-Host "Module: $($mod.Name), $($mod.CodeModule.CountOfLines) lines"

# Check last line
$lastLine = $mod.CodeModule.Lines($mod.CodeModule.CountOfLines, 1).Trim()
Write-Host "Last line: >>$lastLine<<"
if ($lastLine -eq '()' -or $lastLine -eq '') {
    $mod.CodeModule.DeleteLines($mod.CodeModule.CountOfLines, 1)
    Write-Host "Removed garbage last line. Now: $($mod.CodeModule.CountOfLines) lines"
}

# Add ThisWorkbook code
$twb = $wb.VBProject.VBComponents.Item('ThisWorkbook')
$twbCode = @"
Option Explicit

Private Sub Workbook_Open()
    Application.OnTime Now + TimeValue("00:00:02"), "VBAIEditor.StartVBAIEditor"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    On Error Resume Next
    VBAIEditor.StopVBAIEditor
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Sh.Name = "Editor" And Target.Row = 1 Then
        Select Case Target.Column
            Case 3: VBAIEditor.CommandPrompt
            Case 4: VBAIEditor.OpenFileInEditor
            Case 5: VBAIEditor.RunParser
            Case 6: VBAIEditor.DeployCode
            Case 7: VBAIEditor.BrowseFiles
            Case 8: VBAIEditor.AskCopilot
            Case 9: VBAIEditor.TestParser
        End Select
    End If
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Sh.Name = "Dashboard" Then
        VBAIEditor.HandleDashboardChange Target
    End If
    If Sh.Name = "Editor" Then
        ' Re-highlight changed code line
        If Target.Row >= 4 And Target.Column = 3 Then
            Dim sLine As String
            sLine = CStr(Target.Value)
            If Len(sLine) > 0 And Len(sLine) <= 255 Then
                VBAIEditor.HighlightLine Sh, Target.Row, sLine
            End If
        End If
    End If
End Sub
"@
$twb.CodeModule.AddFromString($twbCode)
Write-Host "ThisWorkbook code added"

# Rename Sheet1
try { $wb.Sheets.Item('Sheet1').Name = 'Workspace' } catch {}

# Save as .xlsm
$wb.SaveAs($xlsmPath, 52)  # xlOpenXMLWorkbookMacroEnabled
$wb.Close($false)
$xl.Quit()
[System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null

Write-Host ""
Write-Host "SUCCESS: $xlsmPath"
Write-Host "Double-click to open. Enable macros. Editor auto-starts."
