$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open((Join-Path $PSScriptRoot 'VBAIEditor.xlsm'))

Start-Sleep -Seconds 10

# Wait for auto-start to complete
Write-Host "Waiting for VBA AI Editor to initialize..."
Start-Sleep -Seconds 5

$dash = $wb.Sheets.Item('Dashboard')

Write-Host ""
Write-Host "============================================"
Write-Host " TEST 1: Good Complex Macro"
Write-Host "============================================"

# Write a working macro
$goodCode = @(
    "Option Explicit",
    "",
    "Sub CreateReport()",
    "    Dim ws As Worksheet",
    "    Set ws = ThisWorkbook.Sheets.Add",
    "    ws.Name = ""Report_"" & Format(Now, ""hhmmss"")",
    "    ws.Cells(1, 1).Value = ""Generated Report""",
    "    ws.Cells(1, 1).Font.Bold = True",
    "    ws.Cells(1, 1).Font.Size = 14",
    "    Dim i As Long",
    "    For i = 1 To 10",
    "        ws.Cells(i + 1, 1).Value = ""Item "" & i",
    "        ws.Cells(i + 1, 2).Value = Int(Rnd * 1000)",
    "    Next i",
    "    ws.Range(""A1:B11"").Borders.LineStyle = xlContinuous",
    "    ws.Columns(""A:B"").AutoFit",
    "End Sub"
)

$xl.Application.EnableEvents = $false
$dash.Cells(14, 2).Value = "ReportMaker"
for ($i = 0; $i -lt $goodCode.Count; $i++) {
    $dash.Cells(15 + $i, 2).Value = $goodCode[$i]
}
for ($i = $goodCode.Count; $i -lt 100; $i++) {
    $dash.Cells(15 + $i, 2).Value = ""
}
$xl.Application.EnableEvents = $true
Write-Host "Good macro written to Dashboard ($($goodCode.Count) lines)"

Start-Sleep -Seconds 2
$dash.Cells(5, 2).Value = "GO"
Start-Sleep -Seconds 8
$compResult = $dash.Cells(5, 3).Value()
Write-Host "Compile result: $compResult"

# Check Compiler Output
$compSheet = $wb.Sheets.Item('Compiler Output')
$issueCount = 0
for ($r = 2; $r -le 50; $r++) {
    if ($compSheet.Cells($r, 3).Value() -ne $null -and $compSheet.Cells($r, 3).Value() -ne '') {
        $issueCount++
    } else { break }
}
Write-Host "Issues found: $issueCount"
if ($issueCount -eq 0) { Write-Host "  PASS: Good macro compiled clean" }
else { Write-Host "  INFO: $issueCount issues (may be warnings)" }

# Deploy
$dash.Cells(6, 2).Value = "ReportMaker"
Start-Sleep -Seconds 5
$deployResult = $dash.Cells(6, 3).Value()
Write-Host "Deploy result: $deployResult"

# Verify module exists
$modCount = $wb.VBProject.VBComponents.Count
$found = $false
foreach ($comp in $wb.VBProject.VBComponents) {
    if ($comp.Name -eq 'ReportMaker') {
        $found = $true
        Write-Host "  PASS: Module ReportMaker deployed ($($comp.CodeModule.CountOfLines) lines)"
    }
}
if (-not $found) { Write-Host "  FAIL: Module ReportMaker not found" }

# Run the macro
Write-Host "Running CreateReport..."
try {
    $xl.Run("ReportMaker.CreateReport")
    Write-Host "  PASS: CreateReport executed successfully"
    Write-Host "  Sheets: $($wb.Sheets.Count)"
} catch {
    Write-Host "  FAIL: $($_.Exception.Message)"
}

Write-Host ""
Write-Host "============================================"
Write-Host " TEST 2: Bad Macro (intentional errors)"
Write-Host "============================================"

$badCode = @(
    "Option Explicit",
    "",
    "Sub BrokenMacro()",
    "    Dim x As",
    "    Dim ws As Worksheet",
    "    ws = ThisWorkbook.Sheets(1)",
    "    Set y = 5",
    "    z = 10 / 0",
    "    If ws = Nothing Then",
    "    Application.ScreenUpdating = False",
    "    f = ""C:\Users\test\data.txt""",
    "End Sub",
    "",
    "Function WrongExit() As Long",
    "    Exit Sub",
    "End Function",
    "",
    "Sub DupSub()",
    "End Sub",
    "Sub DupSub()",
    "End Sub"
)

# Disable events while writing code to prevent premature triggers
$xl.Application.EnableEvents = $false
$dash.Cells(14, 2).Value = "BrokenModule"
for ($i = 0; $i -lt $badCode.Count; $i++) {
    $dash.Cells(15 + $i, 2).Value = $badCode[$i]
}
for ($i = $badCode.Count; $i -lt 100; $i++) {
    $dash.Cells(15 + $i, 2).Value = ""
}
$xl.Application.EnableEvents = $true
Write-Host "Bad macro written ($($badCode.Count) lines)"

# Call functions directly instead of cell-trigger to avoid timing
Start-Sleep -Seconds 2
try {
    $xl.Run("VBAIEditor.LoadDashboardCodeToEditor")
    Start-Sleep -Seconds 1
    $xl.Run("VBAIEditor.RunParser")
    Write-Host "Parser ran via direct call"
} catch {
    Write-Host "Direct call failed, using cell trigger"
    $dash.Cells(5, 2).Value = "GO"
}
Start-Sleep -Seconds 5
$compResult = $dash.Cells(5, 3).Value()
Write-Host "Compile result: $compResult"

# Re-fetch Compiler Output (it may have been refreshed)
Start-Sleep -Seconds 2
$compSheet2 = $wb.Sheets.Item('Compiler Output')
$issueCount = 0
Write-Host "Parser findings:"
for ($r = 2; $r -le 50; $r++) {
    $rule = $compSheet2.Cells($r, 3).Value()
    if ($rule -ne $null -and $rule -ne '') {
        $sev = $compSheet2.Cells($r, 2).Value()
        $msg = $compSheet2.Cells($r, 4).Value()
        Write-Host "  $sev $rule : $msg"
        $issueCount++
    } else { break }
}
Write-Host "Total issues: $issueCount"
Write-Host "Dashboard status says: $compResult"
if ($issueCount -ge 5 -or $compResult -match '\d+ issues') {
    Write-Host "  PASS: Parser caught errors in bad code"
} else {
    Write-Host "  WARN: Expected more errors (check Dashboard log)"
}

Write-Host ""
Write-Host "============================================"
Write-Host " TEST 3: Dangerous Macro (infinite loop)"
Write-Host "============================================"

$dangerCode = @(
    "Sub InfiniteLoop()",
    "    Dim i As Integer",
    "    For i = 1 To 50000",
    "        Cells(1,1).Value = i",
    "    Next i",
    "    While True",
    "        DoEvents",
    "    Wend",
    "    Do",
    "        x = x + 1",
    "    Loop",
    "    For i = 1 To 10 Step 0",
    "        Debug.Print i",
    "    Next i",
    "End Sub"
)

$xl.Application.EnableEvents = $false
$dash.Cells(14, 2).Value = "DangerModule"
for ($i = 0; $i -lt $dangerCode.Count; $i++) {
    $dash.Cells(15 + $i, 2).Value = $dangerCode[$i]
}
for ($i = $dangerCode.Count; $i -lt 100; $i++) {
    $dash.Cells(15 + $i, 2).Value = ""
}
$xl.Application.EnableEvents = $true
Write-Host "Dangerous macro written ($($dangerCode.Count) lines)"

Start-Sleep -Seconds 2
$dash.Cells(5, 2).Value = "GO"
Start-Sleep -Seconds 8

$issueCount = 0
Write-Host "Parser findings:"
for ($r = 2; $r -le 50; $r++) {
    $rule = $compSheet.Cells($r, 3).Value()
    if ($rule -ne $null -and $rule -ne '') {
        $sev = $compSheet.Cells($r, 2).Value()
        $msg = $compSheet.Cells($r, 4).Value()
        Write-Host "  $sev $rule : $msg"
        $issueCount++
    } else { break }
}
Write-Host "Total issues: $issueCount"
if ($issueCount -ge 3) { Write-Host "  PASS: Parser caught dangerous patterns" }

# Check Dashboard logs
Write-Host ""
Write-Host "============================================"
Write-Host " Dashboard Log"
Write-Host "============================================"
for ($r = 525; $r -le 550; $r++) {
    $ts = $dash.Cells($r, 1).Value()
    $msg = $dash.Cells($r, 2).Value()
    if ($ts -ne $null -and $ts -ne '') {
        Write-Host "  $ts : $msg"
    }
}

Write-Host ""
Write-Host "============================================"
Write-Host " VBA Editor Status Check"
Write-Host "============================================"

# Verify the VBA editor isn't locked up
try {
    $modCount = $wb.VBProject.VBComponents.Count
    Write-Host "  VBProject accessible: $modCount components"
    Write-Host "  PASS: VBA editor NOT locked up"
} catch {
    Write-Host "  FAIL: VBA editor may be locked - $($_.Exception.Message)"
}

Write-Host ""
Write-Host "ALL TESTS COMPLETE"
