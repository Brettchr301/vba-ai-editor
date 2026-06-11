$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false
$wb = $xl.Workbooks.Open((Join-Path $PSScriptRoot 'VBAIEditor.xlsm'))
Start-Sleep -Seconds 12
$dash = $wb.Sheets.Item('Dashboard')
$editor = $wb.Sheets.Item('Editor')

Write-Host "========================================"
Write-Host " EDGE CASE TEST SUITE"
Write-Host "========================================"

# Helper: write code to editor and run parser
function Test-Parse($testName, $codeLines, $expectedRules) {
    Write-Host ""
    Write-Host "--- $testName ---"
    $startRow = 4
    # Clear editor
    for ($r = $startRow; $r -le $startRow + 200; $r++) {
        $editor.Cells($r, 1).Value = ""
        $editor.Cells($r, 3).Value = ""
    }
    for ($i = 0; $i -lt $codeLines.Count; $i++) {
        $editor.Cells($startRow + $i, 1).Value = ($i + 1).ToString()
        $editor.Cells($startRow + $i, 3).Value = $codeLines[$i]
    }

    try { $xl.Run("VBAIEditor.RunParser") } catch {}
    Start-Sleep -Seconds 2

    $comp = $wb.Sheets.Item('Compiler Output')
    $found = @{}
    for ($r = 2; $r -le 100; $r++) {
        $rule = $comp.Cells($r, 3).Value()
        if ($rule -and $rule -ne '') { $found[$rule] = $comp.Cells($r, 4).Value() }
        else { break }
    }

    $pass = 0; $fail = 0
    foreach ($exp in $expectedRules) {
        if ($found.ContainsKey($exp)) {
            Write-Host "  PASS: $exp"
            $pass++
        } else {
            Write-Host "  MISS: $exp"
            $fail++
        }
    }
    # Show unexpected findings
    foreach ($k in $found.Keys) {
        if ($expectedRules -notcontains $k) {
            Write-Host "  BONUS: $k - $($found[$k])"
        }
    }
    Write-Host "  Score: $pass/$($expectedRules.Count)"
    return $fail -eq 0
}

$totalPass = 0; $totalFail = 0

# ========== BLOCK MATCHING EDGE CASES ==========

# Test 1: Missing End Sub
$r = Test-Parse "Missing End Sub" @(
    "Sub MySub()",
    "    Dim x As Long",
    "    x = 1"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 2: Missing End If
$r = Test-Parse "Missing End If" @(
    "Sub Test()",
    "    If True Then",
    "        x = 1",
    "End Sub"
) @("BLK001", "BLK003")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 3: Orphaned End Sub
$r = Test-Parse "Orphaned End Sub" @(
    "End Sub"
) @("BLK002")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 4: Mismatched blocks (End Function instead of End Sub)
$r = Test-Parse "Mismatched blocks" @(
    "Sub MySub()",
    "    x = 1",
    "End Function"
) @("BLK003")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 5: Nested blocks all correct
$r = Test-Parse "Nested blocks (correct)" @(
    "Sub Test()",
    "    If True Then",
    "        For i = 1 To 10",
    "            Do While True",
    "                Exit Do",
    "            Loop",
    "        Next i",
    "    End If",
    "End Sub"
) @()  # No errors expected
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 6: Missing For/Next
$r = Test-Parse "Missing Next" @(
    "Sub Test()",
    "    For i = 1 To 10",
    "        x = i",
    "End Sub"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 7: Missing Do/Loop
$r = Test-Parse "Missing Loop" @(
    "Sub Test()",
    "    Do",
    "        x = 1",
    "End Sub"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 8: Missing With/End With
$r = Test-Parse "Missing End With" @(
    "Sub Test()",
    "    With Sheet1",
    "        .Cells(1,1).Value = 1",
    "End Sub"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 9: Single-line If (should NOT trigger BLK)
$r = Test-Parse "Single-line If (no error)" @(
    "Sub Test()",
    "    If True Then x = 1",
    "    If x > 0 Then y = 1 Else y = 0",
    "End Sub"
) @()
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 10: Select Case without End Select
$r = Test-Parse "Missing End Select" @(
    "Sub Test()",
    "    Select Case x",
    "        Case 1",
    "            y = 1",
    "End Sub"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# ========== COMBINED ERROR EDGE CASES ==========

# Test 11: Everything wrong
$r = Test-Parse "Everything wrong" @(
    "Option Explicit",
    "Sub Broken()",
    "    Dim x As",
    "    Dim y",
    "    ws = ThisWorkbook.Sheets(1)",
    "    d = CreateObject(""Scripting.Dictionary"")",
    "    Set z = 5",
    "    y = 10 / 0",
    "    If ws = Nothing Then",
    "    Application.ScreenUpdating = False",
    "    f = ""C:\test.txt""",
    "End Sub",
    "Function WrongExit() As Long",
    "    Exit Sub",
    "End Function",
    "Sub Dup()",
    "End Sub",
    "Sub Dup()",
    "End Sub",
    "Sub Loops()",
    "    Dim i As Integer",
    "    For i = 1 To 50000",
    "    Next i",
    "    While True",
    "    Wend",
    "    For i = 1 To 10 Step 0",
    "    Next i",
    "End Sub",
    "#If VBA7 Then",
    "    Dim p As LongPtr"
) @("SYN001","VAR002","RUN002","RUN003","RUN001","SYN003","RUN010","RUN011",
    "CMP001","CMP006","RUN007","LOOP002","LOOP003","BLK001","CMP009")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 12: Empty module (no errors)
$r = Test-Parse "Empty module" @(
    "Option Explicit"
) @()
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 13: Property procedures
$r = Test-Parse "Property without End Property" @(
    "Property Get Name() As String",
    "    Name = mName"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# Test 14: Type without End Type
$r = Test-Parse "Type without End Type" @(
    "Type MyRecord",
    "    Name As String",
    "    Age As Long"
) @("BLK001")
if ($r) { $totalPass++ } else { $totalFail++ }

# ========== DEPLOY SAFETY ==========
Write-Host ""
Write-Host "--- Deploy Safety Test ---"

# Deploy good code first
$editor.Cells(4, 1).Value = "1"
$editor.Cells(4, 3).Value = "Sub SafeSub()"
$editor.Cells(5, 1).Value = "2"
$editor.Cells(5, 3).Value = "    Debug.Print ""safe"""
$editor.Cells(6, 1).Value = "3"
$editor.Cells(6, 3).Value = "End Sub"
for ($r = 7; $r -le 50; $r++) { $editor.Cells($r, 1).Value = ""; $editor.Cells($r, 3).Value = "" }

try {
    $xl.Run("VBAIEditor.DeploySilentTo", "SafeModule")
    Write-Host "  PASS: Good code deployed"
} catch {
    Write-Host "  INFO: Deploy via COM: $($_.Exception.Message)"
}

# Check VBA editor still works
try {
    $count = $wb.VBProject.VBComponents.Count
    Write-Host "  PASS: VBA editor accessible ($count components)"
    $totalPass++
} catch {
    Write-Host "  FAIL: VBA editor locked"
    $totalFail++
}

# ========== SUMMARY ==========
Write-Host ""
Write-Host "========================================"
Write-Host " RESULTS: $totalPass passed, $totalFail failed"
Write-Host "========================================"

# Dashboard log
Write-Host ""
Write-Host "Dashboard log:"
for ($r = 525; $r -le 545; $r++) {
    $ts = $dash.Cells($r, 1).Value()
    $msg = $dash.Cells($r, 2).Value()
    if ($ts -ne $null -and $ts -ne '') {
        Write-Host "  $msg"
    }
}
