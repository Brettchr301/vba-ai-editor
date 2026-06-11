# Test parser against known-bad code by loading directly into Editor
$xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb = $xl.ActiveWorkbook

# Write bad code directly to Editor sheet (bypass Dashboard)
$editor = $wb.Sheets.Item('Editor')

$badLines = @(
    "Option Explicit",
    "",
    "Sub BrokenMacro()",
    "    Dim x As",
    "    Dim y",
    "    Dim ws As Worksheet",
    "    ws = ThisWorkbook.Sheets(1)",
    "    Dim d As Object",
    "    d = CreateObject(""Scripting.Dictionary"")",
    "    Set z = 5",
    "    y = 10 / 0",
    "    If ws = Nothing Then",
    "        MsgBox ""bad""",
    "    End If",
    "    Application.ScreenUpdating = False",
    "    f = ""C:\Users\test\file.txt""",
    "End Sub",
    "",
    "Function WrongExit() As Long",
    "    Exit Sub",
    "End Function",
    "",
    "Sub DupSub()",
    "End Sub",
    "Sub DupSub()",
    "End Sub",
    "",
    "Sub LoopBugs()",
    "    Dim i As Integer",
    "    For i = 1 To 50000",
    "    Next i",
    "    While True",
    "    Wend",
    "    For i = 1 To 10 Step 0",
    "    Next i",
    "End Sub"
)

# Clear editor
$startRow = 4  # ROW_CODE_START
for ($r = $startRow; $r -le $startRow + 200; $r++) {
    $editor.Cells($r, 1).Value = ""
    $editor.Cells($r, 3).Value = ""
}

# Write bad code
for ($i = 0; $i -lt $badLines.Count; $i++) {
    $editor.Cells($startRow + $i, 1).Value = ($i + 1).ToString()
    $editor.Cells($startRow + $i, 3).Value = $badLines[$i]
}
Write-Host "Wrote $($badLines.Count) lines of bad code to Editor"

# Run parser
Start-Sleep -Seconds 1
try {
    $xl.Run("VBAIEditor.RunParser")
    Write-Host "Parser executed"
} catch {
    Write-Host "Parser run failed: $($_.Exception.Message)"
}

Start-Sleep -Seconds 3

# Read Compiler Output
$comp = $wb.Sheets.Item('Compiler Output')
Write-Host ""
Write-Host "PARSER RESULTS:"
Write-Host "==============="
$count = 0
for ($r = 2; $r -le 100; $r++) {
    $line = $comp.Cells($r, 1).Value()
    $sev = $comp.Cells($r, 2).Value()
    $rule = $comp.Cells($r, 3).Value()
    $msg = $comp.Cells($r, 4).Value()
    if ($rule -ne $null -and $rule -ne '') {
        Write-Host "  Line $line | $sev | $rule | $msg"
        $count++
    } else { break }
}
Write-Host ""
Write-Host "Total issues: $count"

# Expected errors:
$expected = @(
    "SYN001",  # Dim x As (no type)
    "VAR002",  # Dim y (no As)
    "RUN002",  # ws = ... missing Set
    "RUN002",  # d = CreateObject missing Set
    "RUN003",  # Set z = 5
    "RUN001",  # y = 10 / 0
    "SYN003",  # = Nothing
    "RUN010",  # ScreenUpdating not restored
    "RUN011",  # Hardcoded path
    "CMP001",  # Exit Sub in Function
    "CMP006",  # Duplicate DupSub
    "RUN007",  # Integer overflow 50000
    "LOOP002", # While True
    "LOOP003"  # Step 0
)

Write-Host ""
Write-Host "EXPECTED vs FOUND:"
$foundRules = @{}
for ($r = 2; $r -le 100; $r++) {
    $rule = $comp.Cells($r, 3).Value()
    if ($rule -ne $null -and $rule -ne '') {
        $foundRules[$rule] = $true
    } else { break }
}

$pass = 0
$fail = 0
foreach ($exp in $expected) {
    if ($foundRules.ContainsKey($exp)) {
        Write-Host "  PASS: $exp detected"
        $pass++
    } else {
        Write-Host "  MISS: $exp NOT detected"
        $fail++
    }
}
Write-Host ""
Write-Host "Score: $pass/$($expected.Count) rules fired ($fail missed)"

# Check Dashboard log
$dash = $wb.Sheets.Item('Dashboard')
Write-Host ""
Write-Host "Dashboard log:"
for ($r = 525; $r -le 535; $r++) {
    $ts = $dash.Cells($r, 1).Value()
    $msg = $dash.Cells($r, 2).Value()
    if ($ts -ne $null -and $ts -ne '') {
        Write-Host "  $msg"
    }
}
