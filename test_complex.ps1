$xl = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb = $xl.ActiveWorkbook

# Get Dashboard sheet
$dash = $wb.Sheets.Item('Dashboard')

# Write a complex macro into the code cells (B15 onward)
# This macro: creates a new workbook, adds sheets, creates a VBA module in it,
# writes data, formats it, and saves as PDF

$codeLines = @(
    "Option Explicit",
    "",
    "' Complex test macro: creates a new workbook with data and modules",
    "Sub CrossWorkbookAutomation()",
    "    On Error GoTo ErrHandler",
    "    Application.ScreenUpdating = False",
    "    ",
    "    ' Create a brand new workbook",
    "    Dim wbNew As Workbook",
    "    Set wbNew = Application.Workbooks.Add",
    "    ",
    "    ' Rename Sheet1 to Summary",
    "    wbNew.Sheets(1).Name = ""Summary""",
    "    ",
    "    ' Add a Data sheet",
    "    Dim wsData As Worksheet",
    "    Set wsData = wbNew.Sheets.Add(After:=wbNew.Sheets(wbNew.Sheets.Count))",
    "    wsData.Name = ""SalesData""",
    "    ",
    "    ' Populate headers",
    "    wsData.Cells(1, 1).Value = ""Month""",
    "    wsData.Cells(1, 2).Value = ""Revenue""",
    "    wsData.Cells(1, 3).Value = ""Expenses""",
    "    wsData.Cells(1, 4).Value = ""Profit""",
    "    ",
    "    ' Populate 12 months of fake data",
    "    Dim months As Variant",
    "    months = Array(""Jan"", ""Feb"", ""Mar"", ""Apr"", ""May"", ""Jun"",",
    "                   ""Jul"", ""Aug"", ""Sep"", ""Oct"", ""Nov"", ""Dec"")",
    "    Dim i As Long",
    "    For i = 0 To 11",
    "        wsData.Cells(i + 2, 1).Value = months(i)",
    "        wsData.Cells(i + 2, 2).Value = Int(Rnd * 50000) + 10000",
    "        wsData.Cells(i + 2, 3).Value = Int(Rnd * 30000) + 5000",
    "        wsData.Cells(i + 2, 4).Formula = ""=B"" & (i + 2) & ""-C"" & (i + 2)",
    "    Next i",
    "    ",
    "    ' Format as table with borders",
    "    Dim rng As Range",
    "    Set rng = wsData.Range(""A1:D13"")",
    "    rng.Borders.LineStyle = xlContinuous",
    "    wsData.Range(""A1:D1"").Font.Bold = True",
    "    wsData.Range(""A1:D1"").Interior.Color = RGB(0, 120, 215)",
    "    wsData.Range(""A1:D1"").Font.Color = RGB(255, 255, 255)",
    "    wsData.Range(""B2:D13"").NumberFormat = ""$#,##0""",
    "    wsData.Columns(""A:D"").AutoFit",
    "    ",
    "    ' Build Summary sheet",
    "    Dim wsSumm As Worksheet",
    "    Set wsSumm = wbNew.Sheets(""Summary"")",
    "    wsSumm.Cells(1, 1).Value = ""Annual Summary Report""",
    "    wsSumm.Cells(1, 1).Font.Size = 16",
    "    wsSumm.Cells(1, 1).Font.Bold = True",
    "    wsSumm.Cells(3, 1).Value = ""Total Revenue:""",
    "    wsSumm.Cells(3, 2).Formula = ""=SUM(SalesData!B2:B13)""",
    "    wsSumm.Cells(4, 1).Value = ""Total Expenses:""",
    "    wsSumm.Cells(4, 2).Formula = ""=SUM(SalesData!C2:C13)""",
    "    wsSumm.Cells(5, 1).Value = ""Total Profit:""",
    "    wsSumm.Cells(5, 2).Formula = ""=SUM(SalesData!D2:D13)""",
    "    wsSumm.Cells(6, 1).Value = ""Generated:""",
    "    wsSumm.Cells(6, 2).Value = Format(Now, ""yyyy-mm-dd hh:mm:ss"")",
    "    wsSumm.Range(""B3:B5"").NumberFormat = ""$#,##0""",
    "    wsSumm.Columns(""A:B"").AutoFit",
    "    ",
    "    ' Try to add a VBA module to the new workbook",
    "    On Error Resume Next",
    "    Dim vbComp As Object",
    "    Set vbComp = wbNew.VBProject.VBComponents.Add(1)",
    "    If Not vbComp Is Nothing Then",
    "        vbComp.Name = ""AutoReport""",
    "        Dim sCode As String",
    "        sCode = ""Sub RefreshReport()"" & vbCrLf",
    "        sCode = sCode & ""    MsgBox """"Report refreshed at """" & Now"" & vbCrLf",
    "        sCode = sCode & ""End Sub""",
    "        vbComp.CodeModule.AddFromString sCode",
    "    End If",
    "    On Error GoTo ErrHandler",
    "    ",
    "    ' Save the workbook",
    "    Dim savePath As String",
    "    savePath = ThisWorkbook.Path",
    "    If Len(savePath) = 0 Then savePath = Environ$(""USERPROFILE"") & ""\Documents""",
    "    savePath = savePath & ""\GeneratedReport_"" & Format(Now, ""yyyymmdd_hhmmss"") & "".xlsx""",
    "    wbNew.SaveAs savePath, 51",
    "    ",
    "    Application.ScreenUpdating = True",
    "    wsSumm.Activate",
    "    ",
    "    Exit Sub",
    "ErrHandler:",
    "    Application.ScreenUpdating = True",
    "    Debug.Print ""Error: "" & Err.Description",
    "End Sub"
)

Write-Host "Writing $($codeLines.Count) lines of code to Dashboard..."

# Set module name
$dash.Cells(14, 2).Value = "CrossWorkbookTest"

# Write code lines
for ($i = 0; $i -lt $codeLines.Count; $i++) {
    $dash.Cells(15 + $i, 2).Value = $codeLines[$i]
}
Write-Host "Code written to Dashboard cells B15-B$($codeLines.Count + 14)"

# Now load it into the editor by calling LoadDashboardCodeToEditor
Start-Sleep -Seconds 1
try {
    $xl.Run("VBAIEditor.LoadDashboardCodeToEditor")
    Write-Host "Code loaded into Editor"
} catch {
    Write-Host "LoadDashboardCodeToEditor failed: $($_.Exception.Message)"
    Write-Host "Trying via Immediate window..."
}

Start-Sleep -Seconds 2

# Run the parser
try {
    $xl.Run("VBAIEditor.RunParser")
    Write-Host "Parser executed"
} catch {
    Write-Host "RunParser failed: $($_.Exception.Message)"
}

Start-Sleep -Seconds 2

# Check the Compiler Output sheet for results
$compSheet = $wb.Sheets.Item('Compiler Output')
$errorCount = 0
for ($r = 2; $r -le 50; $r++) {
    $rule = $compSheet.Cells($r, 3).Value()
    if ($rule -ne $null -and $rule -ne '') {
        $sev = $compSheet.Cells($r, 2).Value()
        $msg = $compSheet.Cells($r, 4).Value()
        Write-Host "  $sev : $rule - $msg"
        $errorCount++
    } else {
        break
    }
}
Write-Host ""
Write-Host "Parser found $errorCount issues"

# Deploy the code
Start-Sleep -Seconds 1
try {
    $xl.Run("VBAIEditor.DeployCode")
    Write-Host "Deploy executed"
} catch {
    Write-Host "Deploy failed: $($_.Exception.Message)"
}

Start-Sleep -Seconds 2

# Run the deployed macro
try {
    $xl.Run("CrossWorkbookTest.CrossWorkbookAutomation")
    Write-Host "CrossWorkbookAutomation executed!"
} catch {
    Write-Host "Macro run failed: $($_.Exception.Message)"
}

# Check results
Start-Sleep -Seconds 2
Write-Host ""
Write-Host "Open workbooks:"
foreach ($w in $xl.Workbooks) {
    Write-Host "  $($w.Name) - $($w.Sheets.Count) sheets"
}

# Check Dashboard log
Write-Host ""
Write-Host "Dashboard log:"
for ($r = 71; $r -le 80; $r++) {
    $ts = $dash.Cells($r, 1).Value()
    $msg = $dash.Cells($r, 2).Value()
    if ($ts -ne $null -and $ts -ne '') {
        Write-Host "  $ts $msg"
    }
}
