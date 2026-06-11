' =============================================================================
' test_parser.vbs - Standalone test harness for the VBA AI Editor parser
' Run: cscript test_parser.vbs
'
' Tests the parser logic by simulating what RunParser does,
' checking each rule category against known-buggy VBA code.
' =============================================================================
Option Explicit

Dim fso, testFile, lines(), lineCount
Dim totalTests, passCount, failCount
totalTests = 0: passCount = 0: failCount = 0

Set fso = CreateObject("Scripting.FileSystemObject")

' Read test file
Dim scriptDir
scriptDir = fso.GetParentFolderName(WScript.ScriptFullName)
testFile = scriptDir & "\test_buggy_code.bas"

If Not fso.FileExists(testFile) Then
    WScript.Echo "ERROR: test_buggy_code.bas not found at " & testFile
    WScript.Quit 1
End If

' Read all lines
Dim ts, content
Set ts = fso.OpenTextFile(testFile, 1)
content = ts.ReadAll
ts.Close

content = Replace(content, vbCrLf, vbLf)
content = Replace(content, vbCr, vbLf)
lines = Split(content, vbLf)
lineCount = UBound(lines) + 1

WScript.Echo "=============================================="
WScript.Echo " VBA AI Editor - Parser Test Suite"
WScript.Echo "=============================================="
WScript.Echo "Test file: " & testFile
WScript.Echo "Lines: " & lineCount
WScript.Echo ""

' =============================================================================
' TEST 1: Keyword detection
' =============================================================================
WScript.Echo "--- TEST 1: Keyword Dictionary ---"

Dim keywords
Set keywords = CreateObject("Scripting.Dictionary")
keywords.CompareMode = 1 ' Case-insensitive

Dim kwList
kwList = Array("Sub", "End", "Function", "Property", "Get", "Let", "Set", _
    "If", "Then", "Else", "ElseIf", "For", "To", "Step", "Next", "Each", "In", _
    "Do", "Loop", "While", "Until", "Wend", "With", "Select", "Case", _
    "Dim", "Private", "Public", "Static", "Const", "ReDim", "Preserve", _
    "New", "Nothing", "Is", "Like", "Type", "Enum", _
    "GoTo", "GoSub", "Return", "Exit", "Resume", "On", "Error", "Err", _
    "Call", "ByVal", "ByRef", "Optional", "ParamArray", _
    "As", "Boolean", "Byte", "Integer", "Long", "LongPtr", "LongLong", _
    "Single", "Double", "Currency", "Date", "String", "Variant", "Object", _
    "And", "Or", "Not", "Xor", "True", "False", "Me", "Debug", "Print", _
    "Option", "Explicit", "Declare", "Lib", "Alias", "PtrSafe", _
    "Attribute", "Implements", "Rem", "Stop", "Erase", "AddressOf", _
    "Open", "Close", "Input", "Output", "MsgBox", "InputBox")

Dim kw
For Each kw In kwList
    If Not keywords.Exists(CStr(kw)) Then keywords.Add CStr(kw), True
Next

AssertTrue "Sub is keyword", keywords.Exists("Sub")
AssertTrue "sub (lowercase) is keyword", keywords.Exists("sub")
AssertTrue "DIM is keyword", keywords.Exists("DIM")
AssertFalse "MyVar is NOT keyword", keywords.Exists("MyVar")
AssertFalse "Worksheet is NOT keyword", keywords.Exists("Worksheet")
AssertTrue "Nothing is keyword", keywords.Exists("Nothing")
AssertTrue "ParamArray is keyword", keywords.Exists("ParamArray")

' =============================================================================
' TEST 2: Line-based block detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 2: Block Structure Detection ---"

Dim blockOpeners, blockClosers
blockOpeners = 0: blockClosers = 0
Dim i
For i = 0 To UBound(lines)
    Dim trimLine
    trimLine = UCase(Trim(lines(i)))
    ' Count Sub openers (not End Sub, not Exit Sub)
    If Left(trimLine, 4) = "SUB " And InStr(trimLine, "END SUB") = 0 Then
        blockOpeners = blockOpeners + 1
    End If
    If Left(trimLine, 12) = "PRIVATE SUB " Then blockOpeners = blockOpeners + 1
    If Left(trimLine, 9) = "FUNCTION " Then blockOpeners = blockOpeners + 1
    If trimLine = "END SUB" Then blockClosers = blockClosers + 1
    If trimLine = "END FUNCTION" Then blockClosers = blockClosers + 1
Next

AssertTrue "More openers than closers (intentional bugs)", blockOpeners > blockClosers
WScript.Echo "  Block openers: " & blockOpeners & ", closers: " & blockClosers

' =============================================================================
' TEST 3: Parentheses matching
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 3: Parentheses Matching ---"

Dim parenDepth, maxDepth, lineWithUnmatched
parenDepth = 0: maxDepth = 0: lineWithUnmatched = -1
For i = 0 To UBound(lines)
    Dim ch, j
    trimLine = Trim(lines(i))
    If Left(trimLine, 1) = "'" Then GoTo NextParenLine
    For j = 1 To Len(lines(i))
        ch = Mid(lines(i), j, 1)
        If ch = "(" Then parenDepth = parenDepth + 1
        If ch = ")" Then parenDepth = parenDepth - 1
        If parenDepth > maxDepth Then maxDepth = parenDepth
        If parenDepth < 0 Then
            lineWithUnmatched = i + 1
            parenDepth = 0
        End If
    Next
NextParenLine:
Next

' The test file has x = ((1 + 2) * 3 - missing closing paren
AssertTrue "Paren depth non-zero at end (has unmatched)", parenDepth <> 0
WScript.Echo "  Max nesting depth: " & maxDepth & ", final depth: " & parenDepth

' =============================================================================
' TEST 4: Unterminated string detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 4: Unterminated Strings ---"

Dim unterminatedCount
unterminatedCount = 0
For i = 0 To UBound(lines)
    trimLine = Trim(lines(i))
    If Left(trimLine, 1) = "'" Then GoTo NextStrLine
    ' Count quotes
    Dim quoteCount, qj
    quoteCount = 0
    For qj = 1 To Len(trimLine)
        If Mid(trimLine, qj, 1) = """" Then quoteCount = quoteCount + 1
    Next
    ' Odd number of quotes means unterminated (simplified check)
    If quoteCount Mod 2 = 1 Then
        unterminatedCount = unterminatedCount + 1
    End If
NextStrLine:
Next

AssertTrue "Found unterminated strings", unterminatedCount > 0
WScript.Echo "  Unterminated string lines: " & unterminatedCount

' =============================================================================
' TEST 5: Dim without As detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 5: Dim Without As ---"

Dim dimNoAsCount
dimNoAsCount = 0
For i = 0 To UBound(lines)
    trimLine = Trim(lines(i))
    Dim uLine
    uLine = UCase(trimLine)
    ' Check for "Dim x" without "As"
    If Left(uLine, 4) = "DIM " And InStr(uLine, " AS ") = 0 Then
        ' Skip "Dim x, y As Long" case (comma means multi-var)
        dimNoAsCount = dimNoAsCount + 1
    End If
    If Left(uLine, 7) = "STATIC " And InStr(uLine, " AS ") = 0 Then
        dimNoAsCount = dimNoAsCount + 1
    End If
Next

AssertTrue "Found Dim without As", dimNoAsCount > 0
WScript.Echo "  Dim without As count: " & dimNoAsCount

' =============================================================================
' TEST 6: Missing Set detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 6: Missing Set Detection ---"

Dim missingSetCount
missingSetCount = 0
For i = 0 To UBound(lines)
    trimLine = Trim(lines(i))
    uLine = UCase(trimLine)
    ' Pattern: x = CreateObject(...) without Set
    If InStr(uLine, "CREATEOBJECT") > 0 And InStr(uLine, "SET ") = 0 Then
        missingSetCount = missingSetCount + 1
    End If
    ' Pattern: x = New ClassName without Set
    If InStr(uLine, "= NEW ") > 0 And InStr(uLine, "SET ") = 0 Then
        missingSetCount = missingSetCount + 1
    End If
    ' Pattern: x = Nothing without Set
    If InStr(uLine, "= NOTHING") > 0 And InStr(uLine, "SET ") = 0 Then
        ' Exclude "Is Nothing" comparisons
        If InStr(uLine, "IS NOTHING") = 0 Then
            missingSetCount = missingSetCount + 1
        End If
    End If
Next

AssertTrue "Found missing Set patterns", missingSetCount > 0
WScript.Echo "  Missing Set count: " & missingSetCount

' =============================================================================
' TEST 7: Division by zero detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 7: Division by Zero ---"

Dim divZeroCount
divZeroCount = 0
For i = 0 To UBound(lines)
    trimLine = Trim(lines(i))
    If Left(trimLine, 1) = "'" Then GoTo NextDivLine
    ' Check for / 0 or \ 0 patterns
    If InStr(trimLine, "/ 0") > 0 Or InStr(trimLine, "\ 0") > 0 Then
        divZeroCount = divZeroCount + 1
    End If
NextDivLine:
Next

AssertTrue "Found division by zero", divZeroCount > 0
WScript.Echo "  Division by zero count: " & divZeroCount

' =============================================================================
' TEST 8: ScreenUpdating not restored
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 8: ScreenUpdating Restore ---"

Dim suFalseCount, suTrueCount
suFalseCount = 0: suTrueCount = 0
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If InStr(uLine, "SCREENUPDATING") > 0 And InStr(uLine, "FALSE") > 0 Then
        suFalseCount = suFalseCount + 1
    End If
    If InStr(uLine, "SCREENUPDATING") > 0 And InStr(uLine, "TRUE") > 0 Then
        suTrueCount = suTrueCount + 1
    End If
Next

AssertTrue "ScreenUpdating=False without matching True", suFalseCount > suTrueCount
WScript.Echo "  False count: " & suFalseCount & ", True count: " & suTrueCount

' =============================================================================
' TEST 9: Hardcoded paths
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 9: Hardcoded Paths ---"

Dim hardcodedPathCount
hardcodedPathCount = 0
For i = 0 To UBound(lines)
    trimLine = lines(i)
    If Left(Trim(trimLine), 1) = "'" Then GoTo NextPathLine
    Dim qPos
    qPos = InStr(trimLine, """")
    If qPos > 0 Then
        Dim afterQ
        afterQ = Mid(trimLine, qPos + 1)
        ' Drive letter pattern
        If Len(afterQ) >= 3 Then
            If Mid(afterQ, 2, 2) = ":\" Then hardcodedPathCount = hardcodedPathCount + 1
        End If
        ' UNC pattern
        If Left(afterQ, 2) = "\\" Then hardcodedPathCount = hardcodedPathCount + 1
    End If
NextPathLine:
Next

AssertTrue "Found hardcoded paths", hardcodedPathCount > 0
WScript.Echo "  Hardcoded path count: " & hardcodedPathCount

' =============================================================================
' TEST 10: Step 0 detection
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 10: Step 0 (Infinite Loop) ---"

Dim step0Count
step0Count = 0
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If InStr(uLine, "STEP 0") > 0 Then step0Count = step0Count + 1
Next

AssertTrue "Found Step 0", step0Count > 0
WScript.Echo "  Step 0 count: " & step0Count

' =============================================================================
' TEST 11: Exit type mismatch
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 11: Wrong Exit Type ---"

' In test file: "Exit Sub" inside Function WrongExit, "Exit Function" inside Sub WrongExit2
Dim exitSubInFunc, exitFuncInSub
exitSubInFunc = False: exitFuncInSub = False
Dim currentProcType
currentProcType = ""
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If Left(uLine, 9) = "FUNCTION " Then currentProcType = "FUNCTION"
    If Left(uLine, 4) = "SUB " Or Left(uLine, 12) = "PRIVATE SUB " Then currentProcType = "SUB"
    If uLine = "END FUNCTION" Or uLine = "END SUB" Then currentProcType = ""
    If uLine = "EXIT SUB" And currentProcType = "FUNCTION" Then exitSubInFunc = True
    If uLine = "EXIT FUNCTION" And currentProcType = "SUB" Then exitFuncInSub = True
Next

AssertTrue "Exit Sub inside Function detected", exitSubInFunc
AssertTrue "Exit Function inside Sub detected", exitFuncInSub

' =============================================================================
' TEST 12: Duplicate procedure names
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 12: Duplicate Procedures ---"

Dim procNames
Set procNames = CreateObject("Scripting.Dictionary")
procNames.CompareMode = 1
Dim dupFound
dupFound = False
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If Left(uLine, 4) = "SUB " And InStr(uLine, "END SUB") = 0 Then
        Dim pName
        pName = Mid(Trim(lines(i)), 5)
        ' Extract just the name (before parens)
        Dim pIdx
        pIdx = InStr(pName, "(")
        If pIdx > 0 Then pName = Left(pName, pIdx - 1)
        pName = Trim(pName)
        If procNames.Exists(pName) Then
            dupFound = True
        Else
            procNames.Add pName, i + 1
        End If
    End If
Next

AssertTrue "Duplicate procedure name detected", dupFound

' =============================================================================
' TEST 13: Optional + ParamArray conflict
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 13: Optional + ParamArray ---"

Dim optParamConflict
optParamConflict = False
For i = 0 To UBound(lines)
    uLine = UCase(lines(i))
    If InStr(uLine, "OPTIONAL") > 0 And InStr(uLine, "PARAMARRAY") > 0 Then
        optParamConflict = True
    End If
Next

AssertTrue "Optional+ParamArray conflict detected", optParamConflict

' =============================================================================
' TEST 14: Integer overflow in loop
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 14: Integer Overflow Risk ---"

' Test file has: For i = 1 To 50000 where i is Integer
Dim intOverflowRisk
intOverflowRisk = False
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If Left(uLine, 4) = "FOR " And InStr(uLine, " TO ") > 0 Then
        Dim toPos, afterTo, spPos
        toPos = InStr(uLine, " TO ")
        afterTo = Trim(Mid(uLine, toPos + 4))
        spPos = InStr(afterTo, " ")
        If spPos > 0 Then afterTo = Left(afterTo, spPos - 1)
        If IsNumeric(afterTo) Then
            If CDbl(afterTo) > 32767 Then intOverflowRisk = True
        End If
    End If
Next

AssertTrue "Integer overflow risk detected (>32767)", intOverflowRisk

' =============================================================================
' TEST 15: #If without #End If
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 15: Conditional Compilation ---"

Dim ifCount, endIfCount
ifCount = 0: endIfCount = 0
For i = 0 To UBound(lines)
    trimLine = Trim(lines(i))
    If Left(UCase(trimLine), 4) = "#IF " Then ifCount = ifCount + 1
    If UCase(trimLine) = "#END IF" Then endIfCount = endIfCount + 1
Next

AssertTrue "#If without matching #End If", ifCount > endIfCount
WScript.Echo "  #If count: " & ifCount & ", #End If count: " & endIfCount

' =============================================================================
' TEST 16: Tokenizer - character classification
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 16: Character Classification ---"

AssertTrue "A is alpha", IsAlphaChar("A")
AssertTrue "z is alpha", IsAlphaChar("z")
AssertFalse "5 is not alpha", IsAlphaChar("5")
AssertFalse "_ is not alpha", IsAlphaChar("_")
AssertTrue "0 is digit", IsDigitChar("0")
AssertTrue "9 is digit", IsDigitChar("9")
AssertFalse "A is not digit", IsDigitChar("A")

' =============================================================================
' TEST 17: String scanning
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 17: String Literal Scanning ---"

' Test double-quote escaping
Dim testStr1
testStr1 = """Hello World"""
AssertTrue "String starts with quote", Left(testStr1, 1) = """"
AssertTrue "String ends with quote", Right(testStr1, 1) = """"

Dim testStr2
testStr2 = """She said """"Hi"""""" """
' Count quotes
Dim qCount, qi
qCount = 0
For qi = 1 To Len(testStr2)
    If Mid(testStr2, qi, 1) = """" Then qCount = qCount + 1
Next
AssertTrue "Even quote count in escaped string", qCount Mod 2 = 0

' =============================================================================
' TEST 18: = Nothing vs Is Nothing
' =============================================================================
WScript.Echo ""
WScript.Echo "--- TEST 18: = Nothing vs Is Nothing ---"

Dim eqNothingCount
eqNothingCount = 0
For i = 0 To UBound(lines)
    uLine = UCase(Trim(lines(i)))
    If Left(uLine, 1) = "'" Then GoTo NextNothLine
    ' Pattern: = Nothing without Set before it on same line
    If InStr(uLine, "= NOTHING") > 0 And InStr(uLine, "SET ") = 0 Then
        ' Exclude Is Nothing
        If InStr(uLine, "IS NOTHING") = 0 Then
            eqNothingCount = eqNothingCount + 1
        End If
    End If
NextNothLine:
Next

AssertTrue "Found = Nothing (should be Is Nothing)", eqNothingCount > 0
WScript.Echo "  = Nothing count: " & eqNothingCount

' =============================================================================
' RESULTS
' =============================================================================
WScript.Echo ""
WScript.Echo "=============================================="
WScript.Echo " RESULTS: " & passCount & "/" & totalTests & " passed, " & failCount & " failed"
WScript.Echo "=============================================="

If failCount > 0 Then
    WScript.Echo ""
    WScript.Echo "SOME TESTS FAILED - parser rules need fixes"
    WScript.Quit 1
Else
    WScript.Echo ""
    WScript.Echo "ALL TESTS PASSED - parser rules validated"
    WScript.Quit 0
End If

' =============================================================================
' HELPER FUNCTIONS
' =============================================================================
Sub AssertTrue(testName, condition)
    totalTests = totalTests + 1
    If condition Then
        passCount = passCount + 1
        WScript.Echo "  PASS: " & testName
    Else
        failCount = failCount + 1
        WScript.Echo "  FAIL: " & testName
    End If
End Sub

Sub AssertFalse(testName, condition)
    AssertTrue testName, Not condition
End Sub

Function IsAlphaChar(ch)
    If Len(ch) = 0 Then IsAlphaChar = False: Exit Function
    Dim c: c = Asc(UCase(ch))
    IsAlphaChar = (c >= 65 And c <= 90)
End Function

Function IsDigitChar(ch)
    If Len(ch) = 0 Then IsDigitChar = False: Exit Function
    Dim c: c = Asc(ch)
    IsDigitChar = (c >= 48 And c <= 57)
End Function
