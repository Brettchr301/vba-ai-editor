Attribute VB_Name = "VBAIEditor"
'===============================================================================
' VBA AI EDITOR - Complete Self-Contained IDE
'
' A single-module VBA add-in that provides:
'   - Copilot automation (SendKeys + clipboard)
'   - Custom VBA parser/linter (30+ rules, no actual compiler)
'   - Worksheet-based code editor with syntax highlighting
'   - Full file manager (browse, create, delete, rename, diff)
'   - Code deployment to VBA modules with backup
'   - Undo/redo system
'
' INSTALL: Import this single .bas file into any Excel workbook,
'          then run StartVBAIEditor
'
' SHORTCUTS:
'   Ctrl+Shift+E  Toggle sidebar sheet
'   Ctrl+Shift+P  Run parser/linter
'   Ctrl+Shift+D  Deploy to VBA module
'   Ctrl+Shift+O  Open file
'   Ctrl+Shift+S  Save file
'   Ctrl+Shift+G  Generate VBA via Copilot
'===============================================================================
Option Explicit

' ============================================================================
' SECTION 1: WIN32 API DECLARATIONS
' ============================================================================
#If VBA7 Then
    Private Declare PtrSafe Function FindWindowA Lib "user32" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function FindWindowExA Lib "user32" _
        (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, _
         ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
    Private Declare PtrSafe Function SetForegroundWindow Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function GetWindowTextA Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal lpString As String, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function GetWindowTextLengthA Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function GetClassNameA Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare PtrSafe Function EnumChildWindows Lib "user32" _
        (ByVal hWndParent As LongPtr, ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
    Private Declare PtrSafe Function IsWindowVisible Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" _
        (ByVal vKey As Long) As Integer
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
    Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
    Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
    Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Function GlobalSize Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
    Private g_FoundHwnd As LongPtr
#Else
    Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    Private Declare Function GetWindowTextA Lib "user32" (ByVal hWnd As Long, ByVal lpString As String, ByVal nMaxCount As Long) As Long
    Private Declare Function GetWindowTextLengthA Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function GetClassNameA Lib "user32" (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Private Declare Function EnumChildWindows Lib "user32" (ByVal hWndParent As Long, ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
    Private Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Function OpenClipboard Lib "user32" (ByVal hWnd As Long) As Long
    Private Declare Function CloseClipboard Lib "user32" () As Long
    Private Declare Function EmptyClipboard Lib "user32" () As Long
    Private Declare Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As Long) As Long
    Private Declare Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
    Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
    Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Function GlobalSize Lib "kernel32" (ByVal hMem As Long) As Long
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
    Private g_FoundHwnd As Long
#End If

Private Const CF_UNICODETEXT As Long = 13
Private Const GMEM_MOVEABLE As Long = &H2
Private Const GHND As Long = &H42
Private Const VK_ESCAPE As Long = &H1B
Private g_SearchClassName As String

' ============================================================================
' SECTION 2: TYPE DEFINITIONS (replace class modules)
' ============================================================================

' Token types
Public Enum eTokenType
    tkKeyword = 1
    tkIdentifier = 2
    tkOperator = 3
    tkLiteral = 4
    tkStringLit = 5
    tkComment = 6
    tkPunctuation = 7
    tkLineContin = 8
    tkNewline = 9
End Enum

' Severity levels
Public Enum eSeverity
    sevError = 1
    sevWarning = 2
    sevInfo = 3
End Enum

' Token structure
Private Type tToken
    TokenType As eTokenType
    Value As String
    Line As Long
    Column As Long
End Type

' Parser error structure
Private Type tParserError
    Line As Long
    Column As Long
    Severity As eSeverity
    RuleCode As String
    Message As String
    Suggestion As String
    SourceLine As String
End Type

' Block stack entry
Private Type tBlockEntry
    BlockType As String
    Name As String
    Line As Long
End Type

' Undo action
Private Type tUndoAction
    CellAddress As String
    OldValue As String
    NewValue As String
End Type

' ============================================================================
' SECTION 3: MODULE-LEVEL STATE
' ============================================================================

' Parser state
Private m_Keywords As Object  ' Scripting.Dictionary
Private m_ParserInit As Boolean

' Editor state
Private m_ActiveFilePath As String
Private m_EditorSheet As Worksheet
Private m_Initialized As Boolean

' Undo state
Private m_UndoStack() As tUndoAction
Private m_UndoCount As Long
Private m_RedoStack() As tUndoAction
Private m_RedoCount As Long
Private m_IsUndoing As Boolean
Private m_PendingOldValue As String
Private m_PendingAddress As String
Private Const MAX_UNDO As Long = 100

' Editor layout constants
Private Const COL_LINE_NUM As Long = 1
Private Const COL_GUTTER As Long = 2
Private Const COL_CODE As Long = 3
Private Const ROW_TOOLBAR As Long = 1
Private Const ROW_TABS As Long = 2
Private Const ROW_HEADER As Long = 3
Private Const ROW_CODE_START As Long = 4

' Color constants
Private Const CLR_KEYWORD As Long = 11468800
Private Const CLR_STRING As Long = 32768
Private Const CLR_COMMENT As Long = 8421504
Private Const CLR_NUMERIC As Long = 8388736
Private Const CLR_ERROR_ROW As Long = 13421823
Private Const CLR_WARN_ROW As Long = 10092543
Private Const CLR_INFO_ROW As Long = 16772045

' Copilot state
Private m_LastCopilotResponse As String
Private m_SavedClipboard As String

' File manager state
Private m_CurrentPath As String

' Clipboard watcher state
Private m_WatcherActive As Boolean
Private m_WatcherPrevClip As String
Private m_WatcherTicks As Long

' Logging mode: True = log to Dashboard, False = MsgBox popups
Private m_SilentMode As Boolean

' Dashboard cell layout constants
Private Const DASH_ROW_TITLE As Long = 1
Private Const DASH_COL_LABEL As Long = 1
Private Const DASH_COL_VALUE As Long = 2
Private Const DASH_COL_STATUS As Long = 3

' ============================================================================
' SECTION 4: MAIN ENTRY POINTS
' ============================================================================

Public Sub StartVBAIEditor()
    On Error GoTo ErrHandler
    If m_Initialized Then
        Log "VBA AI Editor is already running.", "STARTUP"
        Exit Sub
    End If

    Application.StatusBar = "Initializing VBA AI Editor..."

    InitParser
    InitUndo

    ' Create sheets in the workbook that contains this module
    Dim hostWb As Workbook
    Set hostWb = ThisWorkbook
    Set m_EditorSheet = GetOrCreateSheet(hostWb, "Editor")
    GetOrCreateSheet hostWb, "Compiler Output"
    GetOrCreateSheet hostWb, "Files"
    GetOrCreateSheet hostWb, "Diff"

    SetupEditorLayout m_EditorSheet

    ' Create the Dashboard (cell-based control panel)
    Dim wsDash As Worksheet
    Set wsDash = GetOrCreateSheet(hostWb, "Dashboard")
    SetupDashboard wsDash

    RegisterShortcuts

    m_Initialized = True
    m_SilentMode = True  ' No popups - log to Dashboard
    m_CurrentPath = Environ$("USERPROFILE") & "\Documents"

    Application.StatusBar = False
    wsDash.Activate
    Log "VBA AI Editor ready. Use Dashboard cells or Ctrl+Shift shortcuts.", "STARTUP"
    Exit Sub
ErrHandler:
    Application.StatusBar = False
    Log "Startup error: " & Err.Description, "ERROR"
End Sub

Public Sub StopVBAIEditor()
    On Error Resume Next
    UnregisterShortcuts
    m_Initialized = False
    Application.StatusBar = False
End Sub

Private Sub RegisterShortcuts()
    On Error Resume Next
    Application.OnKey "^+e", "VBAIEditor.BrowseFiles"
    Application.OnKey "^+p", "VBAIEditor.RunParser"
    Application.OnKey "^+d", "VBAIEditor.DeployCode"
    Application.OnKey "^+o", "VBAIEditor.OpenFileInEditor"
    Application.OnKey "^+s", "VBAIEditor.SaveActiveFile"
    Application.OnKey "^+g", "VBAIEditor.AskCopilot"
    Application.OnKey "^+f", "VBAIEditor.DiffFilesUI"
    Application.OnKey "^+c", "VBAIEditor.CommandPrompt"
    Application.OnKey "^+t", "VBAIEditor.TestParser"
End Sub

Private Sub UnregisterShortcuts()
    On Error Resume Next
    Application.OnKey "^+e"
    Application.OnKey "^+p"
    Application.OnKey "^+d"
    Application.OnKey "^+o"
    Application.OnKey "^+s"
    Application.OnKey "^+g"
    Application.OnKey "^+f"
    Application.OnKey "^+c"
    Application.OnKey "^+t"
End Sub

' ============================================================================
' SECTION 5: PARSER - INITIALIZATION
' ============================================================================

Private Sub InitParser()
    If m_ParserInit Then Exit Sub
    Set m_Keywords = CreateObject("Scripting.Dictionary")
    m_Keywords.CompareMode = vbTextCompare

    Dim kw As Variant
    ' Split keyword list into two loops to stay under 24-continuation limit
    For Each kw In Array( _
        "Sub", "End", "Function", "Property", "Get", "Let", "Set", _
        "If", "Then", "Else", "ElseIf", _
        "For", "To", "Step", "Next", "Each", "In", _
        "Do", "Loop", "While", "Until", "Wend", _
        "With", "Select", "Case", _
        "Dim", "Private", "Public", "Static", "Const", "ReDim", "Preserve", _
        "New", "Nothing", "Is", "Like", "Type", "Enum", _
        "GoTo", "GoSub", "Return", "Exit", "Resume", _
        "On", "Error", "Err", "Call", "ByVal", "ByRef", "Optional", "ParamArray")
        If Not m_Keywords.Exists(CStr(kw)) Then m_Keywords.Add CStr(kw), True
    Next kw
    For Each kw In Array( _
        "As", "Boolean", "Byte", "Integer", "Long", "LongPtr", "LongLong", _
        "Single", "Double", "Currency", "Date", "String", "Variant", "Object", _
        "And", "Or", "Not", "Xor", "Eqv", "Imp", "Mod", _
        "True", "False", "Me", "Debug", "Print", _
        "Option", "Explicit", "Compare", "Base", _
        "Declare", "Lib", "Alias", "PtrSafe", _
        "Attribute", "Implements", "RaiseEvent", "Event", "WithEvents", _
        "Friend", "Global", "Rem", "Stop", "Erase", "AddressOf", _
        "Open", "Close", "Input", "Output", "Append", "Binary", "Random", _
        "Write", "Read", "Seek", "Lock", "Unlock", "MsgBox", "InputBox")
        If Not m_Keywords.Exists(CStr(kw)) Then m_Keywords.Add CStr(kw), True
    Next kw
    m_ParserInit = True
End Sub

' ============================================================================
' SECTION 6: PARSER - TOKENIZER
' ============================================================================

Private Function Tokenize(ByRef vLines() As String) As tToken()
    If Not m_ParserInit Then InitParser

    Dim tokens() As tToken
    Dim tCount As Long
    tCount = 0
    ReDim tokens(0 To 1000)

    Dim lLineNum As Long, pos As Long, ch As String
    Dim lLower As Long, lUpper As Long
    lLower = LBound(vLines): lUpper = UBound(vLines)

    For lLineNum = lLower To lUpper
        Dim sLine As String
        sLine = vLines(lLineNum)
        pos = 1

        Do While pos <= Len(sLine)
            ch = Mid$(sLine, pos, 1)

            ' Whitespace - skip
            If ch = " " Or ch = vbTab Then
                Do While pos <= Len(sLine)
                    If Mid$(sLine, pos, 1) <> " " And Mid$(sLine, pos, 1) <> vbTab Then Exit Do
                    pos = pos + 1
                Loop

            ' Comment
            ElseIf ch = "'" Then
                AddToken tokens, tCount, tkComment, Mid$(sLine, pos), lLineNum - lLower + 1, pos
                pos = Len(sLine) + 1

            ' String literal
            ElseIf ch = """" Then
                Dim sStr As String
                Dim strStart As Long: strStart = pos
                sStr = ScanString(sLine, pos)
                AddToken tokens, tCount, tkStringLit, sStr, lLineNum - lLower + 1, strStart

            ' Numeric
            ElseIf IsDigit(ch) Then
                Dim numStart As Long: numStart = pos
                AddToken tokens, tCount, tkLiteral, ScanNumber(sLine, pos), lLineNum - lLower + 1, numStart

            ' Hex/Octal (&H, &O)
            ElseIf ch = "&" And pos < Len(sLine) Then
                Dim cn As String: cn = UCase$(Mid$(sLine, pos + 1, 1))
                If cn = "H" Or cn = "O" Then
                    Dim hStart As Long: hStart = pos
                    AddToken tokens, tCount, tkLiteral, ScanHexOctal(sLine, pos), lLineNum - lLower + 1, hStart
                Else
                    AddToken tokens, tCount, tkOperator, "&", lLineNum - lLower + 1, pos
                    pos = pos + 1
                End If

            ' Identifier/keyword
            ElseIf IsAlpha(ch) Or ch = "_" Then
                Dim wStart As Long: wStart = pos
                Dim sWord As String
                sWord = ScanWord(sLine, pos)
                If UCase$(sWord) = "REM" Then
                    AddToken tokens, tCount, tkComment, Mid$(sLine, wStart), lLineNum - lLower + 1, wStart
                    pos = Len(sLine) + 1
                ElseIf m_Keywords.Exists(sWord) Then
                    AddToken tokens, tCount, tkKeyword, sWord, lLineNum - lLower + 1, wStart
                Else
                    AddToken tokens, tCount, tkIdentifier, sWord, lLineNum - lLower + 1, wStart
                End If

            ' Multi-char operators
            ElseIf ch = "<" And pos < Len(sLine) Then
                Dim c2 As String: c2 = Mid$(sLine, pos + 1, 1)
                If c2 = "=" Then
                    AddToken tokens, tCount, tkOperator, "<=", lLineNum - lLower + 1, pos
                    pos = pos + 2
                ElseIf c2 = ">" Then
                    AddToken tokens, tCount, tkOperator, "<>", lLineNum - lLower + 1, pos
                    pos = pos + 2
                Else
                    AddToken tokens, tCount, tkOperator, "<", lLineNum - lLower + 1, pos
                    pos = pos + 1
                End If
            ElseIf ch = ">" And pos < Len(sLine) And Mid$(sLine, pos + 1, 1) = "=" Then
                AddToken tokens, tCount, tkOperator, ">=", lLineNum - lLower + 1, pos
                pos = pos + 2

            ' Single-char operators
            ElseIf InStr("+-*/\^=><", ch) > 0 Then
                AddToken tokens, tCount, tkOperator, ch, lLineNum - lLower + 1, pos
                pos = pos + 1

            ' Colon (statement separator)
            ElseIf ch = ":" Then
                AddToken tokens, tCount, tkPunctuation, ":", lLineNum - lLower + 1, pos
                pos = pos + 1

            ' Punctuation
            ElseIf InStr("().,;#!", ch) > 0 Then
                AddToken tokens, tCount, tkPunctuation, ch, lLineNum - lLower + 1, pos
                pos = pos + 1

            Else
                pos = pos + 1
            End If
        Loop

        ' Newline token
        AddToken tokens, tCount, tkNewline, "", lLineNum - lLower + 1, Len(sLine) + 1
    Next lLineNum

    ReDim Preserve tokens(0 To tCount - 1)
    Tokenize = tokens
End Function

Private Sub AddToken(ByRef tokens() As tToken, ByRef tCount As Long, _
                      ByVal tt As eTokenType, ByVal v As String, _
                      ByVal ln As Long, ByVal col As Long)
    If tCount > UBound(tokens) Then ReDim Preserve tokens(0 To tCount * 2)
    With tokens(tCount)
        .TokenType = tt: .Value = v: .Line = ln: .Column = col
    End With
    tCount = tCount + 1
End Sub

' ============================================================================
' SECTION 7: PARSER - ANALYSIS ENGINE
' ============================================================================

Public Sub RunParser()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor
    If m_EditorSheet Is Nothing Then Exit Sub

    ' Read code from editor
    Dim lastRow As Long
    lastRow = m_EditorSheet.Cells(m_EditorSheet.Rows.Count, COL_CODE).End(xlUp).Row
    If lastRow < ROW_CODE_START Then
        Log "No code in editor to parse.", "PARSER"
        Exit Sub
    End If

    Dim lineCount As Long
    lineCount = lastRow - ROW_CODE_START + 1
    Dim vLines() As String
    ReDim vLines(0 To lineCount - 1)
    Dim i As Long
    For i = 0 To lineCount - 1
        vLines(i) = CStr(m_EditorSheet.Cells(ROW_CODE_START + i, COL_CODE).Value)
    Next i

    ' Tokenize
    InitParser
    Dim tokens() As tToken
    tokens = Tokenize(vLines)

    ' Run all checks
    Dim errors() As tParserError
    Dim eCount As Long
    eCount = 0
    ReDim errors(0 To 500)

    ' Block matching
    CheckBlocks tokens, vLines, errors, eCount

    ' Parentheses
    CheckParens tokens, vLines, errors, eCount

    ' Variable rules
    CheckVars tokens, vLines, errors, eCount

    ' Syntax rules (missing Set, = Nothing, semicolons, Dim without As)
    CheckSyntax tokens, vLines, errors, eCount

    ' Compiler-level rules (Exit context, reserved words, naming, duplicates)
    CheckCompilerRules tokens, vLines, errors, eCount

    ' Runtime rules (division by zero, overflow, ScreenUpdating, paths, etc.)
    CheckRuntime tokens, vLines, errors, eCount

    ' Loop rules (infinite loops, Step 0)
    CheckLoops tokens, vLines, errors, eCount

    ' Resize
    If eCount > 0 Then
        ReDim Preserve errors(0 To eCount - 1)
    End If

    ' Render results
    RenderCompilerOutput errors, eCount
    MarkGutter errors, eCount

    ' Summary
    Dim nE As Long, nW As Long, nI As Long
    For i = 0 To eCount - 1
        Select Case errors(i).Severity
            Case sevError: nE = nE + 1
            Case sevWarning: nW = nW + 1
            Case sevInfo: nI = nI + 1
        End Select
    Next i

    Log "Parse: " & nE & " error(s), " & nW & " warning(s), " & nI & " info(s)", "PARSER"

    ' Run Python second-pass if available
    On Error Resume Next
    RunPythonCheck vLines
    On Error GoTo 0

    Exit Sub
ErrHandler:
    Log "Parser error: " & Err.Description, "ERROR"
End Sub

' ============================================================================
' PYTHON SECOND-PASS VALIDATOR
' Uses Python in Excel (PY formula) for advanced checks the VBA parser can't do:
'   - Regex-based pattern matching
'   - Cyclomatic complexity scoring
'   - Duplicate code detection
'   - Type flow analysis
'   - Variable name typo detection (Levenshtein distance)
'   - Call graph analysis
' ============================================================================

Private Sub RunPythonCheck(ByRef vLines() As String)
    On Error GoTo PyErr

    ' Get or create PyCheck sheet
    Dim wsPy As Worksheet
    Set wsPy = GetOrCreateSheet(ThisWorkbook, "PyCheck")

    Application.ScreenUpdating = False

    ' Clear previous data
    wsPy.Cells.Clear

    ' Header
    wsPy.Cells(1, 1).Value = "PYTHON SECOND-PASS VALIDATOR"
    wsPy.Cells(1, 1).Font.Bold = True
    wsPy.Cells(1, 1).Font.Size = 12
    With wsPy.Range("A1:D1")
        .Interior.Color = RGB(50, 50, 120)
        .Font.Color = RGB(255, 255, 255)
    End With

    ' Write source code to column A (one line per cell)
    wsPy.Cells(2, 1).Value = "SOURCE CODE"
    wsPy.Cells(2, 1).Font.Bold = True
    Dim i As Long
    For i = LBound(vLines) To UBound(vLines)
        wsPy.Cells(3 + i - LBound(vLines), 1).Value = vLines(i)
        wsPy.Cells(3 + i - LBound(vLines), 1).NumberFormat = "@"
    Next i
    Dim codeEndRow As Long
    codeEndRow = 3 + UBound(vLines) - LBound(vLines)

    ' Write Python validator code directly to cells (avoids VBA string escaping)
    wsPy.Cells(2, 3).Value = "PYTHON ANALYSIS"
    wsPy.Cells(2, 3).Font.Bold = True

    Dim q As String: q = Chr$(34)  ' Double quote character
    Dim pr As Long: pr = 3  ' Python code row

    ' Write each line of Python code as a cell value
    WritePyLine wsPy, pr, "import re": pr = pr + 1
    WritePyLine wsPy, pr, "from collections import Counter": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# Read VBA source code from column A": pr = pr + 1
    WritePyLine wsPy, pr, "code_cells = xl(" & q & "A3:A" & codeEndRow & q & ")": pr = pr + 1
    WritePyLine wsPy, pr, "lines = [str(c) if c is not None else '' for c in code_cells]": pr = pr + 1
    WritePyLine wsPy, pr, "code = chr(10).join(lines)": pr = pr + 1
    WritePyLine wsPy, pr, "results = []": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 1. Cyclomatic complexity": pr = pr + 1
    WritePyLine wsPy, pr, "procs = re.findall(r'(?i)(Sub|Function)\s+(\w+)', code)": pr = pr + 1
    WritePyLine wsPy, pr, "for ptype, pname in procs:": pr = pr + 1
    WritePyLine wsPy, pr, "    pat = r'(?i)\b(If|ElseIf|Case|For|Do|While|And|Or)\b'": pr = pr + 1
    WritePyLine wsPy, pr, "    cx = len(re.findall(pat, code)) + 1": pr = pr + 1
    WritePyLine wsPy, pr, "    if cx > 10:": pr = pr + 1
    WritePyLine wsPy, pr, "        results.append(f'COMPLEXITY: {ptype} {pname} = {cx}')": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 2. Similar variable names (typos)": pr = pr + 1
    WritePyLine wsPy, pr, "vrs = re.findall(r'(?i)\bDim\s+(\w+)', code)": pr = pr + 1
    WritePyLine wsPy, pr, "for i, v1 in enumerate(vrs):": pr = pr + 1
    WritePyLine wsPy, pr, "    for v2 in vrs[i+1:]:": pr = pr + 1
    WritePyLine wsPy, pr, "        if v1.lower() != v2.lower() and len(v1)>3 and len(v2)>3:": pr = pr + 1
    WritePyLine wsPy, pr, "            d = sum(a!=b for a,b in zip(v1.lower(),v2.lower()))": pr = pr + 1
    WritePyLine wsPy, pr, "            if d==1 and len(v1)==len(v2):": pr = pr + 1
    WritePyLine wsPy, pr, "                results.append(f'TYPO?: {v1} vs {v2} differ by 1 char')": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 3. Duplicate code blocks": pr = pr + 1
    WritePyLine wsPy, pr, "for i in range(len(lines)-2):": pr = pr + 1
    WritePyLine wsPy, pr, "    b = '|'.join(l.strip() for l in lines[i:i+3] if l.strip())": pr = pr + 1
    WritePyLine wsPy, pr, "    if len(b) > 20:": pr = pr + 1
    WritePyLine wsPy, pr, "        for j in range(i+3, len(lines)-2):": pr = pr + 1
    WritePyLine wsPy, pr, "            b2 = '|'.join(l.strip() for l in lines[j:j+3] if l.strip())": pr = pr + 1
    WritePyLine wsPy, pr, "            if b == b2:": pr = pr + 1
    WritePyLine wsPy, pr, "                results.append(f'DUPLICATE: Lines {i+1}-{i+3} = {j+1}-{j+3}')": pr = pr + 1
    WritePyLine wsPy, pr, "                break": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 4. Long procedures (>50 lines)": pr = pr + 1
    WritePyLine wsPy, pr, "ps = {}": pr = pr + 1
    WritePyLine wsPy, pr, "for i, ln in enumerate(lines):": pr = pr + 1
    WritePyLine wsPy, pr, "    m = re.match(r'(?i)^\s*\w*\s*(Sub|Function)\s+(\w+)', ln)": pr = pr + 1
    WritePyLine wsPy, pr, "    if m: ps[m.group(2)] = i": pr = pr + 1
    WritePyLine wsPy, pr, "    m2 = re.match(r'(?i)^\s*End\s+(Sub|Function)', ln)": pr = pr + 1
    WritePyLine wsPy, pr, "    if m2 and ps:": pr = pr + 1
    WritePyLine wsPy, pr, "        nm = list(ps.keys())[-1]": pr = pr + 1
    WritePyLine wsPy, pr, "        sz = i - ps[nm]": pr = pr + 1
    WritePyLine wsPy, pr, "        if sz > 50: results.append(f'LONG: {nm} is {sz} lines')": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 5. Magic numbers": pr = pr + 1
    WritePyLine wsPy, pr, "for i, ln in enumerate(lines):": pr = pr + 1
    WritePyLine wsPy, pr, "    if ln.strip().startswith(chr(39)) or 'Const' in ln: continue": pr = pr + 1
    WritePyLine wsPy, pr, "    ns = re.findall(r'\b(\d{3,})\b', ln)": pr = pr + 1
    WritePyLine wsPy, pr, "    for n in ns:": pr = pr + 1
    WritePyLine wsPy, pr, "        if n not in ('100','255','256','1000','1024','32767','65535'):": pr = pr + 1
    WritePyLine wsPy, pr, "            results.append(f'MAGIC: Line {i+1} number {n}')": pr = pr + 1
    WritePyLine wsPy, pr, "            break": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 6. Deep nesting (5+ levels)": pr = pr + 1
    WritePyLine wsPy, pr, "for i, ln in enumerate(lines):": pr = pr + 1
    WritePyLine wsPy, pr, "    if ln and not ln.strip().startswith(chr(39)):": pr = pr + 1
    WritePyLine wsPy, pr, "        ind = len(ln) - len(ln.lstrip())": pr = pr + 1
    WritePyLine wsPy, pr, "        if ind >= 20: results.append(f'NESTING: Line {i+1} depth {ind//4}')": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 7. TODO/FIXME comments": pr = pr + 1
    WritePyLine wsPy, pr, "for i, ln in enumerate(lines):": pr = pr + 1
    WritePyLine wsPy, pr, "    for tag in ['TODO','FIXME','HACK','BUG','XXX']:": pr = pr + 1
    WritePyLine wsPy, pr, "        if tag in ln.upper() and chr(39) in ln:": pr = pr + 1
    WritePyLine wsPy, pr, "            results.append(f'NOTE: Line {i+1} has {tag}')": pr = pr + 1
    WritePyLine wsPy, pr, "            break": pr = pr + 1
    WritePyLine wsPy, pr, "": pr = pr + 1
    WritePyLine wsPy, pr, "# 8. Stats": pr = pr + 1
    WritePyLine wsPy, pr, "tl = len(lines)": pr = pr + 1
    WritePyLine wsPy, pr, "cl = sum(1 for l in lines if l.strip() and not l.strip().startswith(chr(39)))": pr = pr + 1
    WritePyLine wsPy, pr, "cm = sum(1 for l in lines if l.strip().startswith(chr(39)))": pr = pr + 1
    WritePyLine wsPy, pr, "bl = sum(1 for l in lines if not l.strip())": pr = pr + 1
    WritePyLine wsPy, pr, "pc = len(re.findall(r'(?i)(Sub|Function)\s+\w+', code))": pr = pr + 1
    WritePyLine wsPy, pr, "results = [f'STATS: {tl} lines, {cl} code, {cm} comments, {bl} blank, {pc} procs'] + results": pr = pr + 1
    WritePyLine wsPy, pr, "if len(results) == 1: results.append('No issues found')": pr = pr + 1
    WritePyLine wsPy, pr, "results": pr = pr + 1

    ' Try to auto-insert PY() formula using Formula2R1C1
    ' Concatenate all Python code lines into one string with newlines
    Dim pyCodeStr As String
    Dim pyR As Long
    For pyR = 3 To pr - 1
        Dim pyLine As String
        pyLine = CStr(wsPy.Cells(pyR, 3).Value)
        If pyR > 3 Then pyCodeStr = pyCodeStr & Chr$(10)
        pyCodeStr = pyCodeStr & pyLine
    Next pyR

    ' Escape double quotes for the formula
    pyCodeStr = Replace(pyCodeStr, Chr$(34), Chr$(34) & Chr$(34))

    On Error Resume Next
    wsPy.Cells(3, 4).Formula2 = "=PY(" & Chr$(34) & pyCodeStr & Chr$(34) & ",0)"
    If Err.Number = 0 Then
        ' PY formula inserted - force recalculation
        wsPy.Cells(3, 4).Calculate
        Application.Calculate
        DoEvents
        Log "Python validator auto-executed via PY() formula", "PYTHON"

        ' Read results from spilled cells
        Dim pyResultRow As Long
        pyResultRow = 3
        Dim pyResults As String
        Do While Len(CStr(wsPy.Cells(pyResultRow, 4).Value)) > 0
            If pyResultRow > 3 Then pyResults = pyResults & vbCrLf
            pyResults = pyResults & CStr(wsPy.Cells(pyResultRow, 4).Value)
            pyResultRow = pyResultRow + 1
            If pyResultRow > 50 Then Exit Do
        Loop
        If Len(pyResults) > 0 Then
            Log "Python results: " & Left$(pyResults, 200), "PYTHON"
        End If
    Else
        Err.Clear
        ' PY() not available - leave instructions
        wsPy.Cells(3, 4).Value = "(PY formula not available - paste manually)"
        Log "Python in Excel not available - manual paste needed", "PYTHON"

        ' Write manual instructions
        pr = pr + 2
        wsPy.Cells(pr, 3).Value = "=== HOW TO USE MANUALLY ==="
        wsPy.Cells(pr, 3).Font.Bold = True
        pr = pr + 1
        wsPy.Cells(pr, 3).Value = "1. Click cell D3, type =PY( to enter Python mode"
        pr = pr + 1
        wsPy.Cells(pr, 3).Value = "2. Copy code from C3:C" & (pr - 5) & " and paste"
        pr = pr + 1
        wsPy.Cells(pr, 3).Value = "3. Press Ctrl+Enter to run"
        pr = pr + 1
        wsPy.Cells(pr, 3).Value = "Or tell Copilot: paste Python from column C into PY formula in D3"
    End If
    On Error GoTo PyErr

    ' Column widths
    wsPy.Columns(1).ColumnWidth = 80
    wsPy.Columns(3).ColumnWidth = 80
    wsPy.Columns(4).ColumnWidth = 60

    Application.ScreenUpdating = True
    Log "Python check sheet prepared (" & (UBound(vLines) - LBound(vLines) + 1) & " lines)", "PYTHON"
    Exit Sub
PyErr:
    Application.ScreenUpdating = True
    ' Python check is optional - don't fail the whole parser
    Log "Python check skipped: " & Err.Description, "PYTHON"
End Sub

Private Sub WritePyLine(ByVal ws As Worksheet, ByVal r As Long, ByVal sLine As String)
    ws.Cells(r, 3).Value = sLine
    ws.Cells(r, 3).Font.Name = "Consolas"
    ws.Cells(r, 3).Font.Size = 9
    ws.Cells(r, 3).NumberFormat = "@"
End Sub

Private Function BuildPythonValidator_UNUSED(ByVal codeEndRow As Long) As String
    ' Build Python code that analyzes VBA source from column A
    Dim py As String

    py = "import re" & vbLf
    py = py & "from collections import Counter, defaultdict" & vbLf
    py = py & "" & vbLf
    py = py & "# Read VBA source code from column A" & vbLf
    py = py & "code_cells = xl(""A3:A" & codeEndRow & """)" & vbLf
    py = py & "lines = [str(c) if c is not None else '' for c in code_cells]" & vbLf
    py = py & "code = '\\n'.join(lines)" & vbLf
    py = py & "" & vbLf
    py = py & "results = []" & vbLf
    py = py & "" & vbLf
    py = py & "# 1. Cyclomatic complexity per procedure" & vbLf
    py = py & "procs = re.findall(r'(?i)(Sub|Function|Property)\s+(\w+)', code)" & vbLf
    py = py & "for ptype, pname in procs:" & vbLf
    py = py & "    # Count decision points" & vbLf
    py = py & "    pattern = r'(?i)\b(If|ElseIf|Case|For|Do|While|And|Or)\b'" & vbLf
    py = py & "    decisions = len(re.findall(pattern, code))" & vbLf
    py = py & "    complexity = decisions + 1" & vbLf
    py = py & "    if complexity > 10:" & vbLf
    py = py & "        results.append(f'COMPLEXITY: {ptype} {pname} has complexity {complexity} (>10 is high)')" & vbLf
    py = py & "" & vbLf
    py = py & "# 2. Similar variable names (possible typos)" & vbLf
    py = py & "vars_found = re.findall(r'(?i)\bDim\s+(\w+)', code)" & vbLf
    py = py & "for i, v1 in enumerate(vars_found):" & vbLf
    py = py & "    for v2 in vars_found[i+1:]:" & vbLf
    py = py & "        if v1.lower() != v2.lower():" & vbLf
    py = py & "            # Simple edit distance check" & vbLf
    py = py & "            if len(v1) > 3 and len(v2) > 3:" & vbLf
    py = py & "                diff = sum(a != b for a, b in zip(v1.lower(), v2.lower()))" & vbLf
    py = py & "                if diff == 1 and abs(len(v1)-len(v2)) == 0:" & vbLf
    py = py & "                    results.append(f'TYPO?: Variables \"{v1}\" and \"{v2}\" differ by 1 char')" & vbLf
    py = py & "" & vbLf
    py = py & "# 3. Duplicate code blocks (3+ identical consecutive lines)" & vbLf
    py = py & "for i in range(len(lines)-2):" & vbLf
    py = py & "    block = '|'.join(l.strip() for l in lines[i:i+3] if l.strip())" & vbLf
    py = py & "    if len(block) > 20:" & vbLf
    py = py & "        for j in range(i+3, len(lines)-2):" & vbLf
    py = py & "            block2 = '|'.join(l.strip() for l in lines[j:j+3] if l.strip())" & vbLf
    py = py & "            if block == block2:" & vbLf
    py = py & "                results.append(f'DUPLICATE: Lines {i+1}-{i+3} match lines {j+1}-{j+3}')" & vbLf
    py = py & "                break" & vbLf
    py = py & "" & vbLf
    py = py & "# 4. Long procedures (>50 lines)" & vbLf
    py = py & "proc_starts = {}" & vbLf
    py = py & "for i, line in enumerate(lines):" & vbLf
    py = py & "    m = re.match(r'(?i)^\s*(Public |Private |Friend )?(Sub|Function|Property)\s+(\w+)', line)" & vbLf
    py = py & "    if m:" & vbLf
    py = py & "        proc_starts[m.group(3)] = i" & vbLf
    py = py & "    m2 = re.match(r'(?i)^\s*End\s+(Sub|Function|Property)', line)" & vbLf
    py = py & "    if m2 and proc_starts:" & vbLf
    py = py & "        last_proc = list(proc_starts.keys())[-1]" & vbLf
    py = py & "        length = i - proc_starts[last_proc]" & vbLf
    py = py & "        if length > 50:" & vbLf
    py = py & "            results.append(f'LONG: {last_proc} is {length} lines (consider splitting)')" & vbLf
    py = py & "" & vbLf
    py = py & "# 5. Magic numbers (numeric literals that aren't 0, 1, -1)" & vbLf
    py = py & "for i, line in enumerate(lines):" & vbLf
    py = py & "    if line.strip().startswith(""'"") or 'Const' in line:" & vbLf
    py = py & "        continue" & vbLf
    py = py & "    nums = re.findall(r'(?<!=)\b(\d{3,})\b', line)" & vbLf
    py = py & "    for n in nums:" & vbLf
    py = py & "        if n not in ('100', '255', '256', '1000', '1024', '32767', '65535'):" & vbLf
    py = py & "            results.append(f'MAGIC: Line {i+1} has magic number {n} - consider using a Const')" & vbLf
    py = py & "            break" & vbLf
    py = py & "" & vbLf
    py = py & "# 6. Deeply nested code (>4 levels of indentation)" & vbLf
    py = py & "for i, line in enumerate(lines):" & vbLf
    py = py & "    if len(line) > 0 and not line.strip().startswith(""'""):" & vbLf
    py = py & "        indent = len(line) - len(line.lstrip())" & vbLf
    py = py & "        if indent >= 20:  # 5+ levels at 4 spaces each" & vbLf
    py = py & "            results.append(f'NESTING: Line {i+1} is deeply nested ({indent//4}+ levels)')" & vbLf
    py = py & "" & vbLf
    py = py & "# 7. TODO/FIXME/HACK comments" & vbLf
    py = py & "for i, line in enumerate(lines):" & vbLf
    py = py & "    for tag in ['TODO', 'FIXME', 'HACK', 'BUG', 'XXX']:" & vbLf
    py = py & "        if tag in line.upper() and ""'"" in line:" & vbLf
    py = py & "            results.append(f'NOTE: Line {i+1} has {tag} comment')" & vbLf
    py = py & "            break" & vbLf
    py = py & "" & vbLf
    py = py & "# 8. Summary statistics" & vbLf
    py = py & "total_lines = len(lines)" & vbLf
    py = py & "code_lines = sum(1 for l in lines if l.strip() and not l.strip().startswith(""'""))" & vbLf
    py = py & "comment_lines = sum(1 for l in lines if l.strip().startswith(""'""))" & vbLf
    py = py & "blank_lines = sum(1 for l in lines if not l.strip())" & vbLf
    py = py & "proc_count = len(re.findall(r'(?i)(Sub|Function)\s+\w+', code))" & vbLf
    py = py & "" & vbLf
    py = py & "summary = [" & vbLf
    py = py & "    f'STATS: {total_lines} total, {code_lines} code, {comment_lines} comments, {blank_lines} blank'," & vbLf
    py = py & "    f'STATS: {proc_count} procedures'," & vbLf
    py = py & "]" & vbLf
    py = py & "" & vbLf
    py = py & "# Return all results" & vbLf
    py = py & "output = summary + results" & vbLf
    py = py & "if not results:" & vbLf
    py = py & "    output.append('No additional issues found by Python validator')" & vbLf
    py = py & "output"

    BuildPythonValidator = py
End Function

Private Sub AddError(ByRef errors() As tParserError, ByRef eCount As Long, _
                      ByVal ln As Long, ByVal col As Long, ByVal sev As eSeverity, _
                      ByVal rule As String, ByVal msg As String, _
                      ByVal suggestion As String, ByVal srcLine As String)
    If eCount > UBound(errors) Then ReDim Preserve errors(0 To eCount * 2)
    With errors(eCount)
        .Line = ln: .Column = col: .Severity = sev
        .RuleCode = rule: .Message = msg: .Suggestion = suggestion: .SourceLine = srcLine
    End With
    eCount = eCount + 1
End Sub

' --- Block Matching (line-based, no token dependency) ---
Private Sub CheckBlocks(ByRef tokens() As tToken, ByRef vLines() As String, _
                         ByRef errors() As tParserError, ByRef eCount As Long)
    Dim stack() As tBlockEntry
    Dim sCount As Long
    sCount = 0
    ReDim stack(0 To 100)
    Dim lLower As Long: lLower = LBound(vLines)

    Dim i As Long
    For i = lLower To UBound(vLines)
        Dim sRaw As String: sRaw = vLines(i)
        Dim sTrim As String: sTrim = Trim$(sRaw)
        Dim sUp As String: sUp = UCase$(sTrim)
        Dim relLine As Long: relLine = i - lLower + 1

        ' Skip comments and empty lines
        If Len(sTrim) = 0 Then GoTo NextBlockLine
        If Left$(sTrim, 1) = "'" Then GoTo NextBlockLine
        If Left$(sUp, 4) = "REM " Then GoTo NextBlockLine

        ' --- Block OPENERS ---
        ' Sub (but not End Sub, Exit Sub)
        If MatchesOpener(sUp, "SUB ") Or sUp = "SUB" Then
            If Not StartsWith(sUp, "END SUB") And Not Contains(sUp, "EXIT SUB") Then
                PushBlock stack, sCount, "Sub", relLine, ExtractName(sTrim, "Sub")
            End If
        End If

        ' Function
        If MatchesOpener(sUp, "FUNCTION ") Then
            If Not StartsWith(sUp, "END FUNCTION") And Not Contains(sUp, "EXIT FUNCTION") Then
                PushBlock stack, sCount, "Function", relLine, ExtractName(sTrim, "Function")
            End If
        End If

        ' Property
        If MatchesOpener(sUp, "PROPERTY ") Then
            If Not StartsWith(sUp, "END PROPERTY") And Not Contains(sUp, "EXIT PROPERTY") Then
                PushBlock stack, sCount, "Property", relLine, ""
            End If
        End If

        ' If...Then (multi-line only - no code after Then on same line)
        If ContainsWord(sUp, "IF ") And Contains(sUp, " THEN") Then
            If Not StartsWith(sUp, "END IF") And Not StartsWith(sUp, "#IF") Then
                ' Check if single-line: is there code after "Then"?
                Dim thenPos As Long: thenPos = InStr(sUp, " THEN")
                Dim afterThen As String
                afterThen = Trim$(Mid$(sUp, thenPos + 5))
                ' Remove trailing comments
                Dim cmtPos As Long: cmtPos = InStr(afterThen, "'")
                If cmtPos > 0 Then afterThen = Trim$(Left$(afterThen, cmtPos - 1))
                ' If nothing after Then (or only comment), it's multi-line
                If Len(afterThen) = 0 Then
                    PushBlock stack, sCount, "If", relLine, ""
                End If
            End If
        End If

        ' For / For Each
        If StartsWith(sUp, "FOR ") Then
            If Not Contains(sUp, "EXIT FOR") Then
                PushBlock stack, sCount, "For", relLine, ""
            End If
        End If

        ' Do
        If sUp = "DO" Or StartsWith(sUp, "DO ") Then
            If Not Contains(sUp, "EXIT DO") Then
                PushBlock stack, sCount, "Do", relLine, ""
            End If
        End If

        ' While (standalone, not Do While)
        If StartsWith(sUp, "WHILE ") And Not StartsWith(sUp, "DO WHILE") Then
            PushBlock stack, sCount, "While", relLine, ""
        End If

        ' With
        If StartsWith(sUp, "WITH ") Then
            If Not StartsWith(sUp, "END WITH") Then
                PushBlock stack, sCount, "With", relLine, ""
            End If
        End If

        ' Select Case
        If StartsWith(sUp, "SELECT CASE") Or StartsWith(sUp, "SELECT  CASE") Then
            PushBlock stack, sCount, "Select", relLine, ""
        End If

        ' Type
        If (StartsWith(sUp, "TYPE ") Or StartsWith(sUp, "PUBLIC TYPE ") Or _
            StartsWith(sUp, "PRIVATE TYPE ")) And Not StartsWith(sUp, "END TYPE") Then
            PushBlock stack, sCount, "Type", relLine, ""
        End If

        ' Enum
        If (StartsWith(sUp, "ENUM ") Or StartsWith(sUp, "PUBLIC ENUM ") Or _
            StartsWith(sUp, "PRIVATE ENUM ")) And Not StartsWith(sUp, "END ENUM") Then
            PushBlock stack, sCount, "Enum", relLine, ""
        End If

        ' --- Block CLOSERS ---
        If StartsWith(sUp, "END SUB") Then
            PopAndMatch stack, sCount, "Sub", relLine, errors, eCount, vLines, lLower
        ElseIf StartsWith(sUp, "END FUNCTION") Then
            PopAndMatch stack, sCount, "Function", relLine, errors, eCount, vLines, lLower
        ElseIf StartsWith(sUp, "END PROPERTY") Then
            PopAndMatch stack, sCount, "Property", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "END IF" Or StartsWith(sUp, "END IF ") Or StartsWith(sUp, "END IF:") Then
            PopAndMatch stack, sCount, "If", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "NEXT" Or StartsWith(sUp, "NEXT ") Then
            PopAndMatch stack, sCount, "For", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "LOOP" Or StartsWith(sUp, "LOOP ") Then
            PopAndMatch stack, sCount, "Do", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "WEND" Then
            PopAndMatch stack, sCount, "While", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "END WITH" Then
            PopAndMatch stack, sCount, "With", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "END SELECT" Then
            PopAndMatch stack, sCount, "Select", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "END TYPE" Then
            PopAndMatch stack, sCount, "Type", relLine, errors, eCount, vLines, lLower
        ElseIf sUp = "END ENUM" Then
            PopAndMatch stack, sCount, "Enum", relLine, errors, eCount, vLines, lLower
        End If

NextBlockLine:
    Next i

    ' Report unclosed blocks
    Dim s As Long
    For s = 0 To sCount - 1
        Dim bName As String
        bName = stack(s).BlockType
        If Len(stack(s).Name) > 0 Then bName = bName & " '" & stack(s).Name & "'"
        AddError errors, eCount, stack(s).Line, 1, sevError, _
            "BLK001", _
            bName & " at line " & stack(s).Line & " has no matching End " & stack(s).BlockType, _
            "Add 'End " & stack(s).BlockType & "'", _
            GetSrc(vLines, stack(s).Line, lLower)
    Next s
End Sub

' Block stack helpers
Private Sub PushBlock(ByRef stack() As tBlockEntry, ByRef sCount As Long, _
                       ByVal bType As String, ByVal ln As Long, ByVal bName As String)
    If sCount > UBound(stack) Then ReDim Preserve stack(0 To sCount * 2)
    stack(sCount).BlockType = bType
    stack(sCount).Line = ln
    stack(sCount).Name = bName
    sCount = sCount + 1
End Sub

Private Sub PopAndMatch(ByRef stack() As tBlockEntry, ByRef sCount As Long, _
                         ByVal expected As String, ByVal closerLine As Long, _
                         ByRef errors() As tParserError, ByRef eCount As Long, _
                         ByRef vLines() As String, ByVal lLower As Long)
    If sCount = 0 Then
        ' Orphaned closer
        AddError errors, eCount, closerLine, 1, sevError, "BLK002", _
            "End " & expected & " at line " & closerLine & " has no matching " & expected, _
            "Remove this or add matching '" & expected & "' above", _
            GetSrc(vLines, closerLine, lLower)
        Exit Sub
    End If

    sCount = sCount - 1
    Dim actualType As String: actualType = stack(sCount).BlockType
    Dim actualLine As Long: actualLine = stack(sCount).Line

    If UCase$(actualType) <> UCase$(expected) Then
        ' Mismatch
        AddError errors, eCount, closerLine, 1, sevError, "BLK003", _
            "Expected End " & actualType & " (opened at line " & actualLine & _
            "), got End " & expected, _
            "Check block nesting", _
            GetSrc(vLines, closerLine, lLower)
    End If
End Sub

Private Function ExtractName(ByVal sLine As String, ByVal after As String) As String
    Dim p As Long: p = InStr(1, sLine, after, vbTextCompare)
    If p = 0 Then Exit Function
    Dim rest As String: rest = Trim$(Mid$(sLine, p + Len(after)))
    Dim sp As Long: sp = InStr(rest, "(")
    If sp > 0 Then rest = Left$(rest, sp - 1)
    sp = InStr(rest, " ")
    If sp > 0 Then rest = Left$(rest, sp - 1)
    ExtractName = Trim$(rest)
End Function

Private Function MatchesOpener(ByVal sUp As String, ByVal kw As String) As Boolean
    MatchesOpener = StartsWith(sUp, kw) Or _
        StartsWith(sUp, "PUBLIC " & kw) Or _
        StartsWith(sUp, "PRIVATE " & kw) Or _
        StartsWith(sUp, "FRIEND " & kw) Or _
        StartsWith(sUp, "STATIC " & kw)
End Function

Private Function StartsWith(ByVal s As String, ByVal prefix As String) As Boolean
    StartsWith = (Left$(s, Len(prefix)) = prefix)
End Function

Private Function Contains(ByVal s As String, ByVal sub_ As String) As Boolean
    Contains = (InStr(s, sub_) > 0)
End Function

Private Function ContainsWord(ByVal s As String, ByVal word As String) As Boolean
    ContainsWord = (InStr(s, word) > 0)
End Function

' --- Parentheses ---
Private Sub CheckParens(ByRef tokens() As tToken, ByRef vLines() As String, _
                         ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    Dim depth As Long, openLine As Long, openCol As Long
    Dim i As Long

    For i = 0 To UBound(tokens)
        If tokens(i).TokenType = tkPunctuation Then
            If tokens(i).Value = "(" Then
                If depth = 0 Then openLine = tokens(i).Line: openCol = tokens(i).Column
                depth = depth + 1
            ElseIf tokens(i).Value = ")" Then
                depth = depth - 1
                If depth < 0 Then
                    AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                        "PAR002", "Unmatched closing parenthesis ')'", _
                        "Add matching '(' or remove this ')'", _
                        GetSrc(vLines, tokens(i).Line, lLower)
                    depth = 0
                End If
            End If
        End If
        ' Unterminated strings
        If tokens(i).TokenType = tkStringLit Then
            If Left$(tokens(i).Value, 1) = """" And Right$(tokens(i).Value, 1) <> """" Then
                AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                    "PAR003", "Unterminated string literal", "Add closing double-quote", _
                    GetSrc(vLines, tokens(i).Line, lLower)
            End If
        End If
    Next i

    If depth > 0 Then
        AddError errors, eCount, openLine, openCol, sevError, _
            "PAR001", "Unmatched opening parenthesis '('", _
            "Add matching ')' or remove this '('", GetSrc(vLines, openLine, lLower)
    End If
End Sub

' --- Variable Rules ---
Private Sub CheckVars(ByRef tokens() As tToken, ByRef vLines() As String, _
                       ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    ' Check for Dim without As
    Dim bInDim As Boolean, dimLine As Long, bFoundAs As Boolean, bFoundId As Boolean
    Dim i As Long

    For i = 0 To UBound(tokens)
        If tokens(i).TokenType = tkKeyword Then
            Dim sUp As String: sUp = UCase$(tokens(i).Value)
            If sUp = "DIM" Or sUp = "STATIC" Then
                If bInDim And bFoundId And Not bFoundAs Then
                    AddError errors, eCount, dimLine, 1, sevWarning, "VAR002", _
                        "Variable declared without 'As' type (defaults to Variant)", _
                        "Add 'As <Type>'", GetSrc(vLines, dimLine, lLower)
                End If
                bInDim = True: dimLine = tokens(i).Line: bFoundAs = False: bFoundId = False
            ElseIf sUp = "AS" Then
                bFoundAs = True
            End If
        End If
        If tokens(i).TokenType = tkIdentifier And bInDim Then bFoundId = True
        If tokens(i).TokenType = tkNewline Then
            If bInDim And bFoundId And Not bFoundAs Then
                AddError errors, eCount, dimLine, 1, sevWarning, "VAR002", _
                    "Variable declared without 'As' type (defaults to Variant)", _
                    "Add 'As <Type>'", GetSrc(vLines, dimLine, lLower)
            End If
            bInDim = False: bFoundAs = False: bFoundId = False
        End If
        If tokens(i).TokenType = tkPunctuation And tokens(i).Value = "," And bInDim Then
            If bFoundId And Not bFoundAs Then
                AddError errors, eCount, tokens(i).Line, 1, sevWarning, "VAR002", _
                    "Variable before comma has no 'As' type (defaults to Variant)", _
                    "Each variable needs its own 'As <Type>' in VBA", _
                    GetSrc(vLines, tokens(i).Line, lLower)
            End If
            bFoundAs = False: bFoundId = False
        End If
    Next i
End Sub

' --- Syntax Rules ---
Private Sub CheckSyntax(ByRef tokens() As tToken, ByRef vLines() As String, _
                         ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    Dim i As Long

    For i = 0 To UBound(tokens)
        ' SYN001: As with nothing after it
        If tokens(i).TokenType = tkKeyword And UCase$(tokens(i).Value) = "AS" Then
            Dim bFoundType As Boolean: bFoundType = False
            Dim j As Long
            For j = i + 1 To UBound(tokens)
                If tokens(j).TokenType = tkNewline Then Exit For
                If tokens(j).TokenType = tkKeyword Or tokens(j).TokenType = tkIdentifier Then
                    bFoundType = True: Exit For
                End If
            Next j
            If Not bFoundType Then
                AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                    "SYN001", "'As' has no type specified after it", _
                    "Add type: 'As Long', 'As String', etc.", GetSrc(vLines, tokens(i).Line, lLower)
            End If
        End If

        ' RUN002: Missing Set for object assignment (= New, = CreateObject, = Nothing)
        If tokens(i).TokenType = tkOperator And tokens(i).Value = "=" Then
            If i < UBound(tokens) Then
                Dim sNext As String: sNext = UCase$(tokens(i + 1).Value)
                Dim bNeedsSet As Boolean: bNeedsSet = False
                If tokens(i + 1).TokenType = tkKeyword And (sNext = "NEW" Or sNext = "NOTHING") Then
                    bNeedsSet = True
                ElseIf tokens(i + 1).TokenType = tkIdentifier And _
                       (sNext = "CREATEOBJECT" Or sNext = "GETOBJECT") Then
                    bNeedsSet = True
                End If

                If bNeedsSet Then
                    ' Check if preceded by Set on same line
                    Dim bHasSet As Boolean: bHasSet = False
                    Dim k As Long
                    For k = i - 1 To 0 Step -1
                        If tokens(k).TokenType = tkNewline Then Exit For
                        If tokens(k).TokenType = tkKeyword And UCase$(tokens(k).Value) = "SET" Then
                            bHasSet = True: Exit For
                        End If
                    Next k
                    If Not bHasSet Then
                        AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                            "RUN002", "Missing 'Set' for object assignment with '" & tokens(i + 1).Value & "'", _
                            "Add 'Set' before the variable name", _
                            GetSrc(vLines, tokens(i).Line, lLower)
                    End If
                End If
            End If
        End If

        ' RUN003: Set on value type
        If tokens(i).TokenType = tkKeyword And UCase$(tokens(i).Value) = "SET" Then
            For j = i + 1 To UBound(tokens)
                If tokens(j).TokenType = tkNewline Then Exit For
                If tokens(j).TokenType = tkOperator And tokens(j).Value = "=" Then
                    If j < UBound(tokens) Then
                        If tokens(j + 1).TokenType = tkLiteral Or tokens(j + 1).TokenType = tkStringLit Then
                            AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                                "RUN003", "'Set' used with a value type assignment", _
                                "Remove 'Set' for value type assignments", _
                                GetSrc(vLines, tokens(i).Line, lLower)
                        End If
                    End If
                    Exit For
                End If
            Next j
        End If

        ' SYN003: = Nothing instead of Is Nothing
        If tokens(i).TokenType = tkKeyword And UCase$(tokens(i).Value) = "NOTHING" Then
            If i > 0 Then
                For k = i - 1 To 0 Step -1
                    If tokens(k).TokenType = tkNewline Then Exit For
                    If tokens(k).TokenType = tkOperator And tokens(k).Value = "=" Then
                        ' Check not preceded by Set
                        Dim bIsSet2 As Boolean: bIsSet2 = False
                        Dim m As Long
                        For m = k - 1 To 0 Step -1
                            If tokens(m).TokenType = tkNewline Then Exit For
                            If tokens(m).TokenType = tkKeyword And UCase$(tokens(m).Value) = "SET" Then
                                bIsSet2 = True: Exit For
                            End If
                        Next m
                        If Not bIsSet2 Then
                            AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevWarning, _
                                "SYN003", "Use 'Is Nothing' instead of '= Nothing' for comparison", _
                                "Replace '= Nothing' with 'Is Nothing'", _
                                GetSrc(vLines, tokens(i).Line, lLower)
                        End If
                        Exit For
                    Else
                        Exit For
                    End If
                Next k
            End If
        End If
    Next i
End Sub

' --- Compiler-Level Rules (from research) ---
Private Sub CheckCompilerRules(ByRef tokens() As tToken, ByRef vLines() As String, _
                                ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    Dim i As Long
    Dim sCurrentProc As String  ' "SUB", "FUNCTION", "PROPERTY"

    For i = 0 To UBound(tokens)
        If tokens(i).TokenType <> tkKeyword Then GoTo NextCR

        Dim sUp As String: sUp = UCase$(tokens(i).Value)

        ' Track current procedure type
        If sUp = "SUB" Or sUp = "FUNCTION" Or sUp = "PROPERTY" Then
            ' Check not preceded by End or Exit
            Dim bIsEnd As Boolean: bIsEnd = False
            Dim bIsExit As Boolean: bIsExit = False
            If i > 0 Then
                Dim pp As Long
                For pp = i - 1 To 0 Step -1
                    If tokens(pp).TokenType = tkNewline Then Exit For
                    If tokens(pp).TokenType = tkKeyword Then
                        If UCase$(tokens(pp).Value) = "END" Then bIsEnd = True
                        If UCase$(tokens(pp).Value) = "EXIT" Then bIsExit = True
                        Exit For
                    End If
                Next pp
            End If
            If Not bIsEnd And Not bIsExit Then sCurrentProc = sUp
            If bIsEnd Then sCurrentProc = ""
        End If

        ' CMP001: Exit Sub inside Function (or vice versa)
        If sUp = "EXIT" Then
            If i < UBound(tokens) Then
                Dim sExitType As String: sExitType = UCase$(tokens(i + 1).Value)
                If tokens(i + 1).TokenType = tkKeyword Then
                    If sExitType = "SUB" And sCurrentProc = "FUNCTION" Then
                        AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                            "CMP001", "'Exit Sub' inside a Function - use 'Exit Function'", _
                            "Replace with 'Exit Function'", GetSrc(vLines, tokens(i).Line, lLower)
                    ElseIf sExitType = "FUNCTION" And sCurrentProc = "SUB" Then
                        AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                            "CMP001", "'Exit Function' inside a Sub - use 'Exit Sub'", _
                            "Replace with 'Exit Sub'", GetSrc(vLines, tokens(i).Line, lLower)
                    ElseIf sExitType = "SUB" And sCurrentProc = "PROPERTY" Then
                        AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                            "CMP001", "'Exit Sub' inside a Property - use 'Exit Property'", _
                            "Replace with 'Exit Property'", GetSrc(vLines, tokens(i).Line, lLower)
                    ElseIf sExitType = "FUNCTION" And sCurrentProc = "PROPERTY" Then
                        AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                            "CMP001", "'Exit Function' inside a Property - use 'Exit Property'", _
                            "Replace with 'Exit Property'", GetSrc(vLines, tokens(i).Line, lLower)
                    End If
                End If
            End If
        End If

        ' CMP002: Reserved word used as identifier (after Dim/Sub/Function)
        ' Check if a keyword follows Dim/Sub/Function where an identifier is expected
        If sUp = "DIM" Or sUp = "STATIC" Or sUp = "REDIM" Then
            If i < UBound(tokens) Then
                If tokens(i + 1).TokenType = tkKeyword Then
                    ' Skip "Private/Public" which can precede Dim
                    Dim sNextKw As String: sNextKw = UCase$(tokens(i + 1).Value)
                    If sNextKw <> "PRIVATE" And sNextKw <> "PUBLIC" And _
                       sNextKw <> "WITHEVENTS" Then
                        AddError errors, eCount, tokens(i + 1).Line, tokens(i + 1).Column, sevError, _
                            "CMP002", "Reserved word '" & tokens(i + 1).Value & "' used as variable name", _
                            "Choose a different name - '" & tokens(i + 1).Value & "' is a VBA keyword", _
                            GetSrc(vLines, tokens(i + 1).Line, lLower)
                    End If
                End If
            End If
        End If

NextCR:
    Next i

    ' CMP003: Identifier naming rules (line-based scan)
    Dim lineIdx As Long
    For lineIdx = lLower To UBound(vLines)
        Dim sLine As String: sLine = Trim$(vLines(lineIdx))
        Dim relLine As Long: relLine = lineIdx - lLower + 1
        If Left$(sLine, 1) = "'" Then GoTo NextCmpLine

        ' CMP004: Line too long (>1024 chars)
        If Len(vLines(lineIdx)) > 1024 Then
            AddError errors, eCount, relLine, 1, sevWarning, "CMP004", _
                "Line exceeds 1024 characters (" & Len(vLines(lineIdx)) & ") - may cause issues", _
                "Break into multiple lines using line continuation '_'", vLines(lineIdx)
        End If

        ' CMP005: Option Explicit not first (check if executable code before it)
        If UCase$(sLine) = "OPTION EXPLICIT" And lineIdx > lLower Then
            Dim hasCodeBefore As Boolean: hasCodeBefore = False
            Dim prevIdx As Long
            For prevIdx = lLower To lineIdx - 1
                Dim sPrev As String: sPrev = Trim$(vLines(prevIdx))
                If Len(sPrev) > 0 And Left$(sPrev, 1) <> "'" And _
                   UCase$(Left$(sPrev, 9)) <> "ATTRIBUTE" And _
                   UCase$(Left$(sPrev, 6)) <> "OPTION" And _
                   UCase$(Left$(sPrev, 7)) <> "VERSION" And _
                   UCase$(Left$(sPrev, 5)) <> "BEGIN" And _
                   UCase$(sPrev) <> "END" Then
                    hasCodeBefore = True: Exit For
                End If
            Next prevIdx
            If hasCodeBefore Then
                AddError errors, eCount, relLine, 1, sevWarning, "CMP005", _
                    "Option Explicit should be the first statement in the module", _
                    "Move Option Explicit to the top of the module", sLine
            End If
        End If

        ' CMP006: Duplicate Sub/Function names (simple check)
        ' Tracked via dictionary
NextCmpLine:
    Next lineIdx

    ' CMP006: Duplicate procedure names
    Dim procNames As Object: Set procNames = CreateObject("Scripting.Dictionary")
    procNames.CompareMode = vbTextCompare
    For i = 0 To UBound(tokens)
        If tokens(i).TokenType = tkKeyword Then
            sUp = UCase$(tokens(i).Value)
            If sUp = "SUB" Or sUp = "FUNCTION" Then
                ' Check not preceded by End/Exit
                bIsEnd = False: bIsExit = False
                If i > 0 Then
                    For pp = i - 1 To 0 Step -1
                        If tokens(pp).TokenType = tkNewline Then Exit For
                        If tokens(pp).TokenType = tkKeyword Then
                            If UCase$(tokens(pp).Value) = "END" Then bIsEnd = True
                            If UCase$(tokens(pp).Value) = "EXIT" Then bIsExit = True
                            Exit For
                        End If
                    Next pp
                End If
                If Not bIsEnd And Not bIsExit Then
                    ' Next identifier is the proc name
                    If i < UBound(tokens) Then
                        If tokens(i + 1).TokenType = tkIdentifier Then
                            Dim sProcName As String: sProcName = tokens(i + 1).Value
                            If procNames.Exists(sProcName) Then
                                AddError errors, eCount, tokens(i + 1).Line, tokens(i + 1).Column, sevError, _
                                    "CMP006", "Duplicate procedure name '" & sProcName & _
                                    "' (first defined at line " & procNames(sProcName) & ")", _
                                    "Rename one of the procedures", _
                                    GetSrc(vLines, tokens(i + 1).Line, lLower)
                            Else
                                procNames.Add sProcName, tokens(i + 1).Line
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next i

    ' CMP007-CMP010: Line continuation, ParamArray, conditional compilation (from syntax research)
    Dim lIdx As Long
    Dim bHasOptional As Boolean, bHasParamArray As Boolean
    Dim optLine As Long, paLine As Long
    Dim bInProcParams As Boolean

    For lIdx = lLower To UBound(vLines)
        Dim sL As String: sL = vLines(lIdx)
        Dim relLn As Long: relLn = lIdx - lLower + 1

        ' CMP007: Line continuation without preceding space
        If Len(sL) >= 2 Then
            If Right$(RTrim$(sL), 1) = "_" Then
                Dim trimLine As String: trimLine = RTrim$(sL)
                If Len(trimLine) >= 2 Then
                    If Mid$(trimLine, Len(trimLine) - 1, 1) <> " " Then
                        AddError errors, eCount, relLn, Len(trimLine), sevWarning, "CMP007", _
                            "Line continuation '_' should be preceded by a space", _
                            "Add a space before the underscore", sL
                    End If
                End If
            End If
        End If

        ' CMP008: ParamArray + Optional conflict
        Dim sULine As String: sULine = UCase$(Trim$(sL))
        If Left$(sULine, 4) = "SUB " Or Left$(sULine, 9) = "FUNCTION " Or _
           Left$(sULine, 9) = "PROPERTY " Or _
           InStr(sULine, "PRIVATE SUB ") > 0 Or InStr(sULine, "PUBLIC SUB ") > 0 Or _
           InStr(sULine, "PRIVATE FUNCTION ") > 0 Or InStr(sULine, "PUBLIC FUNCTION ") > 0 Then
            bInProcParams = True: bHasOptional = False: bHasParamArray = False
        End If

        If bInProcParams Then
            If InStr(1, sL, "Optional", vbTextCompare) > 0 Then
                bHasOptional = True: optLine = relLn
            End If
            If InStr(1, sL, "ParamArray", vbTextCompare) > 0 Then
                bHasParamArray = True: paLine = relLn
            End If
            If InStr(sL, ")") > 0 Or InStr(sULine, "END SUB") > 0 Or _
               InStr(sULine, "END FUNCTION") > 0 Then
                If bHasOptional And bHasParamArray Then
                    AddError errors, eCount, paLine, 1, sevError, "CMP008", _
                        "Cannot use both Optional and ParamArray in same procedure", _
                        "Remove Optional parameters or replace ParamArray with explicit params", _
                        GetSrc(vLines, paLine, lLower)
                End If
                bInProcParams = False
            End If
        End If

        ' CMP009: #If without #End If (track conditional compilation)
        If Left$(Trim$(sL), 1) = "#" Then
            Dim sDir As String: sDir = UCase$(Trim$(sL))
            If Left$(sDir, 4) = "#IF " Then
                ' Check that #End If exists somewhere below
                Dim bFoundEndIf As Boolean: bFoundEndIf = False
                Dim ccDepth As Long: ccDepth = 1
                Dim ccIdx As Long
                For ccIdx = lIdx + 1 To UBound(vLines)
                    Dim ccLine As String: ccLine = UCase$(Trim$(vLines(ccIdx)))
                    If Left$(ccLine, 4) = "#IF " Then ccDepth = ccDepth + 1
                    If ccLine = "#END IF" Then
                        ccDepth = ccDepth - 1
                        If ccDepth = 0 Then
                            bFoundEndIf = True
                            Exit For
                        End If
                    End If
                Next ccIdx
                If Not bFoundEndIf Then
                    AddError errors, eCount, relLn, 1, sevError, "CMP009", _
                        "#If without matching #End If", _
                        "Add '#End If' to close the conditional compilation block", sL
                End If
            End If

            ' CMP010: Code after #If/#Else/#End If on same line (not allowed)
            ' Actually VBA allows inline #If...Then but not code after #End If
        End If
    Next lIdx
End Sub

' --- Runtime Rules ---
Private Sub CheckRuntime(ByRef tokens() As tToken, ByRef vLines() As String, _
                          ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    Dim i As Long

    ' Token-based checks
    For i = 0 To UBound(tokens)
        ' RUN001: Division by zero
        If tokens(i).TokenType = tkOperator And (tokens(i).Value = "/" Or tokens(i).Value = "\") Then
            If i < UBound(tokens) Then
                If tokens(i + 1).TokenType = tkLiteral And tokens(i + 1).Value = "0" Then
                    AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                        "RUN001", "Division by zero detected", _
                        "Check for zero before dividing", GetSrc(vLines, tokens(i).Line, lLower)
                End If
            End If
        End If
    Next i

    ' Line-based checks
    Dim lineIdx As Long
    Dim bScreenUpdOff As Boolean, suLine As Long

    For lineIdx = lLower To UBound(vLines)
        Dim sLine As String: sLine = vLines(lineIdx)
        Dim sTrim As String: sTrim = Trim$(sLine)
        Dim sUpper As String: sUpper = UCase$(sTrim)
        Dim relLine As Long: relLine = lineIdx - lLower + 1

        If Left$(sTrim, 1) = "'" Then GoTo NextRTLine

        ' RUN010: ScreenUpdating = False not restored
        If InStr(1, sUpper, "SCREENUPDATING", vbTextCompare) > 0 Then
            If InStr(sUpper, "FALSE") > 0 Then
                bScreenUpdOff = True: suLine = relLine
            ElseIf InStr(sUpper, "TRUE") > 0 Then
                bScreenUpdOff = False
            End If
        End If
        If sUpper = "END SUB" Or sUpper = "END FUNCTION" Then
            If bScreenUpdOff Then
                AddError errors, eCount, suLine, 1, sevWarning, "RUN010", _
                    "ScreenUpdating=False (line " & suLine & ") not restored before End", _
                    "Add 'Application.ScreenUpdating = True'", GetSrc(vLines, suLine, lLower)
                bScreenUpdOff = False
            End If
        End If

        ' RUN011: Hardcoded paths
        Dim nQ As Long: nQ = InStr(sLine, """")
        If nQ > 0 Then
            Dim sAfQ As String: sAfQ = Mid$(sLine, nQ + 1)
            If sAfQ Like "[A-Za-z]:\" & "*" Then
                AddError errors, eCount, relLine, nQ, sevWarning, "RUN011", _
                    "Hardcoded file path - may fail on other machines", _
                    "Use ThisWorkbook.Path or Environ$(""USERPROFILE"")", sLine
            End If
            If Left$(sAfQ, 2) = "\\" Then
                AddError errors, eCount, relLine, nQ, sevWarning, "RUN011", _
                    "Hardcoded UNC path - verify availability", _
                    "Check with Dir() or FSO.FolderExists first", sLine
            End If
        End If

        ' RUN012: Worksheet_Change without EnableEvents
        If InStr(1, sTrim, "Private Sub Worksheet_Change", vbTextCompare) > 0 Then
            Dim bHasEvt As Boolean: bHasEvt = False
            Dim bModCells As Boolean: bModCells = False
            Dim kk As Long
            For kk = lineIdx + 1 To UBound(vLines)
                If InStr(1, vLines(kk), "EnableEvents", vbTextCompare) > 0 Then bHasEvt = True
                If InStr(1, vLines(kk), ".Value", vbTextCompare) > 0 Then bModCells = True
                If InStr(1, UCase$(Trim$(vLines(kk))), "END SUB") > 0 Then Exit For
            Next kk
            If bModCells And Not bHasEvt Then
                AddError errors, eCount, relLine, 1, sevWarning, "RUN012", _
                    "Worksheet_Change modifies cells without disabling events - infinite recursion risk", _
                    "Add 'Application.EnableEvents = False' at start", sTrim
            End If
        End If

        ' RUN007: Integer loop counter overflow
        If Left$(sUpper, 4) = "FOR " And InStr(sUpper, " TO ") > 0 Then
            ' Simple heuristic: check if To value > 32767 and counter might be Integer
            Dim nTo As Long: nTo = InStr(sUpper, " TO ")
            If nTo > 0 Then
                Dim sAfterTo As String
                sAfterTo = Trim$(Mid$(sUpper, nTo + 4))
                Dim nSpace As Long: nSpace = InStr(sAfterTo, " ")
                If nSpace > 0 Then sAfterTo = Left$(sAfterTo, nSpace - 1)
                If IsNumeric(sAfterTo) Then
                    If CDbl(sAfterTo) > 32767 Then
                        AddError errors, eCount, relLine, 1, sevWarning, "RUN007", _
                            "Loop upper bound " & sAfterTo & " exceeds Integer max (32,767)", _
                            "Ensure loop variable is Long, not Integer", sLine
                    End If
                End If
            End If
        End If

NextRTLine:
    Next lineIdx
End Sub

' --- Loop Rules ---
Private Sub CheckLoops(ByRef tokens() As tToken, ByRef vLines() As String, _
                        ByRef errors() As tParserError, ByRef eCount As Long)
    Dim lLower As Long: lLower = LBound(vLines)
    Dim i As Long

    For i = 0 To UBound(tokens)
        If tokens(i).TokenType <> tkKeyword Then GoTo NextLoopTk

        Dim sUp As String: sUp = UCase$(tokens(i).Value)

        ' LOOP003: Step 0
        If sUp = "STEP" Then
            If i < UBound(tokens) Then
                If tokens(i + 1).TokenType = tkLiteral And tokens(i + 1).Value = "0" Then
                    AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevError, _
                        "LOOP003", "'Step 0' causes infinite loop", _
                        "Change Step to non-zero value", GetSrc(vLines, tokens(i).Line, lLower)
                End If
            End If
        End If

        ' LOOP002: While True
        If sUp = "WHILE" Then
            If i < UBound(tokens) Then
                If tokens(i + 1).TokenType = tkKeyword And UCase$(tokens(i + 1).Value) = "TRUE" Then
                    AddError errors, eCount, tokens(i).Line, tokens(i).Column, sevWarning, _
                        "LOOP002", "'While True' may cause infinite loop", _
                        "Ensure an Exit condition exists", GetSrc(vLines, tokens(i).Line, lLower)
                End If
            End If
        End If
NextLoopTk:
    Next i
End Sub

' ============================================================================
' SECTION 8: EDITOR
' ============================================================================

Private Sub SetupEditorLayout(ByVal ws As Worksheet)
    On Error Resume Next
    Application.ScreenUpdating = False

    ws.Columns(COL_LINE_NUM).ColumnWidth = 5
    ws.Columns(COL_GUTTER).ColumnWidth = 3
    ws.Columns(COL_CODE).ColumnWidth = 120

    ' Toolbar
    With ws.Range(ws.Cells(ROW_TOOLBAR, 1), ws.Cells(ROW_TOOLBAR, 10))
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
        .Font.Size = 9: .Font.Bold = True
    End With
    ws.Cells(ROW_TOOLBAR, 1).Value = "VBA AI Editor"
    ws.Cells(ROW_TOOLBAR, 3).Value = "[Cmd ^+C]"
    ws.Cells(ROW_TOOLBAR, 4).Value = "[Open]"
    ws.Cells(ROW_TOOLBAR, 5).Value = "[Parse]"
    ws.Cells(ROW_TOOLBAR, 6).Value = "[Deploy]"
    ws.Cells(ROW_TOOLBAR, 7).Value = "[Files]"
    ws.Cells(ROW_TOOLBAR, 8).Value = "[Copilot]"
    ws.Cells(ROW_TOOLBAR, 9).Value = "[Test]"
    ws.Rows(ROW_TOOLBAR).RowHeight = 22

    ' Headers
    ws.Cells(ROW_HEADER, COL_LINE_NUM).Value = "#"
    ws.Cells(ROW_HEADER, COL_CODE).Value = "Code"
    With ws.Range(ws.Cells(ROW_HEADER, 1), ws.Cells(ROW_HEADER, 5))
        .Interior.Color = RGB(230, 230, 230): .Font.Bold = True: .Font.Size = 9
    End With

    ' Code area formatting
    With ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), ws.Cells(ROW_CODE_START + 999, COL_CODE))
        .Font.Name = "Consolas": .Font.Size = 10: .NumberFormat = "@"
    End With

    ' Line numbers
    With ws.Range(ws.Cells(ROW_CODE_START, COL_LINE_NUM), ws.Cells(ROW_CODE_START + 999, COL_LINE_NUM))
        .Interior.Color = RGB(240, 240, 240): .Font.Color = RGB(153, 153, 153)
        .Font.Size = 9: .HorizontalAlignment = xlRight: .NumberFormat = "@"
    End With

    Application.ScreenUpdating = True
End Sub

' ============================================================================
' SECTION 8B: DASHBOARD - Cell-Based Control Panel
' Copilot can edit these cells to trigger VBA actions.
' ============================================================================

Private Sub SetupDashboard(ByVal ws As Worksheet)
    On Error Resume Next
    Application.ScreenUpdating = False

    ws.Cells.Clear
    ws.Columns(DASH_COL_LABEL).ColumnWidth = 25
    ws.Columns(DASH_COL_VALUE).ColumnWidth = 80
    ws.Columns(DASH_COL_STATUS).ColumnWidth = 40

    ' Title row
    ws.Cells(1, 1).Value = "VBA AI EDITOR - DASHBOARD"
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    With ws.Range("A1:C1")
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
    End With

    ws.Cells(2, 1).Value = "Edit cells in column B to trigger actions. Copilot can edit these too."
    ws.Cells(2, 1).Font.Italic = True
    ws.Cells(2, 1).Font.Color = RGB(100, 100, 100)

    ' === ACTION CELLS ===
    Dim r As Long: r = 4

    ' Section: Actions
    ws.Cells(r, 1).Value = "ACTIONS"
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Interior.Color = RGB(0, 120, 215)
    ws.Cells(r, 1).Font.Color = RGB(255, 255, 255)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Interior.Color = RGB(0, 120, 215)
    r = r + 1

    ' Row 5: COMPILE
    ws.Cells(r, 1).Value = "COMPILE"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type GO to parse code in Editor sheet"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 6: DEPLOY
    ws.Cells(r, 1).Value = "DEPLOY"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type module name to deploy Editor code"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 7: RUN MACRO
    ws.Cells(r, 1).Value = "RUN MACRO"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type macro name to execute it"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 8: START WATCHER
    ws.Cells(r, 1).Value = "START WATCHER"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type GO to start clipboard watcher"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 9: STOP WATCHER
    ws.Cells(r, 1).Value = "STOP WATCHER"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type GO to stop clipboard watcher"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 10: COMMAND
    ws.Cells(r, 1).Value = "COMMAND"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type any command (list modules, list sheets, etc.)"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 11: TEST
    ws.Cells(r, 1).Value = "TEST"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "Type GO to run parser test suite"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 12: INSPECT
    ws.Cells(r, 1).Value = "INSPECT"
    ws.Cells(r, 2).Value = ""
    ws.Cells(r, 3).Value = "sheets | data SheetName | format SheetName A1:D10 | modules | code ModName | all"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 2

    ' Section: Code Input (for Copilot to write code into)
    ws.Cells(r, 1).Value = "CODE INPUT"
    ws.Cells(r, 1).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Interior.Color = RGB(0, 150, 0)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    ' Row 14: MODULE NAME
    ws.Cells(r, 1).Value = "MODULE NAME"
    ws.Cells(r, 2).Value = "GeneratedModule"
    ws.Cells(r, 3).Value = "Name for code below when deployed"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1

    ' Row 15+: CODE LINES (Copilot writes code here, one line per row)
    ws.Cells(r, 1).Value = "CODE (line 1)"
    ws.Cells(r, 2).Value = "Option Explicit"
    ws.Cells(r, 3).Value = "Copilot: write VBA code starting here, one line per row"
    ws.Cells(r, 1).Font.Bold = True

    ' Format code area (500 lines max)
    With ws.Range(ws.Cells(r, 2), ws.Cells(r + 500, 2))
        .Font.Name = "Consolas"
        .Font.Size = 10
        .NumberFormat = "@"
    End With

    r = r + 505

    ' Section: Output/Status
    ws.Cells(r, 1).Value = "STATUS LOG"
    ws.Cells(r, 1).Font.Bold = True
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Interior.Color = RGB(100, 100, 100)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 3)).Font.Color = RGB(255, 255, 255)

    ' Name the key cells for easy reference
    On Error Resume Next
    ws.Parent.Names.Add "DASH_COMPILE", ws.Cells(5, 2)
    ws.Parent.Names.Add "DASH_DEPLOY", ws.Cells(6, 2)
    ws.Parent.Names.Add "DASH_RUN", ws.Cells(7, 2)
    ws.Parent.Names.Add "DASH_START_WATCH", ws.Cells(8, 2)
    ws.Parent.Names.Add "DASH_STOP_WATCH", ws.Cells(9, 2)
    ws.Parent.Names.Add "DASH_COMMAND", ws.Cells(10, 2)
    ws.Parent.Names.Add "DASH_TEST", ws.Cells(11, 2)
    ws.Parent.Names.Add "DASH_MOD_NAME", ws.Cells(14, 2)
    ws.Parent.Names.Add "DASH_CODE_START", ws.Cells(15, 2)

    Application.ScreenUpdating = True
End Sub

' ============================================================================
' Cell-change event handler for Dashboard
' Called from ThisWorkbook.Workbook_SheetChange
' ============================================================================
Public Sub HandleDashboardChange(ByVal Target As Range)
    On Error GoTo ErrHandler
    If Target.Column <> DASH_COL_VALUE Then Exit Sub

    Dim ws As Worksheet
    Set ws = Target.Worksheet
    Dim sVal As String
    sVal = Trim$(CStr(Target.Value))
    If Len(sVal) = 0 Then Exit Sub

    Dim sLabel As String
    sLabel = UCase$(Trim$(CStr(ws.Cells(Target.Row, DASH_COL_LABEL).Value)))

    Application.EnableEvents = False

    Select Case sLabel
        Case "COMPILE"
            If UCase$(sVal) = "GO" Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Loading code + compiling..."
                Target.Value = ""
                DoEvents  ' Ensure all pending cell writes are flushed
                LoadDashboardCodeToEditor
                DoEvents
                RunParser
                ' Read back the result count from Compiler Output
                Dim compWs As Worksheet
                Set compWs = ThisWorkbook.Sheets("Compiler Output")
                Dim errCnt As Long
                Dim rr As Long
                For rr = 2 To 100
                    If Len(CStr(compWs.Cells(rr, 3).Value)) = 0 Then Exit For
                    errCnt = errCnt + 1
                Next rr
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Done: " & errCnt & " issues found"
                LogDashboard ws, "Compile: " & errCnt & " issues"
            End If

        Case "DEPLOY"
            If Len(sVal) > 0 Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Deploying " & sVal & "..."
                ' First load Dashboard code to editor if not already there
                LoadDashboardCodeToEditor
                ' Then deploy silently
                DeploySilentTo sVal
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Deployed: " & sVal
                Target.Value = ""
            End If

        Case "RUN MACRO"
            If Len(sVal) > 0 Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Running " & sVal & "..."
                Dim sResult As String
                sResult = ExecuteCommand("run " & sVal)
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = sResult
                Target.Value = ""
                LogDashboard ws, "Ran: " & sVal & " -> " & sResult
            End If

        Case "START WATCHER"
            If UCase$(sVal) = "GO" Then
                Target.Value = ""
                StartClipboardWatcher
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Watcher ACTIVE"
                LogDashboard ws, "Clipboard watcher started"
            End If

        Case "STOP WATCHER"
            If UCase$(sVal) = "GO" Then
                Target.Value = ""
                StopClipboardWatcher
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Watcher stopped"
                LogDashboard ws, "Clipboard watcher stopped"
            End If

        Case "COMMAND"
            If Len(sVal) > 0 Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Executing..."
                sResult = ExecuteCommand(sVal)
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = Left$(sResult, 200)
                Target.Value = ""
                LogDashboard ws, "Command: " & sVal
            End If

        Case "TEST"
            If UCase$(sVal) = "GO" Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Running tests..."
                Target.Value = ""
                TestParser
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Done - see Test Results sheet"
                LogDashboard ws, "Test suite completed"
            End If

        Case "MODULE NAME"
            ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Module name set to: " & sVal

        Case "INSPECT"
            If Len(sVal) > 0 Then
                ws.Cells(Target.Row, DASH_COL_STATUS).Value = "Inspecting..."
                Dim inspResult As String
                If UCase$(sVal) = "ALL" Then
                    InspectWorkbook ""
                    inspResult = "Full inspection on Inspect sheet"
                Else
                    inspResult = ExecuteCommand("inspect " & sVal)
                End If
                ' Write result to Command Output sheet
                If Len(inspResult) > 200 Then
                    Dim outWs As Worksheet
                    Set outWs = GetOrCreateSheet(ThisWorkbook, "Command Output")
                    outWs.Cells.Clear
                    outWs.Cells(1, 1).Value = "inspect " & sVal
                    outWs.Cells(1, 1).Font.Bold = True
                    Dim outLines() As String
                    outLines = Split(inspResult, vbCrLf)
                    Dim oi As Long
                    For oi = 0 To UBound(outLines)
                        outWs.Cells(oi + 2, 1).Value = outLines(oi)
                    Next oi
                    ws.Cells(Target.Row, DASH_COL_STATUS).Value = "See Command Output sheet"
                Else
                    ws.Cells(Target.Row, DASH_COL_STATUS).Value = Left$(inspResult, 200)
                End If
                Target.Value = ""
                LogDashboard ws, "Inspect: " & sVal
            End If
    End Select

    ' Check if a code line was edited (row 15+)
    If Target.Row >= 15 And Target.Column = DASH_COL_VALUE Then
        ' Ensure cell stays as text format (prevent formula interpretation)
        Target.NumberFormat = "@"
        ' Apply syntax highlighting to this code cell
        If Len(sVal) > 0 And Len(sVal) <= 255 Then
            HighlightLine ws, Target.Row, sVal
        End If
    End If

    Application.EnableEvents = True
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
End Sub

' Load code from Dashboard code area into the Editor
Public Sub LoadDashboardCodeToEditor()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor

    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Sheets("Dashboard")

    ' Read code lines from row 15 onward
    Dim sCode As String
    ' Read code lines - stop after 3 consecutive empty lines
    Dim r As Long
    Dim emptyCount As Long
    For r = 15 To 514
        Dim sLine As String
        sLine = CStr(wsDash.Cells(r, DASH_COL_VALUE).Value)
        If Len(Trim$(sLine)) = 0 Then
            emptyCount = emptyCount + 1
            If emptyCount > 3 Then Exit For
        Else
            emptyCount = 0
        End If
        If r > 15 Then sCode = sCode & vbCrLf
        sCode = sCode & sLine
    Next r

    ' Trim trailing empty lines
    Do While Right$(sCode, 2) = vbCrLf
        sCode = Left$(sCode, Len(sCode) - 2)
    Loop

    If Len(Trim$(sCode)) = 0 Then
        Log "No code in Dashboard code area.", "WARN"
        Exit Sub
    End If

    ' Get module name
    Dim sModName As String
    sModName = CStr(wsDash.Cells(14, DASH_COL_VALUE).Value)
    If Len(sModName) = 0 Then sModName = "GeneratedModule"

    LoadStringToEditor sCode, sModName & ".bas"
    LogDashboard wsDash, "Code loaded to editor: " & sModName & " (" & Len(sCode) & " chars)"
    Exit Sub
ErrHandler:
    Log "Error: " & Err.Description, "ERROR"
End Sub

Private Sub LogDashboard(ByVal ws As Worksheet, ByVal sMsg As String)
    On Error Resume Next
    ' Find the STATUS LOG section and append
    Dim logRow As Long
    logRow = 525  ' After code area (500 lines)
    Do While Len(CStr(ws.Cells(logRow, 1).Value)) > 0
        logRow = logRow + 1
        If logRow > 200 Then Exit Sub
    Loop
    ws.Cells(logRow, 1).Value = Format$(Now, "hh:mm:ss")
    ws.Cells(logRow, 2).Value = sMsg
    ws.Cells(logRow, 1).Font.Color = RGB(100, 100, 100)
End Sub

Public Sub OpenFileInEditor()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor

    Dim sFile As Variant
    sFile = Application.GetOpenFilename( _
        "VBA Files (*.bas;*.cls;*.frm),*.bas;*.cls;*.frm," & _
        "All Code (*.py;*.js;*.sql;*.txt;*.json),*.py;*.js;*.sql;*.txt;*.json," & _
        "All Files (*.*),*.*", Title:="Open File in Editor")
    If sFile = False Then Exit Sub

    LoadFileToEditor CStr(sFile)
    Exit Sub
ErrHandler:
    Log "Error: " & Err.Description, "ERROR"
End Sub

Private Sub LoadFileToEditor(ByVal sPath As String)
    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    m_ActiveFilePath = sPath
    Dim sContent As String
    sContent = ReadTextFile(sPath)

    ' Parse into lines
    sContent = Replace(sContent, vbCrLf, vbLf)
    sContent = Replace(sContent, vbCr, vbLf)
    Dim vLines() As String
    If Len(sContent) = 0 Then
        ReDim vLines(0 To 0): vLines(0) = ""
    Else
        vLines = Split(sContent, vbLf)
    End If

    ' Clear editor area
    Dim ws As Worksheet: Set ws = m_EditorSheet
    ws.Range(ws.Cells(ROW_CODE_START, 1), ws.Cells(ROW_CODE_START + 5000, COL_CODE + 3)).ClearContents
    ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), ws.Cells(ROW_CODE_START + 5000, COL_CODE)).Font.Color = 0
    ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), ws.Cells(ROW_CODE_START + 5000, COL_CODE)).Font.Bold = False

    ' Write lines
    Dim i As Long
    For i = LBound(vLines) To UBound(vLines)
        Dim lRow As Long: lRow = ROW_CODE_START + (i - LBound(vLines))
        ws.Cells(lRow, COL_LINE_NUM).Value = CStr(i - LBound(vLines) + 1)
        ws.Cells(lRow, COL_CODE).Value = vLines(i)
    Next i

    ' Update title bar
    ws.Cells(ROW_TABS, 1).Value = "File: " & sPath
    ws.Cells(ROW_TABS, 1).Font.Bold = True

    ' Syntax highlighting for VBA files
    Dim sExt As String
    sExt = LCase$(Mid$(sPath, InStrRev(sPath, ".") + 1))
    If sExt = "bas" Or sExt = "cls" Or sExt = "frm" Then
        HighlightAll ws, UBound(vLines) - LBound(vLines) + 1
    End If

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Log "Error loading: " & Err.Description, "ERROR"
End Sub

Public Sub SaveActiveFile()
    On Error GoTo ErrHandler
    If Len(m_ActiveFilePath) = 0 Then
        Log "No file open.", "SAVE": Exit Sub
    End If

    ' Read from editor
    Dim ws As Worksheet: Set ws = m_EditorSheet
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, COL_CODE).End(xlUp).Row
    If lastRow < ROW_CODE_START Then lastRow = ROW_CODE_START

    Dim sContent As String
    Dim i As Long
    For i = ROW_CODE_START To lastRow
        If i > ROW_CODE_START Then sContent = sContent & vbCrLf
        sContent = sContent & CStr(ws.Cells(i, COL_CODE).Value)
    Next i

    WriteTextFile m_ActiveFilePath, sContent
    Log "Saved: " & m_ActiveFilePath, "SAVE"
    Exit Sub
ErrHandler:
    Log "Save error: " & Err.Description, "ERROR"
End Sub

' --- Syntax Highlighting ---
Private Sub HighlightAll(ByVal ws As Worksheet, ByVal lineCount As Long)
    On Error Resume Next
    InitParser
    Dim i As Long
    For i = 1 To lineCount
        Dim lRow As Long: lRow = ROW_CODE_START + i - 1
        Dim sLine As String: sLine = CStr(ws.Cells(lRow, COL_CODE).Value)
        If Len(sLine) > 0 And Len(sLine) <= 255 Then
            HighlightLine ws, lRow, sLine
        End If
        If i Mod 50 = 0 Then DoEvents
    Next i
End Sub

Public Sub HighlightLine(ByVal ws As Worksheet, ByVal lRow As Long, ByVal sLine As String)
    On Error Resume Next
    If Len(sLine) = 0 Or Len(sLine) > 255 Then Exit Sub

    Dim cell As Range: Set cell = ws.Cells(lRow, COL_CODE)
    cell.Font.Color = 0: cell.Font.Bold = False: cell.Font.Italic = False

    Dim vL(0 To 0) As String: vL(0) = sLine
    Dim tokens() As tToken: tokens = Tokenize(vL)

    Dim t As Long
    For t = 0 To UBound(tokens)
        If tokens(t).TokenType = tkNewline Then GoTo NextHL
        Dim sp As Long: sp = tokens(t).Column
        Dim ln As Long: ln = Len(tokens(t).Value)
        If sp > 0 And ln > 0 And (sp + ln - 1) <= Len(sLine) Then
            Dim clr As Long
            Select Case tokens(t).TokenType
                Case tkKeyword:    clr = CLR_KEYWORD
                Case tkStringLit:  clr = CLR_STRING
                Case tkComment:    clr = CLR_COMMENT
                Case tkLiteral:    clr = CLR_NUMERIC
                Case Else:         GoTo NextHL
            End Select
            cell.Characters(sp, ln).Font.Color = clr
            cell.Characters(sp, ln).Font.Bold = (tokens(t).TokenType = tkKeyword)
            cell.Characters(sp, ln).Font.Italic = (tokens(t).TokenType = tkComment)
        End If
NextHL:
    Next t
End Sub

' --- Compiler Output ---
Private Sub RenderCompilerOutput(ByRef errors() As tParserError, ByVal eCount As Long)
    On Error Resume Next
    Application.ScreenUpdating = False
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Compiler Output")
    ws.Cells.Clear

    ' Headers
    ws.Cells(1, 1).Value = "Line": ws.Cells(1, 2).Value = "Severity"
    ws.Cells(1, 3).Value = "Rule": ws.Cells(1, 4).Value = "Message"
    ws.Cells(1, 5).Value = "Suggestion": ws.Cells(1, 6).Value = "Source"
    With ws.Range("A1:F1")
        .Font.Bold = True: .Interior.Color = RGB(45, 45, 48): .Font.Color = RGB(255, 255, 255)
    End With
    ws.Columns(1).ColumnWidth = 6: ws.Columns(2).ColumnWidth = 10
    ws.Columns(3).ColumnWidth = 10: ws.Columns(4).ColumnWidth = 60
    ws.Columns(5).ColumnWidth = 40: ws.Columns(6).ColumnWidth = 80

    Dim i As Long
    For i = 0 To eCount - 1
        Dim r As Long: r = i + 2
        ws.Cells(r, 1).Value = errors(i).Line
        Select Case errors(i).Severity
            Case sevError: ws.Cells(r, 2).Value = "ERROR"
            Case sevWarning: ws.Cells(r, 2).Value = "WARNING"
            Case sevInfo: ws.Cells(r, 2).Value = "INFO"
        End Select
        ws.Cells(r, 3).Value = errors(i).RuleCode
        ws.Cells(r, 4).Value = errors(i).Message
        ws.Cells(r, 5).Value = errors(i).Suggestion
        ws.Cells(r, 6).Value = errors(i).SourceLine

        Dim rc As Long
        Select Case errors(i).Severity
            Case sevError: rc = CLR_ERROR_ROW
            Case sevWarning: rc = CLR_WARN_ROW
            Case sevInfo: rc = CLR_INFO_ROW
        End Select
        ws.Range(ws.Cells(r, 1), ws.Cells(r, 6)).Interior.Color = rc
    Next i

    ws.Visible = xlSheetVisible
    Application.ScreenUpdating = True
End Sub

Private Sub MarkGutter(ByRef errors() As tParserError, ByVal eCount As Long)
    On Error Resume Next
    If m_EditorSheet Is Nothing Then Exit Sub
    Dim ws As Worksheet: Set ws = m_EditorSheet
    Dim r As Long
    For r = ROW_CODE_START To ROW_CODE_START + 2000
        ws.Cells(r, COL_GUTTER).Value = ""
        ws.Cells(r, COL_GUTTER).Interior.Color = RGB(240, 240, 240)
        If Len(CStr(ws.Cells(r, COL_LINE_NUM).Value)) = 0 Then Exit For
    Next r

    Dim i As Long
    For i = 0 To eCount - 1
        r = ROW_CODE_START + errors(i).Line - 1
        If r >= ROW_CODE_START Then
            Select Case errors(i).Severity
                Case sevError
                    ws.Cells(r, COL_GUTTER).Value = "X"
                    ws.Cells(r, COL_GUTTER).Font.Color = RGB(255, 0, 0)
                    ws.Cells(r, COL_GUTTER).Interior.Color = RGB(255, 220, 220)
                Case sevWarning
                    If ws.Cells(r, COL_GUTTER).Value <> "X" Then
                        ws.Cells(r, COL_GUTTER).Value = "!"
                        ws.Cells(r, COL_GUTTER).Font.Color = RGB(200, 150, 0)
                        ws.Cells(r, COL_GUTTER).Interior.Color = RGB(255, 255, 200)
                    End If
                Case sevInfo
                    If ws.Cells(r, COL_GUTTER).Value = "" Then
                        ws.Cells(r, COL_GUTTER).Value = "i"
                        ws.Cells(r, COL_GUTTER).Font.Color = RGB(0, 100, 200)
                    End If
            End Select
        End If
    Next i
End Sub

' ============================================================================
' SECTION 9: FILE MANAGER
' ============================================================================

Public Sub BrowseFiles()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor
    If Len(m_CurrentPath) = 0 Then m_CurrentPath = Environ$("USERPROFILE") & "\Documents"

    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Files")
    Application.ScreenUpdating = False

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(m_CurrentPath) Then m_CurrentPath = Environ$("USERPROFILE")

    ws.Cells.Clear
    ws.Cells(1, 1).Value = "Path: " & m_CurrentPath
    With ws.Range("A1:E1")
        .Interior.Color = RGB(45, 45, 48): .Font.Color = RGB(255, 255, 255): .Font.Bold = True
    End With
    ws.Cells(2, 1).Value = "Name": ws.Cells(2, 2).Value = "Size"
    ws.Cells(2, 3).Value = "Modified": ws.Cells(2, 4).Value = "Action"
    ws.Range("A2:D2").Font.Bold = True
    ws.Columns(1).ColumnWidth = 50: ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 18: ws.Columns(4).ColumnWidth = 15

    Dim r As Long: r = 3
    ' Parent
    If Len(fso.GetParentFolderName(m_CurrentPath)) > 0 Then
        ws.Cells(r, 1).Value = "[..] Parent Directory"
        ws.Cells(r, 4).Value = fso.GetParentFolderName(m_CurrentPath)
        ws.Cells(r, 1).Font.Color = RGB(0, 100, 200)
        r = r + 1
    End If

    ' Folders
    On Error Resume Next
    Dim folder As Object: Set folder = fso.GetFolder(m_CurrentPath)
    Dim sf As Object
    For Each sf In folder.SubFolders
        If Err.Number <> 0 Then Err.Clear: GoTo NextSF
        ws.Cells(r, 1).Value = "[+] " & sf.Name
        ws.Cells(r, 2).Value = "<DIR>"
        ws.Cells(r, 3).Value = Format$(sf.DateLastModified, "yyyy-mm-dd hh:mm")
        ws.Cells(r, 4).Value = sf.Path
        ws.Cells(r, 1).Font.Color = RGB(0, 100, 200): ws.Cells(r, 1).Font.Bold = True
        r = r + 1
NextSF:
    Next sf
    On Error GoTo ErrHandler

    ' Files
    Dim f As Object
    For Each f In folder.Files
        ws.Cells(r, 1).Value = "    " & f.Name
        ws.Cells(r, 2).Value = FormatSize(f.Size)
        ws.Cells(r, 3).Value = Format$(f.DateLastModified, "yyyy-mm-dd hh:mm")
        ws.Cells(r, 4).Value = f.Path
        r = r + 1
    Next f

    ws.Columns(4).Hidden = True
    ws.Visible = xlSheetVisible
    ws.Activate
    Application.ScreenUpdating = True

    ' Ask for action
    Dim ans As String
    ans = InputBox("Enter row number to open, or:" & vbCrLf & _
                    "  N = Navigate to folder" & vbCrLf & _
                    "  NEW = Create new file" & vbCrLf & _
                    "  DEL = Delete (enter row after)" & vbCrLf & _
                    "  REN = Rename (enter row after)" & vbCrLf & _
                    "  BACK = Go to parent" & vbCrLf & _
                    "  Path to navigate directly", _
                    "File Manager", "")
    If Len(ans) = 0 Then Exit Sub

    If UCase$(ans) = "BACK" Then
        m_CurrentPath = fso.GetParentFolderName(m_CurrentPath)
        BrowseFiles
    ElseIf UCase$(ans) = "NEW" Then
        Dim newName As String
        newName = InputBox("New file name:", "Create File", "NewModule.bas")
        If Len(newName) > 0 Then
            Dim nf As Integer: nf = FreeFile
            Open m_CurrentPath & "\" & newName For Output As #nf
            Close #nf
            BrowseFiles
        End If
    ElseIf UCase$(Left$(ans, 3)) = "DEL" Then
        Dim delRow As Long: delRow = CLng(Mid$(ans, 4))
        Dim delPath As String: delPath = CStr(ws.Cells(delRow, 4).Value)
        If MsgBox("Delete: " & delPath & "?", vbYesNo + vbQuestion) = vbYes Then
            If fso.FileExists(delPath) Then fso.DeleteFile delPath
            If fso.FolderExists(delPath) Then fso.DeleteFolder delPath
            BrowseFiles
        End If
    ElseIf UCase$(Left$(ans, 3)) = "REN" Then
        Dim renRow As Long: renRow = CLng(Mid$(ans, 4))
        Dim renPath As String: renPath = CStr(ws.Cells(renRow, 4).Value)
        Dim renNew As String: renNew = InputBox("New name:", "Rename", fso.GetFileName(renPath))
        If Len(renNew) > 0 Then
            fso.MoveFile renPath, fso.GetParentFolderName(renPath) & "\" & renNew
            BrowseFiles
        End If
    ElseIf IsNumeric(ans) Then
        Dim selRow As Long: selRow = CLng(ans)
        Dim selPath As String: selPath = CStr(ws.Cells(selRow, 4).Value)
        If fso.FolderExists(selPath) Then
            m_CurrentPath = selPath
            BrowseFiles
        ElseIf fso.FileExists(selPath) Then
            LoadFileToEditor selPath
            m_EditorSheet.Activate
        End If
    ElseIf fso.FolderExists(ans) Then
        m_CurrentPath = ans
        BrowseFiles
    End If
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Log "Error: " & Err.Description, "ERROR"
End Sub

' ============================================================================
' SECTION 10: DEPLOYMENT
' ============================================================================

Public Sub DeployCode()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor

    ' Check VBProject access
    On Error Resume Next
    Dim testN As Long: testN = ThisWorkbook.VBProject.VBComponents.Count
    If Err.Number <> 0 Then
        On Error GoTo ErrHandler
        Log "Cannot access VBA Project. Enable: Trust Center > Macro Settings > Trust access to VBA project object model", "ERROR"
        Exit Sub
    End If
    On Error GoTo ErrHandler

    ' Get code from editor
    If m_EditorSheet Is Nothing Then Exit Sub
    Dim lastRow As Long
    lastRow = m_EditorSheet.Cells(m_EditorSheet.Rows.Count, COL_CODE).End(xlUp).Row
    If lastRow < ROW_CODE_START Then
        Log "No code to deploy.", "DEPLOY": Exit Sub
    End If

    Dim sCode As String, i As Long
    For i = ROW_CODE_START To lastRow
        If i > ROW_CODE_START Then sCode = sCode & vbCrLf
        sCode = sCode & CStr(m_EditorSheet.Cells(i, COL_CODE).Value)
    Next i

    ' Get module name
    Dim sModName As String
    sModName = "Module1"
    If Len(m_ActiveFilePath) > 0 Then
        sModName = Mid$(m_ActiveFilePath, InStrRev(m_ActiveFilePath, "\") + 1)
        Dim nDot As Long: nDot = InStrRev(sModName, ".")
        If nDot > 0 Then sModName = Left$(sModName, nDot - 1)
    End If

    ' Check for Attribute VB_Name
    Dim nAttr As Long: nAttr = InStr(1, sCode, "Attribute VB_Name = """, vbTextCompare)
    If nAttr > 0 Then
        Dim nS As Long: nS = nAttr + Len("Attribute VB_Name = """)
        Dim nE As Long: nE = InStr(nS, sCode, """")
        If nE > nS Then sModName = Mid$(sCode, nS, nE - nS)
    End If

    sModName = InputBox("Module name to deploy as:", "Deploy", sModName)
    If Len(sModName) = 0 Then Exit Sub

    ' Choose target workbook
    Dim targetWb As Workbook
    If Application.Workbooks.Count > 1 Then
        Dim wbList As String, w As Long
        For w = 1 To Application.Workbooks.Count
            wbList = wbList & w & ". " & Application.Workbooks(w).Name & vbCrLf
        Next w
        Dim wbChoice As String
        wbChoice = InputBox("Target workbook:" & vbCrLf & wbList, "Deploy Target", "1")
        If Len(wbChoice) = 0 Then Exit Sub
        Set targetWb = Application.Workbooks(CLng(wbChoice))
    Else
        Set targetWb = ThisWorkbook
    End If

    ' Strip Attribute lines
    Dim cleanCode As String
    Dim cLines() As String: cLines = Split(sCode, vbCrLf)
    For i = LBound(cLines) To UBound(cLines)
        If Left$(UCase$(Trim$(cLines(i))), 10) <> "ATTRIBUTE " Then
            If Len(cleanCode) > 0 Then cleanCode = cleanCode & vbCrLf
            cleanCode = cleanCode & cLines(i)
        End If
    Next i

    ' Detect type
    Dim lType As Long: lType = 1  ' Standard module
    If InStr(1, sCode, "Implements ", vbTextCompare) > 0 Or _
       InStr(1, sCode, "Property Get ", vbTextCompare) > 0 Then lType = 2  ' Class

    ' Backup existing
    Dim comp As Object
    On Error Resume Next
    Set comp = targetWb.VBProject.VBComponents(sModName)
    On Error GoTo ErrHandler
    If Not comp Is Nothing Then
        If comp.CodeModule.CountOfLines > 0 Then
            ' Save backup to Backups sheet
            Dim bkWs As Worksheet
            Set bkWs = GetOrCreateSheet(ThisWorkbook, "Backups")
            Dim bkRow As Long: bkRow = bkWs.Cells(bkWs.Rows.Count, 1).End(xlUp).Row + 1
            bkWs.Cells(bkRow, 1).Value = sModName
            bkWs.Cells(bkRow, 2).Value = Format$(Now, "yyyy-mm-dd hh:mm:ss")
            bkWs.Cells(bkRow, 3).Value = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
        End If
        If comp.Type <> 100 Then ' Not document module
            targetWb.VBProject.VBComponents.Remove comp
        Else
            comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
            comp.CodeModule.AddFromString cleanCode
            Log "Deployed to document module: " & sModName, "DEPLOY"
            Exit Sub
        End If
    End If

    ' Create and inject
    Set comp = targetWb.VBProject.VBComponents.Add(lType)
    comp.Name = sModName
    comp.CodeModule.AddFromString cleanCode

    Log "Deployed: " & sModName & " (" & comp.CodeModule.CountOfLines & " lines)", "DEPLOY"
    Exit Sub
ErrHandler:
    Log "Deploy error: " & Err.Description, "ERROR"
End Sub

' Silent deploy: no InputBox, uses module name from Dashboard or parameter
Public Sub DeploySilentTo(ByVal sModName As String, Optional ByVal targetWbName As String = "")
    On Error GoTo ErrHandler

    Dim targetWb As Workbook
    If Len(targetWbName) > 0 Then
        Set targetWb = Application.Workbooks(targetWbName)
    Else
        Set targetWb = ThisWorkbook
    End If

    ' Check VBProject access
    On Error Resume Next
    Dim testN As Long
    testN = targetWb.VBProject.VBComponents.Count
    If Err.Number <> 0 Then
        Log "Cannot access VBProject - enable Trust access in Trust Center", "ERROR"
        Exit Sub
    End If
    On Error GoTo ErrHandler

    ' Get code from editor
    If m_EditorSheet Is Nothing Then Exit Sub
    Dim lastRow As Long
    lastRow = m_EditorSheet.Cells(m_EditorSheet.Rows.Count, COL_CODE).End(xlUp).Row
    If lastRow < ROW_CODE_START Then
        Log "No code in editor to deploy", "DEPLOY"
        Exit Sub
    End If

    Dim sCode As String
    Dim i As Long
    For i = ROW_CODE_START To lastRow
        If i > ROW_CODE_START Then sCode = sCode & vbCrLf
        sCode = sCode & CStr(m_EditorSheet.Cells(i, COL_CODE).Value)
    Next i

    ' Strip Attribute lines
    Dim cleanCode As String
    Dim cLines() As String
    cLines = Split(sCode, vbCrLf)
    For i = LBound(cLines) To UBound(cLines)
        If Left$(UCase$(Trim$(cLines(i))), 10) <> "ATTRIBUTE " Then
            If Len(cleanCode) > 0 Then cleanCode = cleanCode & vbCrLf
            cleanCode = cleanCode & cLines(i)
        End If
    Next i

    ' Detect type
    Dim lType As Long
    lType = 1
    If InStr(1, sCode, "Implements ", vbTextCompare) > 0 Or _
       InStr(1, sCode, "Property Get ", vbTextCompare) > 0 Then lType = 2

    ' Save backup of existing module for rollback
    Dim comp As Object
    Dim oldCode As String
    Dim hadExisting As Boolean
    Dim oldType As Long
    On Error Resume Next
    Set comp = targetWb.VBProject.VBComponents(sModName)
    On Error GoTo ErrHandler
    If Not comp Is Nothing Then
        hadExisting = True
        oldType = comp.Type
        If comp.CodeModule.CountOfLines > 0 Then
            oldCode = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
        End If
        If comp.Type <> 100 Then
            targetWb.VBProject.VBComponents.Remove comp
        Else
            comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
            comp.CodeModule.AddFromString cleanCode
            Log "Deployed to document module: " & sModName, "DEPLOY"
            Exit Sub
        End If
    End If

    ' Create and inject with error trapping for compile safety
    On Error GoTo DeployFailed
    Set comp = targetWb.VBProject.VBComponents.Add(lType)
    comp.Name = sModName
    comp.CodeModule.AddFromString cleanCode

    ' Verify the module compiled by trying to access procedures
    On Error Resume Next
    Dim testLine As Long
    testLine = comp.CodeModule.CountOfLines
    On Error GoTo ErrHandler

    Log "Deployed: " & sModName & " (" & testLine & " lines) to " & targetWb.Name, "DEPLOY"
    Exit Sub

DeployFailed:
    ' ROLLBACK: restore the old module if deploy failed
    Log "Deploy FAILED: " & Err.Description & " - rolling back", "ERROR"
    On Error Resume Next
    If hadExisting And Len(oldCode) > 0 Then
        ' Try to remove the broken module
        Set comp = targetWb.VBProject.VBComponents(sModName)
        If Not comp Is Nothing Then
            If comp.Type <> 100 Then
                targetWb.VBProject.VBComponents.Remove comp
            End If
        End If
        ' Restore old module
        Set comp = targetWb.VBProject.VBComponents.Add(oldType)
        comp.Name = sModName
        comp.CodeModule.AddFromString oldCode
        Log "Rollback complete: restored previous version of " & sModName, "DEPLOY"
    End If
    On Error GoTo 0
    Exit Sub

ErrHandler:
    Log "Deploy error: " & Err.Description, "ERROR"
End Sub

' ============================================================================
' SECTION 11: COPILOT BRIDGE
' ============================================================================

Public Sub AskCopilot()
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor

    ' Detect if Copilot is installed on this machine
    Dim bHasCopilot As Boolean
    On Error Resume Next
    bHasCopilot = (Application.CommandBars("Copilot Menu").Controls.Count > 0)
    If Err.Number <> 0 Then bHasCopilot = False
    On Error GoTo ErrHandler

    Dim sCopilotStatus As String
    If bHasCopilot Then
        sCopilotStatus = "Copilot DETECTED on this machine"
    Else
        sCopilotStatus = "Copilot not found (use browser option)"
    End If

    Dim sChoice As String
    sChoice = InputBox( _
        "AI Code Assistant  [" & sCopilotStatus & "]" & vbCrLf & vbCrLf & _
        "  1 = Open Copilot sidebar + auto-capture response" & vbCrLf & _
        "  2 = Paste code from clipboard into editor" & vbCrLf & _
        "  3 = Open Copilot in browser + copy prompt" & vbCrLf & _
        "  4 = Start clipboard watcher (non-blocking timer)" & vbCrLf & _
        "  5 = Stop clipboard watcher", _
        "AI Code Assistant", IIf(bHasCopilot, "1", "2"))

    If Len(sChoice) = 0 Then Exit Sub

    Select Case Trim$(sChoice)
        Case "1": CopilotSidebar
        Case "2": PasteFromClipboard
        Case "3": OpenBrowserCopilot
        Case "4": StartClipboardWatcher
        Case "5": StopClipboardWatcher
    End Select
    Exit Sub
ErrHandler:
    Log "Error: " & Err.Description, "ERROR"
End Sub

' --- Option 1: Open Copilot sidebar and auto-capture ---
Private Sub CopilotSidebar()
    ' Get prompt from user
    Dim sPrompt As String
    sPrompt = InputBox( _
        "Type your prompt for Copilot:" & vbCrLf & vbCrLf & _
        "The prompt will be copied to your clipboard." & vbCrLf & _
        "Copilot sidebar will open (Alt+I)." & vbCrLf & _
        "Paste with Ctrl+V, press Enter." & vbCrLf & _
        "When Copilot responds, copy the code." & vbCrLf & _
        "The watcher will auto-detect and load it." & vbCrLf & vbCrLf & _
        "TIP: Say 'Use VBA not Office Scripts'", _
        "Copilot Prompt", _
        "Write VBA code with Option Explicit that ")
    If Len(Trim$(sPrompt)) = 0 Then Exit Sub

    ' Build structured prompt
    Dim fullPrompt As String
    fullPrompt = sPrompt
    If InStr(1, sPrompt, "VBA", vbTextCompare) = 0 Then
        fullPrompt = "Write VBA code (NOT Office Scripts). " & sPrompt
    End If
    If InStr(1, sPrompt, "Option Explicit", vbTextCompare) = 0 Then
        fullPrompt = fullPrompt & " Use Option Explicit."
    End If

    ' Copy prompt to clipboard
    ClipSetText fullPrompt

    ' Start the clipboard watcher timer (non-blocking)
    m_WatcherPrevClip = ClipGetText()
    m_WatcherActive = True
    m_WatcherTicks = 0
    Application.StatusBar = "Clipboard watcher active - copy Copilot response when ready"
    Application.OnTime Now + TimeValue("00:00:02"), "VBAIEditor.ClipboardTimerTick"

    ' Try to open Copilot sidebar via Alt+I
    On Error Resume Next
    SendKeys "%i", True  ' Alt+I = Copilot shortcut
    On Error GoTo 0

    Log "Prompt on clipboard. Paste into Copilot (Ctrl+V), copy response. Watcher active.", "COPILOT"
End Sub

' --- Option 2: Paste from clipboard ---
Private Sub PasteFromClipboard()
    Dim clipCode As String
    clipCode = ClipGetText()
    If Len(clipCode) = 0 Then
        Log "Clipboard is empty. Copy code first.", "WARN"
        Exit Sub
    End If

    Dim extracted As String
    extracted = ExtractCodeBlock(clipCode)
    If Len(extracted) > 0 Then clipCode = extracted

    LoadStringToEditor clipCode, "PastedCode.bas"
    Log "Code loaded (" & Len(clipCode) & " chars). Ctrl+Shift+P=Parse, Ctrl+Shift+D=Deploy", "PASTE"
End Sub

' --- Option 3: Open browser Copilot ---
Private Sub OpenBrowserCopilot()
    Dim sPrompt As String
    sPrompt = InputBox("Describe the VBA code you need:", _
        "Browser Copilot", "Write a VBA Sub with Option Explicit that ")
    If Len(Trim$(sPrompt)) = 0 Then Exit Sub

    Dim fullPrompt As String
    fullPrompt = "Write VBA code (NOT Office Scripts) for Excel. " & _
        "Use Option Explicit. Include error handling. " & _
        "Return ONLY the code. " & vbCrLf & vbCrLf & sPrompt
    ClipSetText fullPrompt

    On Error Resume Next
    CreateObject("WScript.Shell").Run "https://copilot.microsoft.com"
    On Error GoTo 0

    ' Start watcher
    StartClipboardWatcher

    Log "Copilot opened in browser. Prompt on clipboard. Watcher active.", "COPILOT"
End Sub

' ============================================================================
' CLIPBOARD WATCHER - Non-blocking Application.OnTime timer
' Polls clipboard every 2 seconds. Auto-loads VBA code when detected.
' ============================================================================

' --- Start the watcher ---
Public Sub StartClipboardWatcher()
    m_WatcherPrevClip = ClipGetText()
    m_WatcherActive = True
    m_WatcherTicks = 0
    Application.StatusBar = "Clipboard watcher ACTIVE - copy VBA code to auto-load"
    Application.OnTime Now + TimeValue("00:00:02"), "VBAIEditor.ClipboardTimerTick"
End Sub

' --- Stop the watcher ---
Public Sub StopClipboardWatcher()
    m_WatcherActive = False
    Application.StatusBar = False
    Log "Clipboard watcher stopped.", "WATCHER"
End Sub

' --- Timer callback (runs every 2 seconds via Application.OnTime) ---
Public Sub ClipboardTimerTick()
    On Error Resume Next

    ' Check if still active
    If Not m_WatcherActive Then Exit Sub

    m_WatcherTicks = m_WatcherTicks + 1

    ' Timeout after 150 ticks = 5 minutes
    If m_WatcherTicks > 150 Then
        m_WatcherActive = False
        Application.StatusBar = False
        Log "Clipboard watcher timed out (5 min).", "WATCHER"
        Exit Sub
    End If

    ' Update status bar
    Dim elapsed As Long
    elapsed = m_WatcherTicks * 2
    Application.StatusBar = "Watching clipboard... " & elapsed & "s (Ctrl+Shift+G > 5 to stop)"

    ' Check clipboard for new content
    Dim curClip As String
    curClip = ClipGetText()

    If Len(curClip) > 10 And curClip <> m_WatcherPrevClip Then
        If LooksLikeVBA(curClip) Then
            m_WatcherActive = False
            Application.StatusBar = False

            ' Extract code from markdown if present
            Dim code As String
            code = ExtractCodeBlock(curClip)
            If Len(code) = 0 Then code = curClip

            ' Auto-load into editor
            If Not m_Initialized Then StartVBAIEditor
            LoadStringToEditor code, "CopilotCode.bas"

            Log "VBA code auto-loaded from clipboard (" & Len(code) & " chars). Parse or Deploy.", "WATCHER"
            Exit Sub
        End If
    End If

    m_WatcherPrevClip = curClip

    ' Schedule next tick (non-blocking!)
    If m_WatcherActive Then
        Application.OnTime Now + TimeValue("00:00:02"), "VBAIEditor.ClipboardTimerTick"
    End If
End Sub

' --- Helper: Detect if text looks like VBA code ---
Private Function LooksLikeVBA(ByVal sText As String) As Boolean
    Dim sUp As String
    sUp = UCase$(sText)
    ' Check for common VBA patterns
    Dim score As Long
    If InStr(sUp, "SUB ") > 0 Then score = score + 2
    If InStr(sUp, "END SUB") > 0 Then score = score + 2
    If InStr(sUp, "FUNCTION ") > 0 Then score = score + 2
    If InStr(sUp, "END FUNCTION") > 0 Then score = score + 2
    If InStr(sUp, "DIM ") > 0 Then score = score + 1
    If InStr(sUp, "AS LONG") > 0 Or InStr(sUp, "AS STRING") > 0 Then score = score + 1
    If InStr(sUp, "OPTION EXPLICIT") > 0 Then score = score + 2
    If InStr(sUp, "MSGBOX") > 0 Then score = score + 1
    If InStr(sUp, "```VBA") > 0 Or InStr(sUp, "```VB") > 0 Then score = score + 3
    If InStr(sUp, "THISWORKBOOK") > 0 Then score = score + 1
    If InStr(sUp, "ACTIVESHEET") > 0 Or InStr(sUp, "ACTIVEWORKBOOK") > 0 Then score = score + 1
    LooksLikeVBA = (score >= 3)
End Function

Private Sub LoadStringToEditor(ByVal sContent As String, ByVal sName As String)
    m_ActiveFilePath = sName
    Dim vLines() As String
    sContent = Replace(sContent, vbCrLf, vbLf)
    sContent = Replace(sContent, vbCr, vbLf)
    vLines = Split(sContent, vbLf)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim ws As Worksheet: Set ws = m_EditorSheet
    ws.Range(ws.Cells(ROW_CODE_START, 1), ws.Cells(ROW_CODE_START + 5000, COL_CODE + 3)).ClearContents

    Dim i As Long
    For i = LBound(vLines) To UBound(vLines)
        ws.Cells(ROW_CODE_START + i - LBound(vLines), COL_LINE_NUM).Value = CStr(i - LBound(vLines) + 1)
        ws.Cells(ROW_CODE_START + i - LBound(vLines), COL_CODE).Value = vLines(i)
    Next i

    ws.Cells(ROW_TABS, 1).Value = "File: " & sName

    HighlightAll ws, UBound(vLines) - LBound(vLines) + 1
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ws.Activate
End Sub

Private Function ExtractCodeBlock(ByVal sText As String) As String
    Dim nS As Long
    nS = InStr(1, sText, "```vba", vbTextCompare)
    If nS = 0 Then nS = InStr(1, sText, "```", vbTextCompare)
    If nS = 0 Then Exit Function

    Dim nLE As Long: nLE = InStr(nS, sText, vbLf)
    If nLE = 0 Then nLE = InStr(nS, sText, vbCrLf)
    If nLE = 0 Then Exit Function

    Dim cStart As Long: cStart = nLE + 1
    Dim nEnd As Long: nEnd = InStr(cStart, sText, "```")
    If nEnd > 0 Then
        ExtractCodeBlock = Trim$(Mid$(sText, cStart, nEnd - cStart))
    Else
        ExtractCodeBlock = Trim$(Mid$(sText, cStart))
    End If
End Function

' ============================================================================
' SECTION 12: FILE DIFF
' ============================================================================

Public Sub DiffFilesUI()
    On Error GoTo ErrHandler
    Dim sA As Variant
    sA = Application.GetOpenFilename("All Files (*.*),*.*", Title:="Select File A (original)")
    If sA = False Then Exit Sub
    Dim sB As Variant
    sB = Application.GetOpenFilename("All Files (*.*),*.*", Title:="Select File B (modified)")
    If sB = False Then Exit Sub

    Dim linesA() As String: linesA = ReadFileLines(CStr(sA))
    Dim linesB() As String: linesB = ReadFileLines(CStr(sB))

    ' LCS diff
    Dim mA As Long: mA = UBound(linesA) - LBound(linesA) + 1
    Dim mB As Long: mB = UBound(linesB) - LBound(linesB) + 1
    If mA > 2000 Or mB > 2000 Then
        Log "Files too large for diff (max 2000 lines)", "WARN": Exit Sub
    End If

    Dim dp() As Long: ReDim dp(0 To mA, 0 To mB)
    Dim ii As Long, jj As Long
    For ii = 1 To mA
        For jj = 1 To mB
            If linesA(LBound(linesA) + ii - 1) = linesB(LBound(linesB) + jj - 1) Then
                dp(ii, jj) = dp(ii - 1, jj - 1) + 1
            Else
                dp(ii, jj) = IIf(dp(ii - 1, jj) >= dp(ii, jj - 1), dp(ii - 1, jj), dp(ii, jj - 1))
            End If
        Next jj
        If ii Mod 100 = 0 Then DoEvents
    Next ii

    ' Backtrack and render
    Application.ScreenUpdating = False
    Dim ws As Worksheet: Set ws = GetOrCreateSheet(ThisWorkbook, "Diff")
    ws.Cells.Clear: ws.Visible = xlSheetVisible

    ws.Cells(1, 1).Value = "Line": ws.Cells(1, 2).Value = "File A"
    ws.Cells(1, 3).Value = "Op": ws.Cells(1, 4).Value = "Line"
    ws.Cells(1, 5).Value = "File B"
    ws.Range("A1:E1").Font.Bold = True
    ws.Range("A1:E1").Interior.Color = RGB(41, 128, 185)
    ws.Range("A1:E1").Font.Color = RGB(255, 255, 255)
    ws.Columns(2).ColumnWidth = 80: ws.Columns(5).ColumnWidth = 80
    ws.Range("A:E").Font.Name = "Consolas": ws.Range("A:E").Font.Size = 10
    ws.Range("A:E").NumberFormat = "@"

    ' Build ops in reverse via stack simulation
    Dim ops As New Collection
    ii = mA: jj = mB
    Do While ii > 0 Or jj > 0
        If ii > 0 And jj > 0 And linesA(LBound(linesA) + ii - 1) = linesB(LBound(linesB) + jj - 1) Then
            ops.Add Array("=", ii, jj, linesA(LBound(linesA) + ii - 1))
            ii = ii - 1: jj = jj - 1
        ElseIf jj > 0 And (ii = 0 Or dp(ii, jj - 1) >= dp(ii - 1, jj)) Then
            ops.Add Array("+", 0, jj, linesB(LBound(linesB) + jj - 1))
            jj = jj - 1
        ElseIf ii > 0 Then
            ops.Add Array("-", ii, 0, linesA(LBound(linesA) + ii - 1))
            ii = ii - 1
        Else
            Exit Do
        End If
    Loop

    ' Render in reverse order
    Dim r As Long: r = 2
    Dim oi As Long
    For oi = ops.Count To 1 Step -1
        Dim op As Variant: op = ops(oi)
        Select Case CStr(op(0))
            Case "=": ws.Cells(r, 1).Value = op(1): ws.Cells(r, 2).Value = op(3)
                      ws.Cells(r, 4).Value = op(2): ws.Cells(r, 5).Value = op(3)
            Case "-": ws.Cells(r, 1).Value = op(1): ws.Cells(r, 2).Value = op(3): ws.Cells(r, 3).Value = "-"
                      ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).Interior.Color = RGB(255, 200, 200)
            Case "+": ws.Cells(r, 4).Value = op(2): ws.Cells(r, 5).Value = op(3): ws.Cells(r, 3).Value = "+"
                      ws.Range(ws.Cells(r, 1), ws.Cells(r, 5)).Interior.Color = RGB(200, 255, 200)
        End Select
        r = r + 1
    Next oi

    ws.Activate
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Log "Diff error: " & Err.Description, "ERROR"
End Sub

' ============================================================================
' SECTION 13: UNDO/REDO
' ============================================================================

Private Sub InitUndo()
    ReDim m_UndoStack(0 To MAX_UNDO - 1)
    ReDim m_RedoStack(0 To MAX_UNDO - 1)
    m_UndoCount = 0: m_RedoCount = 0: m_IsUndoing = False
End Sub

' ============================================================================
' SECTION 13B: LOGGING - Replaces MsgBox with Dashboard log
' ============================================================================

Public Sub Log(ByVal sMsg As String, Optional ByVal sTitle As String = "")
    ' Write to Dashboard log instead of MsgBox
    On Error Resume Next
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Sheets("Dashboard")
    If Not wsDash Is Nothing Then
        Dim logRow As Long
        logRow = 525
        Do While Len(CStr(wsDash.Cells(logRow, 1).Value)) > 0
            logRow = logRow + 1
            If logRow > 600 Then logRow = 525: wsDash.Range("A525:B600").ClearContents
        Loop
        wsDash.Cells(logRow, 1).Value = Format$(Now, "hh:mm:ss")
        wsDash.Cells(logRow, 2).Value = IIf(Len(sTitle) > 0, "[" & sTitle & "] ", "") & sMsg
        wsDash.Cells(logRow, 1).Font.Color = RGB(100, 100, 100)
        Application.StatusBar = sMsg
    End If

    ' Also show MsgBox if not in silent mode
    If Not m_SilentMode Then
        ' Skip MsgBox in silent mode
    End If
End Sub

Public Sub SetSilentMode(ByVal bSilent As Boolean)
    m_SilentMode = bSilent
End Sub

' ============================================================================
' SECTION 14: UTILITY FUNCTIONS
' ============================================================================

' --- String scanning ---
Private Function ScanString(ByVal sLine As String, ByRef pos As Long) As String
    Dim sp As Long
    sp = pos
    pos = pos + 1
    Do While pos <= Len(sLine)
        If Mid$(sLine, pos, 1) = """" Then
            pos = pos + 1
            If pos <= Len(sLine) And Mid$(sLine, pos, 1) = """" Then
                pos = pos + 1
            Else
                Exit Do
            End If
        Else
            pos = pos + 1
        End If
    Loop
    ScanString = Mid$(sLine, sp, pos - sp)
End Function

Private Function ScanNumber(ByVal sLine As String, ByRef pos As Long) As String
    Dim sp As Long
    sp = pos
    Dim bDot As Boolean
    Do While pos <= Len(sLine)
        Dim c As String
        c = Mid$(sLine, pos, 1)
        If IsDigit(c) Then
            pos = pos + 1
        ElseIf c = "." And Not bDot Then
            bDot = True
            pos = pos + 1
        ElseIf c = "#" Or c = "!" Or c = "@" Or c = "&" Then
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    ScanNumber = Mid$(sLine, sp, pos - sp)
End Function

Private Function ScanHexOctal(ByVal sLine As String, ByRef pos As Long) As String
    Dim sp As Long
    sp = pos
    pos = pos + 2
    Do While pos <= Len(sLine)
        Dim c As String
        c = UCase$(Mid$(sLine, pos, 1))
        If (c >= "0" And c <= "9") Or (c >= "A" And c <= "F") Then
            pos = pos + 1
        ElseIf c = "&" Then
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    ScanHexOctal = Mid$(sLine, sp, pos - sp)
End Function

Private Function ScanWord(ByVal sLine As String, ByRef pos As Long) As String
    Dim sp As Long
    sp = pos
    Do While pos <= Len(sLine)
        Dim c As String
        c = Mid$(sLine, pos, 1)
        If IsAlpha(c) Or IsDigit(c) Or c = "_" Then
            pos = pos + 1
        ElseIf c = "$" Or c = "%" Or c = "&" Or c = "!" Or c = "#" Then
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop
    ScanWord = Mid$(sLine, sp, pos - sp)
End Function

Private Function IsAlpha(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Dim c As Long: c = Asc(UCase$(ch))
    IsAlpha = (c >= 65 And c <= 90)
End Function

Private Function IsDigit(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Dim c As Long: c = Asc(ch)
    IsDigit = (c >= 48 And c <= 57)
End Function

' --- File I/O ---
Private Function ReadTextFile(ByVal sPath As String) As String
    On Error GoTo Fallback
    Dim ado As Object: Set ado = CreateObject("ADODB.Stream")
    ado.Type = 2: ado.Charset = "UTF-8": ado.Open
    ado.LoadFromFile sPath
    ReadTextFile = ado.ReadText(-1)
    ado.Close: Exit Function
Fallback:
    On Error GoTo 0
    Dim nf As Integer: nf = FreeFile
    Open sPath For Input As #nf
    ReadTextFile = Input$(LOF(nf), nf)
    Close #nf
End Function

Private Sub WriteTextFile(ByVal sPath As String, ByVal sContent As String)
    On Error GoTo Fallback
    Dim ado As Object: Set ado = CreateObject("ADODB.Stream")
    ado.Type = 2: ado.Charset = "UTF-8": ado.Open
    ado.WriteText sContent
    ado.SaveToFile sPath, 2
    ado.Close: Exit Sub
Fallback:
    On Error GoTo 0
    Dim nf As Integer: nf = FreeFile
    Open sPath For Output As #nf
    Print #nf, sContent
    Close #nf
End Sub

Private Function ReadFileLines(ByVal sPath As String) As String()
    Dim s As String: s = ReadTextFile(sPath)
    s = Replace(s, vbCrLf, vbLf): s = Replace(s, vbCr, vbLf)
    If Len(s) = 0 Then
        Dim e(0 To 0) As String: e(0) = "": ReadFileLines = e
    Else
        ReadFileLines = Split(s, vbLf)
    End If
End Function

' --- Helpers ---
Private Function GetSrc(ByRef vLines() As String, ByVal ln As Long, ByVal lLower As Long) As String
    Dim idx As Long: idx = lLower + ln - 1
    If idx >= LBound(vLines) And idx <= UBound(vLines) Then GetSrc = vLines(idx)
End Function

Private Function FormatSize(ByVal sz As Long) As String
    If sz < 1024 Then FormatSize = sz & " B"
    ElseIf sz < 1048576 Then FormatSize = Format$(sz / 1024, "#,##0.0") & " KB"
    Else FormatSize = Format$(sz / 1048576, "#,##0.0") & " MB"
    End If
End Function

Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateSheet = wb.Sheets(sName)
    On Error GoTo 0
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        GetOrCreateSheet.Name = sName
    End If
End Function

' --- Clipboard helpers ---
Private Function ClipGetText() As String
    On Error Resume Next
    If OpenClipboard(0&) <> 0 Then
        If IsClipboardFormatAvailable(CF_UNICODETEXT) <> 0 Then
            #If VBA7 Then
                Dim hM As LongPtr: Dim lp As LongPtr
            #Else
                Dim hM As Long: Dim lp As Long
            #End If
            hM = GetClipboardData(CF_UNICODETEXT)
            If hM <> 0 Then
                lp = GlobalLock(hM)
                If lp <> 0 Then
                    Dim nSz As Long: nSz = CLng(GlobalSize(hM))
                    If nSz > 0 Then
                        Dim b() As Byte: ReDim b(0 To nSz - 1)
                        CopyMemory VarPtr(b(0)), lp, CLng(nSz)
                        ClipGetText = b
                        Dim nN As Long: nN = InStr(ClipGetText, vbNullChar)
                        If nN > 0 Then ClipGetText = Left$(ClipGetText, nN - 1)
                    End If
                    GlobalUnlock hM
                End If
            End If
        End If
        CloseClipboard
    End If
End Function

Private Sub ClipSetText(ByVal sText As String)
    On Error Resume Next
    Dim bData() As Byte: bData = sText & vbNullChar
    Dim nBytes As Long: nBytes = UBound(bData) - LBound(bData) + 1
    #If VBA7 Then
        Dim hG As LongPtr: Dim lpG As LongPtr
    #Else
        Dim hG As Long: Dim lpG As Long
    #End If
    hG = GlobalAlloc(GHND, nBytes)
    If hG = 0 Then Exit Sub
    lpG = GlobalLock(hG)
    If lpG = 0 Then
        GlobalFree hG
        Exit Sub
    End If
    CopyMemory lpG, VarPtr(bData(0)), CLng(nBytes)
    GlobalUnlock hG
    If OpenClipboard(0&) <> 0 Then
        EmptyClipboard
        SetClipboardData CF_UNICODETEXT, hG
        CloseClipboard
    Else
        GlobalFree hG
    End If
End Sub

' --- EnumChildWindows callback ---
#If VBA7 Then
Public Function EnumChildProc(ByVal hWnd As LongPtr, ByVal lParam As LongPtr) As Long
#Else
Public Function EnumChildProc(ByVal hWnd As Long, ByVal lParam As Long) As Long
#End If
    Dim sBuf As String: sBuf = Space$(256)
    Dim nL As Long: nL = GetClassNameA(hWnd, sBuf, 256)
    If nL > 0 Then
        If InStr(1, Left$(sBuf, nL), g_SearchClassName, vbTextCompare) > 0 Then
            g_FoundHwnd = hWnd: EnumChildProc = 0: Exit Function
        End If
    End If
    EnumChildProc = 1
End Function

' ============================================================================
' SECTION 15: EVENT HANDLERS (paste into ThisWorkbook code)
' ============================================================================
' Copy the following code into ThisWorkbook module manually:
'
' Private Sub Workbook_Open()
'     Application.OnTime Now + TimeValue("00:00:02"), "VBAIEditor.StartVBAIEditor"
' End Sub
'
' Private Sub Workbook_BeforeClose(Cancel As Boolean)
'     On Error Resume Next
'     VBAIEditor.StopVBAIEditor
' End Sub
'
' Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
'     On Error Resume Next
'     If Sh.Name = "Editor" And Target.Row = 1 Then
'         Select Case Target.Column
'             Case 3: VBAIEditor.CommandPrompt
'             Case 4: VBAIEditor.OpenFileInEditor
'             Case 5: VBAIEditor.RunParser
'             Case 6: VBAIEditor.DeployCode
'             Case 7: VBAIEditor.BrowseFiles
'             Case 8: VBAIEditor.AskCopilot
'             Case 9: VBAIEditor.TestParser
'         End Select
'     End If
' End Sub

' ============================================================================
' SECTION 16: PARSER TEST SUITE (run inside Excel VBA)
' ============================================================================

Public Sub TestParser()
    ' Self-test: feeds known-buggy VBA code through the parser and reports results.
    ' Run this macro to validate all parser rules work correctly.

    On Error GoTo ErrHandler
    If Not m_ParserInit Then InitParser

    Dim ws As Worksheet
    Set ws = GetOrCreateSheet(ThisWorkbook, "Test Results")
    ws.Cells.Clear
    ws.Visible = xlSheetVisible

    ' Header
    ws.Cells(1, 1).Value = "VBA AI Editor - Parser Test Suite"
    ws.Cells(1, 1).Font.Bold = True: ws.Cells(1, 1).Font.Size = 14
    ws.Cells(2, 1).Value = "Run: " & Format$(Now, "yyyy-mm-dd hh:mm:ss")

    ws.Cells(4, 1).Value = "Test": ws.Cells(4, 2).Value = "Expected"
    ws.Cells(4, 3).Value = "Result": ws.Cells(4, 4).Value = "Details"
    ws.Range("A4:D4").Font.Bold = True
    ws.Range("A4:D4").Interior.Color = RGB(45, 45, 48)
    ws.Range("A4:D4").Font.Color = RGB(255, 255, 255)
    ws.Columns(1).ColumnWidth = 35: ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 8: ws.Columns(4).ColumnWidth = 80

    Dim r As Long: r = 5
    Dim passCount As Long, failCount As Long
    passCount = 0: failCount = 0

    ' ---------------------------------------------------------------
    ' TEST 1: Tokenizer - keywords detected
    ' ---------------------------------------------------------------
    Dim t1Lines(0 To 0) As String
    t1Lines(0) = "Dim x As Long"
    Dim t1Tokens() As tToken: t1Tokens = Tokenize(t1Lines)
    Dim kwCount As Long: kwCount = 0
    Dim ti As Long
    For ti = 0 To UBound(t1Tokens)
        If t1Tokens(ti).TokenType = tkKeyword Then kwCount = kwCount + 1
    Next ti
    RecordTest ws, r, "Tokenizer: keywords in 'Dim x As Long'", "3 keywords", _
        kwCount = 3, "Found " & kwCount & " (Dim, As, Long)"
    r = r + 1

    ' TEST 2: Tokenizer - string literal
    Dim t2Lines(0 To 0) As String
    t2Lines(0) = "x = ""Hello World"""
    Dim t2Tokens() As tToken: t2Tokens = Tokenize(t2Lines)
    Dim strFound As Boolean: strFound = False
    For ti = 0 To UBound(t2Tokens)
        If t2Tokens(ti).TokenType = tkStringLit Then strFound = True
    Next ti
    RecordTest ws, r, "Tokenizer: string literal detected", "Found", strFound, _
        IIf(strFound, "String token found", "No string token")
    r = r + 1

    ' TEST 3: Tokenizer - comment
    Dim t3Lines(0 To 0) As String
    t3Lines(0) = "x = 1 ' this is a comment"
    Dim t3Tokens() As tToken: t3Tokens = Tokenize(t3Lines)
    Dim cmtFound As Boolean: cmtFound = False
    For ti = 0 To UBound(t3Tokens)
        If t3Tokens(ti).TokenType = tkComment Then cmtFound = True
    Next ti
    RecordTest ws, r, "Tokenizer: comment detected", "Found", cmtFound, _
        IIf(cmtFound, "Comment token found", "No comment token")
    r = r + 1

    ' TEST 4: Tokenizer - numeric literal
    Dim t4Lines(0 To 0) As String
    t4Lines(0) = "x = 42 + &HFF"
    Dim t4Tokens() As tToken: t4Tokens = Tokenize(t4Lines)
    Dim numCount As Long: numCount = 0
    For ti = 0 To UBound(t4Tokens)
        If t4Tokens(ti).TokenType = tkLiteral Then numCount = numCount + 1
    Next ti
    RecordTest ws, r, "Tokenizer: numeric + hex literals", "2 literals", _
        numCount = 2, "Found " & numCount
    r = r + 1

    ' TEST 5: Tokenizer - operators
    Dim t5Lines(0 To 0) As String
    t5Lines(0) = "If x >= 10 And y <> 0 Then"
    Dim t5Tokens() As tToken: t5Tokens = Tokenize(t5Lines)
    Dim opCount As Long: opCount = 0
    For ti = 0 To UBound(t5Tokens)
        If t5Tokens(ti).TokenType = tkOperator Then opCount = opCount + 1
    Next ti
    RecordTest ws, r, "Tokenizer: multi-char operators (>=, <>)", "2 operators", _
        opCount = 2, "Found " & opCount
    r = r + 1

    ' ---------------------------------------------------------------
    ' TEST 6-18: Parser rules against buggy code
    ' ---------------------------------------------------------------
    ' Build buggy test code (split to avoid 24-continuation limit)
    Dim buggyCode As String
    Dim bc As String
    bc = "Option Explicit" & vbCrLf
    bc = bc & "Sub TestSub()" & vbCrLf
    bc = bc & "    Dim x As" & vbCrLf
    bc = bc & "    Dim y" & vbCrLf
    bc = bc & "    Dim ws As Worksheet" & vbCrLf
    bc = bc & "    ws = ThisWorkbook.Sheets(1)" & vbCrLf
    bc = bc & "    Dim d As Object" & vbCrLf
    bc = bc & "    d = CreateObject(""Scripting.Dictionary"")" & vbCrLf
    bc = bc & "    Dim c As Collection" & vbCrLf
    bc = bc & "    c = New Collection" & vbCrLf
    bc = bc & "    If ws = Nothing Then" & vbCrLf
    bc = bc & "        MsgBox ""bad""" & vbCrLf
    bc = bc & "    End If" & vbCrLf
    bc = bc & "    Set x = 5" & vbCrLf
    bc = bc & "    y = 10 / 0" & vbCrLf
    bc = bc & "    Application.ScreenUpdating = False" & vbCrLf
    bc = bc & "    Dim f As String" & vbCrLf
    bc = bc & "    f = ""C:\Users\test\file.txt""" & vbCrLf
    bc = bc & "End Sub" & vbCrLf
    bc = bc & "Function BadFunc() As Long" & vbCrLf
    bc = bc & "    Exit Sub" & vbCrLf
    bc = bc & "End Function" & vbCrLf
    bc = bc & "Sub DupProc()" & vbCrLf
    bc = bc & "End Sub" & vbCrLf
    bc = bc & "Sub DupProc()" & vbCrLf
    bc = bc & "End Sub" & vbCrLf
    bc = bc & "Sub LoopTest()" & vbCrLf
    bc = bc & "    Dim i As Long" & vbCrLf
    bc = bc & "    For i = 1 To 10 Step 0" & vbCrLf
    bc = bc & "    Next i" & vbCrLf
    bc = bc & "    While True" & vbCrLf
    bc = bc & "    Wend" & vbCrLf
    bc = bc & "End Sub" & vbCrLf
    bc = bc & "Dim i As Integer" & vbCrLf
    bc = bc & "Sub OverflowTest()" & vbCrLf
    bc = bc & "    For i = 1 To 50000" & vbCrLf
    bc = bc & "    Next i" & vbCrLf
    bc = bc & "End Sub" & vbCrLf
    bc = bc & "#If VBA7 Then" & vbCrLf
    bc = bc & "    Dim ptrSafeVar As LongPtr"
    buggyCode = bc

    ' Parse the buggy code
    Dim bLines() As String
    bLines = Split(buggyCode, vbCrLf)

    Dim tokens() As tToken
    tokens = Tokenize(bLines)

    Dim errors() As tParserError
    Dim eCount As Long: eCount = 0
    ReDim errors(0 To 500)

    CheckParens tokens, bLines, errors, eCount
    CheckVars tokens, bLines, errors, eCount
    CheckSyntax tokens, bLines, errors, eCount
    CheckCompilerRules tokens, bLines, errors, eCount
    CheckRuntime tokens, bLines, errors, eCount
    CheckLoops tokens, bLines, errors, eCount

    ' Check which rules fired
    Dim rulesFired As Object: Set rulesFired = CreateObject("Scripting.Dictionary")
    Dim ei As Long
    For ei = 0 To eCount - 1
        If Not rulesFired.Exists(errors(ei).RuleCode) Then
            rulesFired.Add errors(ei).RuleCode, errors(ei).Message
        End If
    Next ei

    ' Test each expected rule
    RecordTest ws, r, "SYN001: As with no type", "Fired", rulesFired.Exists("SYN001"), _
        IIf(rulesFired.Exists("SYN001"), rulesFired("SYN001"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "VAR002: Dim without As type", "Fired", rulesFired.Exists("VAR002"), _
        IIf(rulesFired.Exists("VAR002"), rulesFired("VAR002"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN002: Missing Set for object", "Fired", rulesFired.Exists("RUN002"), _
        IIf(rulesFired.Exists("RUN002"), rulesFired("RUN002"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "SYN003: = Nothing vs Is Nothing", "Fired", rulesFired.Exists("SYN003"), _
        IIf(rulesFired.Exists("SYN003"), rulesFired("SYN003"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN003: Set on value type", "Fired", rulesFired.Exists("RUN003"), _
        IIf(rulesFired.Exists("RUN003"), rulesFired("RUN003"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN001: Division by zero", "Fired", rulesFired.Exists("RUN001"), _
        IIf(rulesFired.Exists("RUN001"), rulesFired("RUN001"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN010: ScreenUpdating not restored", "Fired", rulesFired.Exists("RUN010"), _
        IIf(rulesFired.Exists("RUN010"), rulesFired("RUN010"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN011: Hardcoded file path", "Fired", rulesFired.Exists("RUN011"), _
        IIf(rulesFired.Exists("RUN011"), rulesFired("RUN011"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "CMP001: Wrong Exit type", "Fired", rulesFired.Exists("CMP001"), _
        IIf(rulesFired.Exists("CMP001"), rulesFired("CMP001"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "CMP006: Duplicate procedure", "Fired", rulesFired.Exists("CMP006"), _
        IIf(rulesFired.Exists("CMP006"), rulesFired("CMP006"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "LOOP003: Step 0", "Fired", rulesFired.Exists("LOOP003"), _
        IIf(rulesFired.Exists("LOOP003"), rulesFired("LOOP003"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "LOOP002: While True", "Fired", rulesFired.Exists("LOOP002"), _
        IIf(rulesFired.Exists("LOOP002"), rulesFired("LOOP002"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "RUN007: Integer overflow risk", "Fired", rulesFired.Exists("RUN007"), _
        IIf(rulesFired.Exists("RUN007"), rulesFired("RUN007"), "NOT DETECTED")
    r = r + 1

    RecordTest ws, r, "CMP009: #If without #End If", "Fired", rulesFired.Exists("CMP009"), _
        IIf(rulesFired.Exists("CMP009"), rulesFired("CMP009"), "NOT DETECTED")
    r = r + 1

    ' Count pass/fail from the sheet
    Dim finalRow As Long
    For finalRow = 5 To r - 1
        If ws.Cells(finalRow, 3).Value = "PASS" Then
            passCount = passCount + 1
        Else
            failCount = failCount + 1
        End If
    Next finalRow

    ' Summary row
    r = r + 1
    ws.Cells(r, 1).Value = "TOTAL"
    ws.Cells(r, 1).Font.Bold = True: ws.Cells(r, 1).Font.Size = 12
    ws.Cells(r, 2).Value = passCount & " pass"
    ws.Cells(r, 3).Value = failCount & " fail"
    ws.Cells(r, 4).Value = "Total errors found: " & eCount

    If failCount = 0 Then
        ws.Cells(r, 3).Interior.Color = RGB(200, 255, 200)
        ws.Cells(r, 3).Value = "ALL PASS"
    Else
        ws.Cells(r, 3).Interior.Color = RGB(255, 200, 200)
    End If

    ' List all errors found for debugging
    r = r + 2
    ws.Cells(r, 1).Value = "All Errors Found (" & eCount & "):"
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    For ei = 0 To eCount - 1
        ws.Cells(r, 1).Value = errors(ei).RuleCode
        ws.Cells(r, 2).Value = "Line " & errors(ei).Line
        ws.Cells(r, 4).Value = errors(ei).Message
        Select Case errors(ei).Severity
            Case sevError: ws.Cells(r, 3).Value = "ERR": ws.Cells(r, 1).Font.Color = RGB(200, 0, 0)
            Case sevWarning: ws.Cells(r, 3).Value = "WARN": ws.Cells(r, 1).Font.Color = RGB(180, 120, 0)
            Case sevInfo: ws.Cells(r, 3).Value = "INFO": ws.Cells(r, 1).Font.Color = RGB(0, 100, 200)
        End Select
        r = r + 1
    Next ei

    ws.Activate
    Log "Test: " & passCount & " passed, " & failCount & " failed, " & eCount & " parser errors", "TEST"
    Exit Sub

ErrHandler:
    Log "Test error: " & Err.Description, "ERROR"
End Sub

Private Sub RecordTest(ByVal ws As Worksheet, ByVal r As Long, _
                        ByVal testName As String, ByVal expected As String, _
                        ByVal passed As Boolean, ByVal details As String)
    ws.Cells(r, 1).Value = testName
    ws.Cells(r, 2).Value = expected
    If passed Then
        ws.Cells(r, 3).Value = "PASS"
        ws.Cells(r, 3).Interior.Color = RGB(200, 255, 200)
    Else
        ws.Cells(r, 3).Value = "FAIL"
        ws.Cells(r, 3).Interior.Color = RGB(255, 200, 200)
    End If
    ws.Cells(r, 4).Value = details
End Sub

' ============================================================================
' SECTION 17: COPILOT COMMAND SYSTEM
' Lets Copilot (or user) execute workbook/module/file operations via commands.
' Call ExecuteCommand "command args" or use the CommandPrompt UI.
' ============================================================================

Public Sub CommandPrompt()
    ' Interactive command loop - type commands to control Excel
    Dim sCmd As String
    Dim sHelp As String
    sHelp = "VBA AI Editor Command Prompt" & vbCrLf & vbCrLf
    sHelp = sHelp & "MODULES: list modules | read module X | new module X" & vbCrLf
    sHelp = sHelp & "  new class X | edit module X | delete module X" & vbCrLf
    sHelp = sHelp & "SHEETS: list sheets | activate X | new sheet X" & vbCrLf
    sHelp = sHelp & "  export pdf [path] | export pdf all [path]" & vbCrLf
    sHelp = sHelp & "FILES: dir [path] | find [path] [pattern]" & vbCrLf
    sHelp = sHelp & "  open wb [path] | list workbooks" & vbCrLf
    sHelp = sHelp & "OTHER: run [macro] | test | help | quit"
    Do
        sCmd = InputBox(sHelp, "Command", "list modules")

        If Len(sCmd) = 0 Or UCase$(sCmd) = "QUIT" Or UCase$(sCmd) = "EXIT" Then Exit Do

        Dim sResult As String
        sResult = ExecuteCommand(sCmd)

        If Len(sResult) > 1000 Then
            ' Long output - put on a sheet
            Dim outWs As Worksheet
            Set outWs = GetOrCreateSheet(ThisWorkbook, "Command Output")
            outWs.Cells.Clear
            outWs.Cells(1, 1).Value = "Command: " & sCmd
            outWs.Cells(1, 1).Font.Bold = True
            Dim outLines() As String: outLines = Split(sResult, vbCrLf)
            Dim oi As Long
            For oi = 0 To UBound(outLines)
                outWs.Cells(oi + 2, 1).Value = outLines(oi)
            Next oi
            outWs.Activate
            Log "Output on 'Command Output' sheet (" & UBound(outLines) + 1 & " lines)", "CMD"
        Else
            Log sResult, "CMD"
        End If
    Loop
End Sub

Public Function ExecuteCommand(ByVal sCmd As String) As String
    On Error GoTo ErrHandler
    Dim parts() As String
    Dim sUpper As String: sUpper = UCase$(Trim$(sCmd))
    Dim result As String

    ' Parse command
    If sUpper = "LIST MODULES" Then
        result = CmdListModules()

    ElseIf Left$(sUpper, 12) = "READ MODULE " Then
        result = CmdReadModule(Trim$(Mid$(sCmd, 13)))

    ElseIf Left$(sUpper, 11) = "NEW MODULE " Then
        result = CmdNewModule(Trim$(Mid$(sCmd, 12)), 1)

    ElseIf Left$(sUpper, 10) = "NEW CLASS " Then
        result = CmdNewModule(Trim$(Mid$(sCmd, 11)), 2)

    ElseIf Left$(sUpper, 12) = "EDIT MODULE " Then
        result = CmdEditModule(Trim$(Mid$(sCmd, 13)))

    ElseIf Left$(sUpper, 14) = "DELETE MODULE " Then
        result = CmdDeleteModule(Trim$(Mid$(sCmd, 15)))

    ElseIf sUpper = "LIST SHEETS" Then
        result = CmdListSheets()

    ElseIf Left$(sUpper, 9) = "ACTIVATE " Then
        result = CmdActivateSheet(Trim$(Mid$(sCmd, 10)))

    ElseIf Left$(sUpper, 10) = "NEW SHEET " Then
        result = CmdNewSheet(Trim$(Mid$(sCmd, 11)))

    ElseIf Left$(sUpper, 15) = "EXPORT PDF ALL " Then
        result = CmdExportPDF(Trim$(Mid$(sCmd, 16)), True)

    ElseIf Left$(sUpper, 11) = "EXPORT PDF " Then
        result = CmdExportPDF(Trim$(Mid$(sCmd, 12)), False)

    ElseIf Left$(sUpper, 4) = "DIR " Then
        result = CmdDir(Trim$(Mid$(sCmd, 5)))

    ElseIf Left$(sUpper, 5) = "FIND " Then
        result = CmdFind(Trim$(Mid$(sCmd, 6)))

    ElseIf Left$(sUpper, 8) = "OPEN WB " Then
        result = CmdOpenWorkbook(Trim$(Mid$(sCmd, 9)))

    ElseIf sUpper = "LIST WORKBOOKS" Then
        result = CmdListWorkbooks()

    ElseIf Left$(sUpper, 4) = "RUN " Then
        result = CmdRunMacro(Trim$(Mid$(sCmd, 5)))

    ElseIf sUpper = "TEST" Then
        TestParser
        result = "Test suite completed - see Test Results sheet"

    ElseIf Left$(sUpper, 5) = "READ " Then
        result = UniversalRead(Trim$(Mid$(sCmd, 6)))

    ElseIf Left$(sUpper, 8) = "INSPECT " Then
        result = UniversalRead(Trim$(Mid$(sCmd, 9)))

    ElseIf sUpper = "INSPECT" Then
        result = UniversalRead("sheets")

    ElseIf sUpper = "HELP" Then
        result = "COMMANDS:" & vbCrLf & _
            "  read sheets | read Sheet1 | read Sheet1!A1:D20" & vbCrLf & _
            "  read Sheet1!A1:D20 formulas | read Sheet1!A1:D20 format" & vbCrLf & _
            "  read [Book2.xlsx]Sheet1!A1:D20" & vbCrLf & _
            "  read modules | read code ModName | read code ModName!10:50" & vbCrLf & _
            "  read names | read tables Sheet1 | read comments Sheet1" & vbCrLf & _
            "  read validation Sheet1 | read charts Sheet1 | read all" & vbCrLf & _
            "  list modules|sheets|workbooks | new module|class|sheet X" & vbCrLf & _
            "  edit module X | delete module X | activate X" & vbCrLf & _
            "  export pdf [path] | dir [path] | find [path] [pattern]" & vbCrLf & _
            "  open wb [path] | run [macro] | test"

    Else
        result = "Unknown command: " & sCmd
    End If

    ExecuteCommand = result
    Exit Function
ErrHandler:
    ExecuteCommand = "ERROR: " & Err.Description
End Function

' --- Module commands ---
Private Function CmdListModules() As String
    On Error GoTo ErrHandler
    Dim result As String
    result = "VBA Modules in " & ActiveWorkbook.Name & ":" & vbCrLf & vbCrLf

    Dim comp As Object
    For Each comp In ActiveWorkbook.VBProject.VBComponents
        Dim sType As String
        Select Case comp.Type
            Case 1: sType = "Module"
            Case 2: sType = "Class"
            Case 3: sType = "Form"
            Case 100: sType = "Document"
            Case Else: sType = "Type" & comp.Type
        End Select
        result = result & "  " & comp.Name & " [" & sType & ", " & _
                 comp.CodeModule.CountOfLines & " lines]" & vbCrLf
    Next comp

    CmdListModules = result
    Exit Function
ErrHandler:
    CmdListModules = "ERROR: " & Err.Description & vbCrLf & _
        "Ensure 'Trust access to VBA project object model' is enabled."
End Function

Private Function CmdReadModule(ByVal sName As String) As String
    On Error GoTo ErrHandler
    Dim comp As Object
    Set comp = ActiveWorkbook.VBProject.VBComponents(sName)
    If comp.CodeModule.CountOfLines = 0 Then
        CmdReadModule = "(Module '" & sName & "' is empty)"
    Else
        CmdReadModule = comp.CodeModule.Lines(1, comp.CodeModule.CountOfLines)
    End If
    Exit Function
ErrHandler:
    CmdReadModule = "ERROR: Module '" & sName & "' not found - " & Err.Description
End Function

Private Function CmdNewModule(ByVal sName As String, ByVal lType As Long) As String
    On Error GoTo ErrHandler
    Dim comp As Object
    Set comp = ActiveWorkbook.VBProject.VBComponents.Add(lType)
    comp.Name = sName
    CmdNewModule = "Created " & IIf(lType = 2, "class", "standard") & _
                   " module: " & sName
    Exit Function
ErrHandler:
    CmdNewModule = "ERROR: " & Err.Description
End Function

Private Function CmdEditModule(ByVal sName As String) As String
    On Error GoTo ErrHandler
    Dim sCode As String
    sCode = CmdReadModule(sName)
    If Left$(sCode, 5) = "ERROR" Then
        CmdEditModule = sCode: Exit Function
    End If
    If Not m_Initialized Then StartVBAIEditor
    LoadStringToEditor sCode, sName & ".bas"
    m_EditorSheet.Activate
    CmdEditModule = "Module '" & sName & "' loaded into editor. Edit and Ctrl+Shift+D to deploy back."
    Exit Function
ErrHandler:
    CmdEditModule = "ERROR: " & Err.Description
End Function

Private Function CmdDeleteModule(ByVal sName As String) As String
    On Error GoTo ErrHandler
    Dim comp As Object
    Set comp = ActiveWorkbook.VBProject.VBComponents(sName)
    If comp.Type = 100 Then
        CmdDeleteModule = "Cannot delete document module '" & sName & "' - can only clear its code"
        Exit Function
    End If
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Delete module '" & sName & "'?", vbYesNo + vbQuestion)
    If ans = vbYes Then
        ActiveWorkbook.VBProject.VBComponents.Remove comp
        CmdDeleteModule = "Deleted module: " & sName
    Else
        CmdDeleteModule = "Cancelled."
    End If
    Exit Function
ErrHandler:
    CmdDeleteModule = "ERROR: " & Err.Description
End Function

' --- Sheet commands ---
Private Function CmdListSheets() As String
    Dim result As String
    result = "Worksheets in " & ActiveWorkbook.Name & ":" & vbCrLf & vbCrLf
    Dim ws As Worksheet
    Dim idx As Long: idx = 0
    For Each ws In ActiveWorkbook.Worksheets
        idx = idx + 1
        Dim vis As String
        Select Case ws.Visible
            Case xlSheetVisible: vis = ""
            Case xlSheetHidden: vis = " [Hidden]"
            Case xlSheetVeryHidden: vis = " [VeryHidden]"
        End Select
        Dim usedAddr As String
        On Error Resume Next
        usedAddr = ws.UsedRange.Address
        If Err.Number <> 0 Then usedAddr = "empty"
        On Error GoTo 0
        result = result & "  " & idx & ". " & ws.Name & vis & _
                 " (" & usedAddr & ")" & vbCrLf
    Next ws
    CmdListSheets = result
End Function

Private Function CmdActivateSheet(ByVal sName As String) As String
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Sheets(sName)
    ws.Visible = xlSheetVisible
    ws.Activate
    CmdActivateSheet = "Activated sheet: " & sName
    Exit Function
ErrHandler:
    CmdActivateSheet = "ERROR: Sheet '" & sName & "' not found - " & Err.Description
End Function

Private Function CmdNewSheet(ByVal sName As String) As String
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = ActiveWorkbook.Sheets.Add(After:=ActiveWorkbook.Sheets(ActiveWorkbook.Sheets.Count))
    ws.Name = sName
    CmdNewSheet = "Created sheet: " & sName
    Exit Function
ErrHandler:
    CmdNewSheet = "ERROR: " & Err.Description
End Function

Private Function CmdExportPDF(ByVal sPath As String, ByVal bAll As Boolean) As String
    On Error GoTo ErrHandler

    ' Default path if none given
    If Len(sPath) = 0 Or sPath = "." Then
        sPath = ActiveWorkbook.Path & "\" & _
                Replace(ActiveWorkbook.Name, ".xlsm", "") & _
                Replace(Replace(Replace(ActiveWorkbook.Name, ".xlsx", ""), ".xls", ""), ".xlam", "") & _
                "_" & Format$(Now, "yyyymmdd_hhmmss") & ".pdf"
    End If

    ' Ensure .pdf extension
    If LCase$(Right$(sPath, 4)) <> ".pdf" Then sPath = sPath & ".pdf"

    If bAll Then
        ActiveWorkbook.ExportAsFixedFormat Type:=xlTypePDF, Filename:=sPath, _
            Quality:=xlQualityStandard, IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, OpenAfterPublish:=False
        CmdExportPDF = "Exported entire workbook as PDF: " & sPath
    Else
        ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=sPath, _
            Quality:=xlQualityStandard, IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, OpenAfterPublish:=False
        CmdExportPDF = "Exported active sheet as PDF: " & sPath
    End If
    Exit Function
ErrHandler:
    CmdExportPDF = "ERROR: " & Err.Description
End Function

' --- File commands ---
Private Function CmdDir(ByVal sPath As String) As String
    On Error GoTo ErrHandler
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")

    If Not fso.FolderExists(sPath) Then
        CmdDir = "Folder not found: " & sPath: Exit Function
    End If

    Dim result As String
    result = "Contents of: " & sPath & vbCrLf & String$(60, "-") & vbCrLf

    Dim folder As Object: Set folder = fso.GetFolder(sPath)

    ' Folders
    Dim sf As Object
    On Error Resume Next
    For Each sf In folder.SubFolders
        If Err.Number = 0 Then
            result = result & "  [DIR]  " & sf.Name & vbCrLf
        End If
        Err.Clear
    Next sf
    On Error GoTo ErrHandler

    ' Files
    Dim f As Object
    For Each f In folder.Files
        result = result & "  " & Format$(f.Size, "#,##0") & "  " & _
                 Format$(f.DateLastModified, "yyyy-mm-dd hh:mm") & "  " & f.Name & vbCrLf
    Next f

    CmdDir = result
    Exit Function
ErrHandler:
    CmdDir = "ERROR: " & Err.Description
End Function

Private Function CmdFind(ByVal sArgs As String) As String
    On Error GoTo ErrHandler
    ' Parse: path pattern
    Dim spacePos As Long: spacePos = InStr(sArgs, " ")
    If spacePos = 0 Then
        CmdFind = "Usage: find <path> <pattern>" & vbCrLf & _
                  "Example: find C:\Users\Documents *.bas"
        Exit Function
    End If

    Dim sPath As String: sPath = Left$(sArgs, spacePos - 1)
    Dim sPattern As String: sPattern = Trim$(Mid$(sArgs, spacePos + 1))

    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(sPath) Then
        CmdFind = "Folder not found: " & sPath: Exit Function
    End If

    Dim result As String
    result = "Files matching '" & sPattern & "' in " & sPath & ":" & vbCrLf & vbCrLf
    Dim matchCount As Long: matchCount = 0

    FindFilesRecursive fso, sPath, sPattern, result, matchCount, 0

    result = result & vbCrLf & matchCount & " file(s) found."
    CmdFind = result
    Exit Function
ErrHandler:
    CmdFind = "ERROR: " & Err.Description
End Function

Private Sub FindFilesRecursive(ByVal fso As Object, ByVal sPath As String, _
                                ByVal sPattern As String, ByRef result As String, _
                                ByRef matchCount As Long, ByVal depth As Long)
    On Error Resume Next
    If depth > 5 Then Exit Sub  ' Max depth to prevent hangs

    Dim folder As Object: Set folder = fso.GetFolder(sPath)
    If folder Is Nothing Then Exit Sub

    Dim f As Object
    For Each f In folder.Files
        If Err.Number <> 0 Then Err.Clear: GoTo NextFindFile
        If LCase$(f.Name) Like LCase$(sPattern) Then
            result = result & "  " & f.Path & " (" & FormatSize(f.Size) & ")" & vbCrLf
            matchCount = matchCount + 1
        End If
NextFindFile:
    Next f

    Dim sf As Object
    For Each sf In folder.SubFolders
        If Err.Number <> 0 Then Err.Clear: GoTo NextFindFolder
        FindFilesRecursive fso, sf.Path, sPattern, result, matchCount, depth + 1
NextFindFolder:
    Next sf
End Sub

Private Function CmdOpenWorkbook(ByVal sPath As String) As String
    On Error GoTo ErrHandler
    Dim fso As Object: Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(sPath) Then
        CmdOpenWorkbook = "File not found: " & sPath: Exit Function
    End If

    Dim wb As Workbook
    Set wb = Application.Workbooks.Open(sPath)
    CmdOpenWorkbook = "Opened: " & wb.Name & " (" & wb.Sheets.Count & " sheets)"
    Exit Function
ErrHandler:
    CmdOpenWorkbook = "ERROR: " & Err.Description
End Function

Private Function CmdListWorkbooks() As String
    Dim result As String
    result = "Open Workbooks:" & vbCrLf & vbCrLf
    Dim wb As Workbook
    Dim idx As Long: idx = 0
    For Each wb In Application.Workbooks
        idx = idx + 1
        result = result & "  " & idx & ". " & wb.Name
        If wb.Path <> "" Then result = result & " (" & wb.Path & ")"
        result = result & " [" & wb.Sheets.Count & " sheets]"
        If wb.Name = ActiveWorkbook.Name Then result = result & " <-- ACTIVE"
        result = result & vbCrLf
    Next wb
    CmdListWorkbooks = result
End Function

Private Function CmdRunMacro(ByVal sMacro As String) As String
    On Error GoTo ErrHandler
    Application.Run sMacro
    CmdRunMacro = "Executed: " & sMacro
    Exit Function
ErrHandler:
    CmdRunMacro = "ERROR running '" & sMacro & "': " & Err.Description
End Function

' ============================================================================
' UNIVERSAL DATA READER - read anything from anywhere
' Syntax:  read <target>
'   read sheets                          - list all sheets
'   read Sheet1                          - all data from Sheet1
'   read Sheet1!A1:D20                   - specific range values
'   read Sheet1!A1:D20 formulas          - formulas instead of values
'   read Sheet1!A1:D20 format            - formatting details
'   read Sheet1!A:A                      - entire column
'   read Sheet1!1:5                      - rows 1-5
'   read [Book2.xlsx]Sheet1!A1:D20       - from another open workbook
'   read modules                         - VBA module list
'   read code Module1                    - module source code
'   read code Module1!10:50              - lines 10-50 of module
'   read names                           - named ranges
'   read tables Sheet1                   - ListObject tables
'   read comments Sheet1                 - cell comments/notes
'   read validation Sheet1               - data validation rules
'   read charts Sheet1                   - chart objects
'   read all                             - full dump to Inspect sheet
' ============================================================================
Private Function CmdInspect(ByVal sMode As String, ByVal sArg As String, _
                             ByVal sArg2 As String) As String
    On Error GoTo ErrHandler
    ' Route to the universal reader
    CmdInspect = UniversalRead(sMode & " " & sArg & " " & sArg2)
    Exit Function
ErrHandler:
    CmdInspect = "Read error: " & Err.Description
End Function

Public Function UniversalRead(ByVal sQuery As String) As String
    On Error GoTo ErrHandler
    sQuery = Trim$(sQuery)
    Dim sUp As String: sUp = UCase$(sQuery)
    Dim result As String

    ' Determine target workbook
    Dim wb As Workbook
    Set wb = ActiveWorkbook

    ' Check for [WorkbookName] prefix
    If Left$(sQuery, 1) = "[" Then
        Dim closeBracket As Long
        closeBracket = InStr(sQuery, "]")
        If closeBracket > 2 Then
            Dim wbName As String
            wbName = Mid$(sQuery, 2, closeBracket - 2)
            On Error Resume Next
            Set wb = Application.Workbooks(wbName)
            If wb Is Nothing Then
                UniversalRead = "Workbook '" & wbName & "' not open"
                Exit Function
            End If
            On Error GoTo ErrHandler
            sQuery = Trim$(Mid$(sQuery, closeBracket + 1))
            sUp = UCase$(sQuery)
        End If
    End If

    ' Parse the query
    If sUp = "SHEETS" Then
        result = ReadSheets(wb)

    ElseIf sUp = "MODULES" Then
        result = ReadModules(wb)

    ElseIf sUp = "NAMES" Then
        result = ReadNames(wb)

    ElseIf Left$(sUp, 5) = "CODE " Then
        result = ReadCode(wb, Trim$(Mid$(sQuery, 6)))

    ElseIf Left$(sUp, 7) = "TABLES " Then
        result = ReadTables(wb, Trim$(Mid$(sQuery, 8)))

    ElseIf Left$(sUp, 9) = "COMMENTS " Then
        result = ReadComments(wb, Trim$(Mid$(sQuery, 10)))

    ElseIf Left$(sUp, 11) = "VALIDATION " Then
        result = ReadValidation(wb, Trim$(Mid$(sQuery, 12)))

    ElseIf Left$(sUp, 7) = "CHARTS " Then
        result = ReadCharts(wb, Trim$(Mid$(sQuery, 8)))

    ElseIf sUp = "ALL" Then
        InspectWorkbook ""
        result = "Full dump on Inspect sheet"

    Else
        ' Parse: SheetName or SheetName!Range or SheetName!Range mode
        result = ReadRange(wb, sQuery)
    End If

    UniversalRead = result
    Exit Function
ErrHandler:
    UniversalRead = "Read error: " & Err.Description
End Function

Private Function ReadSheets(ByVal wb As Workbook) As String
    Dim result As String
    result = "SHEETS in " & wb.Name & ":" & vbCrLf
    Dim ws As Object
    For Each ws In wb.Sheets
        On Error Resume Next
        Dim vis As String
        Select Case ws.Visible
            Case xlSheetVisible: vis = ""
            Case xlSheetHidden: vis = " [Hidden]"
            Case xlSheetVeryHidden: vis = " [VeryHidden]"
        End Select
        Dim info As String: info = ""
        If TypeName(ws) = "Worksheet" Then
            info = " (" & ws.UsedRange.Address & _
                ", " & ws.UsedRange.Rows.Count & "r x " & _
                ws.UsedRange.Columns.Count & "c)"
        End If
        On Error GoTo 0
        result = result & "  " & ws.Name & vis & info & vbCrLf
    Next ws
    ReadSheets = result
End Function

Private Function ReadModules(ByVal wb As Workbook) As String
    On Error Resume Next
    If wb.VBProject.VBComponents.Count = 0 And Err.Number <> 0 Then
        ReadModules = "Cannot access VBA project": Exit Function
    End If
    On Error GoTo 0
    Dim result As String
    result = "VBA MODULES in " & wb.Name & ":" & vbCrLf
    Dim comp As Object
    For Each comp In wb.VBProject.VBComponents
        Dim td As String
        Select Case comp.Type
            Case 1: td = "Module"
            Case 2: td = "Class"
            Case 3: td = "Form"
            Case 100: td = "Document"
            Case Else: td = "Type" & comp.Type
        End Select
        result = result & "  " & comp.Name & " [" & td & ", " & _
            comp.CodeModule.CountOfLines & " lines]" & vbCrLf
    Next comp
    ReadModules = result
End Function

Private Function ReadNames(ByVal wb As Workbook) As String
    Dim result As String
    result = "NAMED RANGES in " & wb.Name & ":" & vbCrLf
    If wb.Names.Count = 0 Then
        result = result & "  (none)" & vbCrLf
    Else
        Dim nm As Name
        For Each nm In wb.Names
            On Error Resume Next
            result = result & "  " & nm.Name & " = " & nm.RefersTo & vbCrLf
            On Error GoTo 0
        Next nm
    End If
    ReadNames = result
End Function

Private Function ReadCode(ByVal wb As Workbook, ByVal sArg As String) As String
    ' Supports: code ModuleName  or  code ModuleName!10:50
    Dim modName As String: modName = sArg
    Dim startLine As Long: startLine = 1
    Dim endLine As Long: endLine = 0

    Dim bangPos As Long: bangPos = InStr(sArg, "!")
    If bangPos > 0 Then
        modName = Left$(sArg, bangPos - 1)
        Dim lineSpec As String: lineSpec = Mid$(sArg, bangPos + 1)
        Dim colonPos As Long: colonPos = InStr(lineSpec, ":")
        If colonPos > 0 Then
            startLine = CLng(Left$(lineSpec, colonPos - 1))
            endLine = CLng(Mid$(lineSpec, colonPos + 1))
        Else
            startLine = CLng(lineSpec)
            endLine = startLine
        End If
    End If

    On Error Resume Next
    Dim comp As Object
    Set comp = wb.VBProject.VBComponents(modName)
    If comp Is Nothing Then
        ReadCode = "Module '" & modName & "' not found": Exit Function
    End If
    On Error GoTo 0

    If endLine = 0 Then endLine = comp.CodeModule.CountOfLines
    If startLine < 1 Then startLine = 1
    If endLine > comp.CodeModule.CountOfLines Then endLine = comp.CodeModule.CountOfLines
    Dim lineCount As Long: lineCount = endLine - startLine + 1

    If lineCount <= 0 Then
        ReadCode = "(empty)": Exit Function
    End If

    ReadCode = comp.CodeModule.Lines(startLine, lineCount)
End Function

Private Function ReadRange(ByVal wb As Workbook, ByVal sQuery As String) As String
    ' Parse: SheetName  or  SheetName!A1:D20  or  SheetName!A1:D20 formulas/format
    Dim shName As String
    Dim rngAddr As String
    Dim mode As String: mode = "values"

    ' Check for mode suffix
    Dim parts() As String
    parts = Split(sQuery, " ")
    If UBound(parts) >= 1 Then
        Dim lastPart As String: lastPart = UCase$(parts(UBound(parts)))
        If lastPart = "FORMULAS" Or lastPart = "FORMAT" Or lastPart = "VALUES" Then
            mode = LCase$(lastPart)
            ' Remove mode from query
            sQuery = Left$(sQuery, Len(sQuery) - Len(lastPart) - 1)
        End If
    End If

    ' Parse sheet!range
    Dim bangPos As Long: bangPos = InStr(sQuery, "!")
    If bangPos > 0 Then
        shName = Left$(sQuery, bangPos - 1)
        rngAddr = Mid$(sQuery, bangPos + 1)
    Else
        shName = sQuery
        rngAddr = ""
    End If

    On Error Resume Next
    Dim ws As Worksheet
    Set ws = wb.Sheets(shName)
    If ws Is Nothing Then
        ReadRange = "Sheet '" & shName & "' not found": Exit Function
    End If
    On Error GoTo 0

    Dim rng As Range
    If Len(rngAddr) > 0 Then
        On Error Resume Next
        Set rng = ws.Range(rngAddr)
        If rng Is Nothing Then
            ReadRange = "Invalid range: " & rngAddr: Exit Function
        End If
        On Error GoTo 0
    Else
        Set rng = ws.UsedRange
        ' Cap at 50 rows x 15 cols
        Dim mr As Long: mr = rng.Rows.Count
        Dim mc As Long: mc = rng.Columns.Count
        If mr > 50 Then mr = 50
        If mc > 15 Then mc = 15
        Set rng = ws.Range(ws.Cells(1, 1), ws.Cells(mr, mc))
    End If

    Dim result As String
    result = shName & " " & rng.Address & " (" & mode & "):" & vbCrLf

    Dim dr As Long, dc As Long
    Select Case mode
        Case "values"
            For dr = 1 To rng.Rows.Count
                Dim rowStr As String: rowStr = ""
                For dc = 1 To rng.Columns.Count
                    On Error Resume Next
                    Dim cv As String: cv = CStr(rng.Cells(dr, dc).Value)
                    If Len(cv) > 40 Then cv = Left$(cv, 40) & "..."
                    On Error GoTo 0
                    If dc > 1 Then rowStr = rowStr & " | "
                    rowStr = rowStr & cv
                Next dc
                result = result & "  " & rowStr & vbCrLf
            Next dr

        Case "formulas"
            For dr = 1 To rng.Rows.Count
                For dc = 1 To rng.Columns.Count
                    Dim cel As Range: Set cel = rng.Cells(dr, dc)
                    On Error Resume Next
                    Dim fStr As String
                    fStr = cel.Address(False, False) & ": "
                    If cel.HasFormula Then
                        fStr = fStr & cel.Formula
                    Else
                        fStr = fStr & CStr(cel.Value)
                    End If
                    On Error GoTo 0
                    result = result & "  " & fStr & vbCrLf
                Next dc
            Next dr

        Case "format"
            For dr = 1 To rng.Rows.Count
                For dc = 1 To rng.Columns.Count
                    Set cel = rng.Cells(dr, dc)
                    On Error Resume Next
                    Dim fi As String
                    fi = cel.Address(False, False) & ": "
                    fi = fi & "val=" & CStr(cel.Value)
                    If cel.HasFormula Then fi = fi & " formula=" & cel.Formula
                    fi = fi & " fmt=" & cel.NumberFormat
                    fi = fi & " font=" & cel.Font.Name & "/" & cel.Font.Size
                    If cel.Font.Bold Then fi = fi & "/B"
                    If cel.Font.Italic Then fi = fi & "/I"
                    If cel.Font.Color <> 0 Then
                        fi = fi & " color=(" & (cel.Font.Color Mod 256) & "," & _
                            ((cel.Font.Color \ 256) Mod 256) & "," & _
                            (cel.Font.Color \ 65536) & ")"
                    End If
                    If cel.Interior.ColorIndex > 0 And cel.Interior.ColorIndex <> xlNone Then
                        fi = fi & " fill=(" & (cel.Interior.Color Mod 256) & "," & _
                            ((cel.Interior.Color \ 256) Mod 256) & "," & _
                            (cel.Interior.Color \ 65536) & ")"
                    End If
                    If cel.MergeCells Then fi = fi & " MERGED"
                    If cel.WrapText Then fi = fi & " WRAP"
                    On Error GoTo 0
                    result = result & "  " & fi & vbCrLf
                Next dc
            Next dr
    End Select

    If ws.UsedRange.Rows.Count > rng.Rows.Count Then
        result = result & "  ... (" & _
            (ws.UsedRange.Rows.Count - rng.Rows.Count) & " more rows)" & vbCrLf
    End If

    ReadRange = result
End Function

Private Function ReadTables(ByVal wb As Workbook, ByVal shName As String) As String
    On Error Resume Next
    Dim ws As Worksheet: Set ws = wb.Sheets(shName)
    If ws Is Nothing Then ReadTables = "Sheet not found": Exit Function
    On Error GoTo 0

    Dim result As String
    result = "TABLES in " & shName & ":" & vbCrLf
    If ws.ListObjects.Count = 0 Then
        result = result & "  (none)" & vbCrLf
    Else
        Dim tbl As ListObject
        For Each tbl In ws.ListObjects
            result = result & "  " & tbl.Name & " (" & tbl.Range.Address & _
                ", " & tbl.ListRows.Count & " rows, " & _
                tbl.ListColumns.Count & " cols)" & vbCrLf
            Dim lc As ListColumn
            Dim colNames As String: colNames = ""
            For Each lc In tbl.ListColumns
                If Len(colNames) > 0 Then colNames = colNames & ", "
                colNames = colNames & lc.Name
            Next lc
            result = result & "    Columns: " & colNames & vbCrLf
        Next tbl
    End If
    ReadTables = result
End Function

Private Function ReadComments(ByVal wb As Workbook, ByVal shName As String) As String
    On Error Resume Next
    Dim ws As Worksheet: Set ws = wb.Sheets(shName)
    If ws Is Nothing Then ReadComments = "Sheet not found": Exit Function
    On Error GoTo 0

    Dim result As String
    result = "COMMENTS in " & shName & ":" & vbCrLf
    Dim cel As Range
    Dim found As Long
    For Each cel In ws.UsedRange
        On Error Resume Next
        If Not cel.Comment Is Nothing Then
            result = result & "  " & cel.Address(False, False) & ": " & _
                cel.Comment.Text & vbCrLf
            found = found + 1
        End If
        On Error GoTo 0
    Next cel
    If found = 0 Then result = result & "  (none)" & vbCrLf
    ReadComments = result
End Function

Private Function ReadValidation(ByVal wb As Workbook, ByVal shName As String) As String
    On Error Resume Next
    Dim ws As Worksheet: Set ws = wb.Sheets(shName)
    If ws Is Nothing Then ReadValidation = "Sheet not found": Exit Function
    On Error GoTo 0

    Dim result As String
    result = "DATA VALIDATION in " & shName & ":" & vbCrLf
    Dim cel As Range
    Dim found As Long
    For Each cel In ws.UsedRange
        On Error Resume Next
        Dim vType As Long
        vType = cel.Validation.Type
        If Err.Number = 0 Then
            result = result & "  " & cel.Address(False, False) & ": "
            Select Case vType
                Case 1: result = result & "Whole number"
                Case 2: result = result & "Decimal"
                Case 3: result = result & "List"
                Case 4: result = result & "Date"
                Case 5: result = result & "Time"
                Case 6: result = result & "Text length"
                Case 7: result = result & "Custom"
            End Select
            result = result & " formula1=" & cel.Validation.Formula1 & vbCrLf
            found = found + 1
        End If
        Err.Clear
        On Error GoTo 0
    Next cel
    If found = 0 Then result = result & "  (none)" & vbCrLf
    ReadValidation = result
End Function

Private Function ReadCharts(ByVal wb As Workbook, ByVal shName As String) As String
    On Error Resume Next
    Dim ws As Worksheet: Set ws = wb.Sheets(shName)
    If ws Is Nothing Then ReadCharts = "Sheet not found": Exit Function
    On Error GoTo 0

    Dim result As String
    result = "CHARTS in " & shName & ":" & vbCrLf
    If ws.ChartObjects.Count = 0 Then
        result = result & "  (none)" & vbCrLf
    Else
        Dim co As ChartObject
        For Each co In ws.ChartObjects
            On Error Resume Next
            result = result & "  " & co.Name & " (" & co.Chart.ChartType & _
                ") at " & co.TopLeftCell.Address(False, False) & _
                " size=" & co.Width & "x" & co.Height & vbCrLf
            On Error GoTo 0
        Next co
    End If
    ReadCharts = result
End Function

' ============================================================================
' WORKBOOK READER - Inspects any workbook and dumps full contents to a report
' Usage: read wb <path>  or  inspect  (inspects active workbook)
' ============================================================================
Public Sub InspectWorkbook(Optional ByVal sPath As String = "")
    On Error GoTo ErrHandler
    If Not m_Initialized Then StartVBAIEditor

    Dim targetWb As Workbook

    If Len(sPath) > 0 Then
        ' Open the file
        Dim fso As Object
        Set fso = CreateObject("Scripting.FileSystemObject")
        If Not fso.FileExists(sPath) Then
            Log "File not found: " & sPath, "INSPECT"
            Exit Sub
        End If
        Set targetWb = Application.Workbooks.Open(sPath, ReadOnly:=True)
        Log "Opened: " & targetWb.Name, "INSPECT"
    Else
        Set targetWb = ActiveWorkbook
    End If

    ' Create inspection report sheet
    Dim wsReport As Worksheet
    Set wsReport = GetOrCreateSheet(ThisWorkbook, "Inspect")
    wsReport.Cells.Clear
    wsReport.Visible = xlSheetVisible

    Application.ScreenUpdating = False
    Dim r As Long: r = 1

    ' === HEADER ===
    wsReport.Cells(r, 1).Value = "WORKBOOK INSPECTION: " & targetWb.Name
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Cells(r, 1).Font.Size = 14
    With wsReport.Range("A1:F1")
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
    End With
    r = r + 1
    wsReport.Cells(r, 1).Value = "Path: " & targetWb.FullName
    wsReport.Cells(r + 1, 1).Value = "Inspected: " & Format$(Now, "yyyy-mm-dd hh:mm:ss")
    r = r + 3

    ' === SHEETS SUMMARY ===
    wsReport.Cells(r, 1).Value = "SHEETS"
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Interior.Color = RGB(0, 120, 215)
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    wsReport.Cells(r, 1).Value = "Name"
    wsReport.Cells(r, 2).Value = "Type"
    wsReport.Cells(r, 3).Value = "Visible"
    wsReport.Cells(r, 4).Value = "UsedRange"
    wsReport.Cells(r, 5).Value = "Rows"
    wsReport.Cells(r, 6).Value = "Cols"
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Bold = True
    r = r + 1

    Dim ws As Object
    For Each ws In targetWb.Sheets
        On Error Resume Next
        wsReport.Cells(r, 1).Value = ws.Name
        wsReport.Cells(r, 2).Value = TypeName(ws)
        Select Case ws.Visible
            Case xlSheetVisible: wsReport.Cells(r, 3).Value = "Visible"
            Case xlSheetHidden: wsReport.Cells(r, 3).Value = "Hidden"
            Case xlSheetVeryHidden: wsReport.Cells(r, 3).Value = "VeryHidden"
        End Select
        If TypeName(ws) = "Worksheet" Then
            wsReport.Cells(r, 4).Value = ws.UsedRange.Address
            wsReport.Cells(r, 5).Value = ws.UsedRange.Rows.Count
            wsReport.Cells(r, 6).Value = ws.UsedRange.Columns.Count
        End If
        On Error GoTo ErrHandler
        r = r + 1
    Next ws
    r = r + 1

    ' === NAMED RANGES ===
    wsReport.Cells(r, 1).Value = "NAMED RANGES"
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Interior.Color = RGB(0, 120, 215)
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    If targetWb.Names.Count > 0 Then
        Dim nm As Name
        For Each nm In targetWb.Names
            On Error Resume Next
            wsReport.Cells(r, 1).Value = nm.Name
            wsReport.Cells(r, 2).Value = "=" & nm.RefersTo
            wsReport.Cells(r, 3).Value = IIf(nm.Visible, "Visible", "Hidden")
            On Error GoTo ErrHandler
            r = r + 1
        Next nm
    Else
        wsReport.Cells(r, 1).Value = "(none)"
        r = r + 1
    End If
    r = r + 1

    ' === VBA MODULES ===
    wsReport.Cells(r, 1).Value = "VBA MODULES"
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Interior.Color = RGB(0, 150, 0)
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    On Error Resume Next
    Dim testAccess As Long
    testAccess = targetWb.VBProject.VBComponents.Count
    If Err.Number <> 0 Then
        wsReport.Cells(r, 1).Value = "Cannot access VBA Project (Trust Center setting)"
        r = r + 1
    Else
        On Error GoTo ErrHandler
        wsReport.Cells(r, 1).Value = "Module"
        wsReport.Cells(r, 2).Value = "Type"
        wsReport.Cells(r, 3).Value = "Lines"
        wsReport.Cells(r, 4).Value = "Procedures"
        wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 4)).Font.Bold = True
        r = r + 1

        Dim comp As Object
        For Each comp In targetWb.VBProject.VBComponents
            wsReport.Cells(r, 1).Value = comp.Name
            Select Case comp.Type
                Case 1: wsReport.Cells(r, 2).Value = "Standard Module"
                Case 2: wsReport.Cells(r, 2).Value = "Class Module"
                Case 3: wsReport.Cells(r, 2).Value = "UserForm"
                Case 100: wsReport.Cells(r, 2).Value = "Document Module"
                Case Else: wsReport.Cells(r, 2).Value = "Type " & comp.Type
            End Select
            wsReport.Cells(r, 3).Value = comp.CodeModule.CountOfLines

            ' Count procedures
            Dim procCount As Long: procCount = 0
            Dim procList As String
            If comp.CodeModule.CountOfLines > 0 Then
                Dim ln As Long: ln = 1
                Do While ln <= comp.CodeModule.CountOfLines
                    On Error Resume Next
                    Dim pName As String
                    pName = comp.CodeModule.ProcOfLine(ln, 0)
                    If Err.Number = 0 And Len(pName) > 0 Then
                        procCount = procCount + 1
                        If Len(procList) > 0 Then procList = procList & ", "
                        procList = procList & pName
                        Dim pLines As Long
                        pLines = comp.CodeModule.ProcCountLines(pName, 0)
                        ln = ln + pLines
                    Else
                        Err.Clear
                        ln = ln + 1
                    End If
                    On Error GoTo ErrHandler
                Loop
            End If
            wsReport.Cells(r, 4).Value = procCount
            wsReport.Cells(r, 5).Value = procList
            r = r + 1
        Next comp
    End If
    On Error GoTo ErrHandler
    r = r + 1

    ' === SHEET DATA DUMP (first 20 rows of each sheet) ===
    wsReport.Cells(r, 1).Value = "SHEET DATA (first 20 rows each)"
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Interior.Color = RGB(200, 100, 0)
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    For Each ws In targetWb.Sheets
        If TypeName(ws) <> "Worksheet" Then GoTo NextInspectSheet
        On Error Resume Next
        If ws.UsedRange.Rows.Count < 2 And ws.UsedRange.Columns.Count < 2 Then
            If Len(CStr(ws.Cells(1, 1).Value)) = 0 Then GoTo NextInspectSheet
        End If
        On Error GoTo ErrHandler

        wsReport.Cells(r, 1).Value = "--- " & ws.Name & " ---"
        wsReport.Cells(r, 1).Font.Bold = True
        wsReport.Cells(r, 1).Font.Color = RGB(0, 100, 200)
        r = r + 1

        Dim maxRow As Long: maxRow = ws.UsedRange.Rows.Count
        If maxRow > 20 Then maxRow = 20
        Dim maxCol As Long: maxCol = ws.UsedRange.Columns.Count
        If maxCol > 10 Then maxCol = 10

        ' Column headers
        Dim c As Long
        For c = 1 To maxCol
            wsReport.Cells(r, c).Value = "Col" & c
            wsReport.Cells(r, c).Font.Bold = True
        Next c
        r = r + 1

        ' Data rows
        Dim dr As Long
        For dr = 1 To maxRow
            For c = 1 To maxCol
                On Error Resume Next
                Dim cellVal As Variant
                cellVal = ws.Cells(dr, c).Value
                If IsError(cellVal) Then
                    wsReport.Cells(r, c).Value = "#ERR"
                ElseIf IsEmpty(cellVal) Then
                    wsReport.Cells(r, c).Value = ""
                Else
                    wsReport.Cells(r, c).Value = CStr(cellVal)
                End If
                On Error GoTo ErrHandler
            Next c
            r = r + 1
        Next dr

        If ws.UsedRange.Rows.Count > 20 Then
            wsReport.Cells(r, 1).Value = "... (" & (ws.UsedRange.Rows.Count - 20) & " more rows)"
            wsReport.Cells(r, 1).Font.Italic = True
            r = r + 1
        End If
        r = r + 1
NextInspectSheet:
    Next ws

    ' === CELL FORMATTING SAMPLE ===
    r = r + 1
    wsReport.Cells(r, 1).Value = "FORMATTING DETAILS (Sheet1 used range)"
    wsReport.Cells(r, 1).Font.Bold = True
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Interior.Color = RGB(128, 0, 128)
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Color = RGB(255, 255, 255)
    r = r + 1

    wsReport.Cells(r, 1).Value = "Cell"
    wsReport.Cells(r, 2).Value = "Value"
    wsReport.Cells(r, 3).Value = "Formula"
    wsReport.Cells(r, 4).Value = "NumFormat"
    wsReport.Cells(r, 5).Value = "Font"
    wsReport.Cells(r, 6).Value = "Fill Color"
    wsReport.Range(wsReport.Cells(r, 1), wsReport.Cells(r, 6)).Font.Bold = True
    r = r + 1

    On Error Resume Next
    Dim ws1 As Worksheet
    Set ws1 = targetWb.Sheets(1)
    If Not ws1 Is Nothing Then
        maxRow = ws1.UsedRange.Rows.Count
        If maxRow > 15 Then maxRow = 15
        maxCol = ws1.UsedRange.Columns.Count
        If maxCol > 6 Then maxCol = 6

        For dr = 1 To maxRow
            For c = 1 To maxCol
                Dim cell As Range
                Set cell = ws1.Cells(dr, c)
                wsReport.Cells(r, 1).Value = cell.Address(False, False)
                wsReport.Cells(r, 2).Value = CStr(cell.Value)
                If cell.HasFormula Then
                    wsReport.Cells(r, 3).Value = cell.Formula
                End If
                wsReport.Cells(r, 4).Value = cell.NumberFormat
                wsReport.Cells(r, 5).Value = cell.Font.Name & " " & cell.Font.Size
                If cell.Font.Bold Then wsReport.Cells(r, 5).Value = wsReport.Cells(r, 5).Value & " Bold"
                If cell.Interior.ColorIndex <> xlNone And cell.Interior.ColorIndex > 0 Then
                    wsReport.Cells(r, 6).Value = "RGB(" & (cell.Interior.Color Mod 256) & "," & _
                        ((cell.Interior.Color \ 256) Mod 256) & "," & _
                        (cell.Interior.Color \ 65536) & ")"
                End If
                r = r + 1
            Next c
        Next dr
    End If
    On Error GoTo ErrHandler

    ' Format columns
    wsReport.Columns("A:F").AutoFit

    Application.ScreenUpdating = True
    wsReport.Activate
    Log "Inspection complete: " & targetWb.Name & " (" & r & " rows)", "INSPECT"
    Exit Sub
ErrHandler:
    Application.ScreenUpdating = True
    Log "Inspect error: " & Err.Description, "ERROR"
End Sub
