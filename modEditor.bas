Attribute VB_Name = "modEditor"
'===============================================================================
' Module:    modEditor
' Purpose:   Worksheet-based code editor with syntax highlighting, line numbers,
'            code folding, and multi-file tab management.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modEditor"
Private Const EDITOR_SHEET As String = "Editor"
Private Const COMPILER_SHEET As String = "Compiler Output"
Private Const MAX_VISIBLE_TABS As Long = 10

' ---------------------------------------------------------------------------
' Module state
' ---------------------------------------------------------------------------
Private m_OpenFiles As Object          ' Dictionary(filePath -> clsEditorState)
Private m_ActiveFilePath As String
Private m_EditorSheet As Worksheet
Private m_Initialized As Boolean

' ---------------------------------------------------------------------------
' Initialize the editor system
' ---------------------------------------------------------------------------
Public Sub InitEditor(ByVal wb As Workbook)
    On Error GoTo ErrHandler

    Set m_OpenFiles = CreateObject("Scripting.Dictionary")
    m_OpenFiles.CompareMode = vbTextCompare

    ' Get or create Editor sheet
    Set m_EditorSheet = GetOrCreateSheet(wb, EDITOR_SHEET)
    GetOrCreateSheet wb, COMPILER_SHEET

    ' Setup the editor sheet layout
    SetupEditorLayout m_EditorSheet

    m_Initialized = True
    Exit Sub

ErrHandler:
    MsgBox "Editor init error: " & Err.Description, vbExclamation, "VBA AI Editor"
End Sub

' ---------------------------------------------------------------------------
' Setup the editor sheet layout (toolbar row, tab row, headers, code area)
' ---------------------------------------------------------------------------
Private Sub SetupEditorLayout(ByVal ws As Worksheet)
    On Error Resume Next
    Application.ScreenUpdating = False

    ' Column widths
    ws.Columns(COL_LINE_NUM).ColumnWidth = WIDTH_LINE_NUM
    ws.Columns(COL_GUTTER).ColumnWidth = WIDTH_GUTTER
    ws.Columns(COL_CODE).ColumnWidth = WIDTH_CODE

    ' Row 1: Toolbar area
    With ws.Range(ws.Cells(ROW_TOOLBAR, 1), ws.Cells(ROW_TOOLBAR, 10))
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
        .Font.Size = 9
        .Font.Bold = True
    End With
    ws.Cells(ROW_TOOLBAR, 1).Value = "VBA AI Editor"
    ws.Cells(ROW_TOOLBAR, 3).Value = "[Open]"
    ws.Cells(ROW_TOOLBAR, 4).Value = "[Save]"
    ws.Cells(ROW_TOOLBAR, 5).Value = "[Parse]"
    ws.Cells(ROW_TOOLBAR, 6).Value = "[Deploy]"
    ws.Cells(ROW_TOOLBAR, 7).Value = "[Undo]"
    ws.Cells(ROW_TOOLBAR, 8).Value = "[Redo]"
    ws.Cells(ROW_TOOLBAR, 9).Value = "[Fold]"
    ws.Cells(ROW_TOOLBAR, 10).Value = "[Sidebar]"
    ws.Rows(ROW_TOOLBAR).RowHeight = 22

    ' Row 2: Tab bar
    With ws.Range(ws.Cells(ROW_TABS, 1), ws.Cells(ROW_TABS, 20))
        .Interior.Color = CLR_TAB_INACTIVE
        .Font.Size = 9
    End With
    ws.Rows(ROW_TABS).RowHeight = 20

    ' Row 3: Column headers
    ws.Cells(ROW_HEADER, COL_LINE_NUM).Value = "#"
    ws.Cells(ROW_HEADER, COL_GUTTER).Value = ""
    ws.Cells(ROW_HEADER, COL_CODE).Value = "Code"
    With ws.Range(ws.Cells(ROW_HEADER, 1), ws.Cells(ROW_HEADER, 10))
        .Interior.Color = RGB(230, 230, 230)
        .Font.Bold = True
        .Font.Size = 9
    End With
    ws.Rows(ROW_HEADER).RowHeight = 18

    ' Code area default formatting
    Dim codeRange As Range
    Set codeRange = ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), _
                             ws.Cells(ROW_CODE_START + 999, COL_CODE))
    With codeRange
        .Font.Name = EDITOR_FONT_NAME
        .Font.Size = EDITOR_FONT_SIZE
        .NumberFormat = "@"  ' Text format to prevent auto-formatting
    End With

    ' Line number column formatting
    Dim lnRange As Range
    Set lnRange = ws.Range(ws.Cells(ROW_CODE_START, COL_LINE_NUM), _
                            ws.Cells(ROW_CODE_START + 999, COL_LINE_NUM))
    With lnRange
        .Interior.Color = CLR_LINE_NUM_BG
        .Font.Color = CLR_LINE_NUM_FG
        .Font.Size = 9
        .HorizontalAlignment = xlRight
        .NumberFormat = "@"
    End With

    ' Gutter column
    Dim gutRange As Range
    Set gutRange = ws.Range(ws.Cells(ROW_CODE_START, COL_GUTTER), _
                             ws.Cells(ROW_CODE_START + 999, COL_GUTTER))
    With gutRange
        .Interior.Color = CLR_LINE_NUM_BG
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
    End With

    ' Freeze panes at code start
    ws.Activate
    ws.Cells(ROW_CODE_START, COL_CODE).Select
    ActiveWindow.FreezePanes = True

    Application.ScreenUpdating = True
End Sub

' ---------------------------------------------------------------------------
' Open a file in the editor
' ---------------------------------------------------------------------------
Public Sub OpenFile(ByVal sFilePath As String)
    On Error GoTo ErrHandler
    If Not m_Initialized Then
        MsgBox "Editor not initialized. Call InitEditor first.", vbExclamation
        Exit Sub
    End If

    ' Check if already open
    If m_OpenFiles.Exists(sFilePath) Then
        ' Switch to it
        SwitchToFile sFilePath
        Exit Sub
    End If

    ' Read the file
    Dim sContent As String
    sContent = ReadTextFile(sFilePath)

    ' Create editor state
    Dim state As New clsEditorState
    state.FilePath = sFilePath
    state.LoadFromString sContent

    ' Add to open files
    m_OpenFiles.Add sFilePath, state

    ' Switch to it
    SwitchToFile sFilePath

    Exit Sub
ErrHandler:
    MsgBox "Error opening file: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Switch the active tab/file
' ---------------------------------------------------------------------------
Public Sub SwitchToFile(ByVal sFilePath As String)
    On Error GoTo ErrHandler
    If Not m_OpenFiles.Exists(sFilePath) Then Exit Sub

    ' Save current file's content if any
    If Len(m_ActiveFilePath) > 0 And m_OpenFiles.Exists(m_ActiveFilePath) Then
        SaveEditorToState
    End If

    ' Load new file
    m_ActiveFilePath = sFilePath
    Dim state As clsEditorState
    Set state = m_OpenFiles(sFilePath)

    ' Render to sheet
    RenderCodeToSheet state

    ' Update tab bar
    RenderTabBar

    Exit Sub
ErrHandler:
    MsgBox "Error switching file: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Render code content to the Editor sheet
' ---------------------------------------------------------------------------
Private Sub RenderCodeToSheet(ByVal state As clsEditorState)
    On Error Resume Next
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Dim ws As Worksheet
    Set ws = m_EditorSheet

    ' Clear existing code area
    Dim lMaxRow As Long
    lMaxRow = ROW_CODE_START + 5000
    ws.Range(ws.Cells(ROW_CODE_START, COL_LINE_NUM), _
             ws.Cells(lMaxRow, COL_CODE + 5)).ClearContents
    ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), _
             ws.Cells(lMaxRow, COL_CODE)).Font.Color = RGB(0, 0, 0)
    ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), _
             ws.Cells(lMaxRow, COL_CODE)).Font.Bold = False
    ws.Range(ws.Cells(ROW_CODE_START, COL_CODE), _
             ws.Cells(lMaxRow, COL_CODE)).Font.Italic = False

    ' Write lines
    Dim vLines() As String
    vLines = state.GetLines
    Dim i As Long
    Dim lRow As Long

    For i = LBound(vLines) To UBound(vLines)
        lRow = ROW_CODE_START + (i - LBound(vLines))
        ws.Cells(lRow, COL_LINE_NUM).Value = CStr(i - LBound(vLines) + 1)
        ws.Cells(lRow, COL_CODE).Value = vLines(i)
    Next i

    ' Apply syntax highlighting if it's a VBA file
    If state.IsVBA Then
        HighlightAllLines ws, state.LineCount
    End If

    ' Setup code folding
    If state.IsVBA Then
        SetupCodeFolding ws, vLines
    End If

    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

' ---------------------------------------------------------------------------
' Syntax highlight all visible lines
' ---------------------------------------------------------------------------
Private Sub HighlightAllLines(ByVal ws As Worksheet, ByVal lineCount As Long)
    On Error Resume Next

    If Not m_Initialized Then Exit Sub
    modParser.InitParser

    Dim i As Long
    Dim lRow As Long
    Dim sLine As String
    Dim vSingleLine(0 To 0) As String

    For i = 1 To lineCount
        lRow = ROW_CODE_START + i - 1
        sLine = CStr(ws.Cells(lRow, COL_CODE).Value)

        If Len(sLine) > 0 And Len(sLine) <= 255 Then
            HighlightSingleLine ws, lRow, sLine
        End If

        ' Yield every 50 lines
        If i Mod 50 = 0 Then DoEvents
    Next i
End Sub

' ---------------------------------------------------------------------------
' Highlight a single line using Characters().Font
' ---------------------------------------------------------------------------
Public Sub HighlightSingleLine(ByVal ws As Worksheet, ByVal lRow As Long, _
                                ByVal sLine As String)
    On Error Resume Next
    If Len(sLine) = 0 Or Len(sLine) > 255 Then Exit Sub

    Dim cell As Range
    Set cell = ws.Cells(lRow, COL_CODE)

    ' Reset formatting
    cell.Font.Color = CLR_IDENTIFIER
    cell.Font.Bold = False
    cell.Font.Italic = False

    ' Tokenize this single line
    Dim vLines(0 To 0) As String
    vLines(0) = sLine

    Dim tokens As Collection
    Set tokens = modParser.Tokenize(vLines)

    Dim tk As clsToken
    Dim v As Variant
    For Each v In tokens
        Set tk = v
        If tk.TokenType = tkNewline Or tk.TokenType = tkWhitespace Then GoTo NextTk

        Dim startPos As Long
        Dim Length As Long
        startPos = tk.Column
        Length = Len(tk.Value)

        If startPos > 0 And Length > 0 And (startPos + Length - 1) <= Len(sLine) Then
            With cell.Characters(startPos, Length).Font
                .Color = GetTokenColor(tk.TokenType)
                .Bold = IsTokenBold(tk.TokenType)
                .Italic = IsTokenItalic(tk.TokenType)
            End With
        End If
NextTk:
    Next v
End Sub

' ---------------------------------------------------------------------------
' Setup code folding using row grouping
' ---------------------------------------------------------------------------
Private Sub SetupCodeFolding(ByVal ws As Worksheet, ByRef vLines() As String)
    On Error Resume Next

    ' Clear existing outline
    ws.Outline.ShowLevels RowLevels:=8

    ' Find block boundaries
    Dim i As Long
    Dim sLine As String
    Dim sTrimmed As String

    Dim blockStarts As New Collection  ' Stack of start rows

    For i = LBound(vLines) To UBound(vLines)
        sTrimmed = UCase$(Trim$(vLines(i)))
        Dim lRow As Long
        lRow = ROW_CODE_START + (i - LBound(vLines))

        ' Block openers
        If Left$(sTrimmed, 4) = "SUB " Or sTrimmed = "SUB" Or _
           Left$(sTrimmed, 9) = "FUNCTION " Or _
           Left$(sTrimmed, 9) = "PROPERTY " Or _
           Left$(sTrimmed, 12) = "PRIVATE SUB " Or _
           Left$(sTrimmed, 11) = "PUBLIC SUB " Or _
           Left$(sTrimmed, 17) = "PRIVATE FUNCTION " Or _
           Left$(sTrimmed, 16) = "PUBLIC FUNCTION " Or _
           Left$(sTrimmed, 17) = "PRIVATE PROPERTY " Or _
           Left$(sTrimmed, 16) = "PUBLIC PROPERTY " Then
            blockStarts.Add lRow
        End If

        ' Block closers
        If sTrimmed = "END SUB" Or sTrimmed = "END FUNCTION" Or _
           sTrimmed = "END PROPERTY" Then
            If blockStarts.Count > 0 Then
                Dim startRow As Long
                startRow = blockStarts(blockStarts.Count)
                blockStarts.Remove blockStarts.Count

                ' Group the rows between start and end (exclusive)
                If lRow > startRow + 1 Then
                    ws.Rows(startRow + 1 & ":" & lRow - 1).Group
                    ' Mark in gutter
                    ws.Cells(startRow, COL_GUTTER).Value = "[-]"
                End If
            End If
        End If
    Next i
End Sub

' ---------------------------------------------------------------------------
' Render the tab bar (Row 2)
' ---------------------------------------------------------------------------
Private Sub RenderTabBar()
    On Error Resume Next
    If m_EditorSheet Is Nothing Then Exit Sub

    Dim ws As Worksheet
    Set ws = m_EditorSheet

    ' Clear tab row
    ws.Range(ws.Cells(ROW_TABS, 1), ws.Cells(ROW_TABS, 20)).ClearContents
    ws.Range(ws.Cells(ROW_TABS, 1), ws.Cells(ROW_TABS, 20)).Interior.Color = CLR_TAB_INACTIVE

    Dim colIdx As Long
    colIdx = 1
    Dim vKey As Variant
    For Each vKey In m_OpenFiles.Keys
        Dim state As clsEditorState
        Set state = m_OpenFiles(vKey)

        ws.Cells(ROW_TABS, colIdx).Value = state.TabLabel
        ws.Cells(ROW_TABS, colIdx).Font.Size = 9

        If CStr(vKey) = m_ActiveFilePath Then
            ws.Cells(ROW_TABS, colIdx).Interior.Color = CLR_TAB_ACTIVE
            ws.Cells(ROW_TABS, colIdx).Font.Color = CLR_TAB_ACTIVE_FG
            ws.Cells(ROW_TABS, colIdx).Font.Bold = True
        Else
            ws.Cells(ROW_TABS, colIdx).Interior.Color = CLR_TAB_INACTIVE
            ws.Cells(ROW_TABS, colIdx).Font.Color = CLR_TAB_INACTIVE_FG
            ws.Cells(ROW_TABS, colIdx).Font.Bold = False
        End If

        colIdx = colIdx + 1
        If colIdx > MAX_VISIBLE_TABS Then Exit For
    Next vKey
End Sub

' ---------------------------------------------------------------------------
' Save current editor content back to the active EditorState
' ---------------------------------------------------------------------------
Public Sub SaveEditorToState()
    On Error Resume Next
    If Len(m_ActiveFilePath) = 0 Then Exit Sub
    If Not m_OpenFiles.Exists(m_ActiveFilePath) Then Exit Sub
    If m_EditorSheet Is Nothing Then Exit Sub

    Dim state As clsEditorState
    Set state = m_OpenFiles(m_ActiveFilePath)

    ' Read lines from sheet
    Dim ws As Worksheet
    Set ws = m_EditorSheet
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, COL_CODE).End(xlUp).Row
    If lastRow < ROW_CODE_START Then lastRow = ROW_CODE_START

    Dim lineCount As Long
    lineCount = lastRow - ROW_CODE_START + 1

    Dim vLines() As String
    ReDim vLines(0 To lineCount - 1)

    Dim i As Long
    For i = 0 To lineCount - 1
        vLines(i) = CStr(ws.Cells(ROW_CODE_START + i, COL_CODE).Value)
    Next i

    state.SetLines vLines
    state.IsDirty = True
End Sub

' ---------------------------------------------------------------------------
' Save the active file to disk
' ---------------------------------------------------------------------------
Public Sub SaveActiveFile()
    On Error GoTo ErrHandler
    If Len(m_ActiveFilePath) = 0 Then Exit Sub

    ' Update state from sheet
    SaveEditorToState

    Dim state As clsEditorState
    Set state = m_OpenFiles(m_ActiveFilePath)

    ' Write to file
    WriteTextFile m_ActiveFilePath, state.ToSt

    state.IsDirty = False
    RenderTabBar

    Exit Sub
ErrHandler:
    MsgBox "Error saving file: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Run the parser on current editor content
' ---------------------------------------------------------------------------
Public Sub RunParserOnActiveFile()
    On Error GoTo ErrHandler
    If Len(m_ActiveFilePath) = 0 Then
        MsgBox "No file is open.", vbInformation
        Exit Sub
    End If

    ' Get current content from sheet
    SaveEditorToState

    Dim state As clsEditorState
    Set state = m_OpenFiles(m_ActiveFilePath)

    Dim vLines() As String
    vLines = state.GetLines

    ' Run analysis
    modParser.InitParser
    Dim errors As Collection
    Set errors = modParser.Analyze(vLines)

    ' Analyze now includes ALL rules (block, paren, var, syntax, runtime, loop, type, dim)

    ' Render to Compiler Output sheet
    RenderCompilerOutput errors

    ' Mark gutter errors on editor
    MarkGutterErrors errors

    ' Show results summary
    Dim nErrors As Long, nWarnings As Long, nInfos As Long
    Dim pe As clsParserError
    Dim v As Variant
    For Each v In errors
        Set pe = v
        Select Case pe.Severity
            Case sevError: nErrors = nErrors + 1
            Case sevWarning: nWarnings = nWarnings + 1
            Case sevInfo: nInfos = nInfos + 1
        End Select
    Next v

    MsgBox "Parse complete: " & nErrors & " error(s), " & _
           nWarnings & " warning(s), " & nInfos & " info(s)", _
           IIf(nErrors > 0, vbExclamation, vbInformation), "Parser Results"

    Exit Sub
ErrHandler:
    MsgBox "Parser error: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Render parser results to the Compiler Output sheet
' ---------------------------------------------------------------------------
Private Sub RenderCompilerOutput(ByVal errors As Collection)
    On Error Resume Next
    Application.ScreenUpdating = False

    Dim ws As Worksheet
    Set ws = m_EditorSheet.Parent.Sheets(COMPILER_SHEET)

    ' Clear existing
    ws.Cells.Clear

    ' Headers
    ws.Cells(1, 1).Value = "Line #"
    ws.Cells(1, 2).Value = "Col #"
    ws.Cells(1, 3).Value = "Severity"
    ws.Cells(1, 4).Value = "Rule"
    ws.Cells(1, 5).Value = "Message"
    ws.Cells(1, 6).Value = "Suggestion"
    ws.Cells(1, 7).Value = "Source Line"

    With ws.Range("A1:G1")
        .Font.Bold = True
        .Interior.Color = RGB(45, 45, 48)
        .Font.Color = RGB(255, 255, 255)
    End With

    ' Column widths
    ws.Columns(1).ColumnWidth = 8
    ws.Columns(2).ColumnWidth = 6
    ws.Columns(3).ColumnWidth = 10
    ws.Columns(4).ColumnWidth = 10
    ws.Columns(5).ColumnWidth = 60
    ws.Columns(6).ColumnWidth = 40
    ws.Columns(7).ColumnWidth = 80

    ' Write errors
    Dim lRow As Long
    lRow = 2
    Dim pe As clsParserError
    Dim v As Variant

    For Each v In errors
        Set pe = v
        ws.Cells(lRow, 1).Value = pe.Line
        ws.Cells(lRow, 2).Value = pe.Column
        ws.Cells(lRow, 3).Value = pe.SeverityText
        ws.Cells(lRow, 4).Value = pe.RuleCode
        ws.Cells(lRow, 5).Value = pe.Message
        ws.Cells(lRow, 6).Value = pe.Suggestion
        ws.Cells(lRow, 7).Value = pe.SourceLine

        ' Color code
        Dim rowColor As Long
        Select Case pe.Severity
            Case sevError:   rowColor = CLR_ERROR_ROW
            Case sevWarning: rowColor = CLR_WARN_ROW
            Case sevInfo:    rowColor = CLR_INFO_ROW
        End Select
        ws.Range(ws.Cells(lRow, 1), ws.Cells(lRow, 7)).Interior.Color = rowColor

        lRow = lRow + 1
    Next v

    ' Make sheet visible
    ws.Visible = xlSheetVisible

    Application.ScreenUpdating = True
End Sub

' ---------------------------------------------------------------------------
' Mark error/warning indicators in the gutter column
' ---------------------------------------------------------------------------
Private Sub MarkGutterErrors(ByVal errors As Collection)
    On Error Resume Next
    If m_EditorSheet Is Nothing Then Exit Sub

    ' Clear existing gutter markers (preserve fold markers)
    Dim ws As Worksheet
    Set ws = m_EditorSheet
    Dim lRow As Long
    For lRow = ROW_CODE_START To ROW_CODE_START + 5000
        Dim sGutter As String
        sGutter = CStr(ws.Cells(lRow, COL_GUTTER).Value)
        If sGutter <> "[-]" And sGutter <> "[+]" Then
            ws.Cells(lRow, COL_GUTTER).Value = ""
            ws.Cells(lRow, COL_GUTTER).Interior.Color = CLR_LINE_NUM_BG
        End If
        If Len(CStr(ws.Cells(lRow, COL_LINE_NUM).Value)) = 0 Then Exit For
    Next lRow

    ' Set markers
    Dim pe As clsParserError
    Dim v As Variant
    For Each v In errors
        Set pe = v
        lRow = ROW_CODE_START + pe.Line - 1
        If lRow >= ROW_CODE_START Then
            Select Case pe.Severity
                Case sevError
                    ws.Cells(lRow, COL_GUTTER).Value = "X"
                    ws.Cells(lRow, COL_GUTTER).Font.Color = RGB(255, 0, 0)
                    ws.Cells(lRow, COL_GUTTER).Interior.Color = RGB(255, 220, 220)
                Case sevWarning
                    If ws.Cells(lRow, COL_GUTTER).Value <> "X" Then
                        ws.Cells(lRow, COL_GUTTER).Value = "!"
                        ws.Cells(lRow, COL_GUTTER).Font.Color = RGB(200, 150, 0)
                        ws.Cells(lRow, COL_GUTTER).Interior.Color = RGB(255, 255, 200)
                    End If
                Case sevInfo
                    If ws.Cells(lRow, COL_GUTTER).Value = "" Then
                        ws.Cells(lRow, COL_GUTTER).Value = "i"
                        ws.Cells(lRow, COL_GUTTER).Font.Color = RGB(0, 100, 200)
                    End If
            End Select
        End If
    Next v
End Sub

' ---------------------------------------------------------------------------
' Handle toolbar clicks (called from Worksheet_SelectionChange)
' ---------------------------------------------------------------------------
Public Sub HandleToolbarClick(ByVal lCol As Long)
    Select Case lCol
        Case 3: OpenFileDialog       ' [Open]
        Case 4: SaveActiveFile        ' [Save]
        Case 5: RunParserOnActiveFile ' [Parse]
        Case 6: DeployActiveFile      ' [Deploy]
        Case 7: PerformUndo          ' [Undo]
        Case 8: PerformRedo          ' [Redo]
        Case 9: ToggleAllFolds       ' [Fold]
        Case 10: ShowSidebar         ' [Sidebar]
    End Select
End Sub

' ---------------------------------------------------------------------------
' Handle tab clicks (called from Worksheet_SelectionChange)
' ---------------------------------------------------------------------------
Public Sub HandleTabClick(ByVal lCol As Long)
    Dim i As Long
    i = 0
    Dim vKey As Variant
    For Each vKey In m_OpenFiles.Keys
        i = i + 1
        If i = lCol Then
            SwitchToFile CStr(vKey)
            Exit Sub
        End If
    Next vKey
End Sub

' ---------------------------------------------------------------------------
' Open file dialog
' ---------------------------------------------------------------------------
Public Sub OpenFileDialog()
    Dim sFile As Variant
    sFile = Application.GetOpenFilename( _
        "VBA Files (*.bas;*.cls;*.frm),*.bas;*.cls;*.frm," & _
        "Python (*.py),*.py," & _
        "JavaScript (*.js),*.js," & _
        "SQL (*.sql),*.sql," & _
        "Text Files (*.txt;*.csv;*.json;*.xml),*.txt;*.csv;*.json;*.xml," & _
        "All Files (*.*),*.*", _
        Title:="Open File in Editor")
    If sFile <> False Then
        OpenFile CStr(sFile)
    End If
End Sub

' ---------------------------------------------------------------------------
' Deploy wrapper (calls modDeployment)
' ---------------------------------------------------------------------------
Private Sub DeployActiveFile()
    If Len(m_ActiveFilePath) = 0 Then
        MsgBox "No file is open.", vbInformation
        Exit Sub
    End If
    modDeployment.DeployFromEditor m_ActiveFilePath, m_OpenFiles
End Sub

' ---------------------------------------------------------------------------
' Undo/Redo wrappers
' ---------------------------------------------------------------------------
Private Sub PerformUndo()
    If m_EditorSheet Is Nothing Then Exit Sub
    modUndoRedo.Undo m_EditorSheet
End Sub

Private Sub PerformRedo()
    If m_EditorSheet Is Nothing Then Exit Sub
    modUndoRedo.Redo m_EditorSheet
End Sub

' ---------------------------------------------------------------------------
' Toggle all code folds
' ---------------------------------------------------------------------------
Private Sub ToggleAllFolds()
    On Error Resume Next
    If m_EditorSheet Is Nothing Then Exit Sub
    m_EditorSheet.Outline.ShowLevels RowLevels:=8
End Sub

' ---------------------------------------------------------------------------
' Show sidebar (calls modMain)
' ---------------------------------------------------------------------------
Private Sub ShowSidebar()
    modMain.ToggleSidebar
End Sub

' ---------------------------------------------------------------------------
' File I/O helpers
' ---------------------------------------------------------------------------
Private Function ReadTextFile(ByVal sPath As String) As String
    On Error GoTo ErrHandler
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Try UTF-8 first via ADODB.Stream
    On Error Resume Next
    Dim adoStream As Object
    Set adoStream = CreateObject("ADODB.Stream")
    If Not adoStream Is Nothing Then
        adoStream.Type = 2  ' adTypeText
        adoStream.Charset = "UTF-8"
        adoStream.Open
        adoStream.LoadFromFile sPath
        ReadTextFile = adoStream.ReadText(-1)  ' adReadAll
        adoStream.Close
        Set adoStream = Nothing
        Exit Function
    End If
    On Error GoTo ErrHandler

    ' Fallback: native VBA
    Dim nFile As Integer
    nFile = FreeFile
    Open sPath For Input As #nFile
    ReadTextFile = Input$(LOF(nFile), nFile)
    Close #nFile
    Exit Function

ErrHandler:
    ReadTextFile = ""
End Function

Private Sub WriteTextFile(ByVal sPath As String, ByVal sContent As String)
    On Error GoTo ErrHandler

    ' Try UTF-8 via ADODB.Stream
    On Error Resume Next
    Dim adoStream As Object
    Set adoStream = CreateObject("ADODB.Stream")
    If Not adoStream Is Nothing Then
        adoStream.Type = 2
        adoStream.Charset = "UTF-8"
        adoStream.Open
        adoStream.WriteText sContent
        adoStream.SaveToFile sPath, 2  ' adSaveCreateOverWrite
        adoStream.Close
        Set adoStream = Nothing
        Exit Sub
    End If
    On Error GoTo ErrHandler

    ' Fallback
    Dim nFile As Integer
    nFile = FreeFile
    Open sPath For Output As #nFile
    Print #nFile, sContent
    Close #nFile
    Exit Sub

ErrHandler:
    MsgBox "Error writing file: " & Err.Description, vbExclamation
End Sub

' ---------------------------------------------------------------------------
' Get or create a worksheet by name
' ---------------------------------------------------------------------------
Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sName As String) As Worksheet
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = wb.Sheets(sName)
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = sName
    End If

    Set GetOrCreateSheet = ws
End Function

' ---------------------------------------------------------------------------
' Properties for external access
' ---------------------------------------------------------------------------
Public Property Get ActiveFilePath() As String
    ActiveFilePath = m_ActiveFilePath
End Property

Public Property Get OpenFileCount() As Long
    If m_OpenFiles Is Nothing Then Exit Property
    OpenFileCount = m_OpenFiles.Count
End Property

Public Property Get EditorSheet() As Worksheet
    Set EditorSheet = m_EditorSheet
End Property

Public Function GetOpenFiles() As Object
    Set GetOpenFiles = m_OpenFiles
End Function

' ---------------------------------------------------------------------------
' Close a file tab
' ---------------------------------------------------------------------------
Public Sub CloseFile(ByVal sFilePath As String)
    If Not m_OpenFiles.Exists(sFilePath) Then Exit Sub

    Dim state As clsEditorState
    Set state = m_OpenFiles(sFilePath)

    If state.IsDirty Then
        Dim ans As VbMsgBoxResult
        ans = MsgBox("Save changes to " & state.FileName & "?", _
                      vbYesNoCancel + vbQuestion, "Close File")
        If ans = vbCancel Then Exit Sub
        If ans = vbYes Then
            m_ActiveFilePath = sFilePath
            SaveActiveFile
        End If
    End If

    m_OpenFiles.Remove sFilePath

    ' Switch to another file or clear
    If m_OpenFiles.Count > 0 Then
        Dim vKey As Variant
        For Each vKey In m_OpenFiles.Keys
            SwitchToFile CStr(vKey)
            Exit For
        Next vKey
    Else
        m_ActiveFilePath = ""
        If Not m_EditorSheet Is Nothing Then
            m_EditorSheet.Range(m_EditorSheet.Cells(ROW_CODE_START, 1), _
                m_EditorSheet.Cells(ROW_CODE_START + 5000, COL_CODE + 5)).ClearContents
        End If
        RenderTabBar
    End If
End Sub

' ---------------------------------------------------------------------------
' Load content from a string (used by Copilot bridge to inject code)
' ---------------------------------------------------------------------------
Public Sub LoadFromString(ByVal sContent As String, Optional ByVal sVirtualName As String = "Untitled.bas")
    Dim state As New clsEditorState
    state.FilePath = sVirtualName
    state.LoadFromString sContent

    If m_OpenFiles.Exists(sVirtualName) Then
        m_OpenFiles.Remove sVirtualName
    End If
    m_OpenFiles.Add sVirtualName, state

    SwitchToFile sVirtualName
End Sub

' ---------------------------------------------------------------------------
' Get current editor content as string
' ---------------------------------------------------------------------------
Public Function GetActiveContent() As String
    If Len(m_ActiveFilePath) = 0 Then Exit Function
    SaveEditorToState
    If m_OpenFiles.Exists(m_ActiveFilePath) Then
        Dim state As clsEditorState
        Set state = m_OpenFiles(m_ActiveFilePath)
        GetActiveContent = state.ToSt
    End If
End Function
