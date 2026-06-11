Attribute VB_Name = "modFileDiff"
'===============================================================================
' Module:    modFileDiff
' Purpose:   LCS-based line-level diff engine. Compares two text files and
'            renders a side-by-side color-coded diff on the "Diff" sheet.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modFileDiff"
Private Const DIFF_SHEET As String = "Diff"

' Colors
Private Const CLR_ADDED As Long = 13434828     ' RGB(204, 255, 204) - light green
Private Const CLR_DELETED As Long = 13421823   ' RGB(255, 200, 200) - light red
Private Const CLR_MODIFIED As Long = 10092543  ' RGB(255, 255, 200) - light yellow
Private Const CLR_UNCHANGED As Long = 16777215 ' RGB(255, 255, 255) - white
Private Const CLR_HEADER As Long = 14277081    ' RGB(41, 128, 185) - blue

' ---------------------------------------------------------------------------
' Public: Compare two files and render diff
' ---------------------------------------------------------------------------
Public Sub DiffFiles(ByVal sPathA As String, ByVal sPathB As String, _
                      ByVal wb As Workbook)
    On Error GoTo ErrHandler

    ' Read files
    Dim linesA() As String
    Dim linesB() As String
    linesA = ReadFileLines(sPathA)
    linesB = ReadFileLines(sPathB)

    ' Compute LCS
    Dim lcs() As Long
    lcs = ComputeLCSTable(linesA, linesB)

    ' Build diff operations from LCS backtrack
    Dim ops As Collection
    Set ops = BacktrackLCS(linesA, linesB, lcs)

    ' Render to sheet
    RenderDiff ops, sPathA, sPathB, wb

    Exit Sub
ErrHandler:
    MsgBox "Diff error: " & Err.Description, vbExclamation, MODULE_NAME
End Sub

' ---------------------------------------------------------------------------
' Compute LCS dynamic programming table
' ---------------------------------------------------------------------------
Private Function ComputeLCSTable(ByRef linesA() As String, _
                                  ByRef linesB() As String) As Long()
    Dim m As Long, n As Long
    m = UBound(linesA) - LBound(linesA) + 1
    n = UBound(linesB) - LBound(linesB) + 1

    ' Cap at 2000 lines to prevent memory issues
    If m > 2000 Or n > 2000 Then
        MsgBox "Files too large for diff (max 2000 lines each)", vbExclamation
        Dim empty() As Long
        ReDim empty(0 To 0, 0 To 0)
        ComputeLCSTable = empty
        Exit Function
    End If

    Dim dp() As Long
    ReDim dp(0 To m, 0 To n)

    Dim i As Long, j As Long
    For i = 1 To m
        For j = 1 To n
            If linesA(LBound(linesA) + i - 1) = linesB(LBound(linesB) + j - 1) Then
                dp(i, j) = dp(i - 1, j - 1) + 1
            Else
                If dp(i - 1, j) >= dp(i, j - 1) Then
                    dp(i, j) = dp(i - 1, j)
                Else
                    dp(i, j) = dp(i, j - 1)
                End If
            End If
        Next j

        ' Yield every 100 rows
        If i Mod 100 = 0 Then DoEvents
    Next i

    ComputeLCSTable = dp
End Function

' ---------------------------------------------------------------------------
' Backtrack the LCS table to produce diff operations
' Returns Collection of Array(op, lineA, lineB, textA, textB)
' op: "=" (equal), "+" (added in B), "-" (deleted from A), "~" (modified)
' ---------------------------------------------------------------------------
Private Function BacktrackLCS(ByRef linesA() As String, _
                               ByRef linesB() As String, _
                               ByRef dp() As Long) As Collection
    Dim ops As New Collection
    Dim i As Long, j As Long
    i = UBound(dp, 1)
    j = UBound(dp, 2)

    ' Backtrack from bottom-right
    Dim tempOps As New Collection  ' Build in reverse, then reverse

    Do While i > 0 Or j > 0
        If i > 0 And j > 0 And _
           linesA(LBound(linesA) + i - 1) = linesB(LBound(linesB) + j - 1) Then
            ' Match
            tempOps.Add Array("=", i, j, _
                linesA(LBound(linesA) + i - 1), _
                linesB(LBound(linesB) + j - 1))
            i = i - 1
            j = j - 1
        ElseIf j > 0 And (i = 0 Or dp(i, j - 1) >= dp(i - 1, j)) Then
            ' Added in B
            tempOps.Add Array("+", 0, j, "", _
                linesB(LBound(linesB) + j - 1))
            j = j - 1
        ElseIf i > 0 Then
            ' Deleted from A
            tempOps.Add Array("-", i, 0, _
                linesA(LBound(linesA) + i - 1), "")
            i = i - 1
        Else
            Exit Do
        End If
    Loop

    ' Reverse the operations
    Dim k As Long
    For k = tempOps.Count To 1 Step -1
        ops.Add tempOps(k)
    Next k

    Set BacktrackLCS = ops
End Function

' ---------------------------------------------------------------------------
' Render diff to the Diff sheet
' ---------------------------------------------------------------------------
Private Sub RenderDiff(ByVal ops As Collection, ByVal sPathA As String, _
                        ByVal sPathB As String, ByVal wb As Workbook)
    Application.ScreenUpdating = False

    ' Get or create Diff sheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Sheets(DIFF_SHEET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Sheets.Add(After:=wb.Sheets(wb.Sheets.Count))
        ws.Name = DIFF_SHEET
    End If

    ws.Cells.Clear
    ws.Visible = xlSheetVisible

    ' Headers
    ws.Cells(1, 1).Value = "Line"
    ws.Cells(1, 2).Value = "File A: " & GetFileName(sPathA)
    ws.Cells(1, 3).Value = "Op"
    ws.Cells(1, 4).Value = "Line"
    ws.Cells(1, 5).Value = "File B: " & GetFileName(sPathB)

    With ws.Range("A1:E1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = CLR_HEADER
    End With

    ws.Columns(1).ColumnWidth = 6
    ws.Columns(2).ColumnWidth = 80
    ws.Columns(3).ColumnWidth = 3
    ws.Columns(4).ColumnWidth = 6
    ws.Columns(5).ColumnWidth = 80

    ' Set font
    ws.Range("A:E").Font.Name = "Consolas"
    ws.Range("A:E").Font.Size = 10
    ws.Range("A:E").NumberFormat = "@"

    ' Write diff lines
    Dim lRow As Long
    lRow = 2
    Dim v As Variant
    Dim op As Variant

    For Each v In ops
        op = v
        Dim sOp As String
        sOp = CStr(op(0))

        Dim rowColor As Long

        Select Case sOp
            Case "="
                ws.Cells(lRow, 1).Value = op(1)
                ws.Cells(lRow, 2).Value = op(3)
                ws.Cells(lRow, 3).Value = " "
                ws.Cells(lRow, 4).Value = op(2)
                ws.Cells(lRow, 5).Value = op(4)
                rowColor = CLR_UNCHANGED

            Case "-"
                ws.Cells(lRow, 1).Value = op(1)
                ws.Cells(lRow, 2).Value = op(3)
                ws.Cells(lRow, 3).Value = "-"
                ws.Cells(lRow, 3).Font.Color = RGB(200, 0, 0)
                ws.Cells(lRow, 4).Value = ""
                ws.Cells(lRow, 5).Value = ""
                rowColor = CLR_DELETED

            Case "+"
                ws.Cells(lRow, 1).Value = ""
                ws.Cells(lRow, 2).Value = ""
                ws.Cells(lRow, 3).Value = "+"
                ws.Cells(lRow, 3).Font.Color = RGB(0, 150, 0)
                ws.Cells(lRow, 4).Value = op(2)
                ws.Cells(lRow, 5).Value = op(4)
                rowColor = CLR_ADDED
        End Select

        ws.Range(ws.Cells(lRow, 1), ws.Cells(lRow, 5)).Interior.Color = rowColor
        lRow = lRow + 1

        If lRow Mod 100 = 0 Then DoEvents
    Next v

    ' Summary
    Dim nAdded As Long, nDeleted As Long, nEqual As Long
    For Each v In ops
        op = v
        Select Case CStr(op(0))
            Case "+": nAdded = nAdded + 1
            Case "-": nDeleted = nDeleted + 1
            Case "=": nEqual = nEqual + 1
        End Select
    Next v

    lRow = lRow + 1
    ws.Cells(lRow, 1).Value = "Summary:"
    ws.Cells(lRow, 2).Value = nEqual & " unchanged, " & nAdded & " added, " & nDeleted & " deleted"
    ws.Cells(lRow, 1).Font.Bold = True

    ws.Activate
    Application.ScreenUpdating = True
End Sub

' ---------------------------------------------------------------------------
' Public: Diff two files by letting user pick them
' ---------------------------------------------------------------------------
Public Sub DiffFileDialog(ByVal wb As Workbook)
    Dim sFileA As Variant
    sFileA = Application.GetOpenFilename("All Files (*.*),*.*", Title:="Select File A (original)")
    If sFileA = False Then Exit Sub

    Dim sFileB As Variant
    sFileB = Application.GetOpenFilename("All Files (*.*),*.*", Title:="Select File B (modified)")
    If sFileB = False Then Exit Sub

    DiffFiles CStr(sFileA), CStr(sFileB), wb
End Sub

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
Private Function ReadFileLines(ByVal sPath As String) As String()
    On Error GoTo ErrHandler
    Dim sContent As String

    ' Try ADODB.Stream for UTF-8
    On Error Resume Next
    Dim adoStream As Object
    Set adoStream = CreateObject("ADODB.Stream")
    If Not adoStream Is Nothing Then
        adoStream.Type = 2
        adoStream.Charset = "UTF-8"
        adoStream.Open
        adoStream.LoadFromFile sPath
        sContent = adoStream.ReadText(-1)
        adoStream.Close
        Set adoStream = Nothing
        GoTo ParseContent
    End If
    On Error GoTo ErrHandler

    ' Fallback
    Dim nFile As Integer
    nFile = FreeFile
    Open sPath For Input As #nFile
    sContent = Input$(LOF(nFile), nFile)
    Close #nFile

ParseContent:
    ' Normalize line endings
    sContent = Replace(sContent, vbCrLf, vbLf)
    sContent = Replace(sContent, vbCr, vbLf)

    If Len(sContent) = 0 Then
        Dim emptyArr(0 To 0) As String
        emptyArr(0) = ""
        ReadFileLines = emptyArr
    Else
        ReadFileLines = Split(sContent, vbLf)
    End If
    Exit Function

ErrHandler:
    Dim errArr(0 To 0) As String
    errArr(0) = "[Error reading file: " & Err.Description & "]"
    ReadFileLines = errArr
End Function

Private Function GetFileName(ByVal sPath As String) As String
    Dim n As Long
    n = InStrRev(sPath, "\")
    If n = 0 Then n = InStrRev(sPath, "/")
    If n > 0 Then
        GetFileName = Mid$(sPath, n + 1)
    Else
        GetFileName = sPath
    End If
End Function
