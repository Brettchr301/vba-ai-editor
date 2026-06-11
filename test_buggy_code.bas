Attribute VB_Name = "TestBuggy"
' =============================================================================
' TEST FILE: Contains intentional bugs for parser validation
' Each section tests a specific rule category
' =============================================================================

Option Explicit

' --- BLK: Block matching errors ---
Sub MissingEndSub()
    Dim x As Long
    x = 1
    ' No End Sub!

Sub OrphanedEnd()
    If True Then
        x = 1
    ' Missing End If
End Sub

Function MismatchedBlocks() As Long
    For i = 1 To 10
        Do While True
    Next i
    Loop
End Function

' --- PAR: Parentheses/string errors ---
Sub BadParens()
    Dim x As Long
    x = ((1 + 2) * 3
    Dim s As String
    s = "unterminated string
End Sub

' --- VAR: Variable rules ---
Sub VarIssues()
    Dim a
    Dim b, c As Long
    Static d
    Dim unused As String
    unused = "hello"
End Sub

' --- SYN001: As with no type ---
Sub MissingType()
    Dim x As
End Sub

' --- SYN003: = Nothing instead of Is Nothing ---
Sub BadNothingCheck()
    Dim ws As Worksheet
    If ws = Nothing Then
        MsgBox "bad"
    End If
End Sub

' --- RUN002: Missing Set ---
Sub MissingSet()
    Dim ws As Worksheet
    ws = ThisWorkbook.Sheets(1)

    Dim dict As Object
    dict = CreateObject("Scripting.Dictionary")

    Dim col As Collection
    col = New Collection

    Dim rng As Range
    rng = Nothing
End Sub

' --- RUN003: Set on value type ---
Sub SetOnValue()
    Dim x As Long
    Set x = 5
    Set x = "hello"
End Sub

' --- RUN001: Division by zero ---
Sub DivByZero()
    Dim x As Long
    x = 10 / 0
    x = 100 \ 0
End Sub

' --- RUN007: Integer overflow ---
Sub IntOverflow()
    Dim i As Integer
    For i = 1 To 50000
        Debug.Print i
    Next i
End Sub

' --- RUN010: ScreenUpdating not restored ---
Sub NoScreenRestore()
    Application.ScreenUpdating = False
    Dim i As Long
    For i = 1 To 100
        Cells(i, 1).Value = i
    Next i
    ' Forgot to set ScreenUpdating = True!
End Sub

' --- RUN011: Hardcoded paths ---
Sub HardcodedPaths()
    Dim f As String
    f = "C:\Users\example\Documents\data.txt"
    Open "\\server\share\file.csv" For Input As #1
    Close #1
End Sub

' --- RUN012: Worksheet_Change without EnableEvents ---
Private Sub Worksheet_Change(ByVal Target As Range)
    Target.Offset(0, 1).Value = Now
End Sub

' --- LOOP003: Step 0 ---
Sub InfiniteLoop()
    Dim i As Long
    For i = 1 To 10 Step 0
        Debug.Print i
    Next i
End Sub

' --- LOOP002: While True ---
Sub WhileTrueLoop()
    While True
        DoEvents
    Wend
End Sub

' --- CMP001: Wrong Exit type ---
Function WrongExit() As Long
    Exit Sub
End Function

Sub WrongExit2()
    Exit Function
End Sub

' --- CMP002: Reserved word as variable ---
Sub ReservedWordVar()
    Dim String As Long
    Dim Next As String
End Sub

' --- CMP004: Line too long ---
Sub LongLine()
    Dim x As String: x = "aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa"
End Sub

' --- CMP006: Duplicate procedure ---
Sub DuplicateProc()
    Debug.Print "first"
End Sub

Sub DuplicateProc()
    Debug.Print "second"
End Sub

' --- CMP008: Optional + ParamArray conflict ---
Sub BadParams(Optional x As Long = 1, ParamArray args() As Variant)
    Debug.Print x
End Sub

' --- CMP007: Line continuation without space ---
Sub BadContinuation()
    Dim x As Long: x =_
        1 + 2
End Sub

' --- CMP009: #If without #End If ---
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
