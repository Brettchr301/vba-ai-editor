VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsBlockStack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsBlockStack
' Purpose:   Stack data structure for matching VBA block constructs
'            (Sub/End Sub, If/End If, For/Next, etc.)
'===============================================================================
Option Explicit

Private Type BlockEntry
    BlockType As String    ' "SUB", "FUNCTION", "IF", "FOR", "DO", "WHILE", "WITH", "SELECT", "PROPERTY", "TYPE", "ENUM"
    Name As String         ' Procedure/type name (if applicable)
    Line As Long           ' Line number where block opened
    Column As Long         ' Column where block keyword starts
End Type

Private m_Stack() As BlockEntry
Private m_Count As Long
Private m_Capacity As Long

Private Sub Class_Initialize()
    m_Count = 0
    m_Capacity = 32
    ReDim m_Stack(0 To m_Capacity - 1)
End Sub

' Push a new block onto the stack
Public Sub Push(ByVal sBlockType As String, ByVal lLine As Long, _
                Optional ByVal sName As String = "", _
                Optional ByVal lColumn As Long = 1)
    If m_Count >= m_Capacity Then
        m_Capacity = m_Capacity * 2
        ReDim Preserve m_Stack(0 To m_Capacity - 1)
    End If

    With m_Stack(m_Count)
        .BlockType = UCase$(sBlockType)
        .Name = sName
        .Line = lLine
        .Column = lColumn
    End With
    m_Count = m_Count + 1
End Sub

' Pop the top block off the stack. Returns True if stack was non-empty.
Public Function Pop(ByRef sBlockType As String, ByRef lLine As Long, _
                    Optional ByRef sName As String = "") As Boolean
    If m_Count = 0 Then
        Pop = False
        Exit Function
    End If

    m_Count = m_Count - 1
    With m_Stack(m_Count)
        sBlockType = .BlockType
        lLine = .Line
        sName = .Name
    End With
    Pop = True
End Function

' Peek at the top block without removing it
Public Function Peek(ByRef sBlockType As String, ByRef lLine As Long, _
                     Optional ByRef sName As String = "") As Boolean
    If m_Count = 0 Then
        Peek = False
        Exit Function
    End If

    With m_Stack(m_Count - 1)
        sBlockType = .BlockType
        lLine = .Line
        sName = .Name
    End With
    Peek = True
End Function

' Get the block type at the top without full peek
Public Function PeekType() As String
    If m_Count = 0 Then
        PeekType = ""
    Else
        PeekType = m_Stack(m_Count - 1).BlockType
    End If
End Function

Public Property Get Count() As Long
    Count = m_Count
End Property

Public Property Get IsEmpty() As Boolean
    IsEmpty = (m_Count = 0)
End Property

' Get all unclosed blocks as a collection of strings for error reporting
Public Function GetUnclosedBlocks() As Collection
    Dim col As New Collection
    Dim i As Long
    For i = 0 To m_Count - 1
        With m_Stack(i)
            Dim sDesc As String
            If Len(.Name) > 0 Then
                sDesc = .BlockType & " '" & .Name & "' at line " & .Line
            Else
                sDesc = .BlockType & " at line " & .Line
            End If
            col.Add Array(.BlockType, .Line, .Name, sDesc)
        End With
    Next i
    Set GetUnclosedBlocks = col
End Function

Public Sub Clear()
    m_Count = 0
End Sub
