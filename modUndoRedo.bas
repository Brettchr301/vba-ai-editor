Attribute VB_Name = "modUndoRedo"
'===============================================================================
' Module:    modUndoRedo
' Purpose:   In-memory undo/redo stack for the worksheet-based code editor.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modUndoRedo"
Private Const MAX_UNDO_DEPTH As Long = 100

Private m_UndoStack As Collection
Private m_RedoStack As Collection
Private m_PendingOldValue As String
Private m_PendingAddress As String
Private m_IsUndoing As Boolean  ' Flag to prevent recording during undo/redo

' ---------------------------------------------------------------------------
' Initialize stacks (call from modMain init)
' ---------------------------------------------------------------------------
Public Sub InitUndoRedo()
    Set m_UndoStack = New Collection
    Set m_RedoStack = New Collection
    m_IsUndoing = False
End Sub

' ---------------------------------------------------------------------------
' Record the current cell value BEFORE editing (call from SelectionChange)
' ---------------------------------------------------------------------------
Public Sub SnapshotBeforeEdit(ByVal sAddress As String, ByVal sValue As String)
    If m_IsUndoing Then Exit Sub
    m_PendingAddress = sAddress
    m_PendingOldValue = sValue
End Sub

' ---------------------------------------------------------------------------
' Record the completed edit (call from Worksheet_Change)
' ---------------------------------------------------------------------------
Public Sub RecordEdit(ByVal sAddress As String, ByVal sNewValue As String)
    If m_IsUndoing Then Exit Sub
    If m_UndoStack Is Nothing Then InitUndoRedo

    ' Only record if address matches and value actually changed
    If sAddress = m_PendingAddress And sNewValue <> m_PendingOldValue Then
        Dim action As New clsUndoAction
        action.Init sAddress, m_PendingOldValue, sNewValue

        m_UndoStack.Add action

        ' Trim stack if too large
        Do While m_UndoStack.Count > MAX_UNDO_DEPTH
            m_UndoStack.Remove 1
        Loop

        ' Clear redo stack (new edit branch)
        Set m_RedoStack = New Collection
    End If
End Sub

' ---------------------------------------------------------------------------
' Undo the last action
' ---------------------------------------------------------------------------
Public Function Undo(ByVal ws As Object) As Boolean
    On Error GoTo ErrHandler
    If m_UndoStack Is Nothing Then Exit Function
    If m_UndoStack.Count = 0 Then Exit Function

    m_IsUndoing = True

    Dim action As clsUndoAction
    Set action = m_UndoStack(m_UndoStack.Count)
    m_UndoStack.Remove m_UndoStack.Count

    ' Apply the old value
    ws.Range(action.CellAddress).Value = action.OldValue

    ' Push to redo stack
    m_RedoStack.Add action

    m_IsUndoing = False
    Undo = True
    Exit Function

ErrHandler:
    m_IsUndoing = False
End Function

' ---------------------------------------------------------------------------
' Redo the last undone action
' ---------------------------------------------------------------------------
Public Function Redo(ByVal ws As Object) As Boolean
    On Error GoTo ErrHandler
    If m_RedoStack Is Nothing Then Exit Function
    If m_RedoStack.Count = 0 Then Exit Function

    m_IsUndoing = True

    Dim action As clsUndoAction
    Set action = m_RedoStack(m_RedoStack.Count)
    m_RedoStack.Remove m_RedoStack.Count

    ' Apply the new value
    ws.Range(action.CellAddress).Value = action.NewValue

    ' Push back to undo stack
    m_UndoStack.Add action

    m_IsUndoing = False
    Redo = True
    Exit Function

ErrHandler:
    m_IsUndoing = False
End Function

' ---------------------------------------------------------------------------
' Properties
' ---------------------------------------------------------------------------
Public Property Get CanUndo() As Boolean
    If m_UndoStack Is Nothing Then Exit Property
    CanUndo = (m_UndoStack.Count > 0)
End Property

Public Property Get CanRedo() As Boolean
    If m_RedoStack Is Nothing Then Exit Property
    CanRedo = (m_RedoStack.Count > 0)
End Property

Public Property Get UndoCount() As Long
    If m_UndoStack Is Nothing Then Exit Property
    UndoCount = m_UndoStack.Count
End Property

Public Property Get RedoCount() As Long
    If m_RedoStack Is Nothing Then Exit Property
    RedoCount = m_RedoStack.Count
End Property

Public Property Get IsPerformingUndoRedo() As Boolean
    IsPerformingUndoRedo = m_IsUndoing
End Property

' ---------------------------------------------------------------------------
' Clear all history
' ---------------------------------------------------------------------------
Public Sub ClearHistory()
    Set m_UndoStack = New Collection
    Set m_RedoStack = New Collection
End Sub
