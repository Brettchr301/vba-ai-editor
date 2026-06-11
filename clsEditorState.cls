VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsEditorState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsEditorState
' Purpose:   Holds the current editor session state for one open file.
'===============================================================================
Option Explicit

Private m_FilePath As String
Private m_FileName As String
Private m_FileType As String       ' "bas", "cls", "py", "js", etc.
Private m_IsDirty As Boolean
Private m_CursorRow As Long
Private m_CursorCol As Long
Private m_ScrollTopRow As Long
Private m_Lines() As String
Private m_LineCount As Long
Private m_IsVBA As Boolean

Private Sub Class_Initialize()
    m_IsDirty = False
    m_CursorRow = 1
    m_CursorCol = 1
    m_ScrollTopRow = 1
    m_LineCount = 0
    m_IsVBA = False
    ReDim m_Lines(0 To 0)
End Sub

Public Property Get FilePath() As String: FilePath = m_FilePath: End Property
Public Property Let FilePath(ByVal v As String)
    m_FilePath = v
    ' Extract filename and type
    Dim nSlash As Long
    nSlash = InStrRev(v, "\")
    If nSlash = 0 Then nSlash = InStrRev(v, "/")
    If nSlash > 0 Then
        m_FileName = Mid$(v, nSlash + 1)
    Else
        m_FileName = v
    End If
    Dim nDot As Long
    nDot = InStrRev(m_FileName, ".")
    If nDot > 0 Then
        m_FileType = LCase$(Mid$(m_FileName, nDot + 1))
    Else
        m_FileType = ""
    End If
    m_IsVBA = (m_FileType = "bas" Or m_FileType = "cls" Or m_FileType = "frm")
End Property

Public Property Get FileName() As String: FileName = m_FileName: End Property
Public Property Get FileType() As String: FileType = m_FileType: End Property
Public Property Get IsVBA() As Boolean: IsVBA = m_IsVBA: End Property

Public Property Get IsDirty() As Boolean: IsDirty = m_IsDirty: End Property
Public Property Let IsDirty(ByVal v As Boolean): m_IsDirty = v: End Property

Public Property Get CursorRow() As Long: CursorRow = m_CursorRow: End Property
Public Property Let CursorRow(ByVal v As Long): m_CursorRow = v: End Property

Public Property Get CursorCol() As Long: CursorCol = m_CursorCol: End Property
Public Property Let CursorCol(ByVal v As Long): m_CursorCol = v: End Property

Public Property Get ScrollTopRow() As Long: ScrollTopRow = m_ScrollTopRow: End Property
Public Property Let ScrollTopRow(ByVal v As Long): m_ScrollTopRow = v: End Property

Public Property Get LineCount() As Long: LineCount = m_LineCount: End Property

' Store all lines from editor
Public Sub SetLines(ByRef vLines() As String)
    m_Lines = vLines
    m_LineCount = UBound(vLines) - LBound(vLines) + 1
End Sub

' Retrieve stored lines
Public Function GetLines() As String()
    GetLines = m_Lines
End Function

' Get a single line (1-based)
Public Function GetLine(ByVal lLineNum As Long) As String
    If lLineNum >= 1 And lLineNum <= m_LineCount Then
        GetLine = m_Lines(LBound(m_Lines) + lLineNum - 1)
    Else
        GetLine = ""
    End If
End Function

' Set a single line (1-based)
Public Sub SetLine(ByVal lLineNum As Long, ByVal sText As String)
    If lLineNum >= 1 And lLineNum <= m_LineCount Then
        m_Lines(LBound(m_Lines) + lLineNum - 1) = sText
        m_IsDirty = True
    End If
End Sub

' Load content from a string (split by vbCrLf)
Public Sub LoadFromString(ByVal sContent As String)
    If Len(sContent) = 0 Then
        ReDim m_Lines(0 To 0)
        m_Lines(0) = ""
        m_LineCount = 1
    Else
        ' Normalize line endings
        sContent = Replace(sContent, vbCrLf, vbLf)
        sContent = Replace(sContent, vbCr, vbLf)
        m_Lines = Split(sContent, vbLf)
        m_LineCount = UBound(m_Lines) - LBound(m_Lines) + 1
    End If
    m_IsDirty = False
    m_CursorRow = 1
    m_CursorCol = 1
    m_ScrollTopRow = 1
End Sub

' Export content as string
Public Function ToSt() As String
    If m_LineCount = 0 Then
        ToSt = ""
    Else
        ToSt = Join(m_Lines, vbCrLf)
    End If
End Function

' Tab display label (shows dirty indicator)
Public Function TabLabel() As String
    If m_IsDirty Then
        TabLabel = m_FileName & " *"
    Else
        TabLabel = m_FileName
    End If
End Function
