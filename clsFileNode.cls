VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFileNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsFileNode
' Purpose:   Tree node for directory browser.
'===============================================================================
Option Explicit

Private m_Name As String
Private m_FullPath As String
Private m_IsFolder As Boolean
Private m_Depth As Long
Private m_Size As Long
Private m_DateModified As Date
Private m_Extension As String
Private m_IsExpanded As Boolean
Private m_Children As Collection

Private Sub Class_Initialize()
    Set m_Children = New Collection
    m_IsExpanded = False
    m_Depth = 0
End Sub

Public Property Get Name() As String: Name = m_Name: End Property
Public Property Let Name(ByVal v As String): m_Name = v: End Property

Public Property Get FullPath() As String: FullPath = m_FullPath: End Property
Public Property Let FullPath(ByVal v As String): m_FullPath = v: End Property

Public Property Get IsFolder() As Boolean: IsFolder = m_IsFolder: End Property
Public Property Let IsFolder(ByVal v As Boolean): m_IsFolder = v: End Property

Public Property Get Depth() As Long: Depth = m_Depth: End Property
Public Property Let Depth(ByVal v As Long): m_Depth = v: End Property

Public Property Get Size() As Long: Size = m_Size: End Property
Public Property Let Size(ByVal v As Long): m_Size = v: End Property

Public Property Get DateModified() As Date: DateModified = m_DateModified: End Property
Public Property Let DateModified(ByVal v As Date): m_DateModified = v: End Property

Public Property Get Extension() As String: Extension = m_Extension: End Property
Public Property Let Extension(ByVal v As String): m_Extension = v: End Property

Public Property Get IsExpanded() As Boolean: IsExpanded = m_IsExpanded: End Property
Public Property Let IsExpanded(ByVal v As Boolean): m_IsExpanded = v: End Property

Public Property Get Children() As Collection: Set Children = m_Children: End Property

Public Sub AddChild(ByVal node As clsFileNode)
    m_Children.Add node
End Sub

' Initialize from a FileSystemObject File or Folder
Public Sub InitFromFSO(ByVal fsoItem As Object, ByVal lDepth As Long)
    m_Name = fsoItem.Name
    m_FullPath = fsoItem.Path
    m_Depth = lDepth
    m_DateModified = fsoItem.DateLastModified

    If TypeName(fsoItem) = "Folder" Then
        m_IsFolder = True
        m_Size = 0
        m_Extension = ""
    Else
        m_IsFolder = False
        m_Size = fsoItem.Size
        Dim nDot As Long
        nDot = InStrRev(m_Name, ".")
        If nDot > 0 Then
            m_Extension = LCase$(Mid$(m_Name, nDot))
        Else
            m_Extension = ""
        End If
    End If
End Sub

' Display label with indentation and folder icon
Public Function DisplayLabel() As String
    Dim sIndent As String
    sIndent = Space$(m_Depth * 2)

    If m_IsFolder Then
        If m_IsExpanded Then
            DisplayLabel = sIndent & "[-] " & m_Name & "\"
        Else
            DisplayLabel = sIndent & "[+] " & m_Name & "\"
        End If
    Else
        DisplayLabel = sIndent & "    " & m_Name
    End If
End Function

' Format file size for display
Public Function FormatSize() As String
    If m_IsFolder Then
        FormatSize = "<DIR>"
    ElseIf m_Size < 1024 Then
        FormatSize = m_Size & " B"
    ElseIf m_Size < 1048576 Then
        FormatSize = Format$(m_Size / 1024, "#,##0.0") & " KB"
    Else
        FormatSize = Format$(m_Size / 1048576, "#,##0.0") & " MB"
    End If
End Function
