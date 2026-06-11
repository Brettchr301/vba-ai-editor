VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsToken"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsToken
' Purpose:   Represents a single lexer token from VBA source code.
'===============================================================================
Option Explicit

' Token type constants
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
    tkWhitespace = 10
End Enum

Private m_TokenType As eTokenType
Private m_Value As String
Private m_Line As Long
Private m_Column As Long

Public Property Get TokenType() As eTokenType
    TokenType = m_TokenType
End Property

Public Property Let TokenType(ByVal v As eTokenType)
    m_TokenType = v
End Property

Public Property Get Value() As String
    Value = m_Value
End Property

Public Property Let Value(ByVal v As String)
    m_Value = v
End Property

Public Property Get Line() As Long
    Line = m_Line
End Property

Public Property Let Line(ByVal v As Long)
    m_Line = v
End Property

Public Property Get Column() As Long
    Column = m_Column
End Property

Public Property Let Column(ByVal v As Long)
    m_Column = v
End Property

' Convenience: upper-case value for keyword comparison
Public Property Get UpperValue() As String
    UpperValue = UCase$(m_Value)
End Property

' Readable description for debugging
Public Function ToString() As String
    Dim sType As String
    Select Case m_TokenType
        Case tkKeyword:     sType = "KW"
        Case tkIdentifier:  sType = "ID"
        Case tkOperator:    sType = "OP"
        Case tkLiteral:     sType = "LIT"
        Case tkStringLit:   sType = "STR"
        Case tkComment:     sType = "CMT"
        Case tkPunctuation: sType = "PUN"
        Case tkLineContin:  sType = "LC"
        Case tkNewline:     sType = "NL"
        Case tkWhitespace:  sType = "WS"
        Case Else:          sType = "??"
    End Select
    ToString = sType & ":" & m_Value & " [L" & m_Line & ":C" & m_Column & "]"
End Function
