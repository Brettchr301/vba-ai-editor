VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsParserError"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsParserError
' Purpose:   Represents a single parser/lint finding.
'===============================================================================
Option Explicit

Public Enum eSeverity
    sevError = 1
    sevWarning = 2
    sevInfo = 3
End Enum

Private m_Line As Long
Private m_Column As Long
Private m_Severity As eSeverity
Private m_RuleCode As String
Private m_Message As String
Private m_Suggestion As String
Private m_SourceLine As String

Public Property Get Line() As Long: Line = m_Line: End Property
Public Property Let Line(ByVal v As Long): m_Line = v: End Property

Public Property Get Column() As Long: Column = m_Column: End Property
Public Property Let Column(ByVal v As Long): m_Column = v: End Property

Public Property Get Severity() As eSeverity: Severity = m_Severity: End Property
Public Property Let Severity(ByVal v As eSeverity): m_Severity = v: End Property

Public Property Get RuleCode() As String: RuleCode = m_RuleCode: End Property
Public Property Let RuleCode(ByVal v As String): m_RuleCode = v: End Property

Public Property Get Message() As String: Message = m_Message: End Property
Public Property Let Message(ByVal v As String): m_Message = v: End Property

Public Property Get Suggestion() As String: Suggestion = m_Suggestion: End Property
Public Property Let Suggestion(ByVal v As String): m_Suggestion = v: End Property

Public Property Get SourceLine() As String: SourceLine = m_SourceLine: End Property
Public Property Let SourceLine(ByVal v As String): m_SourceLine = v: End Property

Public Property Get SeverityText() As String
    Select Case m_Severity
        Case sevError:   SeverityText = "ERROR"
        Case sevWarning: SeverityText = "WARNING"
        Case sevInfo:    SeverityText = "INFO"
        Case Else:       SeverityText = "UNKNOWN"
    End Select
End Property

' Factory-style init
Public Sub Init(ByVal lLine As Long, ByVal lCol As Long, ByVal eSev As eSeverity, _
                ByVal sRule As String, ByVal sMsg As String, _
                Optional ByVal sSuggestion As String = "", _
                Optional ByVal sSrcLine As String = "")
    m_Line = lLine
    m_Column = lCol
    m_Severity = eSev
    m_RuleCode = sRule
    m_Message = sMsg
    m_Suggestion = sSuggestion
    m_SourceLine = sSrcLine
End Sub
