VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsUndoAction"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'===============================================================================
' Class:     clsUndoAction
' Purpose:   Represents a single undo-able edit action.
'===============================================================================
Option Explicit

Private m_CellAddress As String
Private m_OldValue As String
Private m_NewValue As String
Private m_Timestamp As Date
Private m_SheetName As String

Public Property Get CellAddress() As String: CellAddress = m_CellAddress: End Property
Public Property Let CellAddress(ByVal v As String): m_CellAddress = v: End Property

Public Property Get OldValue() As String: OldValue = m_OldValue: End Property
Public Property Let OldValue(ByVal v As String): m_OldValue = v: End Property

Public Property Get NewValue() As String: NewValue = m_NewValue: End Property
Public Property Let NewValue(ByVal v As String): m_NewValue = v: End Property

Public Property Get Timestamp() As Date: Timestamp = m_Timestamp: End Property
Public Property Let Timestamp(ByVal v As Date): m_Timestamp = v: End Property

Public Property Get SheetName() As String: SheetName = m_SheetName: End Property
Public Property Let SheetName(ByVal v As String): m_SheetName = v: End Property

Public Sub Init(ByVal sAddr As String, ByVal sOld As String, ByVal sNew As String, _
                Optional ByVal sSheet As String = "")
    m_CellAddress = sAddr
    m_OldValue = sOld
    m_NewValue = sNew
    m_Timestamp = Now
    m_SheetName = sSheet
End Sub
