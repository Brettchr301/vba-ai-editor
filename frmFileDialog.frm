VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFileDialog
   Caption         =   "File Operation"
   ClientHeight    =   2400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4200
   OleObjectBlob   =   "frmFileDialog.frx":0000
   StartUpPosition =   1   'CenterOwner
End
Attribute VB_Name = "frmFileDialog"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'===============================================================================
' Form:      frmFileDialog
' Purpose:   Simple modal dialog for file rename, new file, and confirm delete.
'===============================================================================
Option Explicit

Private m_Result As String
Private m_Cancelled As Boolean

' Controls (created at runtime)
Private m_lblPrompt As MSForms.Label
Private m_txtInput As MSForms.TextBox
Private m_btnOK As MSForms.CommandButton
Private m_btnCancel As MSForms.CommandButton

Private Sub UserForm_Initialize()
    m_Cancelled = True
    Me.Width = 350
    Me.Height = 160

    ' Create controls
    Set m_lblPrompt = Me.Controls.Add("Forms.Label.1", "lblPrompt")
    With m_lblPrompt
        .Left = 10: .Top = 10: .Width = 320: .Height = 20
        .Caption = "Enter name:"
    End With

    Set m_txtInput = Me.Controls.Add("Forms.TextBox.1", "txtInput")
    With m_txtInput
        .Left = 10: .Top = 35: .Width = 320: .Height = 22
        .Font.Name = "Consolas"
        .Font.Size = 10
    End With

    Set m_btnOK = Me.Controls.Add("Forms.CommandButton.1", "btnOK")
    With m_btnOK
        .Left = 140: .Top = 70: .Width = 90: .Height = 28
        .Caption = "OK"
        .Default = True
    End With

    Set m_btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel")
    With m_btnCancel
        .Left = 240: .Top = 70: .Width = 90: .Height = 28
        .Caption = "Cancel"
        .Cancel = True
    End With
End Sub

' ---------------------------------------------------------------------------
' Show dialog with custom prompt and default value
' ---------------------------------------------------------------------------
Public Function ShowPrompt(ByVal sCaption As String, ByVal sPrompt As String, _
                            Optional ByVal sDefault As String = "") As String
    Me.Caption = sCaption
    m_lblPrompt.Caption = sPrompt
    m_txtInput.Value = sDefault
    m_Cancelled = True

    Me.Show vbModal

    If m_Cancelled Then
        ShowPrompt = ""
    Else
        ShowPrompt = m_Result
    End If
End Function

Private Sub btnOK_Click()
    m_Result = m_txtInput.Value
    m_Cancelled = False
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    m_Cancelled = True
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then  ' User clicked X
        m_Cancelled = True
        Cancel = True
        Me.Hide
    End If
End Sub
