VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'===============================================================================
' ThisWorkbook code-behind for VBA AI Editor add-in
' Handles auto-start and sheet event routing
'===============================================================================
Option Explicit

Private Sub Workbook_Open()
    ' Auto-start the editor when the add-in loads
    ' Delay slightly to let Excel finish initializing
    Application.OnTime Now + TimeValue("00:00:02"), "modMain.StartVBAIEditor"
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    ' Clean shutdown
    On Error Resume Next
    modMain.StopVBAIEditor
End Sub

Private Sub Workbook_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Sh.Name = "Editor" Then
        modMain.HandleEditorSelectionChange Target
    End If
End Sub

Private Sub Workbook_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    If Sh.Name = "Editor" Then
        modMain.HandleEditorChange Target
    End If
End Sub

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    On Error Resume Next
    If Sh.Name = "Files" Then
        Cancel = True
        modMain.HandleFilesDoubleClick Target
    End If
End Sub
