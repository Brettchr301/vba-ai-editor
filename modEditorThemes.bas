Attribute VB_Name = "modEditorThemes"
'===============================================================================
' Module:    modEditorThemes
' Purpose:   Color/font definitions for syntax highlighting in the editor.
'===============================================================================
Option Explicit

' ---------------------------------------------------------------------------
' Color constants (RGB packed as Long for VBA)
' ---------------------------------------------------------------------------
Public Const CLR_KEYWORD As Long = 11468800     ' RGB(0, 0, 175) - dark blue
Public Const CLR_STRING As Long = 32768         ' RGB(0, 128, 0) - green
Public Const CLR_COMMENT As Long = 8421504      ' RGB(128, 128, 128) - gray
Public Const CLR_NUMERIC As Long = 8388736      ' RGB(128, 0, 128) - purple
Public Const CLR_OPERATOR As Long = 0           ' RGB(0, 0, 0) - black
Public Const CLR_IDENTIFIER As Long = 0         ' RGB(0, 0, 0) - black
Public Const CLR_PUNCTUATION As Long = 4210752  ' RGB(64, 64, 64) - dark gray

' Editor area colors
Public Const CLR_LINE_NUM_BG As Long = 15790320   ' RGB(240, 240, 240) - light gray
Public Const CLR_LINE_NUM_FG As Long = 10066329   ' RGB(153, 153, 153) - medium gray
Public Const CLR_GUTTER_ERROR As Long = 255        ' RGB(255, 0, 0) - red
Public Const CLR_GUTTER_WARN As Long = 65535       ' RGB(255, 255, 0) - yellow
Public Const CLR_GUTTER_INFO As Long = 16776960    ' RGB(0, 255, 255) - cyan
Public Const CLR_ACTIVE_LINE As Long = 15794160    ' RGB(240, 240, 255) - very light blue
Public Const CLR_TAB_ACTIVE As Long = 14120960     ' RGB(0, 120, 215) - blue accent
Public Const CLR_TAB_INACTIVE As Long = 14935011   ' RGB(227, 227, 227) - light gray
Public Const CLR_TAB_ACTIVE_FG As Long = 16777215  ' RGB(255, 255, 255) - white
Public Const CLR_TAB_INACTIVE_FG As Long = 4210752 ' RGB(64, 64, 64) - dark gray

' Compiler output colors
Public Const CLR_ERROR_ROW As Long = 13421823    ' RGB(255, 200, 200) light red
Public Const CLR_WARN_ROW As Long = 10092543     ' RGB(255, 255, 200) light yellow
Public Const CLR_INFO_ROW As Long = 16772045     ' RGB(200, 230, 255) light blue

' ---------------------------------------------------------------------------
' Font settings
' ---------------------------------------------------------------------------
Public Const EDITOR_FONT_NAME As String = "Consolas"
Public Const EDITOR_FONT_SIZE As Single = 10
Public Const EDITOR_FONT_NAME_FALLBACK As String = "Courier New"

' ---------------------------------------------------------------------------
' Column layout constants
' ---------------------------------------------------------------------------
Public Const COL_LINE_NUM As Long = 1    ' Column A
Public Const COL_GUTTER As Long = 2      ' Column B
Public Const COL_CODE As Long = 3        ' Column C

Public Const ROW_TOOLBAR As Long = 1
Public Const ROW_TABS As Long = 2
Public Const ROW_HEADER As Long = 3
Public Const ROW_CODE_START As Long = 4

' Column widths
Public Const WIDTH_LINE_NUM As Double = 5
Public Const WIDTH_GUTTER As Double = 3
Public Const WIDTH_CODE As Double = 120

' ---------------------------------------------------------------------------
' Get color for a token type
' ---------------------------------------------------------------------------
Public Function GetTokenColor(ByVal eType As eTokenType) As Long
    Select Case eType
        Case tkKeyword:     GetTokenColor = CLR_KEYWORD
        Case tkStringLit:   GetTokenColor = CLR_STRING
        Case tkComment:     GetTokenColor = CLR_COMMENT
        Case tkLiteral:     GetTokenColor = CLR_NUMERIC
        Case tkOperator:    GetTokenColor = CLR_OPERATOR
        Case tkIdentifier:  GetTokenColor = CLR_IDENTIFIER
        Case tkPunctuation: GetTokenColor = CLR_PUNCTUATION
        Case Else:          GetTokenColor = CLR_IDENTIFIER
    End Select
End Function

' ---------------------------------------------------------------------------
' Is token type bolded?
' ---------------------------------------------------------------------------
Public Function IsTokenBold(ByVal eType As eTokenType) As Boolean
    IsTokenBold = (eType = tkKeyword)
End Function

' ---------------------------------------------------------------------------
' Is token type italic?
' ---------------------------------------------------------------------------
Public Function IsTokenItalic(ByVal eType As eTokenType) As Boolean
    IsTokenItalic = (eType = tkComment)
End Function
