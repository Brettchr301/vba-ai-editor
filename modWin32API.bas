Attribute VB_Name = "modWin32API"
'===============================================================================
' Module:    modWin32API
' Purpose:   Centralized Win32 API declarations for VBA AI Editor.
'            All Declare Function statements live here. 32/64-bit compatible.
'===============================================================================
Option Explicit

' ---------------------------------------------------------------------------
' Window Finding & Focus
' ---------------------------------------------------------------------------
#If VBA7 Then
    Public Declare PtrSafe Function FindWindowA Lib "user32" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Public Declare PtrSafe Function FindWindowExA Lib "user32" _
        (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, _
         ByVal lpszClass As String, ByVal lpszWindow As String) As LongPtr
    Public Declare PtrSafe Function SetForegroundWindow Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Public Declare PtrSafe Function GetWindowTextA Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal lpString As String, ByVal nMaxCount As Long) As Long
    Public Declare PtrSafe Function GetWindowTextLengthA Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function GetClassNameA Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Public Declare PtrSafe Function EnumChildWindows Lib "user32" _
        (ByVal hWndParent As LongPtr, ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
    Public Declare PtrSafe Function EnumWindows Lib "user32" _
        (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
    Public Declare PtrSafe Function IsWindowVisible Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function GetParent Lib "user32" _
        (ByVal hWnd As LongPtr) As LongPtr

    ' Window Positioning
    Public Declare PtrSafe Function GetWindowRect Lib "user32" _
        (ByVal hWnd As LongPtr, lpRect As RECT_TYPE) As Long
    Public Declare PtrSafe Function MoveWindow Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal X As Long, ByVal Y As Long, _
         ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
    Public Declare PtrSafe Function SetWindowPos Lib "user32" _
        (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
         ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, _
         ByVal wFlags As Long) As Long
    Public Declare PtrSafe Function GetSystemMetrics Lib "user32" _
        (ByVal nIndex As Long) As Long

    ' Keyboard State
    Public Declare PtrSafe Function GetAsyncKeyState Lib "user32" _
        (ByVal vKey As Long) As Integer

    ' Timing
    Public Declare PtrSafe Sub Sleep Lib "kernel32" _
        (ByVal dwMilliseconds As Long)
    Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long

    ' Clipboard (low-level)
    Public Declare PtrSafe Function OpenClipboard Lib "user32" _
        (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
    Public Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
    Public Declare PtrSafe Function GetClipboardData Lib "user32" _
        (ByVal wFormat As Long) As LongPtr
    Public Declare PtrSafe Function SetClipboardData Lib "user32" _
        (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
    Public Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" _
        (ByVal wFormat As Long) As Long
    Public Declare PtrSafe Function GlobalLock Lib "kernel32" _
        (ByVal hMem As LongPtr) As LongPtr
    Public Declare PtrSafe Function GlobalUnlock Lib "kernel32" _
        (ByVal hMem As LongPtr) As Long
    Public Declare PtrSafe Function GlobalAlloc Lib "kernel32" _
        (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
    Public Declare PtrSafe Function GlobalFree Lib "kernel32" _
        (ByVal hMem As LongPtr) As LongPtr
    Public Declare PtrSafe Function GlobalSize Lib "kernel32" _
        (ByVal hMem As LongPtr) As LongPtr
    Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
    Public Declare PtrSafe Function lstrlenA Lib "kernel32" _
        (ByVal lpString As LongPtr) As Long
#Else
    Public Declare Function FindWindowA Lib "user32" _
        (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Public Declare Function FindWindowExA Lib "user32" _
        (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, _
         ByVal lpszClass As String, ByVal lpszWindow As String) As Long
    Public Declare Function SetForegroundWindow Lib "user32" _
        (ByVal hWnd As Long) As Long
    Public Declare Function GetForegroundWindow Lib "user32" () As Long
    Public Declare Function GetWindowTextA Lib "user32" _
        (ByVal hWnd As Long, ByVal lpString As String, ByVal nMaxCount As Long) As Long
    Public Declare Function GetWindowTextLengthA Lib "user32" _
        (ByVal hWnd As Long) As Long
    Public Declare Function GetClassNameA Lib "user32" _
        (ByVal hWnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long
    Public Declare Function EnumChildWindows Lib "user32" _
        (ByVal hWndParent As Long, ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
    Public Declare Function EnumWindows Lib "user32" _
        (ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
    Public Declare Function IsWindowVisible Lib "user32" _
        (ByVal hWnd As Long) As Long
    Public Declare Function GetParent Lib "user32" _
        (ByVal hWnd As Long) As Long

    Public Declare Function GetWindowRect Lib "user32" _
        (ByVal hWnd As Long, lpRect As RECT_TYPE) As Long
    Public Declare Function MoveWindow Lib "user32" _
        (ByVal hWnd As Long, ByVal X As Long, ByVal Y As Long, _
         ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
    Public Declare Function SetWindowPos Lib "user32" _
        (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, _
         ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, _
         ByVal wFlags As Long) As Long
    Public Declare Function GetSystemMetrics Lib "user32" _
        (ByVal nIndex As Long) As Long

    Public Declare Function GetAsyncKeyState Lib "user32" _
        (ByVal vKey As Long) As Integer

    Public Declare Sub Sleep Lib "kernel32" _
        (ByVal dwMilliseconds As Long)
    Public Declare Function GetTickCount Lib "kernel32" () As Long

    Public Declare Function OpenClipboard Lib "user32" _
        (ByVal hWnd As Long) As Long
    Public Declare Function CloseClipboard Lib "user32" () As Long
    Public Declare Function EmptyClipboard Lib "user32" () As Long
    Public Declare Function GetClipboardData Lib "user32" _
        (ByVal wFormat As Long) As Long
    Public Declare Function SetClipboardData Lib "user32" _
        (ByVal wFormat As Long, ByVal hMem As Long) As Long
    Public Declare Function IsClipboardFormatAvailable Lib "user32" _
        (ByVal wFormat As Long) As Long
    Public Declare Function GlobalLock Lib "kernel32" _
        (ByVal hMem As Long) As Long
    Public Declare Function GlobalUnlock Lib "kernel32" _
        (ByVal hMem As Long) As Long
    Public Declare Function GlobalAlloc Lib "kernel32" _
        (ByVal wFlags As Long, ByVal dwBytes As Long) As Long
    Public Declare Function GlobalFree Lib "kernel32" _
        (ByVal hMem As Long) As Long
    Public Declare Function GlobalSize Lib "kernel32" _
        (ByVal hMem As Long) As Long
    Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
    Public Declare Function lstrlenA Lib "kernel32" _
        (ByVal lpString As Long) As Long
#End If

' ---------------------------------------------------------------------------
' Type Definitions
' ---------------------------------------------------------------------------
Public Type RECT_TYPE
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' ---------------------------------------------------------------------------
' Constants
' ---------------------------------------------------------------------------
Public Const CF_TEXT As Long = 1
Public Const CF_UNICODETEXT As Long = 13
Public Const GMEM_MOVEABLE As Long = &H2
Public Const GMEM_ZEROINIT As Long = &H40
Public Const GHND As Long = GMEM_MOVEABLE Or GMEM_ZEROINIT

Public Const HWND_TOPMOST As Long = -1
Public Const HWND_NOTOPMOST As Long = -2
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_SHOWWINDOW As Long = &H40

Public Const SM_CXSCREEN As Long = 0
Public Const SM_CYSCREEN As Long = 1

Public Const VK_ESCAPE As Long = &H1B

' ---------------------------------------------------------------------------
' Module-level state for EnumChildWindows callback
' ---------------------------------------------------------------------------
#If VBA7 Then
    Public g_FoundHwnd As LongPtr
#Else
    Public g_FoundHwnd As Long
#End If
Public g_SearchClassName As String
Public g_SearchPartialTitle As String

' ---------------------------------------------------------------------------
' Helper: Get window title text
' ---------------------------------------------------------------------------
#If VBA7 Then
Public Function GetWindowTitle(ByVal hWnd As LongPtr) As String
#Else
Public Function GetWindowTitle(ByVal hWnd As Long) As String
#End If
    Dim nLen As Long
    nLen = GetWindowTextLengthA(hWnd)
    If nLen > 0 Then
        Dim sBuf As String
        sBuf = Space$(nLen + 1)
        GetWindowTextA hWnd, sBuf, nLen + 1
        GetWindowTitle = Left$(sBuf, nLen)
    Else
        GetWindowTitle = ""
    End If
End Function

' ---------------------------------------------------------------------------
' Helper: Get window class name
' ---------------------------------------------------------------------------
#If VBA7 Then
Public Function GetWinClassName(ByVal hWnd As LongPtr) As String
#Else
Public Function GetWinClassName(ByVal hWnd As Long) As String
#End If
    Dim sBuf As String
    sBuf = Space$(256)
    Dim nLen As Long
    nLen = GetClassNameA(hWnd, sBuf, 256)
    If nLen > 0 Then
        GetWinClassName = Left$(sBuf, nLen)
    Else
        GetWinClassName = ""
    End If
End Function

' ---------------------------------------------------------------------------
' Helper: Check if user pressed Escape (for abort loops)
' ---------------------------------------------------------------------------
Public Function UserPressedEscape() As Boolean
    UserPressedEscape = (GetAsyncKeyState(VK_ESCAPE) And &H8000) <> 0
End Function

' ---------------------------------------------------------------------------
' Helper: Read text from clipboard using Win32
' ---------------------------------------------------------------------------
Public Function ClipboardGetText() As String
    Dim sResult As String
    sResult = ""

    If OpenClipboard(0&) <> 0 Then
        If IsClipboardFormatAvailable(CF_UNICODETEXT) <> 0 Then
            #If VBA7 Then
                Dim hMem As LongPtr
                Dim lpStr As LongPtr
            #Else
                Dim hMem As Long
                Dim lpStr As Long
            #End If
            hMem = GetClipboardData(CF_UNICODETEXT)
            If hMem <> 0 Then
                lpStr = GlobalLock(hMem)
                If lpStr <> 0 Then
                    Dim nSize As Long
                    nSize = CLng(GlobalSize(hMem))
                    If nSize > 0 Then
                        Dim bArr() As Byte
                        ReDim bArr(0 To nSize - 1)
                        CopyMemory VarPtr(bArr(0)), lpStr, CLng(nSize)
                        sResult = bArr
                        ' Trim null terminator
                        Dim nNull As Long
                        nNull = InStr(sResult, vbNullChar)
                        If nNull > 0 Then sResult = Left$(sResult, nNull - 1)
                    End If
                    GlobalUnlock hMem
                End If
            End If
        End If
        CloseClipboard
    End If

    ClipboardGetText = sResult
End Function

' ---------------------------------------------------------------------------
' Helper: Write text to clipboard using Win32
' ---------------------------------------------------------------------------
Public Function ClipboardSetText(ByVal sText As String) As Boolean
    Dim bData() As Byte
    bData = sText & vbNullChar  ' Unicode byte array with null terminator

    Dim nBytes As Long
    nBytes = UBound(bData) - LBound(bData) + 1

    #If VBA7 Then
        Dim hGlobal As LongPtr
        Dim lpGlobal As LongPtr
    #Else
        Dim hGlobal As Long
        Dim lpGlobal As Long
    #End If

    hGlobal = GlobalAlloc(GHND, nBytes)
    If hGlobal = 0 Then Exit Function

    lpGlobal = GlobalLock(hGlobal)
    If lpGlobal = 0 Then
        GlobalFree hGlobal
        Exit Function
    End If

    CopyMemory lpGlobal, VarPtr(bData(0)), CLng(nBytes)
    GlobalUnlock hGlobal

    If OpenClipboard(0&) <> 0 Then
        EmptyClipboard
        SetClipboardData CF_UNICODETEXT, hGlobal
        CloseClipboard
        ClipboardSetText = True
    Else
        GlobalFree hGlobal
    End If
End Function

' ---------------------------------------------------------------------------
' Callback for EnumChildWindows - finds child by class name
' ---------------------------------------------------------------------------
#If VBA7 Then
Public Function EnumChildProc(ByVal hWnd As LongPtr, ByVal lParam As LongPtr) As Long
#Else
Public Function EnumChildProc(ByVal hWnd As Long, ByVal lParam As Long) As Long
#End If
    Dim sClass As String
    sClass = GetWinClassName(hWnd)

    If Len(g_SearchClassName) > 0 Then
        If InStr(1, sClass, g_SearchClassName, vbTextCompare) > 0 Then
            If Len(g_SearchPartialTitle) > 0 Then
                Dim sTitle As String
                sTitle = GetWindowTitle(hWnd)
                If InStr(1, sTitle, g_SearchPartialTitle, vbTextCompare) > 0 Then
                    g_FoundHwnd = hWnd
                    EnumChildProc = 0  ' Stop enumeration
                    Exit Function
                End If
            Else
                g_FoundHwnd = hWnd
                EnumChildProc = 0
                Exit Function
            End If
        End If
    End If

    EnumChildProc = 1  ' Continue enumeration
End Function
