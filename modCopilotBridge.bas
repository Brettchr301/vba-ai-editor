Attribute VB_Name = "modCopilotBridge"
'===============================================================================
' Module:    modCopilotBridge
' Purpose:   Automates Excel's built-in Microsoft 365 Copilot sidebar using
'            SendKeys, Win32 API window finding, and clipboard capture.
'            This is inherently fragile - Copilot UI changes may break it.
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modCopilotBridge"

' Timing constants (milliseconds)
Private Const POLL_INTERVAL_MS As Long = 500
Private Const MAX_WAIT_MS As Long = 30000       ' 30 second timeout
Private Const STABLE_CHECKS As Long = 3          ' Clipboard must be stable for 3 checks
Private Const SENDKEYS_DELAY_MS As Long = 200    ' Delay between SendKeys operations
Private Const COPILOT_OPEN_WAIT_MS As Long = 2000

' ---------------------------------------------------------------------------
' Module state
' ---------------------------------------------------------------------------
Private m_CopilotAvailable As Boolean
Private m_LastResponse As String
Private m_SavedClipboard As String

' ---------------------------------------------------------------------------
' Public: Send a prompt to Copilot and capture the response
' Returns the response text, or empty string on failure
' ---------------------------------------------------------------------------
Public Function SendPromptToCopilot(ByVal sPrompt As String) As String
    On Error GoTo ErrHandler

    If Len(Trim$(sPrompt)) = 0 Then Exit Function

    ' Save user's clipboard
    SaveClipboard

    ' Try to find/open Copilot pane
    If Not EnsureCopilotOpen() Then
        RestoreClipboard
        MsgBox "Could not open Copilot. Make sure it's available in your Excel version.", _
               vbExclamation, MODULE_NAME
        Exit Function
    End If

    ' Focus the Copilot pane and type the prompt
    Sleep SENDKEYS_DELAY_MS
    DoEvents

    ' Clear any existing text in Copilot input
    SendKeys "^a", True
    Sleep 100
    DoEvents

    ' Type the prompt (SendKeys can handle most text)
    ' For long prompts, use clipboard paste instead
    If Len(sPrompt) > 100 Then
        ' Use clipboard for long prompts
        ClipboardSetText sPrompt
        Sleep 100
        SendKeys "^v", True
        Sleep SENDKEYS_DELAY_MS
    Else
        ' Type directly (escape special SendKeys characters)
        Dim sSafe As String
        sSafe = EscapeSendKeys(sPrompt)
        SendKeys sSafe, True
        Sleep SENDKEYS_DELAY_MS
    End If
    DoEvents

    ' Press Enter to send
    SendKeys "{ENTER}", True
    Sleep SENDKEYS_DELAY_MS
    DoEvents

    ' Wait for and capture response
    Dim sResponse As String
    sResponse = WaitForResponse()

    m_LastResponse = sResponse

    ' Restore clipboard
    RestoreClipboard

    ' Return to Excel
    AppActivate Application.Caption
    Sleep 200

    SendPromptToCopilot = sResponse
    Exit Function

ErrHandler:
    RestoreClipboard
    SendPromptToCopilot = ""
End Function

' ---------------------------------------------------------------------------
' Ensure Copilot pane is open
' ---------------------------------------------------------------------------
Private Function EnsureCopilotOpen() As Boolean
    On Error Resume Next

    ' Method 1: Try keyboard shortcut (varies by Excel version)
    ' Excel 365 uses Ctrl+Shift+F5 or the Copilot button
    ' Try activating via the ribbon

    ' First, bring Excel to front
    AppActivate Application.Caption
    Sleep 300
    DoEvents

    ' Try Alt+H for Home tab, then look for Copilot
    ' The exact shortcut depends on Excel version/build
    ' Try multiple approaches

    ' Approach 1: Ctrl+Shift+I (some builds)
    SendKeys "^+i", True
    Sleep COPILOT_OPEN_WAIT_MS
    DoEvents

    ' Check if a Copilot-like window appeared
    If FindCopilotWindow() Then
        EnsureCopilotOpen = True
        Exit Function
    End If

    ' Approach 2: Alt key to access ribbon, then Copilot button
    ' Reset ribbon state
    SendKeys "{ESC}", True
    Sleep 200

    ' Try the Copilot button via ribbon (Alt + specific key tips)
    ' This varies significantly by version
    SendKeys "%", True  ' Alt to show key tips
    Sleep 500
    DoEvents

    ' Look for Copilot in the ribbon
    SendKeys "{ESC}", True  ' Cancel key tips
    Sleep 200

    ' Approach 3: Direct ribbon command via Application.CommandBars
    On Error Resume Next
    Application.CommandBars.ExecuteMso "CopilotTaskPane"
    Sleep COPILOT_OPEN_WAIT_MS
    DoEvents
    On Error GoTo 0

    EnsureCopilotOpen = FindCopilotWindow()
End Function

' ---------------------------------------------------------------------------
' Find the Copilot window/pane
' ---------------------------------------------------------------------------
Private Function FindCopilotWindow() As Boolean
    On Error Resume Next

    ' The Copilot pane is typically a child of the Excel window
    ' It's hosted in a WebView2 control
    ' Look for windows with "Copilot" in title or Chrome_WidgetWin class

    #If VBA7 Then
        Dim hExcel As LongPtr
    #Else
        Dim hExcel As Long
    #End If

    hExcel = FindWindowA("XLMAIN", vbNullString)
    If hExcel = 0 Then
        ' Try with caption
        hExcel = FindWindowA(vbNullString, Application.Caption)
    End If

    If hExcel = 0 Then Exit Function

    ' Search child windows for WebView2 or Copilot-related class
    g_FoundHwnd = 0
    g_SearchClassName = "Chrome_WidgetWin"
    g_SearchPartialTitle = ""

    EnumChildWindows hExcel, AddressOf EnumChildProc, 0

    If g_FoundHwnd <> 0 Then
        FindCopilotWindow = True
        Exit Function
    End If

    ' Also try NUIPane (Office task pane class)
    g_FoundHwnd = 0
    g_SearchClassName = "NUIPane"
    EnumChildWindows hExcel, AddressOf EnumChildProc, 0

    FindCopilotWindow = (g_FoundHwnd <> 0)
End Function

' ---------------------------------------------------------------------------
' Wait for Copilot response to stabilize
' ---------------------------------------------------------------------------
Private Function WaitForResponse() As String
    Dim startTick As Long
    startTick = GetTickCount()

    Dim prevClip As String
    prevClip = ""
    Dim stableCount As Long
    stableCount = 0

    ' Initial wait for Copilot to start generating
    Sleep 1000
    DoEvents

    Do
        ' Check timeout
        If GetTickCount() - startTick > MAX_WAIT_MS Then
            WaitForResponse = "[Timeout: Copilot did not respond within " & _
                              (MAX_WAIT_MS / 1000) & " seconds]"
            Exit Function
        End If

        ' Check user abort
        If UserPressedEscape() Then
            WaitForResponse = "[Aborted by user]"
            Exit Function
        End If

        ' Try to select and copy Copilot response
        ' Focus the Copilot pane
        If g_FoundHwnd <> 0 Then
            SetForegroundWindow g_FoundHwnd
            Sleep 100
        End If

        ' Select all text in Copilot output area
        SendKeys "^a", True
        Sleep 100
        DoEvents
        SendKeys "^c", True
        Sleep 200
        DoEvents

        ' Read clipboard
        Dim currentClip As String
        currentClip = ClipboardGetText()

        ' Check if content has stabilized
        If Len(currentClip) > 0 Then
            If currentClip = prevClip Then
                stableCount = stableCount + 1
                If stableCount >= STABLE_CHECKS Then
                    ' Response is stable - clean and return
                    WaitForResponse = CleanCopilotResponse(currentClip)
                    Exit Function
                End If
            Else
                stableCount = 0  ' Reset - content still changing
            End If
        End If

        prevClip = currentClip

        ' Wait before next poll
        Sleep POLL_INTERVAL_MS
        DoEvents
    Loop
End Function

' ---------------------------------------------------------------------------
' Clean Copilot response text (strip UI chrome, navigation text, etc.)
' ---------------------------------------------------------------------------
Private Function CleanCopilotResponse(ByVal sRaw As String) As String
    Dim sClean As String
    sClean = sRaw

    ' Remove common UI strings that get captured
    Dim uiStrings As Variant
    uiStrings = Array("Copilot", "Send a message", "Type your message", _
                       "Powered by AI", "Learn more", "Privacy", _
                       "Terms of use", "Feedback")

    Dim s As Variant
    For Each s In uiStrings
        sClean = Replace(sClean, CStr(s), "", , , vbTextCompare)
    Next s

    ' Trim whitespace and multiple blank lines
    sClean = Trim$(sClean)

    ' Collapse multiple consecutive blank lines into one
    Do While InStr(sClean, vbCrLf & vbCrLf & vbCrLf) > 0
        sClean = Replace(sClean, vbCrLf & vbCrLf & vbCrLf, vbCrLf & vbCrLf)
    Loop

    CleanCopilotResponse = sClean
End Function

' ---------------------------------------------------------------------------
' Escape special SendKeys characters
' ---------------------------------------------------------------------------
Private Function EscapeSendKeys(ByVal s As String) As String
    ' SendKeys special characters that need escaping: + ^ % ~ { } [ ]
    Dim result As String
    Dim i As Long
    For i = 1 To Len(s)
        Dim ch As String
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "+", "^", "%", "~"
                result = result & "{" & ch & "}"
            Case "{": result = result & "{{}}"
            Case "}": result = result & "{}}"
            Case "[": result = result & "{[}"
            Case "]": result = result & "{]}"
            Case Else
                result = result & ch
        End Select
    Next i
    EscapeSendKeys = result
End Function

' ---------------------------------------------------------------------------
' Clipboard save/restore (preserve user's clipboard)
' ---------------------------------------------------------------------------
Private Sub SaveClipboard()
    On Error Resume Next
    m_SavedClipboard = ClipboardGetText()
End Sub

Private Sub RestoreClipboard()
    On Error Resume Next
    If Len(m_SavedClipboard) > 0 Then
        ClipboardSetText m_SavedClipboard
    End If
    m_SavedClipboard = ""
End Sub

' ---------------------------------------------------------------------------
' Public: Insert Copilot response into the editor
' ---------------------------------------------------------------------------
Public Sub InsertResponseInEditor()
    If Len(m_LastResponse) = 0 Then
        MsgBox "No Copilot response to insert.", vbInformation
        Exit Sub
    End If

    ' Extract code blocks if present (```vba ... ``` pattern)
    Dim sCode As String
    sCode = ExtractCodeBlock(m_LastResponse)

    If Len(sCode) = 0 Then
        sCode = m_LastResponse
    End If

    ' Load into editor
    modEditor.LoadFromString sCode, "CopilotOutput.bas"
End Sub

' ---------------------------------------------------------------------------
' Extract code from markdown code blocks
' ---------------------------------------------------------------------------
Private Function ExtractCodeBlock(ByVal sText As String) As String
    ' Look for ```vba ... ``` or ``` ... ```
    Dim nStart As Long
    nStart = InStr(1, sText, "```vba", vbTextCompare)
    If nStart = 0 Then nStart = InStr(1, sText, "```VBA", vbTextCompare)
    If nStart = 0 Then nStart = InStr(1, sText, "```", vbTextCompare)

    If nStart > 0 Then
        ' Skip past the ``` line
        Dim nLineEnd As Long
        nLineEnd = InStr(nStart, sText, vbLf)
        If nLineEnd = 0 Then nLineEnd = InStr(nStart, sText, vbCrLf)
        If nLineEnd = 0 Then Exit Function

        Dim nCodeStart As Long
        nCodeStart = nLineEnd + 1
        If Mid$(sText, nLineEnd, 2) = vbCrLf Then nCodeStart = nLineEnd + 2

        ' Find closing ```
        Dim nEnd As Long
        nEnd = InStr(nCodeStart, sText, "```")
        If nEnd > 0 Then
            ExtractCodeBlock = Mid$(sText, nCodeStart, nEnd - nCodeStart)
        Else
            ExtractCodeBlock = Mid$(sText, nCodeStart)
        End If

        ' Trim trailing whitespace
        ExtractCodeBlock = RTrim$(ExtractCodeBlock)
        If Right$(ExtractCodeBlock, 2) = vbCrLf Then
            ExtractCodeBlock = Left$(ExtractCodeBlock, Len(ExtractCodeBlock) - 2)
        ElseIf Right$(ExtractCodeBlock, 1) = vbLf Then
            ExtractCodeBlock = Left$(ExtractCodeBlock, Len(ExtractCodeBlock) - 1)
        End If
    End If
End Function

' ---------------------------------------------------------------------------
' Public: Get last response
' ---------------------------------------------------------------------------
Public Property Get LastResponse() As String
    LastResponse = m_LastResponse
End Property

' ---------------------------------------------------------------------------
' Public: Check if Copilot appears available
' ---------------------------------------------------------------------------
Public Function IsCopilotAvailable() As Boolean
    On Error Resume Next
    ' Try the ribbon command check
    Dim bAvail As Boolean
    bAvail = Application.CommandBars.FindControl(ID:=1, Recursive:=True) Is Nothing
    ' Actually, just try to find the window
    IsCopilotAvailable = FindCopilotWindow()
End Function

' ---------------------------------------------------------------------------
' Public: Quick prompt (all-in-one convenience function)
' ---------------------------------------------------------------------------
Public Function AskCopilot(ByVal sPrompt As String) As String
    AskCopilot = SendPromptToCopilot(sPrompt)
End Function

' ---------------------------------------------------------------------------
' Public: Generate VBA code via Copilot
' ---------------------------------------------------------------------------
Public Sub GenerateVBACode(Optional ByVal sDescription As String = "")
    If Len(sDescription) = 0 Then
        sDescription = InputBox("Describe the VBA code you want Copilot to generate:", _
                                 "Generate VBA", _
                                 "Write a VBA function that...")
        If Len(sDescription) = 0 Then Exit Sub
    End If

    ' Prepend VBA-specific instruction
    Dim sPrompt As String
    sPrompt = "Write VBA code for Excel. Return ONLY the code, no explanations. " & _
              "Use Option Explicit. Include error handling. " & vbCrLf & vbCrLf & _
              sDescription

    Dim sResponse As String
    sResponse = SendPromptToCopilot(sPrompt)

    If Len(sResponse) > 0 Then
        ' Extract code and load into editor
        Dim sCode As String
        sCode = ExtractCodeBlock(sResponse)
        If Len(sCode) = 0 Then sCode = sResponse

        modEditor.LoadFromString sCode, "Generated.bas"

        MsgBox "Code generated and loaded into editor." & vbCrLf & _
               "Run the parser to validate before deploying.", _
               vbInformation, "Copilot"
    Else
        MsgBox "No response received from Copilot.", vbExclamation, MODULE_NAME
    End If
End Sub
