Attribute VB_Name = "modParserRules"
'===============================================================================
' Module:    modParserRules
' Purpose:   Individual lint rules for the VBA parser. Each rule function
'            returns a Collection of clsParserError.
'            Rules: SYN (syntax), RUN (runtime), LOOP (infinite loop),
'                   TYPE (type mismatch)
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modParserRules"

' ---------------------------------------------------------------------------
' Syntax Rules (SYN001-SYN006)
' ---------------------------------------------------------------------------
Public Function CheckSyntaxRules(ByVal tokens As Collection, _
                                  ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)
    Dim i As Long
    Dim tk As clsToken

    For i = 1 To tokens.Count
        Set tk = tokens(i)
        If tk.TokenType <> tkKeyword Then GoTo NextSynToken

        Dim sUp As String
        sUp = UCase$(tk.Value)

        ' SYN001: "Dim x As" with nothing after As
        If sUp = "AS" Then
            Dim bFoundType As Boolean
            bFoundType = False
            Dim j As Long
            For j = i + 1 To tokens.Count
                Dim tkNext As clsToken
                Set tkNext = tokens(j)
                If tkNext.TokenType = tkNewline Then Exit For
                If tkNext.TokenType = tkWhitespace Then GoTo NextSynJ
                If tkNext.TokenType = tkKeyword Or tkNext.TokenType = tkIdentifier Then
                    bFoundType = True
                    Exit For
                End If
NextSynJ:
            Next j
            If Not bFoundType Then
                ' Check we're on the same line
                If j <= tokens.Count Then
                    If tokens(j).Line = tk.Line Or j > tokens.Count Then
                        Dim pe1 As New clsParserError
                        pe1.Init tk.Line, tk.Column, sevError, "SYN001", _
                            "'As' keyword has no type specified after it", _
                            "Add a type after 'As' (e.g., 'As Long', 'As String')", _
                            GetSrcLine(vLines, tk.Line, lLower)
                        errors.Add pe1
                    End If
                Else
                    Dim pe1b As New clsParserError
                    pe1b.Init tk.Line, tk.Column, sevError, "SYN001", _
                        "'As' keyword has no type specified after it", _
                        "Add a type after 'As' (e.g., 'As Long', 'As String')", _
                        GetSrcLine(vLines, tk.Line, lLower)
                    errors.Add pe1b
                End If
            End If
        End If

        ' SYN003: "= Nothing" where "Is Nothing" should be used
        If sUp = "NOTHING" Then
            ' Check if preceded by "="
            Dim k As Long
            For k = i - 1 To 1 Step -1
                Set tkNext = tokens(k)
                If tkNext.TokenType = tkWhitespace Then GoTo NextSyn3
                If tkNext.TokenType = tkOperator And tkNext.Value = "=" Then
                    ' Check if this is in an If/comparison context (not Set x = Nothing)
                    Dim bIsSet As Boolean
                    bIsSet = False
                    Dim m As Long
                    For m = k - 1 To 1 Step -1
                        Dim tkPrev As clsToken
                        Set tkPrev = tokens(m)
                        If tkPrev.TokenType = tkNewline Then Exit For
                        If tkPrev.TokenType = tkKeyword And UCase$(tkPrev.Value) = "SET" Then
                            bIsSet = True
                            Exit For
                        End If
                    Next m
                    If Not bIsSet Then
                        Dim pe3 As New clsParserError
                        pe3.Init tk.Line, tk.Column, sevWarning, "SYN003", _
                            "Use 'Is Nothing' instead of '= Nothing' for object comparison", _
                            "Replace '= Nothing' with 'Is Nothing'", _
                            GetSrcLine(vLines, tk.Line, lLower)
                        errors.Add pe3
                    End If
                    Exit For
                Else
                    Exit For
                End If
NextSyn3:
            Next k
        End If

NextSynToken:

        ' SYN002: Semicolon used as argument separator (should be comma)
        If tk.TokenType = tkPunctuation And tk.Value = ";" Then
            ' Check if inside parentheses (function call context)
            Dim parenDepth As Long
            parenDepth = 0
            Dim p As Long
            For p = 1 To i - 1
                If tokens(p).TokenType = tkPunctuation Then
                    If tokens(p).Value = "(" Then parenDepth = parenDepth + 1
                    If tokens(p).Value = ")" Then parenDepth = parenDepth - 1
                End If
            Next p
            If parenDepth > 0 Then
                ' Inside parens and using semicolon - likely wrong
                ' Exception: Print/Debug.Print uses semicolons legitimately
                Dim bIsPrint As Boolean
                bIsPrint = False
                For p = i - 1 To 1 Step -1
                    Set tkNext = tokens(p)
                    If tkNext.TokenType = tkNewline Then Exit For
                    If tkNext.TokenType = tkKeyword And UCase$(tkNext.Value) = "PRINT" Then
                        bIsPrint = True
                        Exit For
                    End If
                Next p
                If Not bIsPrint Then
                    Dim pe2 As New clsParserError
                    pe2.Init tk.Line, tk.Column, sevWarning, "SYN002", _
                        "Semicolon ';' used as separator - did you mean comma ','?", _
                        "Replace ';' with ',' for argument separation", _
                        GetSrcLine(vLines, tk.Line, lLower)
                    errors.Add pe2
                End If
            End If
        End If
    Next i

    Set CheckSyntaxRules = errors
End Function

' ---------------------------------------------------------------------------
' Runtime Error Pattern Rules (RUN001-RUN006)
' ---------------------------------------------------------------------------
Public Function CheckRuntimeRules(ByVal tokens As Collection, _
                                   ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)
    Dim i As Long
    Dim tk As clsToken

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        ' RUN001: Division by zero potential (x / 0)
        If tk.TokenType = tkOperator And (tk.Value = "/" Or tk.Value = "\") Then
            If i < tokens.Count Then
                Dim tkDiv As clsToken
                Set tkDiv = tokens(i + 1)
                If tkDiv.TokenType = tkLiteral And tkDiv.Value = "0" Then
                    Dim pe1 As New clsParserError
                    pe1.Init tk.Line, tk.Column, sevError, "RUN001", _
                        "Division by zero detected", _
                        "Check for zero before dividing", _
                        GetSrcLine(vLines, tk.Line, lLower)
                    errors.Add pe1
                End If
            End If
        End If

        ' RUN002: Missing "Set" for object assignment
        ' Pattern: identifier = CreateObject(...) or identifier = New ClassName
        If tk.TokenType = tkOperator And tk.Value = "=" Then
            ' Check right side for object patterns
            If i < tokens.Count Then
                Dim tkRight As clsToken
                Set tkRight = tokens(i + 1)

                ' Check for "= New"
                If tkRight.TokenType = tkKeyword And UCase$(tkRight.Value) = "NEW" Then
                    ' Check if preceded by Set
                    Dim bHasSet As Boolean
                    bHasSet = False
                    Dim s As Long
                    For s = i - 1 To 1 Step -1
                        Dim tkS As clsToken
                        Set tkS = tokens(s)
                        If tkS.TokenType = tkNewline Then Exit For
                        If tkS.TokenType = tkKeyword And UCase$(tkS.Value) = "SET" Then
                            bHasSet = True
                            Exit For
                        End If
                    Next s
                    If Not bHasSet Then
                        Dim pe2 As New clsParserError
                        pe2.Init tk.Line, tk.Column, sevError, "RUN002", _
                            "Missing 'Set' for object assignment with 'New'", _
                            "Add 'Set' before the variable name", _
                            GetSrcLine(vLines, tk.Line, lLower)
                        errors.Add pe2
                    End If
                End If

                ' Check for "= CreateObject" or "= GetObject"
                If tkRight.TokenType = tkIdentifier Then
                    Dim sFunc As String
                    sFunc = UCase$(tkRight.Value)
                    If sFunc = "CREATEOBJECT" Or sFunc = "GETOBJECT" Then
                        bHasSet = False
                        For s = i - 1 To 1 Step -1
                            Set tkS = tokens(s)
                            If tkS.TokenType = tkNewline Then Exit For
                            If tkS.TokenType = tkKeyword And UCase$(tkS.Value) = "SET" Then
                                bHasSet = True
                                Exit For
                            End If
                        Next s
                        If Not bHasSet Then
                            Dim pe2b As New clsParserError
                            pe2b.Init tk.Line, tk.Column, sevError, "RUN002", _
                                "Missing 'Set' for object assignment with '" & tkRight.Value & "'", _
                                "Add 'Set' before the variable name", _
                                GetSrcLine(vLines, tk.Line, lLower)
                            errors.Add pe2b
                        End If
                    End If
                End If

                ' Check for "= Nothing"
                If tkRight.TokenType = tkKeyword And UCase$(tkRight.Value) = "NOTHING" Then
                    bHasSet = False
                    For s = i - 1 To 1 Step -1
                        Set tkS = tokens(s)
                        If tkS.TokenType = tkNewline Then Exit For
                        If tkS.TokenType = tkKeyword And UCase$(tkS.Value) = "SET" Then
                            bHasSet = True
                            Exit For
                        End If
                    Next s
                    If Not bHasSet Then
                        Dim pe2c As New clsParserError
                        pe2c.Init tk.Line, tk.Column, sevWarning, "RUN002", _
                            "Missing 'Set' when assigning 'Nothing'", _
                            "Use 'Set x = Nothing'", _
                            GetSrcLine(vLines, tk.Line, lLower)
                        errors.Add pe2c
                    End If
                End If
            End If
        End If

        ' RUN003: "Set" on value type assignment (Set x = 5)
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = "SET" Then
            ' Find the = sign and check what's after it
            Dim q As Long
            For q = i + 1 To tokens.Count
                Dim tkQ As clsToken
                Set tkQ = tokens(q)
                If tkQ.TokenType = tkNewline Then Exit For
                If tkQ.TokenType = tkOperator And tkQ.Value = "=" Then
                    ' Check what's after =
                    If q < tokens.Count Then
                        Dim tkAfterEq As clsToken
                        Set tkAfterEq = tokens(q + 1)
                        If tkAfterEq.TokenType = tkLiteral Then
                            Dim pe3 As New clsParserError
                            pe3.Init tk.Line, tk.Column, sevError, "RUN003", _
                                "'Set' used with a value type assignment (not an object)", _
                                "Remove 'Set' for value type assignments", _
                                GetSrcLine(vLines, tk.Line, lLower)
                            errors.Add pe3
                        ElseIf tkAfterEq.TokenType = tkStringLit Then
                            Dim pe3b As New clsParserError
                            pe3b.Init tk.Line, tk.Column, sevError, "RUN003", _
                                "'Set' used with a string literal assignment", _
                                "Remove 'Set' for string assignments", _
                                GetSrcLine(vLines, tk.Line, lLower)
                            errors.Add pe3b
                        End If
                    End If
                    Exit For
                End If
            Next q
        End If

        ' RUN005: For Each with non-Variant loop variable
        ' This is harder to detect without full type info, so we do a pattern check
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = "EACH" Then
            ' Previous token should be "For"
            ' Next token is the loop variable - we'd need to know its type
            ' For now, skip this rule as it requires type resolution
        End If
    Next i

    Set CheckRuntimeRules = errors
End Function

' ---------------------------------------------------------------------------
' Loop Safety Rules (LOOP001-LOOP004)
' ---------------------------------------------------------------------------
Public Function CheckLoopRules(ByVal tokens As Collection, _
                                ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)
    Dim i As Long
    Dim tk As clsToken

    ' Track Do/Loop blocks to check for exit conditions
    Dim doStack As New Collection  ' Stack of (lineNum, hasCondition) pairs

    For i = 1 To tokens.Count
        Set tk = tokens(i)
        If tk.TokenType <> tkKeyword Then GoTo NextLoopToken

        Dim sUp As String
        sUp = UCase$(tk.Value)

        ' LOOP001/LOOP002: Do without exit condition
        If sUp = "DO" Then
            ' Check if followed by While/Until on same line
            Dim bHasCondition As Boolean
            bHasCondition = False
            Dim j As Long
            For j = i + 1 To tokens.Count
                Dim tkJ As clsToken
                Set tkJ = tokens(j)
                If tkJ.TokenType = tkNewline Then Exit For
                If tkJ.TokenType = tkKeyword Then
                    Dim sJUp As String
                    sJUp = UCase$(tkJ.Value)
                    If sJUp = "WHILE" Or sJUp = "UNTIL" Then
                        bHasCondition = True
                        Exit For
                    End If
                End If
            Next j
            doStack.Add Array(tk.Line, bHasCondition, False)  ' line, hasDoCondition, hasExitDo
        End If

        If sUp = "LOOP" Then
            If doStack.Count > 0 Then
                Dim doInfo As Variant
                doInfo = doStack(doStack.Count)
                doStack.Remove doStack.Count

                ' Check if Loop has While/Until
                Dim bLoopCondition As Boolean
                bLoopCondition = False
                For j = i + 1 To tokens.Count
                    Set tkJ = tokens(j)
                    If tkJ.TokenType = tkNewline Then Exit For
                    If tkJ.TokenType = tkKeyword Then
                        sJUp = UCase$(tkJ.Value)
                        If sJUp = "WHILE" Or sJUp = "UNTIL" Then
                            bLoopCondition = True
                            Exit For
                        End If
                    End If
                Next j

                Dim bDoCondition As Boolean
                bDoCondition = CBool(doInfo(1))
                Dim bHasExit As Boolean
                bHasExit = CBool(doInfo(2))

                If Not bDoCondition And Not bLoopCondition And Not bHasExit Then
                    Dim pe1 As New clsParserError
                    pe1.Init CLng(doInfo(0)), 1, sevWarning, "LOOP001", _
                        "Do/Loop without While/Until condition or Exit Do", _
                        "Add a While/Until condition or ensure Exit Do exists inside the loop", _
                        GetSrcLine(vLines, CLng(doInfo(0)), lLower)
                    errors.Add pe1
                End If

                ' LOOP002: Do While True without Exit
                If bDoCondition And Not bHasExit Then
                    ' Check if the condition is literally "True"
                    ' We'd need to look at the tokens after Do While
                    ' Simplified: check source line
                    Dim sSrcLine As String
                    sSrcLine = UCase$(GetSrcLine(vLines, CLng(doInfo(0)), lLower))
                    If InStr(sSrcLine, "DO WHILE TRUE") > 0 Or _
                       InStr(sSrcLine, "DO UNTIL FALSE") > 0 Then
                        If Not bHasExit Then
                            Dim pe2 As New clsParserError
                            pe2.Init CLng(doInfo(0)), 1, sevWarning, "LOOP002", _
                                "Infinite loop: 'Do While True' without 'Exit Do' found in body", _
                                "Add an 'Exit Do' with a condition inside the loop", _
                                GetSrcLine(vLines, CLng(doInfo(0)), lLower)
                            errors.Add pe2
                        End If
                    End If
                End If
            End If
        End If

        ' Track Exit Do inside current Do block
        If sUp = "EXIT" Then
            If i < tokens.Count Then
                Dim tkExit As clsToken
                Set tkExit = tokens(i + 1)
                If tkExit.TokenType = tkKeyword And UCase$(tkExit.Value) = "DO" Then
                    If doStack.Count > 0 Then
                        doInfo = doStack(doStack.Count)
                        doStack.Remove doStack.Count
                        doStack.Add Array(doInfo(0), doInfo(1), True)
                    End If
                End If
            End If
        End If

        ' LOOP003: For i = 1 To n Step 0
        If sUp = "STEP" Then
            If i < tokens.Count Then
                Set tkJ = tokens(i + 1)
                If tkJ.TokenType = tkLiteral And tkJ.Value = "0" Then
                    Dim pe3 As New clsParserError
                    pe3.Init tk.Line, tk.Column, sevError, "LOOP003", _
                        "For loop with 'Step 0' will cause an infinite loop", _
                        "Change Step value to a non-zero number", _
                        GetSrcLine(vLines, tk.Line, lLower)
                    errors.Add pe3
                End If
            End If
        End If

        ' LOOP002 variant: While True / Wend without Exit
        If sUp = "WHILE" Then
            ' Check if condition is literally True
            If i < tokens.Count Then
                Set tkJ = tokens(i + 1)
                If tkJ.TokenType = tkKeyword And UCase$(tkJ.Value) = "TRUE" Then
                    Dim pe4 As New clsParserError
                    pe4.Init tk.Line, tk.Column, sevWarning, "LOOP002", _
                        "'While True' may cause an infinite loop if no exit condition exists", _
                        "Ensure there is a way to exit the loop", _
                        GetSrcLine(vLines, tk.Line, lLower)
                    errors.Add pe4
                End If
            End If
        End If

NextLoopToken:
    Next i

    Set CheckLoopRules = errors
End Function

' ---------------------------------------------------------------------------
' Type Mismatch Pattern Rules (TYPE001-TYPE003)
' ---------------------------------------------------------------------------
Public Function CheckTypeRules(ByVal tokens As Collection, _
                                ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)

    ' Track variable types from Dim statements
    Dim varTypes As Object
    Set varTypes = CreateObject("Scripting.Dictionary")
    varTypes.CompareMode = vbTextCompare

    Dim i As Long
    Dim tk As clsToken
    Dim bInDim As Boolean
    Dim sCurrentVar As String

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        ' Track Dim declarations with types
        If tk.TokenType = tkKeyword Then
            Dim sUp As String
            sUp = UCase$(tk.Value)
            If sUp = "DIM" Or sUp = "PRIVATE" Or sUp = "PUBLIC" Or sUp = "STATIC" Then
                bInDim = True
                sCurrentVar = ""
            ElseIf sUp = "AS" And bInDim And Len(sCurrentVar) > 0 Then
                ' Next token is the type
                If i < tokens.Count Then
                    Dim tkType As clsToken
                    Set tkType = tokens(i + 1)
                    If tkType.TokenType = tkKeyword Or tkType.TokenType = tkIdentifier Then
                        varTypes(sCurrentVar) = UCase$(tkType.Value)
                    End If
                End If
            End If
        End If

        If tk.TokenType = tkIdentifier And bInDim Then
            sCurrentVar = tk.Value
        End If

        If tk.TokenType = tkNewline Then
            bInDim = False
            sCurrentVar = ""
        End If

        ' TYPE001: String literal assigned to numeric variable
        If tk.TokenType = tkOperator And tk.Value = "=" Then
            ' Get variable name before =
            Dim sVarName As String
            sVarName = ""
            Dim p As Long
            For p = i - 1 To 1 Step -1
                Dim tkP As clsToken
                Set tkP = tokens(p)
                If tkP.TokenType = tkIdentifier Then
                    sVarName = tkP.Value
                    Exit For
                ElseIf tkP.TokenType = tkNewline Then
                    Exit For
                End If
            Next p

            If Len(sVarName) > 0 And varTypes.Exists(sVarName) Then
                Dim sType As String
                sType = varTypes(sVarName)

                ' Check right side
                If i < tokens.Count Then
                    Dim tkVal As clsToken
                    Set tkVal = tokens(i + 1)

                    ' String assigned to numeric
                    If IsNumericType(sType) And tkVal.TokenType = tkStringLit Then
                        Dim pe1 As New clsParserError
                        pe1.Init tk.Line, tk.Column, sevWarning, "TYPE001", _
                            "String literal assigned to numeric variable '" & sVarName & _
                            "' (declared As " & sType & ")", _
                            "Use a numeric value or convert with Val()", _
                            GetSrcLine(vLines, tk.Line, lLower)
                        errors.Add pe1
                    End If
                End If
            End If
        End If
    Next i

    Set CheckTypeRules = errors
End Function

' ---------------------------------------------------------------------------
' Dim without As (VAR002 warning)
' ---------------------------------------------------------------------------
Public Function CheckDimWithoutAs(ByVal tokens As Collection, _
                                   ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)
    Dim i As Long
    Dim tk As clsToken
    Dim bInDim As Boolean
    Dim dimLine As Long
    Dim bFoundAs As Boolean
    Dim bFoundIdent As Boolean

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        If tk.TokenType = tkKeyword Then
            Dim sUp As String
            sUp = UCase$(tk.Value)
            If sUp = "DIM" Or sUp = "STATIC" Then
                ' Start tracking
                If bInDim And bFoundIdent And Not bFoundAs Then
                    ' Previous Dim line had no As
                    Dim pe As New clsParserError
                    pe.Init dimLine, 1, sevWarning, "VAR002", _
                        "Variable declared without 'As' type clause (defaults to Variant)", _
                        "Add 'As <Type>' for explicit typing", _
                        GetSrcLine(vLines, dimLine, lLower)
                    errors.Add pe
                End If
                bInDim = True
                dimLine = tk.Line
                bFoundAs = False
                bFoundIdent = False
            ElseIf sUp = "AS" Then
                bFoundAs = True
            End If
        End If

        If tk.TokenType = tkIdentifier And bInDim Then
            bFoundIdent = True
        End If

        If tk.TokenType = tkNewline Then
            If bInDim And bFoundIdent And Not bFoundAs Then
                Dim pe2 As New clsParserError
                pe2.Init dimLine, 1, sevWarning, "VAR002", _
                    "Variable declared without 'As' type clause (defaults to Variant)", _
                    "Add 'As <Type>' for explicit typing", _
                    GetSrcLine(vLines, dimLine, lLower)
                errors.Add pe2
            End If
            bInDim = False
            bFoundAs = False
            bFoundIdent = False
        End If

        ' Handle comma-separated: Dim a, b As Long (a has no type)
        If tk.TokenType = tkPunctuation And tk.Value = "," And bInDim Then
            If bFoundIdent And Not bFoundAs Then
                Dim pe3 As New clsParserError
                pe3.Init tk.Line, 1, sevWarning, "VAR002", _
                    "Variable before comma has no 'As' type clause (defaults to Variant)", _
                    "Each variable needs its own 'As <Type>' in VBA", _
                    GetSrcLine(vLines, tk.Line, lLower)
                errors.Add pe3
            End If
            bFoundAs = False
            bFoundIdent = False
        End If
    Next i

    Set CheckDimWithoutAs = errors
End Function

' ---------------------------------------------------------------------------
' Enhanced Runtime Rules (from research: Error 6, 7, 9, 91, 53/76)
' ---------------------------------------------------------------------------
Public Function CheckEnhancedRuntimeRules(ByVal tokens As Collection, _
                                           ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)

    ' Track variable types for object/scalar detection
    Dim varTypes As Object
    Set varTypes = CreateObject("Scripting.Dictionary")
    varTypes.CompareMode = vbTextCompare

    Dim i As Long
    Dim tk As clsToken
    Dim bInDim As Boolean
    Dim sCurrentVar As String
    Dim bAfterAs As Boolean

    ' State tracking
    Dim bScreenUpdatingOff As Boolean
    Dim screenUpdatingOffLine As Long
    Dim bInLoop As Boolean
    Dim loopStartLine As Long
    Dim loopIterCount As Long
    Dim bHasDoEvents As Boolean
    Dim bStringConcatInLoop As Boolean

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        ' --- Track Dim declarations and types ---
        If tk.TokenType = tkKeyword Then
            Dim sUp As String
            sUp = UCase$(tk.Value)

            If sUp = "DIM" Or sUp = "PRIVATE" Or sUp = "PUBLIC" Or sUp = "STATIC" Then
                bInDim = True
                bAfterAs = False
                sCurrentVar = ""
            ElseIf sUp = "AS" And bInDim Then
                bAfterAs = True
                If i < tokens.Count And Len(sCurrentVar) > 0 Then
                    Dim tkType As clsToken
                    Set tkType = tokens(i + 1)
                    If tkType.TokenType = tkKeyword Or tkType.TokenType = tkIdentifier Then
                        varTypes(sCurrentVar) = UCase$(tkType.Value)
                    End If
                End If
            End If

            ' --- RUN007: Integer overflow risk in For loops ---
            If sUp = "FOR" Then
                bInLoop = True
                loopStartLine = tk.Line
                bHasDoEvents = False
                bStringConcatInLoop = False

                ' Check if loop counter is Integer type
                ' Pattern: For i = 1 To <large_number>
                ' Find the loop variable and check its type
                If i + 4 <= tokens.Count Then
                    Dim tkVar As clsToken
                    Set tkVar = tokens(i + 1)
                    If tkVar.TokenType = tkIdentifier Then
                        Dim sLoopVar As String
                        sLoopVar = tkVar.Value
                        If varTypes.Exists(sLoopVar) Then
                            If varTypes(sLoopVar) = "INTEGER" Then
                                ' Find the "To" value
                                Dim j As Long
                                For j = i + 2 To tokens.Count
                                    Dim tkJ2 As clsToken
                                    Set tkJ2 = tokens(j)
                                    If tkJ2.TokenType = tkNewline Then Exit For
                                    If tkJ2.TokenType = tkKeyword And UCase$(tkJ2.Value) = "TO" Then
                                        If j < tokens.Count Then
                                            Dim tkBound As clsToken
                                            Set tkBound = tokens(j + 1)
                                            If tkBound.TokenType = tkLiteral Then
                                                Dim lBound As Long
                                                On Error Resume Next
                                                lBound = CLng(tkBound.Value)
                                                On Error GoTo 0
                                                If lBound > 32767 Then
                                                    Dim peOvf As New clsParserError
                                                    peOvf.Init tk.Line, tk.Column, sevError, "RUN007", _
                                                        "Integer loop counter '" & sLoopVar & _
                                                        "' will overflow at " & tkBound.Value & _
                                                        " (Integer max = 32,767)", _
                                                        "Change '" & sLoopVar & "' to Long type", _
                                                        GetSrcLine(vLines, tk.Line, lLower)
                                                    errors.Add peOvf
                                                End If
                                            End If
                                        End If
                                        Exit For
                                    End If
                                Next j
                            End If
                        End If
                    End If
                End If
            End If

            ' Track DoEvents
            If sUp = "DOEVENTS" Then bHasDoEvents = True

            ' Track Next/Loop to check for missing DoEvents
            If sUp = "NEXT" Or sUp = "LOOP" Or sUp = "WEND" Then
                If bInLoop And Not bHasDoEvents Then
                    ' Check if loop body seems large (heuristic: > 20 lines)
                    If tk.Line - loopStartLine > 20 Then
                        Dim peDoe As New clsParserError
                        peDoe.Init loopStartLine, 1, sevInfo, "RUN008", _
                            "Long loop body (" & (tk.Line - loopStartLine) & _
                            " lines) without DoEvents - may freeze Excel", _
                            "Add 'If i Mod 100 = 0 Then DoEvents' inside the loop", _
                            GetSrcLine(vLines, loopStartLine, lLower)
                        errors.Add peDoe
                    End If
                End If

                ' Check for string concat in loop warning
                If bInLoop And bStringConcatInLoop Then
                    Dim peConcat As New clsParserError
                    peConcat.Init loopStartLine, 1, sevWarning, "RUN009", _
                        "String concatenation in loop (str = str & ...) is O(n^2) - may cause Out of Memory", _
                        "Use an array and Join() instead, or StringBuilder pattern", _
                        GetSrcLine(vLines, loopStartLine, lLower)
                    errors.Add peConcat
                End If

                bInLoop = False
            End If

            ' --- RUN010: ScreenUpdating = False without restore ---
            If sUp = "SCREENUPDATING" Then
                ' Check for = False
                If i + 1 <= tokens.Count Then
                    Dim tkEq As clsToken
                    Set tkEq = tokens(i + 1)
                    If tkEq.TokenType = tkOperator And tkEq.Value = "=" Then
                        If i + 2 <= tokens.Count Then
                            Dim tkBool As clsToken
                            Set tkBool = tokens(i + 2)
                            If tkBool.TokenType = tkKeyword And UCase$(tkBool.Value) = "FALSE" Then
                                bScreenUpdatingOff = True
                                screenUpdatingOffLine = tk.Line
                            ElseIf tkBool.TokenType = tkKeyword And UCase$(tkBool.Value) = "TRUE" Then
                                bScreenUpdatingOff = False
                            End If
                        End If
                    End If
                End If
            End If

            ' Track End Sub/Function to check if ScreenUpdating was restored
            If sUp = "END" Then
                If i < tokens.Count Then
                    Dim tkAfterEnd As clsToken
                    Set tkAfterEnd = tokens(i + 1)
                    If tkAfterEnd.TokenType = tkKeyword Then
                        Dim sAfter As String
                        sAfter = UCase$(tkAfterEnd.Value)
                        If sAfter = "SUB" Or sAfter = "FUNCTION" Then
                            If bScreenUpdatingOff Then
                                Dim peSU As New clsParserError
                                peSU.Init screenUpdatingOffLine, 1, sevWarning, "RUN010", _
                                    "ScreenUpdating set to False (line " & screenUpdatingOffLine & _
                                    ") but not restored to True before End " & sAfter, _
                                    "Add 'Application.ScreenUpdating = True' before End " & sAfter, _
                                    GetSrcLine(vLines, screenUpdatingOffLine, lLower)
                                errors.Add peSU
                                bScreenUpdatingOff = False
                            End If
                        End If
                    End If
                End If
            End If
        End If

        If tk.TokenType = tkIdentifier And bInDim And Not bAfterAs Then
            sCurrentVar = tk.Value
        End If

        If tk.TokenType = tkNewline Then
            bInDim = False
            bAfterAs = False
            sCurrentVar = ""
        End If

        ' --- String concat in loop detection ---
        ' Pattern: x = x & "..." inside a loop
        If bInLoop And tk.TokenType = tkOperator And tk.Value = "&" Then
            bStringConcatInLoop = True
        End If
    Next i

    ' --- RUN011: Hardcoded file paths ---
    ' Scan source lines directly for patterns like C:\, D:\, \\server
    Dim lineIdx As Long
    For lineIdx = lLower To UBound(vLines)
        Dim sLine As String
        sLine = vLines(lineIdx)
        Dim sTrim As String
        sTrim = Trim$(sLine)

        ' Skip comments
        If Left$(sTrim, 1) = "'" Or UCase$(Left$(sTrim, 4)) = "REM " Then GoTo NextLine

        ' Check for hardcoded drive paths in string literals
        Dim nQuote As Long
        nQuote = InStr(sLine, """")
        If nQuote > 0 Then
            ' Check for drive letter pattern inside strings
            Dim sAfterQuote As String
            sAfterQuote = Mid$(sLine, nQuote + 1)
            If sAfterQuote Like "[A-Z]:\" & "*" Or sAfterQuote Like "[a-z]:\" & "*" Then
                Dim pePath As New clsParserError
                pePath.Init lineIdx - lLower + 1, nQuote, sevWarning, "RUN011", _
                    "Hardcoded file path detected - may fail on other machines", _
                    "Use ThisWorkbook.Path, Environ$(""USERPROFILE""), or Application.GetOpenFilename", _
                    sLine
                errors.Add pePath
            End If

            ' Check for UNC paths
            If Left$(sAfterQuote, 2) = "\\" Then
                Dim peUNC As New clsParserError
                peUNC.Init lineIdx - lLower + 1, nQuote, sevWarning, "RUN011", _
                    "Hardcoded UNC path detected - verify network availability before use", _
                    "Check path existence with Dir() or FSO.FolderExists before accessing", _
                    sLine
                errors.Add peUNC
            End If
        End If

        ' --- RUN012: Worksheet_Change modifying target without disabling events ---
        If InStr(1, sTrim, "Private Sub Worksheet_Change", vbTextCompare) > 0 Then
            ' Scan ahead for EnableEvents = False
            Dim bHasEnableEventsOff As Boolean
            bHasEnableEventsOff = False
            Dim k As Long
            For k = lineIdx + 1 To UBound(vLines)
                If InStr(1, vLines(k), "EnableEvents", vbTextCompare) > 0 And _
                   InStr(1, vLines(k), "False", vbTextCompare) > 0 Then
                    bHasEnableEventsOff = True
                    Exit For
                End If
                If InStr(1, UCase$(Trim$(vLines(k))), "END SUB") > 0 Then Exit For
            Next k
            If Not bHasEnableEventsOff Then
                ' Check if the body modifies any cell values
                Dim bModifiesCells As Boolean
                For k = lineIdx + 1 To UBound(vLines)
                    If InStr(1, vLines(k), ".Value", vbTextCompare) > 0 Or _
                       InStr(1, vLines(k), "Target", vbTextCompare) > 0 Then
                        bModifiesCells = True
                        Exit For
                    End If
                    If InStr(1, UCase$(Trim$(vLines(k))), "END SUB") > 0 Then Exit For
                Next k
                If bModifiesCells Then
                    Dim peEvt As New clsParserError
                    peEvt.Init lineIdx - lLower + 1, 1, sevWarning, "RUN012", _
                        "Worksheet_Change modifies cells without disabling events - may cause infinite recursion", _
                        "Add 'Application.EnableEvents = False' at start and restore to True before exit", _
                        sTrim
                    errors.Add peEvt
                End If
            End If
        End If

        ' --- RUN013: Copy without CutCopyMode = False ---
        If InStr(1, sTrim, ".Copy", vbTextCompare) > 0 And _
           Left$(sTrim, 1) <> "'" Then
            ' Check if CutCopyMode = False appears within next 10 lines
            Dim bHasCutCopy As Boolean
            bHasCutCopy = False
            For k = lineIdx To IIf(lineIdx + 10 <= UBound(vLines), lineIdx + 10, UBound(vLines))
                If InStr(1, vLines(k), "CutCopyMode", vbTextCompare) > 0 Then
                    bHasCutCopy = True
                    Exit For
                End If
            Next k
            If Not bHasCutCopy Then
                Dim peCopy As New clsParserError
                peCopy.Init lineIdx - lLower + 1, 1, sevInfo, "RUN013", _
                    ".Copy without 'Application.CutCopyMode = False' - clipboard data persists in memory", _
                    "Add 'Application.CutCopyMode = False' after paste operation", _
                    sTrim
                errors.Add peCopy
            End If
        End If

NextLine:
    Next lineIdx

    Set CheckEnhancedRuntimeRules = errors
End Function

' ---------------------------------------------------------------------------
' Object Type Detection Helper
' ---------------------------------------------------------------------------
Private Function IsObjectType(ByVal sType As String) As Boolean
    Select Case UCase$(sType)
        Case "WORKSHEET", "WORKBOOK", "RANGE", "COLLECTION", "DICTIONARY", _
             "OBJECT", "SHAPE", "CHART", "LISTOBJECT", "PIVOTTABLE", _
             "QUERYTABLE", "OLEOBJECT", "COMMANDBAR", "COMMANDBARCONTROL", _
             "WORKBOOKS", "WORKSHEETS", "SHAPES", "CHARTS", _
             "APPLICATION", "WINDOW", "PANE", "FONT", "INTERIOR", _
             "BORDER", "BORDERS", "VALIDATION", "COMMENT", "HYPERLINK", _
             "NAME", "STYLE", "FORMATCONDITION", "PIVOTFIELD", "PIVOTITEM", _
             "ADODB.CONNECTION", "ADODB.RECORDSET", "ADODB.COMMAND", _
             "SCRIPTING.FILESYSTEMOBJECT", "SCRIPTING.DICTIONARY", _
             "REGEXP", "MATCH", "XMLHTTP", "DOMDOCUMENT"
            IsObjectType = True
        Case Else
            ' Any type starting with "cls" (class convention)
            If Left$(UCase$(sType), 3) = "CLS" Then
                IsObjectType = True
            End If
    End Select
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
Private Function IsNumericType(ByVal sType As String) As Boolean
    Select Case UCase$(sType)
        Case "BYTE", "INTEGER", "LONG", "LONGPTR", "LONGLONG", _
             "SINGLE", "DOUBLE", "CURRENCY", "DECIMAL"
            IsNumericType = True
        Case Else
            IsNumericType = False
    End Select
End Function

Private Function GetSrcLine(ByRef vLines() As String, ByVal lineNum As Long, _
                              ByVal lLower As Long) As String
    Dim idx As Long
    idx = lLower + lineNum - 1
    If idx >= LBound(vLines) And idx <= UBound(vLines) Then
        GetSrcLine = vLines(idx)
    End If
End Function
