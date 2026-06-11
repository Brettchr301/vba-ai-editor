Attribute VB_Name = "modParser"
'===============================================================================
' Module:    modParser
' Purpose:   VBA tokenizer and structural analysis engine. Two-pass parser
'            that validates VBA code WITHOUT using the actual compiler.
'            Pass 1: Lexer (text -> tokens)
'            Pass 2: Structural analysis + lint rules
'===============================================================================
Option Explicit

Private Const MODULE_NAME As String = "modParser"

' ---------------------------------------------------------------------------
' Keyword dictionary (populated once, reused)
' ---------------------------------------------------------------------------
Private m_Keywords As Object  ' Scripting.Dictionary
Private m_Initialized As Boolean

' ---------------------------------------------------------------------------
' Public: Initialize the parser (call once at startup)
' ---------------------------------------------------------------------------
Public Sub InitParser()
    If m_Initialized Then Exit Sub

    Set m_Keywords = CreateObject("Scripting.Dictionary")
    m_Keywords.CompareMode = vbTextCompare  ' Case-insensitive

    Dim kw As Variant
    For Each kw In Array( _
        "Sub", "End", "Function", "Property", "Get", "Let", "Set", _
        "If", "Then", "Else", "ElseIf", _
        "For", "To", "Step", "Next", "Each", "In", _
        "Do", "Loop", "While", "Until", "Wend", _
        "With", "Select", "Case", _
        "Dim", "Private", "Public", "Static", "Const", "ReDim", "Preserve", _
        "New", "Nothing", "Is", "Like", _
        "Type", "Enum", _
        "GoTo", "GoSub", "Return", "Exit", "Resume", _
        "On", "Error", "Err", _
        "Call", "ByVal", "ByRef", "Optional", "ParamArray", _
        "As", "Boolean", "Byte", "Integer", "Long", "LongPtr", "LongLong", _
        "Single", "Double", "Currency", "Date", "String", "Variant", "Object", _
        "And", "Or", "Not", "Xor", "Eqv", "Imp", "Mod", _
        "True", "False", "Me", "Debug", "Print", _
        "Option", "Explicit", "Compare", "Base", _
        "Declare", "Lib", "Alias", "PtrSafe", _
        "Attribute", "Implements", _
        "RaiseEvent", "Event", "WithEvents", _
        "Friend", "Global", _
        "CBool", "CByte", "CInt", "CLng", "CSng", "CDbl", "CCur", "CStr", "CDate", "CVar", _
        "TypeName", "VarType", _
        "Rem", "Stop", _
        "Open", "Close", "Input", "Output", "Append", "Binary", "Random", _
        "Write", "Read", "Seek", "Lock", "Unlock", _
        "MsgBox", "InputBox", _
        "Erase", "LSet", "RSet", _
        "AddressOf")
        If Not m_Keywords.Exists(CStr(kw)) Then
            m_Keywords.Add CStr(kw), True
        End If
    Next kw

    m_Initialized = True
End Sub

' ---------------------------------------------------------------------------
' Public: Check if a word is a VBA keyword
' ---------------------------------------------------------------------------
Public Function IsKeyword(ByVal sWord As String) As Boolean
    If Not m_Initialized Then InitParser
    IsKeyword = m_Keywords.Exists(sWord)
End Function

' ---------------------------------------------------------------------------
' Public: Tokenize an array of source lines
' Returns a Collection of clsToken objects
' ---------------------------------------------------------------------------
Public Function Tokenize(ByRef vLines() As String) As Collection
    If Not m_Initialized Then InitParser

    Dim tokens As New Collection
    Dim lLineNum As Long
    Dim sLine As String
    Dim pos As Long
    Dim ch As String
    Dim tk As clsToken

    Dim lLower As Long, lUpper As Long
    lLower = LBound(vLines)
    lUpper = UBound(vLines)

    Dim bContinuation As Boolean
    bContinuation = False

    For lLineNum = lLower To lUpper
        sLine = vLines(lLineNum)
        pos = 1

        Do While pos <= Len(sLine)
            ch = Mid$(sLine, pos, 1)

            ' -- Whitespace --
            If ch = " " Or ch = vbTab Then
                Dim wsStart As Long
                wsStart = pos
                Do While pos <= Len(sLine)
                    ch = Mid$(sLine, pos, 1)
                    If ch <> " " And ch <> vbTab Then Exit Do
                    pos = pos + 1
                Loop
                ' Skip whitespace tokens (we track column via pos)

            ' -- Comment (apostrophe) --
            ElseIf ch = "'" Then
                Set tk = New clsToken
                tk.TokenType = tkComment
                tk.Value = Mid$(sLine, pos)
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                tokens.Add tk
                pos = Len(sLine) + 1  ' consume rest of line

            ' -- String literal --
            ElseIf ch = """" Then
                Set tk = New clsToken
                tk.TokenType = tkStringLit
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                Dim sStr As String
                sStr = ScanString(sLine, pos)  ' pos is updated
                tk.Value = sStr
                tokens.Add tk

            ' -- Numeric literal --
            ElseIf IsDigitChar(ch) Then
                Set tk = New clsToken
                tk.TokenType = tkLiteral
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                tk.Value = ScanNumber(sLine, pos)
                tokens.Add tk

            ' -- Hex/Octal literal (&H or &O) --
            ElseIf ch = "&" And pos < Len(sLine) Then
                Dim chNext As String
                chNext = UCase$(Mid$(sLine, pos + 1, 1))
                If chNext = "H" Or chNext = "O" Then
                    Set tk = New clsToken
                    tk.TokenType = tkLiteral
                    tk.Line = lLineNum - lLower + 1
                    tk.Column = pos
                    tk.Value = ScanHexOctal(sLine, pos)
                    tokens.Add tk
                Else
                    ' & as concatenation operator
                    Set tk = New clsToken
                    tk.TokenType = tkOperator
                    tk.Value = "&"
                    tk.Line = lLineNum - lLower + 1
                    tk.Column = pos
                    tokens.Add tk
                    pos = pos + 1
                End If

            ' -- Identifier or keyword --
            ElseIf IsAlphaChar(ch) Or ch = "_" Then
                Set tk = New clsToken
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                Dim sWord As String
                sWord = ScanWord(sLine, pos)
                ' Check for Rem comment
                If UCase$(sWord) = "REM" Then
                    tk.TokenType = tkComment
                    tk.Value = Mid$(sLine, tk.Column)
                    tokens.Add tk
                    pos = Len(sLine) + 1
                ElseIf IsKeyword(sWord) Then
                    tk.TokenType = tkKeyword
                    tk.Value = sWord
                    tokens.Add tk
                Else
                    tk.TokenType = tkIdentifier
                    tk.Value = sWord
                    tokens.Add tk
                End If

            ' -- Line continuation --
            ElseIf ch = "_" And pos = Len(sLine) Then
                Set tk = New clsToken
                tk.TokenType = tkLineContin
                tk.Value = "_"
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                tokens.Add tk
                bContinuation = True
                pos = pos + 1

            ' -- Operators (multi-char first) --
            ElseIf ch = "<" Then
                If pos < Len(sLine) Then
                    Dim ch2 As String
                    ch2 = Mid$(sLine, pos + 1, 1)
                    If ch2 = "=" Then
                        Set tk = New clsToken
                        tk.TokenType = tkOperator
                        tk.Value = "<="
                        tk.Line = lLineNum - lLower + 1
                        tk.Column = pos
                        tokens.Add tk
                        pos = pos + 2
                    ElseIf ch2 = ">" Then
                        Set tk = New clsToken
                        tk.TokenType = tkOperator
                        tk.Value = "<>"
                        tk.Line = lLineNum - lLower + 1
                        tk.Column = pos
                        tokens.Add tk
                        pos = pos + 2
                    Else
                        GoTo SingleCharOp
                    End If
                Else
                    GoTo SingleCharOp
                End If
            ElseIf ch = ">" Then
                If pos < Len(sLine) And Mid$(sLine, pos + 1, 1) = "=" Then
                    Set tk = New clsToken
                    tk.TokenType = tkOperator
                    tk.Value = ">="
                    tk.Line = lLineNum - lLower + 1
                    tk.Column = pos
                    tokens.Add tk
                    pos = pos + 2
                Else
                    GoTo SingleCharOp
                End If
            ElseIf ch = ":" Then
                ' Colon = statement separator (punctuation)
                Set tk = New clsToken
                tk.TokenType = tkPunctuation
                tk.Value = ":"
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                tokens.Add tk
                pos = pos + 1

            ElseIf InStr("+-*/\^", ch) > 0 Then
                GoTo SingleCharOp
            ElseIf ch = "=" Then
                GoTo SingleCharOp

            ' -- Punctuation --
            ElseIf InStr("().,;#!", ch) > 0 Then
                Set tk = New clsToken
                If ch = ";" Then
                    tk.TokenType = tkPunctuation
                Else
                    tk.TokenType = tkPunctuation
                End If
                tk.Value = ch
                tk.Line = lLineNum - lLower + 1
                tk.Column = pos
                tokens.Add tk
                pos = pos + 1

            ' -- Period (could be member access) --
            Else
                ' Unknown character - skip
                pos = pos + 1
            End If

            GoTo ContinueLoop

SingleCharOp:
            Set tk = New clsToken
            tk.TokenType = tkOperator
            tk.Value = ch
            tk.Line = lLineNum - lLower + 1
            tk.Column = pos
            tokens.Add tk
            pos = pos + 1

ContinueLoop:
        Loop

        ' End of line - emit newline token
        If Not bContinuation Then
            Set tk = New clsToken
            tk.TokenType = tkNewline
            tk.Value = ""
            tk.Line = lLineNum - lLower + 1
            tk.Column = Len(sLine) + 1
            tokens.Add tk
        End If
        bContinuation = False
    Next lLineNum

    Set Tokenize = tokens
End Function

' ---------------------------------------------------------------------------
' Public: Run full analysis on source lines
' Returns a Collection of clsParserError
' ---------------------------------------------------------------------------
Public Function Analyze(ByRef vLines() As String) As Collection
    On Error GoTo ErrHandler

    If Not m_Initialized Then InitParser

    ' Tokenize
    Dim tokens As Collection
    Set tokens = Tokenize(vLines)

    ' Run all rules
    Dim errors As New Collection

    ' Block matching
    Dim blockErrors As Collection
    Set blockErrors = CheckBlockMatching(tokens, vLines)
    AppendErrors errors, blockErrors

    ' Parentheses and quotes
    Dim parenErrors As Collection
    Set parenErrors = CheckParentheses(tokens, vLines)
    AppendErrors errors, parenErrors

    ' Variable rules
    Dim varErrors As Collection
    Set varErrors = CheckVariables(tokens, vLines)
    AppendErrors errors, varErrors

    ' Syntax rules
    Dim synErrors As Collection
    Set synErrors = modParserRules.CheckSyntaxRules(tokens, vLines)
    AppendErrors errors, synErrors

    ' Runtime rules
    Dim runErrors As Collection
    Set runErrors = modParserRules.CheckRuntimeRules(tokens, vLines)
    AppendErrors errors, runErrors

    ' Loop rules
    Dim loopErrors As Collection
    Set loopErrors = modParserRules.CheckLoopRules(tokens, vLines)
    AppendErrors errors, loopErrors

    ' Enhanced runtime rules (overflow, ScreenUpdating, paths, events, memory)
    Dim enhErrors As Collection
    Set enhErrors = modParserRules.CheckEnhancedRuntimeRules(tokens, vLines)
    AppendErrors errors, enhErrors

    ' Type mismatch rules
    Dim typeErrors As Collection
    Set typeErrors = modParserRules.CheckTypeRules(tokens, vLines)
    AppendErrors errors, typeErrors

    ' Dim without As warnings
    Dim dimErrors As Collection
    Set dimErrors = modParserRules.CheckDimWithoutAs(tokens, vLines)
    AppendErrors errors, dimErrors

    Set Analyze = errors
    Exit Function

ErrHandler:
    Set Analyze = New Collection
    Dim errTk As New clsParserError
    errTk.Init 0, 0, sevError, "INT001", _
        "Internal parser error: " & Err.Description
    Analyze.Add errTk
End Function

' ---------------------------------------------------------------------------
' Private: Scan a string literal starting at pos (which is on the opening ")
' Returns the full string including quotes. Updates pos.
' ---------------------------------------------------------------------------
Private Function ScanString(ByVal sLine As String, ByRef pos As Long) As String
    Dim startPos As Long
    startPos = pos
    pos = pos + 1  ' skip opening quote

    Do While pos <= Len(sLine)
        Dim c As String
        c = Mid$(sLine, pos, 1)
        If c = """" Then
            pos = pos + 1
            ' Check for escaped quote ""
            If pos <= Len(sLine) And Mid$(sLine, pos, 1) = """" Then
                pos = pos + 1  ' skip second quote
            Else
                ' End of string
                ScanString = Mid$(sLine, startPos, pos - startPos)
                Exit Function
            End If
        Else
            pos = pos + 1
        End If
    Loop

    ' Unterminated string - return what we have
    ScanString = Mid$(sLine, startPos)
End Function

' ---------------------------------------------------------------------------
' Private: Scan a numeric literal. Updates pos.
' ---------------------------------------------------------------------------
Private Function ScanNumber(ByVal sLine As String, ByRef pos As Long) As String
    Dim startPos As Long
    startPos = pos
    Dim bHasDot As Boolean
    bHasDot = False

    Do While pos <= Len(sLine)
        Dim c As String
        c = Mid$(sLine, pos, 1)
        If IsDigitChar(c) Then
            pos = pos + 1
        ElseIf c = "." And Not bHasDot Then
            bHasDot = True
            pos = pos + 1
        ElseIf UCase$(c) = "E" And pos > startPos Then
            ' Scientific notation
            pos = pos + 1
            If pos <= Len(sLine) Then
                c = Mid$(sLine, pos, 1)
                If c = "+" Or c = "-" Then pos = pos + 1
            End If
        ElseIf c = "#" Or c = "!" Or c = "@" Or c = "&" Then
            ' Type suffix
            pos = pos + 1
            Exit Do
        Else
            Exit Do
        End If
    Loop

    ScanNumber = Mid$(sLine, startPos, pos - startPos)
End Function

' ---------------------------------------------------------------------------
' Private: Scan hex (&H) or octal (&O) literal. Updates pos.
' ---------------------------------------------------------------------------
Private Function ScanHexOctal(ByVal sLine As String, ByRef pos As Long) As String
    Dim startPos As Long
    startPos = pos
    pos = pos + 2  ' skip &H or &O

    Dim bHex As Boolean
    bHex = (UCase$(Mid$(sLine, startPos + 1, 1)) = "H")

    Do While pos <= Len(sLine)
        Dim c As String
        c = UCase$(Mid$(sLine, pos, 1))
        If bHex Then
            If IsDigitChar(c) Or (c >= "A" And c <= "F") Then
                pos = pos + 1
            ElseIf c = "&" Then
                pos = pos + 1  ' Long suffix
                Exit Do
            Else
                Exit Do
            End If
        Else
            If c >= "0" And c <= "7" Then
                pos = pos + 1
            Else
                Exit Do
            End If
        End If
    Loop

    ScanHexOctal = Mid$(sLine, startPos, pos - startPos)
End Function

' ---------------------------------------------------------------------------
' Private: Scan an identifier/word. Updates pos.
' ---------------------------------------------------------------------------
Private Function ScanWord(ByVal sLine As String, ByRef pos As Long) As String
    Dim startPos As Long
    startPos = pos

    Do While pos <= Len(sLine)
        Dim c As String
        c = Mid$(sLine, pos, 1)
        If IsAlphaChar(c) Or IsDigitChar(c) Or c = "_" Then
            pos = pos + 1
        Else
            ' Type suffixes on identifiers
            If c = "$" Or c = "%" Or c = "&" Or c = "!" Or c = "#" Or c = "@" Then
                pos = pos + 1
            End If
            Exit Do
        End If
    Loop

    ScanWord = Mid$(sLine, startPos, pos - startPos)
End Function

' ---------------------------------------------------------------------------
' Character classification helpers
' ---------------------------------------------------------------------------
Private Function IsAlphaChar(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = Asc(UCase$(ch))
    IsAlphaChar = (c >= 65 And c <= 90)  ' A-Z
End Function

Private Function IsDigitChar(ByVal ch As String) As Boolean
    Dim c As Long
    If Len(ch) = 0 Then Exit Function
    c = Asc(ch)
    IsDigitChar = (c >= 48 And c <= 57)  ' 0-9
End Function

' ---------------------------------------------------------------------------
' Block Matching Analysis
' ---------------------------------------------------------------------------
Private Function CheckBlockMatching(ByVal tokens As Collection, _
                                     ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim stack As New clsBlockStack
    Dim i As Long
    Dim tk As clsToken
    Dim prevTk As clsToken
    Dim lLower As Long
    lLower = LBound(vLines)

    ' Track tokens on current logical line for single-line If detection
    Dim lineTokens As New Collection
    Dim currentLine As Long
    currentLine = 0

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        ' Track logical lines
        If tk.Line <> currentLine Then
            ' Process previous line's tokens for single-line If
            ProcessLineForBlocks lineTokens, stack, errors, vLines, lLower
            Set lineTokens = New Collection
            currentLine = tk.Line
        End If

        If tk.TokenType <> tkComment And tk.TokenType <> tkNewline Then
            lineTokens.Add tk
        End If

        If tk.TokenType = tkNewline Then
            ' Will be processed at start of next line or end
        End If
    Next i

    ' Process the last line
    ProcessLineForBlocks lineTokens, stack, errors, vLines, lLower

    ' Check for unclosed blocks
    Dim unclosed As Collection
    Set unclosed = stack.GetUnclosedBlocks
    Dim v As Variant
    For Each v In unclosed
        Dim pe As New clsParserError
        Dim sBlockType As String
        sBlockType = v(0)
        pe.Init CLng(v(1)), 1, sevError, "BLK0" & GetBlockRuleNum(sBlockType), _
            sBlockType & " at line " & v(1) & " has no matching End " & ProperCase(sBlockType), _
            "Add 'End " & ProperCase(sBlockType) & "' to close this block", _
            GetSourceLine(vLines, CLng(v(1)), lLower)
        errors.Add pe
    Next v

    Set CheckBlockMatching = errors
End Function

' ---------------------------------------------------------------------------
' Process a single logical line's tokens for block matching
' ---------------------------------------------------------------------------
Private Sub ProcessLineForBlocks(ByVal lineTokens As Collection, _
                                  ByVal stack As clsBlockStack, _
                                  ByVal errors As Collection, _
                                  ByRef vLines() As String, _
                                  ByVal lLower As Long)
    If lineTokens.Count = 0 Then Exit Sub

    Dim i As Long
    Dim tk As clsToken
    Dim lineNum As Long
    Set tk = lineTokens(1)
    lineNum = tk.Line

    ' Build array of keyword values on this line for pattern matching
    Dim kwList As New Collection
    For i = 1 To lineTokens.Count
        Set tk = lineTokens(i)
        If tk.TokenType = tkKeyword Then
            kwList.Add UCase$(tk.Value)
        End If
    Next i

    ' Check for block openers and closers
    For i = 1 To lineTokens.Count
        Set tk = lineTokens(i)
        If tk.TokenType <> tkKeyword Then GoTo NextToken

        Dim sUpper As String
        sUpper = UCase$(tk.Value)

        Select Case sUpper
            Case "SUB"
                ' Check it's not "End Sub" or "Exit Sub"
                If Not IsPrecededBy(lineTokens, i, "END") And _
                   Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    Dim subName As String
                    subName = GetNextIdentifier(lineTokens, i)
                    stack.Push "SUB", lineNum, subName
                End If

            Case "FUNCTION"
                If Not IsPrecededBy(lineTokens, i, "END") And _
                   Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    stack.Push "FUNCTION", lineNum, GetNextIdentifier(lineTokens, i)
                End If

            Case "PROPERTY"
                If Not IsPrecededBy(lineTokens, i, "END") And _
                   Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    stack.Push "PROPERTY", lineNum, GetNextIdentifier(lineTokens, i + 1)
                End If

            Case "IF"
                ' Determine if single-line or multi-line If
                If Not IsSingleLineIf(lineTokens, i) Then
                    stack.Push "IF", lineNum
                End If

            Case "FOR"
                If Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    stack.Push "FOR", lineNum
                End If

            Case "DO"
                If Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    stack.Push "DO", lineNum
                End If

            Case "WHILE"
                ' "While" at start of statement (not "Do While")
                If Not IsPrecededBy(lineTokens, i, "DO") And _
                   Not IsPrecededBy(lineTokens, i, "LOOP") Then
                    stack.Push "WHILE", lineNum
                End If

            Case "WITH"
                If Not IsPrecededBy(lineTokens, i, "END") Then
                    stack.Push "WITH", lineNum
                End If

            Case "SELECT"
                If IsFollowedBy(lineTokens, i, "CASE") Then
                    stack.Push "SELECT", lineNum
                End If

            Case "TYPE"
                If Not IsPrecededBy(lineTokens, i, "END") Then
                    ' Check it's a Type definition, not "As Type"
                    If Not IsPrecededBy(lineTokens, i, "AS") Then
                        stack.Push "TYPE", lineNum, GetNextIdentifier(lineTokens, i)
                    End If
                End If

            Case "ENUM"
                If Not IsPrecededBy(lineTokens, i, "END") Then
                    stack.Push "ENUM", lineNum, GetNextIdentifier(lineTokens, i)
                End If

            ' -- Block closers --
            Case "END"
                Dim sNextKw As String
                sNextKw = GetNextKeywordValue(lineTokens, i)
                If Len(sNextKw) > 0 Then
                    Dim sExpected As String
                    sExpected = MapEndToBlockType(sNextKw)
                    If Len(sExpected) > 0 Then
                        MatchBlockClose stack, sExpected, lineNum, errors, vLines, lLower
                    End If
                End If

            Case "NEXT"
                If Not IsPrecededBy(lineTokens, i, "EXIT") Then
                    MatchBlockClose stack, "FOR", lineNum, errors, vLines, lLower
                End If

            Case "LOOP"
                MatchBlockClose stack, "DO", lineNum, errors, vLines, lLower

            Case "WEND"
                MatchBlockClose stack, "WHILE", lineNum, errors, vLines, lLower

        End Select

NextToken:
    Next i
End Sub

' ---------------------------------------------------------------------------
' Try to match a block closer against the stack
' ---------------------------------------------------------------------------
Private Sub MatchBlockClose(ByVal stack As clsBlockStack, _
                             ByVal sExpected As String, _
                             ByVal lineNum As Long, _
                             ByVal errors As Collection, _
                             ByRef vLines() As String, _
                             ByVal lLower As Long)
    Dim sType As String
    Dim lLine As Long
    Dim sName As String

    If stack.IsEmpty Then
        ' Orphaned closer
        Dim pe As New clsParserError
        pe.Init lineNum, 1, sevError, "BLK012", _
            "End " & ProperCase(sExpected) & " at line " & lineNum & " has no matching opening statement", _
            "Remove this statement or add the matching opener above", _
            GetSourceLine(vLines, lineNum, lLower)
        errors.Add pe
    Else
        stack.Pop sType, lLine, sName
        If sType <> sExpected Then
            Dim pe2 As New clsParserError
            pe2.Init lineNum, 1, sevError, "BLK013", _
                "Expected End " & ProperCase(sType) & " (opened at line " & lLine & _
                "), got End " & ProperCase(sExpected), _
                "Check your block nesting", _
                GetSourceLine(vLines, lineNum, lLower)
            errors.Add pe2
        End If
    End If
End Sub

' ---------------------------------------------------------------------------
' Single-line If detection: If...Then <code> on same line
' ---------------------------------------------------------------------------
Private Function IsSingleLineIf(ByVal lineTokens As Collection, _
                                 ByVal ifIndex As Long) As Boolean
    ' Find "Then" on this line after the If
    Dim i As Long
    Dim foundThen As Boolean
    foundThen = False
    Dim thenIndex As Long

    For i = ifIndex + 1 To lineTokens.Count
        Dim tk As clsToken
        Set tk = lineTokens(i)
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = "THEN" Then
            foundThen = True
            thenIndex = i
            Exit For
        End If
    Next i

    If Not foundThen Then
        IsSingleLineIf = False
        Exit Function
    End If

    ' Check if there are non-whitespace tokens after "Then"
    For i = thenIndex + 1 To lineTokens.Count
        Set tk = lineTokens(i)
        If tk.TokenType <> tkWhitespace And tk.TokenType <> tkComment Then
            IsSingleLineIf = True
            Exit Function
        End If
    Next i

    IsSingleLineIf = False
End Function

' ---------------------------------------------------------------------------
' Check parentheses and quote matching
' ---------------------------------------------------------------------------
Private Function CheckParentheses(ByVal tokens As Collection, _
                                   ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)
    Dim parenDepth As Long
    parenDepth = 0
    Dim parenOpenLine As Long
    Dim parenOpenCol As Long
    Dim i As Long
    Dim tk As clsToken
    Dim currentLine As Long
    currentLine = 0
    Dim lineParenDepth As Long

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        If tk.Line <> currentLine Then
            currentLine = tk.Line
            lineParenDepth = 0
        End If

        If tk.TokenType = tkPunctuation Then
            If tk.Value = "(" Then
                If parenDepth = 0 Then
                    parenOpenLine = tk.Line
                    parenOpenCol = tk.Column
                End If
                parenDepth = parenDepth + 1
            ElseIf tk.Value = ")" Then
                parenDepth = parenDepth - 1
                If parenDepth < 0 Then
                    Dim pe As New clsParserError
                    pe.Init tk.Line, tk.Column, sevError, "PAR002", _
                        "Unmatched closing parenthesis ')'", _
                        "Add matching '(' or remove this ')'", _
                        GetSourceLine(vLines, tk.Line, lLower)
                    errors.Add pe
                    parenDepth = 0  ' Reset
                End If
            End If
        End If

        ' Check for unterminated strings
        If tk.TokenType = tkStringLit Then
            Dim sVal As String
            sVal = tk.Value
            If Left$(sVal, 1) = """" Then
                If Right$(sVal, 1) <> """" Or Len(sVal) < 2 Then
                    Dim pe2 As New clsParserError
                    pe2.Init tk.Line, tk.Column, sevError, "PAR003", _
                        "Unterminated string literal", _
                        "Add closing double-quote", _
                        GetSourceLine(vLines, tk.Line, lLower)
                    errors.Add pe2
                End If
            End If
        End If
    Next i

    ' Check for unclosed parens at end
    If parenDepth > 0 Then
        Dim pe3 As New clsParserError
        pe3.Init parenOpenLine, parenOpenCol, sevError, "PAR001", _
            "Unmatched opening parenthesis '(' (opened at line " & parenOpenLine & ")", _
            "Add matching ')' or remove this '('", _
            GetSourceLine(vLines, parenOpenLine, lLower)
        errors.Add pe3
    End If

    Set CheckParentheses = errors
End Function

' ---------------------------------------------------------------------------
' Variable declaration analysis (Option Explicit simulation)
' ---------------------------------------------------------------------------
Private Function CheckVariables(ByVal tokens As Collection, _
                                 ByRef vLines() As String) As Collection
    Dim errors As New Collection
    Dim lLower As Long
    lLower = LBound(vLines)

    ' Check if Option Explicit is present
    Dim bOptionExplicit As Boolean
    bOptionExplicit = HasOptionExplicit(vLines, lLower)

    ' Track declared and used variables per scope
    Dim moduleDeclared As Object  ' Dictionary
    Set moduleDeclared = CreateObject("Scripting.Dictionary")
    moduleDeclared.CompareMode = vbTextCompare

    Dim scopeDeclared As Object
    Set scopeDeclared = CreateObject("Scripting.Dictionary")
    scopeDeclared.CompareMode = vbTextCompare

    Dim scopeUsed As Object
    Set scopeUsed = CreateObject("Scripting.Dictionary")
    scopeUsed.CompareMode = vbTextCompare

    Dim scopeParams As Object
    Set scopeParams = CreateObject("Scripting.Dictionary")
    scopeParams.CompareMode = vbTextCompare

    Dim bInProcedure As Boolean
    bInProcedure = False
    Dim bInDimLine As Boolean
    Dim bAfterAs As Boolean
    Dim bInParamList As Boolean
    Dim procStartLine As Long

    Dim i As Long
    Dim tk As clsToken
    Dim prevKw As String

    For i = 1 To tokens.Count
        Set tk = tokens(i)

        If tk.TokenType = tkKeyword Then
            Dim sUp As String
            sUp = UCase$(tk.Value)

            Select Case sUp
                Case "SUB", "FUNCTION", "PROPERTY"
                    If Not IsPrecededByToken(tokens, i, "END") And _
                       Not IsPrecededByToken(tokens, i, "EXIT") Then
                        ' Entering a procedure - check previous scope
                        If bInProcedure And bOptionExplicit Then
                            CheckUndeclaredVars scopeDeclared, scopeUsed, scopeParams, _
                                moduleDeclared, errors, vLines, lLower
                        End If
                        bInProcedure = True
                        procStartLine = tk.Line
                        Set scopeDeclared = CreateObject("Scripting.Dictionary")
                        scopeDeclared.CompareMode = vbTextCompare
                        Set scopeUsed = CreateObject("Scripting.Dictionary")
                        scopeUsed.CompareMode = vbTextCompare
                        Set scopeParams = CreateObject("Scripting.Dictionary")
                        scopeParams.CompareMode = vbTextCompare
                        bInParamList = True
                    End If

                    If IsPrecededByToken(tokens, i, "END") Then
                        ' Leaving a procedure
                        If bInProcedure And bOptionExplicit Then
                            CheckUndeclaredVars scopeDeclared, scopeUsed, scopeParams, _
                                moduleDeclared, errors, vLines, lLower
                        End If
                        bInProcedure = False
                    End If

                Case "DIM", "STATIC", "REDIM"
                    bInDimLine = True
                    bAfterAs = False

                Case "PRIVATE", "PUBLIC"
                    bInDimLine = True
                    bAfterAs = False

                Case "CONST"
                    bInDimLine = True
                    bAfterAs = False

                Case "AS"
                    bAfterAs = True

                Case "SET", "LET"
                    ' Next identifier is being assigned
                    bAfterAs = False
                    bInDimLine = False
            End Select

            prevKw = sUp

        ElseIf tk.TokenType = tkIdentifier Then
            Dim sName As String
            sName = tk.Value

            If bInParamList And bInProcedure Then
                scopeParams(sName) = tk.Line
            ElseIf bInDimLine And Not bAfterAs Then
                ' This is a variable being declared
                If bInProcedure Then
                    If scopeDeclared.Exists(sName) Then
                        ' Duplicate declaration
                        Dim pe As New clsParserError
                        pe.Init tk.Line, tk.Column, sevWarning, "SYN006", _
                            "Variable '" & sName & "' is declared more than once in this scope", _
                            "Remove the duplicate declaration", _
                            GetSourceLine(vLines, tk.Line, lLower)
                        errors.Add pe
                    Else
                        scopeDeclared(sName) = tk.Line
                    End If
                Else
                    moduleDeclared(sName) = tk.Line
                End If
            ElseIf Not bInDimLine And bInProcedure Then
                ' Variable being used
                If Not scopeUsed.Exists(sName) Then
                    scopeUsed(sName) = tk.Line
                End If
            End If

        ElseIf tk.TokenType = tkNewline Then
            bInDimLine = False
            bAfterAs = False
            If bInParamList Then
                ' Check if we passed the closing paren of the param list
                ' Simple heuristic: param list ends at first newline after proc declaration
                bInParamList = False
            End If

        ElseIf tk.TokenType = tkPunctuation Then
            If tk.Value = ")" And bInParamList Then
                bInParamList = False
            End If
        End If
    Next i

    ' Final scope check
    If bInProcedure And bOptionExplicit Then
        CheckUndeclaredVars scopeDeclared, scopeUsed, scopeParams, _
            moduleDeclared, errors, vLines, lLower
    End If

    Set CheckVariables = errors
End Function

' ---------------------------------------------------------------------------
' Helper: Check for undeclared variables in current scope
' ---------------------------------------------------------------------------
Private Sub CheckUndeclaredVars(ByVal scopeDeclared As Object, _
                                 ByVal scopeUsed As Object, _
                                 ByVal scopeParams As Object, _
                                 ByVal moduleDeclared As Object, _
                                 ByVal errors As Collection, _
                                 ByRef vLines() As String, _
                                 ByVal lLower As Long)
    ' Check for used but undeclared
    Dim vKey As Variant
    For Each vKey In scopeUsed.Keys
        Dim sVar As String
        sVar = CStr(vKey)
        If Not scopeDeclared.Exists(sVar) And _
           Not scopeParams.Exists(sVar) And _
           Not moduleDeclared.Exists(sVar) And _
           Not IsBuiltInIdentifier(sVar) Then
            Dim pe As New clsParserError
            pe.Init CLng(scopeUsed(vKey)), 1, sevError, "VAR001", _
                "Variable '" & sVar & "' is used but not declared (Option Explicit is on)", _
                "Add 'Dim " & sVar & " As ...' declaration", _
                GetSourceLine(vLines, CLng(scopeUsed(vKey)), lLower)
            errors.Add pe
        End If
    Next vKey

    ' Check for declared but unused
    For Each vKey In scopeDeclared.Keys
        sVar = CStr(vKey)
        If Not scopeUsed.Exists(sVar) Then
            Dim pe2 As New clsParserError
            pe2.Init CLng(scopeDeclared(vKey)), 1, sevInfo, "VAR004", _
                "Variable '" & sVar & "' is declared but never used", _
                "Remove unused variable or use it", _
                GetSourceLine(vLines, CLng(scopeDeclared(vKey)), lLower)
            errors.Add pe2
        End If
    Next vKey
End Sub

' ---------------------------------------------------------------------------
' Helper: Check if Option Explicit is present
' ---------------------------------------------------------------------------
Private Function HasOptionExplicit(ByRef vLines() As String, ByVal lLower As Long) As Boolean
    Dim i As Long
    For i = lLower To UBound(vLines)
        Dim sLine As String
        sLine = Trim$(vLines(i))
        If UCase$(sLine) = "OPTION EXPLICIT" Then
            HasOptionExplicit = True
            Exit Function
        End If
        ' Stop checking after we hit a Sub/Function (Option must be at module level)
        If LCase$(Left$(sLine, 4)) = "sub " Or _
           LCase$(Left$(sLine, 9)) = "function " Or _
           LCase$(Left$(sLine, 9)) = "property " Then
            Exit For
        End If
    Next i
    HasOptionExplicit = False
End Function

' ---------------------------------------------------------------------------
' Helper: Check if an identifier is a built-in (not requiring declaration)
' ---------------------------------------------------------------------------
Private Function IsBuiltInIdentifier(ByVal sName As String) As Boolean
    Dim sUp As String
    sUp = UCase$(sName)
    Select Case sUp
        Case "ME", "ERR", "DEBUG", "APPLICATION", "THISWORKBOOK", "ACTIVEWORKBOOK", _
             "ACTIVESHEET", "ACTIVECELL", "SELECTION", "NOTHING", "EMPTY", "NULL", _
             "VBNEWLINE", "VBCRLF", "VBLF", "VBCR", "VBTAB", "VBNULLCHAR", _
             "VBNULLSTRING", "VBOBJECTERROR", "XLUP", "XLDOWN", "XLTOLEFT", "XLTORIGHT"
            IsBuiltInIdentifier = True
        Case Else
            ' Functions, objects, etc. - be lenient
            If Len(sUp) <= 2 Then
                ' Very short names might be loop vars, allow
                IsBuiltInIdentifier = False
            Else
                IsBuiltInIdentifier = False
            End If
    End Select
End Function

' ---------------------------------------------------------------------------
' Utility helpers
' ---------------------------------------------------------------------------
Private Function IsPrecededBy(ByVal lineTokens As Collection, ByVal idx As Long, _
                               ByVal sKeyword As String) As Boolean
    If idx <= 1 Then Exit Function
    Dim j As Long
    For j = idx - 1 To 1 Step -1
        Dim tk As clsToken
        Set tk = lineTokens(j)
        If tk.TokenType = tkWhitespace Then GoTo NextJ
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = sKeyword Then
            IsPrecededBy = True
            Exit Function
        Else
            Exit Function
        End If
NextJ:
    Next j
End Function

Private Function IsPrecededByToken(ByVal tokens As Collection, ByVal idx As Long, _
                                    ByVal sKeyword As String) As Boolean
    If idx <= 1 Then Exit Function
    Dim j As Long
    For j = idx - 1 To 1 Step -1
        Dim tk As clsToken
        Set tk = tokens(j)
        If tk.TokenType = tkWhitespace Or tk.TokenType = tkNewline Then GoTo NextJ2
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = sKeyword Then
            IsPrecededByToken = True
            Exit Function
        Else
            Exit Function
        End If
NextJ2:
    Next j
End Function

Private Function IsFollowedBy(ByVal lineTokens As Collection, ByVal idx As Long, _
                                ByVal sKeyword As String) As Boolean
    If idx >= lineTokens.Count Then Exit Function
    Dim j As Long
    For j = idx + 1 To lineTokens.Count
        Dim tk As clsToken
        Set tk = lineTokens(j)
        If tk.TokenType = tkWhitespace Then GoTo NextJ3
        If tk.TokenType = tkKeyword And UCase$(tk.Value) = sKeyword Then
            IsFollowedBy = True
            Exit Function
        Else
            Exit Function
        End If
NextJ3:
    Next j
End Function

Private Function GetNextIdentifier(ByVal lineTokens As Collection, _
                                    ByVal afterIdx As Long) As String
    Dim j As Long
    For j = afterIdx + 1 To lineTokens.Count
        Dim tk As clsToken
        Set tk = lineTokens(j)
        If tk.TokenType = tkIdentifier Then
            GetNextIdentifier = tk.Value
            Exit Function
        ElseIf tk.TokenType = tkKeyword Then
            ' Might be Get/Let/Set after Property
            If UCase$(tk.Value) = "GET" Or UCase$(tk.Value) = "LET" Or UCase$(tk.Value) = "SET" Then
                ' Continue to find the actual name
            Else
                Exit Function
            End If
        End If
    Next j
End Function

Private Function GetNextKeywordValue(ByVal lineTokens As Collection, _
                                      ByVal afterIdx As Long) As String
    Dim j As Long
    For j = afterIdx + 1 To lineTokens.Count
        Dim tk As clsToken
        Set tk = lineTokens(j)
        If tk.TokenType = tkKeyword Then
            GetNextKeywordValue = UCase$(tk.Value)
            Exit Function
        ElseIf tk.TokenType <> tkWhitespace Then
            Exit Function
        End If
    Next j
End Function

Private Function MapEndToBlockType(ByVal sAfterEnd As String) As String
    Select Case UCase$(sAfterEnd)
        Case "SUB":      MapEndToBlockType = "SUB"
        Case "FUNCTION": MapEndToBlockType = "FUNCTION"
        Case "PROPERTY": MapEndToBlockType = "PROPERTY"
        Case "IF":       MapEndToBlockType = "IF"
        Case "WITH":     MapEndToBlockType = "WITH"
        Case "SELECT":   MapEndToBlockType = "SELECT"
        Case "TYPE":     MapEndToBlockType = "TYPE"
        Case "ENUM":     MapEndToBlockType = "ENUM"
        Case Else:       MapEndToBlockType = ""
    End Select
End Function

Private Function GetBlockRuleNum(ByVal sBlockType As String) As String
    Select Case sBlockType
        Case "SUB":      GetBlockRuleNum = "01"
        Case "FUNCTION": GetBlockRuleNum = "02"
        Case "IF":       GetBlockRuleNum = "03"
        Case "FOR":      GetBlockRuleNum = "04"
        Case "DO":       GetBlockRuleNum = "05"
        Case "WHILE":    GetBlockRuleNum = "06"
        Case "WITH":     GetBlockRuleNum = "07"
        Case "SELECT":   GetBlockRuleNum = "08"
        Case "PROPERTY": GetBlockRuleNum = "09"
        Case "TYPE":     GetBlockRuleNum = "10"
        Case "ENUM":     GetBlockRuleNum = "11"
        Case Else:       GetBlockRuleNum = "00"
    End Select
End Function

Private Function ProperCase(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    ProperCase = UCase$(Left$(s, 1)) & LCase$(Mid$(s, 2))
End Function

Private Function GetSourceLine(ByRef vLines() As String, ByVal lineNum As Long, _
                                ByVal lLower As Long) As String
    Dim idx As Long
    idx = lLower + lineNum - 1
    If idx >= LBound(vLines) And idx <= UBound(vLines) Then
        GetSourceLine = vLines(idx)
    End If
End Function

Private Sub AppendErrors(ByVal target As Collection, ByVal source As Collection)
    Dim v As Variant
    For Each v In source
        target.Add v
    Next v
End Sub
