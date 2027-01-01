Attribute VB_Name = "Tools_RegexEngine_Api"
Option Explicit

' The string-level API of Tools_RegexEngine. build_regex_engine.py puts the
' declarations above the engine's and the procedures after them; this file is
' not a module of its own.

Private Const MODULE_NAME As String = "Tools_RegexEngine"

' VBScript.RegExp's errors, raised for a pattern it rejects
Private Const VBS_SYNTAX As Long = 5017       ' Syntax error in regular expression
Private Const VBS_QUANTIFIER As Long = 5018   ' Unexpected quantifier
Private Const VBS_BRACKET As Long = 5019      ' Expected ']' in regular expression
Private Const VBS_PAREN As Long = 5020        ' Expected ')' in regular expression
Private Const VBS_RANGE As Long = 5021        ' Invalid range in character set
Private Const VBS_OUT_OF_MEMORY As Long = 7   ' what RegExp raises when its backtracking runs away

' VBScript's \s, written for the inside of an engine class
Private Const VBS_SPACES As String = "\t\n\v\f\r "

' What the last token of the pattern was (VbsToEngine)
Private Const PREV_NONE As Long = 0           ' nothing to repeat: start, (, |, ^, $, \b
Private Const PREV_ATOM As Long = 1           ' something a quantifier may follow
Private Const PREV_QUANT As Long = 2          ' a quantifier; only ? (lazy) may follow
Private Const PREV_LAZY As Long = 3           ' a lazy quantifier; nothing may follow

'-------------------------------------------------------
' Function: RegexEngineTest
' Purpose:  True when the pattern matches somewhere in the text
'
' Parameters:
'   Pattern    - the regular expression
'   Text       - the text to search
'   IgnoreCase - True for a case-insensitive search. Default False
'   MultiLine  - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   Boolean - True when there is a match
'
' Usage:
'   If RegexEngineTest("^\d+$", s) Then Debug.Print "digits only"
'-------------------------------------------------------
Public Function RegexEngineTest(ByVal Pattern As String, ByVal Text As String, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As Boolean
    Dim Rx As RegexTy
    Dim St As MatcherStateTy

    CompileForApi Rx, Pattern, IgnoreCase
    InitializeMatcherState St, localMatch:=True, multiline:=MultiLine
    RegexEngineTest = NextMatch(St, Rx, Text)
End Function

'-------------------------------------------------------
' Function: RegexEngineExecute
' Purpose:  The matches of a pattern, as RegExp.Execute finds them
'
' Description:
'   Returns a 0-based array with one element per match; each element is
'   a 0-based array: (0) the matched text, (1) its FirstIndex (0-based,
'   as RegExp's), (2) its length, (3) a 0-based array of the sub-match
'   texts (Empty for a group that took no part in the match), or an
'   empty array when the pattern has no groups. No match: an empty
'   array (UBound -1).
'
' Parameters:
'   Pattern      - the regular expression
'   Text         - the text to search
'   GlobalSearch - True for every match, False for the first only. Default True
'   IgnoreCase   - True for a case-insensitive search. Default False
'   MultiLine    - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   Variant - the array of matches
'
' Usage:
'   m = RegexEngineExecute("(\d)(\d)", "a12 b34")
'   Debug.Print m(1)(0), m(1)(1), m(1)(3)(0)    ' "34", 5, "3"
'-------------------------------------------------------
Public Function RegexEngineExecute(ByVal Pattern As String, ByVal Text As String, _
    Optional ByVal GlobalSearch As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As Variant
    Dim Rx As RegexTy
    Dim St As MatcherStateTy
    Dim Found() As Variant
    Dim n As Long

    CompileForApi Rx, Pattern, IgnoreCase
    InitializeMatcherState St, localMatch:=Not GlobalSearch, multiline:=MultiLine
    ReDim Found(0 To 15)
    Do While NextMatch(St, Rx, Text)
        If n > UBound(Found) Then ReDim Preserve Found(0 To 2 * n)
        Found(n) = MatchAsArray(St, Text)
        n = n + 1
    Loop
    If n = 0 Then
        RegexEngineExecute = Array()
    Else
        ReDim Preserve Found(0 To n - 1)
        RegexEngineExecute = Found
    End If
End Function

'-------------------------------------------------------
' Function: RegexEngineReplace
' Purpose:  Replaces the matches of a pattern, as RegExp.Replace does
'
' Parameters:
'   Pattern       - the regular expression
'   Text          - the text to search
'   Replacement   - the replacement; $1-$99, $&, $`, $' and $$ as in RegExp
'   GlobalReplace - True replaces every match, False the first only. Default True
'   IgnoreCase    - True for a case-insensitive search. Default False
'   MultiLine     - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   String - the text after replacement; Text unchanged when nothing matches
'
' Usage:
'   s = RegexEngineReplace("\s+", "a  b   c", " ")      ' "a b c"
'-------------------------------------------------------
Public Function RegexEngineReplace(ByVal Pattern As String, ByVal Text As String, _
    ByVal Replacement As String, _
    Optional ByVal GlobalReplace As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As String
    Dim Ms As Variant
    Dim Result As String
    Dim Last As Long
    Dim i As Long

    Ms = RegexEngineExecute(Pattern, Text, GlobalReplace, IgnoreCase, MultiLine)
    Last = 1
    For i = 0 To UBound(Ms)
        Result = Result & Mid$(Text, Last, Ms(i)(1) + 1 - Last) & FillInVbs(Ms(i), Replacement, Text)
        Last = Ms(i)(1) + Ms(i)(2) + 1
    Next i
    RegexEngineReplace = Result & Mid$(Text, Last)
End Function

'-------------------------------------------------------
' Function: NextMatch
' Purpose:  The engine's MatchNext, raising error 7 when a search runs away
'
' Description:
'   The backtracking matcher gives up after its step limit. MatchNext then
'   reports "no match" unless asked to raise; this asks, and turns the
'   engine's step-limit error into 7 ("Out of memory"), which RegExp raises
'   when its own backtracking runs away.
'
' Parameters:
'   St   - the matcher state
'   Rx   - the compiled regex
'   Text - the text searched
'
' Returns:
'   Boolean - True when a further match was found
'
' Usage:
'   Private: Do While NextMatch(St, Rx, Text)
'-------------------------------------------------------
Private Function NextMatch(ByRef St As MatcherStateTy, ByRef Rx As RegexTy, ByRef Text As String) As Boolean
    On Error GoTo Failed
    NextMatch = MatchNext(St, Rx, Text, raiseOnLimit:=True)
    Exit Function
Failed:
    If Err.Number = REGEX_ERR_STEP_LIMIT Then
        Err.Raise VBS_OUT_OF_MEMORY, MODULE_NAME, "Out of memory (the search passed the engine's step limit)"
    End If
    Err.Raise Err.Number, Err.Source, Err.Description
End Function

'-------------------------------------------------------
' Sub: CompileForApi
' Purpose:  Compiles a VBScript pattern for the string-level API
'
' Description:
'   Translates the pattern from VBScript's syntax to the engine's
'   (VbsToEngine), which raises VBScript's own error for a pattern
'   VBScript rejects. An error the engine still raises becomes 5017.
'
' Parameters:
'   Rx         - receives the compiled regex
'   Pattern    - the regular expression, VBScript syntax
'   IgnoreCase - True for a case-insensitive regex
'
' Usage:
'   Private: CompileForApi Rx, "\d+", False
'-------------------------------------------------------
Private Sub CompileForApi(ByRef Rx As RegexTy, ByVal Pattern As String, ByVal IgnoreCase As Boolean)
    Dim Translated As String

    Translated = VbsToEngine(Pattern)
    On Error GoTo EngineRejected
    InitializeRegex Rx, Translated, caseInsensitive:=IgnoreCase
    Exit Sub
EngineRejected:
    Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
End Sub

'-------------------------------------------------------
' Function: VbsToEngine
' Purpose:  A VBScript.RegExp pattern rewritten in the engine's syntax
'
' Description:
'   Reads the pattern as VBScript does and writes what the engine needs
'   for the same matches (measured 26-11-23):
'     .        any character but LF            -> [^\n]
'     \s \S    only [\t\n\v\f\r ] are spaces   -> that class, inside or
'                                                 outside [...]
'     \n (1-9) a back reference when that many groups are open so far
'              (two digits first); otherwise octal, up to 3 digits and
'              255 (\400 is \40 then 0); \8 \9 are the digits
'     \0...    octal the same way
'     \x \u    without 2 / 4 hex digits: the letter itself
'     \cX      X a letter: control character; \c at the end: NUL;
'              \c before another character: never matches
'     \k \p... any other escaped letter is the letter itself
'     {        a quantifier only as {n}, {n,} or {n,m}; otherwise literal
'     [ ] ...  a ] right after [ or [^ is literal; after a class escape
'              (\d, \s...) a - is literal
'   It raises VBScript's errors: 5017 syntax error (unbalanced ")",
'   {n,m} with n > m, a trailing \), 5018 unexpected quantifier (nothing
'   to repeat, or a quantifier after a quantifier), 5019 expected "]",
'   5020 expected ")", 5021 invalid range in a character set.
'   What the engine has and VBScript has not - lookbehind, named
'   groups, (?i) - passes through unchanged.
'
' Parameters:
'   Pattern - the pattern, VBScript syntax
'
' Returns:
'   String - the same pattern in the engine's syntax
'
' Usage:
'   Private: s = VbsToEngine("a.b")    ' "a[^\n]b"
'-------------------------------------------------------
Private Function VbsToEngine(ByVal Pattern As String) As String
    Dim Out As String
    Dim i As Long
    Dim n As Long
    Dim c As String
    Dim Opened As Long
    Dim Depth As Long
    Dim Prev As Long        ' what the last token was: PREV_NONE, PREV_ATOM, PREV_QUANT, PREV_LAZY
    Dim Q As String

    n = Len(Pattern)
    i = 1
    Prev = PREV_NONE
    Do While i <= n
        c = Mid$(Pattern, i, 1)
        Select Case c
            Case "\"
                If i = n Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                Out = Out & EscapeOutside(Pattern, i, Opened, Prev)
            Case "."
                Out = Out & "[^\n]"
                Prev = PREV_ATOM
                i = i + 1
            Case "["
                Out = Out & TranslateClass(Pattern, i)
                Prev = PREV_ATOM
            Case "("
                Depth = Depth + 1
                Prev = PREV_NONE
                If Mid$(Pattern, i + 1, 1) <> "?" Then
                    Opened = Opened + 1
                    Out = Out & c
                    i = i + 1
                Else
                    ' (?: (?= (?! (?<= (?<! (?<name>: copied as one token; any
                    ' other (? goes to the engine as it is
                    Select Case Mid$(Pattern, i + 2, 1)
                        Case ":", "=", "!"
                            Out = Out & Mid$(Pattern, i, 3)
                            i = i + 3
                        Case "<"
                            If Mid$(Pattern, i + 3, 1) = "=" Or Mid$(Pattern, i + 3, 1) = "!" Then
                                Out = Out & Mid$(Pattern, i, 4)
                                i = i + 4
                            Else
                                ' a named group is numbered too; no > is
                                ' VBScript's syntax error, not "expected )"
                                If InStr(i + 3, Pattern, ">") = 0 Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                                Opened = Opened + 1
                                Out = Out & Mid$(Pattern, i, 3)
                                i = i + 3
                            End If
                        Case ""
                            Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                        Case Else
                            Out = Out & "(?"
                            i = i + 2
                    End Select
                End If
            Case ")"
                If Depth = 0 Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
                Depth = Depth - 1
                Out = Out & c
                Prev = PREV_ATOM
                i = i + 1
            Case "*", "+", "?"
                If Prev = PREV_QUANT And c = "?" Then
                    Prev = PREV_LAZY
                ElseIf Prev = PREV_ATOM Then
                    Prev = PREV_QUANT
                Else
                    Err.Raise VBS_QUANTIFIER, MODULE_NAME, "Unexpected quantifier"
                End If
                Out = Out & c
                i = i + 1
            Case "{"
                Q = BraceQuantifier(Pattern, i)
                If Len(Q) = 0 Then
                    Out = Out & "\{"
                    Prev = PREV_ATOM
                    i = i + 1
                ElseIf Prev = PREV_ATOM Then
                    Out = Out & Q
                    Prev = PREV_QUANT
                Else
                    Err.Raise VBS_QUANTIFIER, MODULE_NAME, "Unexpected quantifier"
                End If
            Case "}", "]"
                Out = Out & "\" & c
                Prev = PREV_ATOM
                i = i + 1
            Case "^", "$"
                Out = Out & c
                Prev = PREV_NONE
                i = i + 1
            Case "|"
                Out = Out & c
                Prev = PREV_NONE
                i = i + 1
            Case Else
                Out = Out & c
                Prev = PREV_ATOM
                i = i + 1
        End Select
    Loop
    If Depth > 0 Then Err.Raise VBS_PAREN, MODULE_NAME, "Expected ')' in regular expression"
    VbsToEngine = Out
End Function

'-------------------------------------------------------
' Function: EscapeOutside
' Purpose:  One escape outside a character class, translated
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past the escape
'   Opened  - the groups opened so far (for back references)
'   Prev    - set to what the escape is: PREV_ATOM or PREV_NONE (\b \B)
'
' Returns:
'   String - the escape in the engine's syntax
'
' Usage:
'   Private: Out = Out & EscapeOutside(Pattern, i, Opened, Prev)
'-------------------------------------------------------
Private Function EscapeOutside(ByRef Pattern As String, ByRef i As Long, ByVal Opened As Long, ByRef Prev As Long) As String
    Dim d As String
    Dim Two As Long

    d = Mid$(Pattern, i + 1, 1)
    Prev = PREV_ATOM
    Select Case d
        Case "s"
            EscapeOutside = "[" & VBS_SPACES & "]"
            i = i + 2
        Case "S"
            EscapeOutside = "[^" & VBS_SPACES & "]"
            i = i + 2
        Case "b", "B"
            EscapeOutside = "\" & d
            Prev = PREV_NONE
            i = i + 2
        Case "1" To "9"
            Two = 0
            If Mid$(Pattern, i + 2, 1) Like "#" Then Two = CLng(Mid$(Pattern, i + 1, 2))
            If Two >= 10 And Two <= Opened Then
                EscapeOutside = "(?:\" & Two & ")"
                i = i + 3
            ElseIf CLng(d) <= Opened Then
                EscapeOutside = "(?:\" & d & ")"
                i = i + 2
            Else
                EscapeOutside = OctalOrDigit(Pattern, i)
            End If
        Case "0"
            EscapeOutside = OctalOrDigit(Pattern, i)
        Case Else
            EscapeOutside = CommonEscape(Pattern, i, False)
    End Select
End Function

'-------------------------------------------------------
' Function: TranslateClass
' Purpose:  One [...] class, translated
'
' Description:
'   A ] right after [ or [^ is a literal; \s is VBS_SPACES; \S makes the
'   class a group, (?:[...]|[^spaces]) or, negated,
'   (?:(?![...])[spaces]); digits are octal; a range ending in a class
'   escape, or running backwards, raises 5021; a - after a class escape
'   is literal; no closing ] raises 5019.
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the [; moved past the ]
'
' Returns:
'   String - the class in the engine's syntax
'
' Usage:
'   Private: Out = Out & TranslateClass(Pattern, i)
'-------------------------------------------------------
Private Function TranslateClass(ByRef Pattern As String, ByRef i As Long) As String
    Dim Items As String
    Dim Negated As Boolean
    Dim NotSpace As Boolean
    Dim n As Long
    Dim c As String
    Dim Lo As Long          ' code of the last single character, -1 after a class escape or at the start
    Dim Hi As Long
    Dim Piece As String
    Dim First As Boolean

    n = Len(Pattern)
    i = i + 1
    If Mid$(Pattern, i, 1) = "^" Then
        Negated = True
        i = i + 1
    End If
    First = True
    Lo = -1
    Do
        If i > n Then Err.Raise VBS_BRACKET, MODULE_NAME, "Expected ']' in regular expression"
        c = Mid$(Pattern, i, 1)
        If c = "]" And Not First Then Exit Do
        First = False
        If c = "-" And Lo >= 0 And i < n And Mid$(Pattern, i + 1, 1) <> "]" Then
            ' a range: Lo - next atom
            i = i + 1
            Hi = ClassAtom(Pattern, i, Piece)
            If Hi < 0 Then Err.Raise VBS_RANGE, MODULE_NAME, "Invalid range in character set"
            If Hi < Lo Then Err.Raise VBS_RANGE, MODULE_NAME, "Invalid range in character set"
            Items = Items & "-" & Piece
            Lo = -1
        ElseIf c = "-" Then
            Items = Items & "\-"
            Lo = AscW(c)
            i = i + 1
        ElseIf c = "\" And Mid$(Pattern, i + 1, 1) = "S" Then
            NotSpace = True
            Lo = -1
            i = i + 2
        Else
            Lo = ClassAtom(Pattern, i, Piece)
            Items = Items & Piece
        End If
    Loop
    i = i + 1
    If Not NotSpace Then
        TranslateClass = "[" & IIf(Negated, "^", "") & Items & "]"
    ElseIf Negated Then
        If Len(Items) = 0 Then
            TranslateClass = "[" & VBS_SPACES & "]"
        Else
            TranslateClass = "(?:(?![" & Items & "])[" & VBS_SPACES & "])"
        End If
    ElseIf Len(Items) = 0 Then
        TranslateClass = "[^" & VBS_SPACES & "]"
    Else
        TranslateClass = "(?:[" & Items & "]|[^" & VBS_SPACES & "])"
    End If
End Function

'-------------------------------------------------------
' Function: ClassAtom
' Purpose:  One item of a class: a character or a class escape
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the item; moved past it
'   Piece   - receives the item in the engine's syntax
'
' Returns:
'   Long - the character code, or -1 for a class escape (\d \w \s...)
'
' Usage:
'   Private: Lo = ClassAtom(Pattern, i, Piece)
'-------------------------------------------------------
Private Function ClassAtom(ByRef Pattern As String, ByRef i As Long, ByRef Piece As String) As Long
    Dim c As String
    Dim d As String

    c = Mid$(Pattern, i, 1)
    If c <> "\" Then
        Select Case c
            Case "[", "]", "^", "-", "\"
                Piece = "\" & c
            Case Else
                Piece = c
        End Select
        ClassAtom = AscW(c) And &HFFFF&
        i = i + 1
        Exit Function
    End If
    If i = Len(Pattern) Then Err.Raise VBS_BRACKET, MODULE_NAME, "Expected ']' in regular expression"
    d = Mid$(Pattern, i + 1, 1)
    Select Case d
        Case "d", "D", "w", "W"
            Piece = "\" & d
            ClassAtom = -1
            i = i + 2
        Case "s"
            Piece = VBS_SPACES
            ClassAtom = -1
            i = i + 2
        Case "b"
            Piece = "\x08"
            ClassAtom = 8
            i = i + 2
        Case "0" To "9"
            Piece = OctalOrDigit(Pattern, i)
            ClassAtom = CodeOf(Piece)
        Case "c", "C"   ' measured: \C is the same control escape as \c
            If Mid$(Pattern, i + 2, 1) Like "[A-Za-z]" Then
                Piece = CommonEscape(Pattern, i, True)
                ClassAtom = CodeOf(Piece)
            ElseIf Mid$(Pattern, i + 2, 1) = "]" Then
                ' \c before ]: the class holds ], and that same ] closes it
                ' (measured: [\c]x matches "]x", [a\c] matches "a" and "]")
                Piece = "\]"
                ClassAtom = 93
                i = i + 2
            Else
                ' \c before another non-letter: the \c is dropped (measured: [\c1] matches 1)
                i = i + 2
                ClassAtom = ClassAtom(Pattern, i, Piece)
            End If
        Case Else
            Piece = CommonEscape(Pattern, i, True)
            ClassAtom = CodeOf(Piece)
    End Select
End Function

'-------------------------------------------------------
' Function: CommonEscape
' Purpose:  \x \u \c and the identity escapes, in or out of a class
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past the escape
'   InClass - True inside [...]
'
' Returns:
'   String - the escape in the engine's syntax (a \xHH / \uHHHH, a
'            control escape, a literal or an escaped syntax character)
'
' Usage:
'   Private: s = CommonEscape(Pattern, i, False)
'-------------------------------------------------------
Private Function CommonEscape(ByRef Pattern As String, ByRef i As Long, ByVal InClass As Boolean) As String
    Dim d As String
    Dim h As String

    d = Mid$(Pattern, i + 1, 1)
    Select Case d
        Case "d", "D", "w", "W", "n", "r", "t", "f", "v"
            CommonEscape = "\" & d
            i = i + 2
        Case "x"
            h = Mid$(Pattern, i + 2, 2)
            If h Like "[0-9A-Fa-f][0-9A-Fa-f]" Then
                CommonEscape = "\x" & h
                i = i + 4
            Else
                CommonEscape = "x"
                i = i + 2
            End If
        Case "u"
            h = Mid$(Pattern, i + 2, 4)
            If h Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" Then
                CommonEscape = "\u" & h
                i = i + 6
            Else
                CommonEscape = "u"
                i = i + 2
            End If
        Case "c", "C"   ' measured: \CJ, \C, \C1 and [\C1] act as their \c forms
            h = Mid$(Pattern, i + 2, 1)
            If h Like "[A-Za-z]" Then
                CommonEscape = "\x" & Right$("0" & Hex$(AscW(h) And 31), 2)
                i = i + 3
            ElseIf Len(h) = 0 Then
                CommonEscape = "\x00"
                i = i + 2
            Else
                CommonEscape = "(?!)"     ' measured: \c1 and \c_ never match
                i = i + 2
            End If
        Case Else
            ' any other escaped character is itself; the engine gets it
            ' escaped only where it is syntax there
            If InStr("^$\.*+?()[]{}|", d) > 0 Then
                CommonEscape = "\" & d
            ElseIf InClass And d = "-" Then
                CommonEscape = "\-"
            Else
                CommonEscape = d
            End If
            i = i + 2
    End Select
End Function

'-------------------------------------------------------
' Function: OctalOrDigit
' Purpose:  \ and digits read as an octal escape, or \8 \9 as the digit
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the backslash; moved past what is read
'
' Returns:
'   String - "\xHH" for an octal escape (up to 3 digits, at most 255),
'            or "8" / "9"
'
' Usage:
'   Private: s = OctalOrDigit("\101", i)    ' "\x41"
'-------------------------------------------------------
Private Function OctalOrDigit(ByRef Pattern As String, ByRef i As Long) As String
    Dim v As Long
    Dim k As Long
    Dim d As String

    d = Mid$(Pattern, i + 1, 1)
    If d = "8" Or d = "9" Then
        OctalOrDigit = d
        i = i + 2
        Exit Function
    End If
    i = i + 1
    Do While k < 3
        d = Mid$(Pattern, i, 1)
        If Not d Like "[0-7]" Then Exit Do
        If v * 8 + CLng(d) > 255 Then Exit Do
        v = v * 8 + CLng(d)
        k = k + 1
        i = i + 1
    Loop
    OctalOrDigit = "\x" & Right$("0" & Hex$(v), 2)
End Function

'-------------------------------------------------------
' Function: BraceQuantifier
' Purpose:  A {n}, {n,} or {n,m} quantifier at a position, translated
'
' Parameters:
'   Pattern - the pattern
'   i       - the position of the {; moved past the } when it is one
'
' Returns:
'   String - the quantifier for the engine, or "" when the { is a
'            literal (anything but {n}, {n,} or {n,m}). Raises 5017
'            when n > m. A bound over 2^31 - 1 has no limit (max) or
'            never matches (min).
'
' Usage:
'   Private: q = BraceQuantifier(Pattern, i)
'-------------------------------------------------------
Private Function BraceQuantifier(ByRef Pattern As String, ByRef i As Long) As String
    Dim j As Long
    Dim MinTxt As String
    Dim MaxTxt As String
    Dim HasComma As Boolean
    Dim c As String
    Dim MinV As Double
    Dim MaxV As Double

    j = i + 1
    Do
        c = Mid$(Pattern, j, 1)
        If c Like "#" Then
            If HasComma Then MaxTxt = MaxTxt & c Else MinTxt = MinTxt & c
        ElseIf c = "," And Not HasComma Then
            HasComma = True
        ElseIf c = "}" Then
            Exit Do
        Else
            Exit Function           ' not a quantifier: a literal {
        End If
        j = j + 1
    Loop
    If Len(MinTxt) = 0 Then Exit Function
    MinV = CDbl(MinTxt)
    If Len(MaxTxt) > 0 Then
        MaxV = CDbl(MaxTxt)
        If MaxV < MinV Then Err.Raise VBS_SYNTAX, MODULE_NAME, "Syntax error in regular expression"
    End If
    i = j + 1
    If MinV > 2147483647# Then
        BraceQuantifier = "{0}(?!)"
    ElseIf Not HasComma Then
        BraceQuantifier = "{" & MinTxt & "}"
    ElseIf Len(MaxTxt) = 0 Or MaxV > 2147483647# Then
        BraceQuantifier = "{" & CLng(MinV) & ",}"
    Else
        BraceQuantifier = "{" & CLng(MinV) & "," & CLng(MaxV) & "}"
    End If
End Function

'-------------------------------------------------------
' Function: CodeOf
' Purpose:  The character code a translated single-character piece stands for
'
' Parameters:
'   Piece - "\xHH", "\uHHHH", "\n" and the like, "\c" for an escaped c, or a character
'
' Returns:
'   Long - its code
'
' Usage:
'   Private: n = CodeOf("\x41")    ' 65
'-------------------------------------------------------
Private Function CodeOf(ByVal Piece As String) As Long
    If Left$(Piece, 2) = "\x" Or Left$(Piece, 2) = "\u" Then
        CodeOf = CLng("&H" & Mid$(Piece, 3))
    ElseIf Left$(Piece, 1) = "\" And Len(Piece) = 2 Then
        Select Case Mid$(Piece, 2, 1)
            Case "n": CodeOf = 10
            Case "r": CodeOf = 13
            Case "t": CodeOf = 9
            Case "f": CodeOf = 12
            Case "v": CodeOf = 11
            Case Else: CodeOf = AscW(Mid$(Piece, 2, 1)) And &HFFFF&
        End Select
    Else
        CodeOf = AscW(Piece) And &HFFFF&
    End If
End Function

'-------------------------------------------------------
' Function: MatchAsArray
' Purpose:  The current match of a matcher state, as RegexEngineExecute returns it
'
' Parameters:
'   St   - the matcher state, just after a successful MatchNext
'   Text - the text searched
'
' Returns:
'   Variant - Array(Value, FirstIndex, Length, SubMatches)
'
' Usage:
'   Private: Found(n) = MatchAsArray(St, Text)
'-------------------------------------------------------
Private Function MatchAsArray(ByRef St As MatcherStateTy, ByRef Text As String) As Variant
    Dim Subs() As Variant
    Dim i As Long

    With St.captures
        If .nNumberedCaptures > 0 Then
            ReDim Subs(0 To .nNumberedCaptures - 1)
            For i = 0 To .nNumberedCaptures - 1
                With .numberedCaptures(i)
                    If .start > 0 Then Subs(i) = Mid$(Text, .start, .Length) Else Subs(i) = Empty
                End With
            Next i
            MatchAsArray = Array(Mid$(Text, .entireMatch.start, .entireMatch.Length), _
                .entireMatch.start - 1, .entireMatch.Length, Subs)
        Else
            MatchAsArray = Array(Mid$(Text, .entireMatch.start, .entireMatch.Length), _
                .entireMatch.start - 1, .entireMatch.Length, Array())
        End If
    End With
End Function

'-------------------------------------------------------
' Function: FillInVbs
' Purpose:  Fills a replacement in from one match, as RegExp.Replace does
'
' Description:
'   $$ a dollar sign, $& the match, $` the text before it, $' the text
'   after it, $n / $nn sub-match n (1 to 99: two digits when that
'   sub-match exists, else one). Any other $ is kept as it is.
'
' Parameters:
'   M           - one match, as RegexEngineExecute returns it
'   Replacement - the replacement
'   Text        - the text the match was found in
'
' Returns:
'   String - the filled-in replacement
'
' Usage:
'   Private: s = FillInVbs(Ms(0), "$2-$1", Text)
'-------------------------------------------------------
Private Function FillInVbs(ByRef M As Variant, ByVal Replacement As String, ByRef Text As String) As String
    Dim Result As String
    Dim Groups As Long
    Dim Ch As String
    Dim n As Long
    Dim i As Long

    Groups = UBound(M(3)) + 1
    i = 1
    Do While i <= Len(Replacement)
        Ch = Mid$(Replacement, i, 1)
        If Ch = "$" And i < Len(Replacement) Then
            Ch = Mid$(Replacement, i + 1, 1)
            Select Case Ch
                Case "$"
                    Result = Result & "$"
                    i = i + 2
                Case "&"
                    Result = Result & M(0)
                    i = i + 2
                Case "`"
                    Result = Result & Left$(Text, M(1))
                    i = i + 2
                Case "'"
                    Result = Result & Mid$(Text, M(1) + M(2) + 1)
                    i = i + 2
                Case "0" To "9"
                    n = 0
                    If Mid$(Replacement, i + 2, 1) Like "#" Then n = CLng(Mid$(Replacement, i + 1, 2))
                    If n >= 1 And n <= Groups Then
                        Result = Result & M(3)(n - 1)
                        i = i + 3
                    ElseIf CLng(Ch) >= 1 And CLng(Ch) <= Groups Then
                        Result = Result & M(3)(CLng(Ch) - 1)
                        i = i + 2
                    Else
                        Result = Result & "$"
                        i = i + 1
                    End If
                Case Else
                    Result = Result & "$"
                    i = i + 1
            End Select
        Else
            Result = Result & Ch
            i = i + 1
        End If
    Loop
    FillInVbs = Result
End Function
