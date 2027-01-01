Attribute VB_Name = "Tools_Regex"
Option Explicit

'=======================================================
' Module: Tools_Regex
' Library: VBA-Utilities
' Purpose: Regular-expression search, extract and replace on strings (VBScript.RegExp, else Tools_RegexEngine)
' Author: Mike Wolfe (https://nolongerset.com/now-you-have-two-problems/) -
'         RegEx, RegExReplace, RegExExtract (2010; MatchNo is a local edit)
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: CC BY 4.0 (Mike Wolfe's code, changed: see the Change Log);
'          https://creativecommons.org/licenses/by/4.0/
' Version: 2.2
' Platforms: Windows; Mac partly (untested: through Tools_RegexEngine). On
'            Windows, late-bound VBScript.RegExp, which Microsoft 365 2508
'            and later also answer with VBA's own RegExp; where it cannot
'            be created (Mac, or Windows without VBScript), Tools_RegexEngine
'            gives the same results, unless NO_TOOLS_REGEXENGINE = 1
'
' Description:
'   Thin wrappers over VBScript.RegExp, created late-bound on each call.
'   When CreateObject("VBScript.RegExp") fails, the same call goes to
'   Tools_RegexEngine (plain VBA, the same results, about 100 times
'   slower); with NO_TOOLS_REGEXENGINE = 1 the CreateObject error is raised.
'     RegEx         - the Nth match of a pattern, or "" when there is none
'     RegExExtract  - the extract pattern ($1, $2... back references)
'                     filled in from every match, or the first; "" when
'                     nothing matches. Text outside the matches is left out
'     RegExReplace  - the text with every match (or the first) replaced
'     CleanItemKey  - a key or name with : CR LF ? / \ [ ] * ( ) removed
'   An invalid pattern raises RegExp's own error to the caller (5020,
'   "Expected ')' in regular expression", for an unclosed "(").
'
' Usage:
'   TheDate = RegEx("\d{1,2}[/-]\d{1,2}[/-]\d{2,4}", Txt)          ' "" if none
'   Second = RegEx("\d+", "a1 b22 c333", 2)                         ' "22"
'   Digits = RegExExtract("(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})", _
'                         "My phone # is 570.555.1234.", "$1$2$3")  ' "5705551234"
'   s = RegExReplace("\s+", "a  b   c", " ")                        ' "a b c"
'   k = CleanItemKey("Q1/2026 (draft)")                             ' "Q12026 draft"
'
' Dependencies:
'   - Tools_RegexEngine: RegexEngineExecute, RegexEngineReplace (when
'     VBScript.RegExp cannot be created; not with NO_TOOLS_REGEXENGINE = 1,
'     see Conditional compilation)
'   - Host: Any
'
' Conditional compilation:
'   NO_TOOLS_REGEXENGINE = 1  The project has no Tools_RegexEngine: when
'                     VBScript.RegExp cannot be created, the CreateObject
'                     error (429) is raised, as in 2.0. Left undefined (the
'                     default), the project needs Tools_RegexEngine, or it
'                     does not compile ("Sub or Function not defined" on
'                     RegexEngineExecute). To set it: Tools > <project>
'                     Properties > General > Conditional Compilation
'                     Arguments, add NO_TOOLS_REGEXENGINE = 1 (several
'                     separated by " : "), then Debug > Compile and save.
'                     It is stored in the Office file: importing this
'                     module never sets it.
'
' Change Log:
'   v2.2 - 27-01-01
'       * License line: link to CC BY 4.0, and that the code was changed. No
'         code changed.
'   v2.1 - 26-12-02
'       * When VBScript.RegExp cannot be created, every function uses Tools_RegexEngine instead
'       * New dependency Tools_RegexEngine; NO_TOOLS_REGEXENGINE = 1 leaves it out
'   v2.0 - 26-11-23
'       * Promoted from Pending; parameters ByVal; RegExReplace and CleanItemKey Public
'       * RegEx: MatchNo above 1 works (global search); MatchNo below 1 returns ""
'       * RegExExtract returns only the filled-in extract pattern, without the text around the matches
'       * RegExExtract honours IgnoreCase and MultiLine when looking for a match
'   v1.1 - 26-10-21
'       * Author line: Mike Wolfe (nolongerset.com, CC BY 4.0); CleanItemKey's origin not found
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was Regex); house documentation added
'       * CleanItemKey merged in from CleanItemKeyModule
'   Full wording and older entries: ChangeLogs/Tools_Regex.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Regex"

'---------------------------------------------------------------------------------------vv
' Procedure : RegEx
' Date      : 9/1/2010
' Purpose   : Perform a regular expression search on a string and return the first match
'               or the null string if no matches are found.
' Usage     : If Len(RegEx("\d{1,2}[/-]\d{1,2}[/-]\d{2,4}", txt)) = 0 Then MsgBox "No date in " & txt
'           : TheDate = RegEx("\d{1,2}[/-]\d{1,2}[/-]\d{2,4}", txt)
'           : CUSIP = Regex("[A-Za-z0-9]{8}[0-9]",txt)
'---------------------------------------------------------------------------------------
'^^
'-------------------------------------------------------
' Function: RegEx
' Purpose:  Returns the Nth match of a pattern in a string, or ""
'
' Description:
'   Case-sensitive, single-line search for every match of the pattern;
'   returns the one MatchNo asks for.
'
' Parameters:
'   Pattern      - the VBScript regular expression
'   TextToSearch - the text to search
'   MatchNo      - which match to return, 1-based. Default 1. Below 1,
'                  or above the number of matches, returns ""
'
' Returns:
'   String - the matched text, or vbNullString when there is no such match
'
' Usage:
'   If Len(RegEx("\d+", Txt)) = 0 Then Debug.Print "no number"
'   Debug.Print RegEx("\d+", "abc 123 def 45")       ' -> 123
'   Debug.Print RegEx("\d+", "abc 123 def 45", 2)    ' -> 45
'-------------------------------------------------------
Public Function RegEx(ByVal Pattern As String, ByVal TextToSearch As String, _
    Optional ByVal MatchNo As Long = 1) As String 'vv
    Dim Re As Object
    Dim REMatches As Object
    Dim Ms As Variant

    RegEx = vbNullString
    If MatchNo < 1 Then Exit Function
    Set Re = NewRegExp()
    If Re Is Nothing Then
#If NO_TOOLS_REGEXENGINE Then
        RaiseNoRegExp
#Else
        Ms = RegexEngineExecute(Pattern, TextToSearch, True, False, False)
        If MatchNo <= UBound(Ms) + 1 Then RegEx = Ms(MatchNo - 1)(0)
        Exit Function
#End If
    End If
    With Re
        .MultiLine = False
        .Global = True
        .IgnoreCase = False
        .Pattern = Pattern
        Set REMatches = .Execute(TextToSearch)
    End With
    If MatchNo <= REMatches.Count Then RegEx = REMatches(MatchNo - 1).Value

End Function '^^

'---------------------------------------------------------------------------------------
' Procedure : RegExReplace
' Date      : 11/4/2010
' Purpose   : Attempts to replace text in the TextToSearch with text and back references
'               from the ReplacePattern for any matches found using SearchPattern.
' Notes     - If no matches are found, TextToSearch is returned unaltered.  To get
'               specific info from a string, use RegExExtract instead.
' Usage     : ?RegExReplace("(.*)(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})(.*)", "My phone # is 570.555.1234.", "$1($2)$3-$4$5")
'             My phone # is (570)555-1234.
'---------------------------------------------------------------------------------------
'
'-------------------------------------------------------
' Function: RegExReplace
' Purpose:  Replaces the matches of a pattern, with back references
'
' Parameters:
'   SearchPattern  - the VBScript regular expression to find
'   TextToSearch   - the text to search
'   ReplacePattern - the replacement; may use $1, $2... back references,
'                    $& (the match), $` and $' (the text before and after
'                    it) and $$ (a dollar sign)
'   GlobalReplace  - True replaces every match, False the first only. Default True
'   IgnoreCase     - True for a case-insensitive search. Default False
'   MultiLine      - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   String - the text after replacement; TextToSearch unchanged when
'            nothing matches
'
' Usage:
'   s = RegExReplace("\s+", "a  b   c", " ")       ' -> "a b c"
'   s = RegExReplace("(\d{3})[\s.-](\d{4})", "Call 555.1234", "$1-$2")   ' -> "Call 555-1234"
'-------------------------------------------------------
Public Function RegExReplace(ByVal SearchPattern As String, ByVal TextToSearch As String, _
    ByVal ReplacePattern As String, _
    Optional ByVal GlobalReplace As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As String
    Dim Re As Object

    Set Re = NewRegExp()
    If Re Is Nothing Then
#If NO_TOOLS_REGEXENGINE Then
        RaiseNoRegExp
#Else
        RegExReplace = RegexEngineReplace(SearchPattern, TextToSearch, ReplacePattern, _
            GlobalReplace, IgnoreCase, MultiLine)
        Exit Function
#End If
    End If
    With Re
        .MultiLine = MultiLine
        .Global = GlobalReplace
        .IgnoreCase = IgnoreCase
        .Pattern = SearchPattern
        RegExReplace = .Replace(TextToSearch, ReplacePattern)
    End With
End Function

'---------------------------------------------------------------------------------------
' Procedure : RegExExtract
' Date      : 11/4/2010
' Purpose   : Extracts specific information from a string.  Returns empty string if not found.
' Usage     : ?RegExExtract("(.*)(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})(.*)", "My phone # is 570.555.1234.", "$2$3$4")
'             5705551234
'             ?RegExExtract("(.*)(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})(.*)", "My name is A.", "$2$3$4")
'
'             ?RegExReplace("(.*)(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})(.*)", "My name is A.", "$2$3$4")
'---------------------------------------------------------------------------------------
'
'-------------------------------------------------------
' Function: RegExExtract
' Purpose:  Extracts parts of a string through a pattern and back references
'
' Description:
'   Finds the matches of SearchPattern with the IgnoreCase and MultiLine
'   given, fills PatternToExtract in from each one (from the first only
'   when GlobalReplace is False) and returns the results joined, with
'   nothing between them. Text outside the matches is never returned,
'   so the pattern needs no (.*) at its ends; a pattern that has them
'   still works, but . stops at a line feed.
'   PatternToExtract takes what RegExReplace's ReplacePattern takes.
'
' Parameters:
'   SearchPattern    - the VBScript regular expression
'   TextToSearch     - the text to search
'   PatternToExtract - what to return, built from $1, $2... back references
'   GlobalReplace    - True extracts from every match, False from the first only. Default True
'   IgnoreCase       - True for a case-insensitive search. Default False
'   MultiLine        - True makes ^ and $ match at line breaks. Default False
'
' Returns:
'   String - the extracted text, or vbNullString when nothing matches
'
' Usage:
'   s = RegExExtract("(\d{3})[\)\s.-](\d{3})[\s.-](\d{4})", _
'                    "My phone # is 570.555.1234.", "$1$2$3")   ' -> 5705551234
'   s = RegExExtract("id=(\d+)", "id=1 id=22", "[$1]")          ' -> [1][22]
'   s = RegExExtract("id=(\d+)", "id=1 id=22", "$1", False)     ' -> 1
'-------------------------------------------------------
'@EntryPoint
Public Function RegExExtract(ByVal SearchPattern As String, ByVal TextToSearch As String, _
    ByVal PatternToExtract As String, _
    Optional ByVal GlobalReplace As Boolean = True, _
    Optional ByVal IgnoreCase As Boolean = False, _
    Optional ByVal MultiLine As Boolean = False) As String
    Dim Re As Object
    Dim REMatches As Object
    Dim Ms As Variant
    Dim Result As String
    Dim i As Long

    Set Re = NewRegExp()
    If Re Is Nothing Then
#If NO_TOOLS_REGEXENGINE Then
        RaiseNoRegExp
#Else
        Ms = RegexEngineExecute(SearchPattern, TextToSearch, GlobalReplace, IgnoreCase, MultiLine)
        For i = 0 To UBound(Ms)
            Result = Result & FillIn(Ms(i), PatternToExtract, TextToSearch)
        Next i
        RegExExtract = Result
        Exit Function
#End If
    End If
    With Re
        .MultiLine = MultiLine
        .Global = GlobalReplace
        .IgnoreCase = IgnoreCase
        .Pattern = SearchPattern
        Set REMatches = .Execute(TextToSearch)
    End With
    For i = 0 To REMatches.Count - 1
        Result = Result & FillIn(MatchParts(REMatches(i)), PatternToExtract, TextToSearch)
    Next i
    RegExExtract = Result
End Function

'-------------------------------------------------------
' Function: CleanItemKey
' Purpose:  Strips characters unsafe in a key or name from a string
'
' Description:
'   Removes : CR LF ? / \ [ ] * ( ) - the characters Excel refuses in
'   a sheet name, plus CR, LF and parentheses. A Suffix is cleaned the
'   same way and appended.
'
' Parameters:
'   ItemKey - the text to clean
'   Suffix  - optional text appended after cleaning. Default ""
'
' Returns:
'   String - ItemKey (and Suffix) without the stripped characters
'
' Usage:
'   k = CleanItemKey("Q1/2026 (draft)")          ' -> "Q12026 draft"
'   k = CleanItemKey("a:b", " [v2]")             ' -> "ab v2"
'-------------------------------------------------------
'@EntryPoint
Public Function CleanItemKey(ByVal ItemKey As String, Optional ByVal Suffix As String) As String
    CleanItemKey = RegExReplace("[:" & Chr$(13) & Chr$(10) & "?/\\\[\]*()]", ItemKey, vbNullString)
    If Len(Suffix) Then CleanItemKey = CleanItemKey & CleanItemKey(Suffix)
End Function

'-------------------------------------------------------
' Function: FillIn
' Purpose:  Fills a replace pattern in from one match, as RegExp's Replace does
'
' Description:
'   Expands $$ (a dollar sign), $& (the match), $` (the text before the
'   match), $' (the text after it) and $n / $nn (sub-match n, 1 to 99).
'   Two digits are read as one number when that sub-match exists,
'   otherwise one digit is. A $ that starts none of these is kept as is.
'
' Parameters:
'   M           - one match as Array(Value, FirstIndex, Length, SubMatches),
'                 SubMatches a 0-based array (MatchParts, or an element of
'                 RegexEngineExecute's result)
'   Replacement - the pattern to fill in
'   Text        - the text the match was found in
'
' Returns:
'   String - the filled-in pattern
'
' Usage:
'   Private: called by RegExExtract
'   s = FillIn(MatchParts(Matches(0)), "$2-$1", Txt)
'-------------------------------------------------------
Private Function FillIn(ByVal M As Variant, ByVal Replacement As String, ByVal Text As String) As String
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
    FillIn = Result
End Function

'-------------------------------------------------------
' Function: MatchParts
' Purpose:  A RegExp Match as Array(Value, FirstIndex, Length, SubMatches)
'
' Description:
'   The shape RegexEngineExecute returns each match in, so FillIn reads
'   both alike. SubMatches is a 0-based array; Empty for a group that
'   took no part, as in the Match.
'
' Parameters:
'   Match - a Match object from RegExp.Execute
'
' Returns:
'   Variant - the 4-element array
'
' Usage:
'   Private: s = FillIn(MatchParts(Matches(0)), "$1", Txt)
'-------------------------------------------------------
Private Function MatchParts(ByVal Match As Object) As Variant
    Dim Subs() As Variant
    Dim i As Long

    If Match.SubMatches.Count = 0 Then
        MatchParts = Array(Match.Value, Match.FirstIndex, Match.Length, Array())
        Exit Function
    End If
    ReDim Subs(0 To Match.SubMatches.Count - 1)
    For i = 0 To Match.SubMatches.Count - 1
        Subs(i) = Match.SubMatches(i)
    Next i
    MatchParts = Array(Match.Value, Match.FirstIndex, Match.Length, Subs)
End Function

'-------------------------------------------------------
' Function: NewRegExp
' Purpose:  A new VBScript.RegExp, or Nothing when it cannot be created
'
' Description:
'   Nothing on a Mac and on a Windows without VBScript (Microsoft 365
'   2508 and later answer with VBA's own RegExp); the callers then use
'   Tools_RegexEngine, or RaiseNoRegExp under NO_TOOLS_REGEXENGINE = 1.
'
' Returns:
'   Object - the RegExp, or Nothing
'
' Usage:
'   Private: Set Re = NewRegExp(): If Re Is Nothing Then ...
'-------------------------------------------------------
Private Function NewRegExp() As Object
    On Error GoTo Unavailable
    Set NewRegExp = CreateObject("VBScript.RegExp")
    Exit Function
Unavailable:
    Set NewRegExp = Nothing
End Function

'-------------------------------------------------------
' Sub: RaiseNoRegExp
' Purpose:  Raises the error CreateObject("VBScript.RegExp") raises
'
' Description:
'   Calls CreateObject again with no handler, so the caller gets the
'   error with its own number and text (429, "ActiveX component can't
'   create object", on Windows). Compiled only with NO_TOOLS_REGEXENGINE = 1.
'
' Usage:
'   Private: RaiseNoRegExp
'-------------------------------------------------------
#If NO_TOOLS_REGEXENGINE Then
Private Sub RaiseNoRegExp()
    Dim Re As Object
    Set Re = CreateObject("VBScript.RegExp")
    Err.Raise 429, MODULE_NAME, "VBScript.RegExp could not be created"   ' only if it worked this time
End Sub
#End If
