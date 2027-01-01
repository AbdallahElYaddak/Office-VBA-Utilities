Attribute VB_Name = "Tools_Strings"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Strings
' Library: VBA-Utilities
' Purpose: String helpers - clean names, find whole words, strip characters, ordinals, padding
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.3
' Platforms: Windows, Mac (untested)
'
' Description:
'   Name cleaning:   CleanName (CleanNameMode: VariableName, SheetName,
'                    SectionName)
'   Words:           ContainsWord, InWrd, GetAcronym
'   Characters:      ClearFromStr, CountInStr, UnescapeLineBreaks, CleanURL
'   Formatting:      OrderFormat, Filler, Format2
'   Comparisons are case-insensitive (Option Compare Text). Tools_Utilities'
'   string procedures moved here in v2.0 (Tools_Utilities is deprecated).
'
' Usage:
'   s = CleanName("Q1: Sales/Costs", SheetName)   ' "Q1 SalesCosts"
'   If ContainsWord("the cat sat", "cat") Then ...
'   s = OrderFormat(22)                           ' "22nd"
'   s = Format2("42", "Z(5)RJ")                   ' "00042"
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). To set it:
'                     Tools > <project> Properties > General >
'                     Conditional Compilation Arguments, add
'                     NO_TOOLS_LOG = 1 (several separated by " : "),
'                     then Debug > Compile and save. It is stored in
'                     the Office file: importing this module never
'                     sets it.
'
'
' Change Log:
'   v2.3 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.1 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.0 - 26-10-21
'       * Into the library (from Pending), Option Compare Text. Moved in from
'         Tools_Utilities 3.6, code unchanged: CleanName (+ CleanNameMode),
'         ContainsWord, ClearFromStr, GetAcronym, CleanURL, UnescapeLineBreaks.
'         Dropped: this module's older CleanName, ContainsWord, ClearFromStr,
'         ReadFromText (Tools_FileFolder has it) and xlNameMode, and the
'         unused Private SaveAsText and ReadFromText2
'       * OrderFormat, CountInStr, InWrd, Format2 compare case-insensitively
'       * OrderFormat: 11-13 of every hundred take "th" (111th, was 111st)
'       * CountInStr: parameters SearchIn, Find (were Str, s); "" counts 0
'       * InWrd: the unused Optional i removed
'       * Filler: parameter FillChar (was Str); n <= 0 gives ""
'       * Format2: ByVal; RJ pads on the left, LJ on the right (were swapped);
'         no "(n)", a value n wide or wider, or neither RJ nor LJ returns the
'         value unpadded (was error 5 or "")
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was StringsModule); house
'         documentation added
'   Full wording and older entries: ChangeLogs/Tools_Strings.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONSTANTS
'=======================================================

Private Const MODULE_NAME As String = "Tools_Strings"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Character codes CleanName keeps in SectionName mode - same values as
' the project's Global_Constants
Private Const ASCII_LOWERCASE_A As Long = 97
Private Const ASCII_LOWERCASE_Z As Long = 122
Private Const ASCII_UPPERCASE_A As Long = 65
Private Const ASCII_UPPERCASE_Z As Long = 90
Private Const ASCII_DIGIT_0 As Long = 48
Private Const ASCII_DIGIT_9 As Long = 57
Private Const ASCII_SPACE As Long = 32
Private Const ASCII_HYPHEN As Long = 45
Private Const ASCII_PERIOD As Long = 46
Private Const ASCII_UNDERSCORE As Long = 95

'=======================================================
' ENUMERATIONS
'=======================================================

' What CleanName cleans a name for
Public Enum CleanNameMode
    VariableName = 0 'DEFAULT
    SheetName = 2 ^ 0
    SectionName = 2 ^ 1
End Enum

'=======================================================
' Function: CleanName
' Purpose: Remove, or encode, the characters a name may not contain
'
' Description:
'   Turns tabs into spaces and trims, then by NameMode:
'     - VariableName: drops " < > | : ? [ ] / \ * , line breaks and
'       + - ( ) & . space ^ $ %
'     - SheetName: drops " < > | : ? [ ] / \ * and line breaks
'     - SectionName: keeps only a-z, A-Z, 0-9, _ . - and space. Each
'       dropped character is removed everywhere in the text at once, and
'       the character that slides into its place is checked before
'       moving on, so runs of them all go ("a!@b" gives "ab").
'   With ReplaceWithChr each dropped character becomes "chr_<code>_"
'   instead. An error is logged and returns NameText unchanged.
'
' Parameters:
'   NameText       - the text to clean. Required.
'   NameMode       - CleanNameMode: what the name is for. Optional,
'                    default VariableName.
'   ReplaceWithChr - encode dropped characters as "chr_<code>_" instead
'                    of removing them. Optional, default False.
'
' Returns:
'   String - the cleaned name
'
' Usage:
'   s = CleanName("Total (net)")                    ' "Totalnet"
'   s = CleanName("Q1: Sales", SheetName)           ' "Q1 Sales"
'   s = CleanName("A/B", SectionName, True)         ' "Achr_47_B"
'   s = CleanName("a!@b", SectionName)              ' "ab"
'=======================================================
Function CleanName(NameText As String, Optional NameMode As CleanNameMode, Optional ReplaceWithChr As Boolean) As String
    ' The characters each NameMode drops are listed in the block above;
    ' SectionName mode works the other way round, keeping only a-z, A-Z,
    ' 0-9, underscore, period, hyphen and space
    Const PROC_NAME As String = "CleanName"
    Dim CharStr As String
    Dim i As Long
    Dim CharCode As Long
    Dim Encoded As String
    
    On Error GoTo ErrorHandler
    
    ' Initial cleanup
    CleanName = Replace(NameText, Chr$(9), " ")  ' Replace tabs with spaces
    CleanName = Trim$(CleanName)
    
    CharStr = """<>|:?[]/\*" & Chr(10) & Chr(11) & Chr(12) & Chr(13)
    
    Select Case NameMode
        Case VariableName
            CharStr = CharStr & "+-()&. ^$%"
        Case SheetName
            'CharStr = ":?[]/\*"
        Case SectionName
            i = 1
            Do While i <= Len(CleanName)
                CharCode = Asc(Mid$(CleanName, i, 1))

                Select Case CharCode
                    Case ASCII_LOWERCASE_A To ASCII_LOWERCASE_Z, _
                        ASCII_UPPERCASE_A To ASCII_UPPERCASE_Z, _
                        ASCII_UNDERSCORE, ASCII_PERIOD, _
                        ASCII_DIGIT_0 To ASCII_DIGIT_9, _
                        ASCII_HYPHEN, ASCII_SPACE
                        ' Keep valid characters
                        i = i + 1
                    Case Else
                        If ReplaceWithChr Then
                            ' Step over the code just written: it holds
                            ' only valid characters
                            Encoded = "chr_" & CharCode & "_"
                            CleanName = Replace(CleanName, Mid$(CleanName, i, 1), Encoded)
                            i = i + Len(Encoded)
                        Else
                            ' The next character has slid into position i:
                            ' do not advance, check it on the next pass
                            CleanName = Replace(CleanName, Mid$(CleanName, i, 1), vbNullString)
                        End If
                End Select
            Loop
            Exit Function
    End Select
    
    ' Replace invalid characters for non-SectionName modes
    For i = 1 To Len(CharStr)
        If ReplaceWithChr Then
            CleanName = Replace(CleanName, Mid(CharStr, i, 1), "chr_" & Asc(Mid(CharStr, i, 1)) & "_")
        Else
            CleanName = Replace(CleanName, Mid(CharStr, i, 1), vbNullString)
        End If
    Next
    Exit Function
    
ErrorHandler:
'Resume
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    CleanName = NameText  ' Return original on error
End Function

'=======================================================
' Function: ContainsWord
' Purpose: Tell whether a string contains a word as a whole word
'
' Description:
'   A whole word is one whose neighbours are not letters (in any
'   alphabet), digits or "_" - a space, punctuation, a tab, a line break
'   or the string's start or end. With i, only the occurrence starting at
'   position i is tested (for a caller that formats exactly that one);
'   without it, every occurrence is tried. Case is ignored. Wrd is plain
'   text: *, ?, # and [ have no special meaning. With AllowPlural a
'   trailing "s" still counts ("tables" for "table"). An error is
'   logged and gives False.
'
' Parameters:
'   s           - the text to search. Required.
'   Wrd         - the word to look for. Required.
'   i           - position of the occurrence to test. Optional, default 0
'                 (try every occurrence).
'   AllowPlural - also accept Wrd followed by "s". Optional, default False.
'
' Returns:
'   Boolean - True when Wrd appears as a whole word
'
' Usage:
'   ContainsWord("Scope of work", "of")             ' True
'   ContainsWord("Scope of work", "cope")           ' False
'   ContainsWord("see table, then", "table")        ' True - punctuation is a boundary
'   ContainsWord("subtable and table", "table", 4)  ' False - position 4 is inside subtable
'   ContainsWord("Tables 1-3", "table", , True)     ' True with AllowPlural
'=======================================================
Function ContainsWord(ByVal s As String, ByVal Wrd As String, _
    Optional ByVal i As Long, Optional ByVal AllowPlural As Boolean = False) As Boolean
    Const PROC_NAME As String = "ContainsWord"

    On Error GoTo ErrorHandler

    If Len(s) = 0 Or Len(Wrd) = 0 Then Exit Function

    If i > 0 Then
        ' One given occurrence: test only that one
        If StrComp(Mid$(s, i, Len(Wrd)), Wrd, vbTextCompare) = 0 Then
            ContainsWord = IsWholeWordAt(s, i, Len(Wrd), AllowPlural)
        End If
        Exit Function
    End If

    ' Every occurrence until one stands as a whole word
    i = InStr(1, s, Wrd, vbTextCompare)
    Do While i > 0
        If IsWholeWordAt(s, i, Len(Wrd), AllowPlural) Then
            ContainsWord = True
            Exit Function
        End If
        i = InStr(i + 1, s, Wrd, vbTextCompare)
    Loop
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    ContainsWord = False
End Function

'=======================================================
' Function: IsWholeWordAt
' Purpose: Tell whether the n characters at position i form a whole word
'
' Parameters:
'   s           - the text. Required.
'   i           - start of the candidate. Required.
'   n           - its length. Required.
'   AllowPlural - a following "s" may belong to it. Required.
'
' Returns:
'   Boolean - True when neither neighbour is a word character (after an
'             optional "s" when AllowPlural)
'
' Usage:
'   ContainsWord = IsWholeWordAt(s, i, Len(Wrd), AllowPlural)
'=======================================================
Private Function IsWholeWordAt(ByVal s As String, ByVal i As Long, _
    ByVal n As Long, ByVal AllowPlural As Boolean) As Boolean
    Dim EndPos As Long

    If i > 1 Then
        If IsWordChar(Mid$(s, i - 1, 1)) Then Exit Function
    End If
    EndPos = i + n                         ' first character after the word
    If AllowPlural And EndPos <= Len(s) Then
        If StrComp(Mid$(s, EndPos, 1), "s", vbTextCompare) = 0 Then
            ' "tables": the s belongs to the word if a boundary follows it
            If EndPos + 1 > Len(s) Then
                IsWholeWordAt = True
                Exit Function
            ElseIf Not IsWordChar(Mid$(s, EndPos + 1, 1)) Then
                IsWholeWordAt = True
                Exit Function
            End If
        End If
    End If
    If EndPos > Len(s) Then
        IsWholeWordAt = True
    Else
        IsWholeWordAt = Not IsWordChar(Mid$(s, EndPos, 1))
    End If
End Function

'=======================================================
' Function: IsWordChar
' Purpose: Tell whether a character can be part of a word
'
' Parameters:
'   c - one character. Required.
'
' Returns:
'   Boolean - True for a digit, "_" or a letter in any alphabet (a
'             character whose upper and lower case differ)
'
' Usage:
'   If IsWordChar(Mid$(s, i - 1, 1)) Then ...
'=======================================================
Private Function IsWordChar(ByVal c As String) As Boolean
    If Len(c) = 0 Then Exit Function
    If c Like "[0-9]" Or c = "_" Then
        IsWordChar = True
    Else
        ' Binary compare: the module's Option Compare Text would call "s" and "S" equal
        IsWordChar = (StrComp(LCase$(c), UCase$(c), vbBinaryCompare) <> 0)
    End If
End Function

'=======================================================
' Function: ClearFromStr
' Purpose: Remove a set of characters from a string
'
' Description:
'   Removes every occurrence of each character in Chars - only those.
'   When Chars is omitted the default set is the space character alone,
'   so all spaces are removed. A space is removed with Chars given only
'   when Chars contains one; "" removes nothing. An error is logged and
'   returns s as it stood.
'
' Parameters:
'   s     - the text to clean. Required.
'   Chars - the characters to remove, as one string. Optional, default
'           " " (spaces only).
'
' Returns:
'   String - s without those characters
'
' Usage:
'   s = ClearFromStr("(555) 123-4567", "()- ")   ' "5551234567"
'   s = ClearFromStr("(555) 123-4567", "()-")    ' "555 1234567"
'   s = ClearFromStr("a b c")                    ' "abc"
'=======================================================
Function ClearFromStr(ByVal s As String, Optional ByVal Chars As String = " ") As String
    Const PROC_NAME As String = "ClearFromStr"
    Dim i As Long

    On Error GoTo ErrorHandler

    For i = 1 To Len(Chars)
        s = Replace(s, Mid(Chars, i, 1), "")
    Next
    
    ClearFromStr = s
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    ClearFromStr = s
End Function

'=======================================================
' Function: GetAcronym
' Purpose: Build an acronym from a multi-word string
'
' Description:
'   For text with a space, joins the upper-cased first letter of each
'   space-separated word. Text without a space comes back unchanged,
'   and so does the text on an error.
'
' Parameters:
'   Wrd - the text. Required.
'
' Returns:
'   String - the acronym, or Wrd
'
' Usage:
'   s = GetAcronym("Scope Document")   ' "SD"
'   s = GetAcronym("RFP")              ' "RFP"
'=======================================================
Function GetAcronym(ByVal Wrd As String) As String
    Dim s As String
    Dim Ss() As String
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    If InStr(Wrd, " ") > 0 Then
        Ss = Split(Wrd, " ")
        For i = LBound(Ss) To UBound(Ss)
            s = s & UCase$(Left$(Ss(i), 1))
        Next i
        GetAcronym = s
    Else
        GetAcronym = Wrd
    End If
    Exit Function
    
ErrorHandler:
    GetAcronym = Wrd
End Function

'=======================================================
' Function: CleanURL
' Purpose: Make sure a URL ends with a slash
'
' Description:
'   Returns URL with "/" appended when it does not already end with
'   one. An empty URL returns "".
'
' Parameters:
'   URL - the URL. Required.
'
' Returns:
'   String - the URL ending with "/"
'
' Usage:
'   s = CleanURL("https://example.com/api")    ' "https://example.com/api/"
'=======================================================
Function CleanURL(URL As String) As String
    If Len(URL) = 0 Then Exit Function
    CleanURL = URL
    If Right$(CleanURL, 1) <> "/" Then CleanURL = CleanURL & "/"
End Function

'=======================================================
' Function: UnescapeLineBreaks
' Purpose: Turn escaped line-break sequences into real line breaks
'
' Description:
'   Replaces the literal two- and four-character text "\r\n", "\n" and
'   "\r" (backslash escapes as found in JSON or server text) with CR+LF,
'   LF and CR, in that order, so "\r\n" becomes one CR+LF and not CR
'   then LF separately. Nothing else in the text changes, and nothing is
'   removed. Was RemoveWildCharacters (renamed 26-10-10; manifest.json
'   records the rename so an update rewrites callers).
'
' Parameters:
'   SourceText - the text to convert. Required.
'
' Returns:
'   String - the text with real line breaks
'
' Usage:
'   s = UnescapeLineBreaks("Line 1\nLine 2")   ' "Line 1" & vbLf & "Line 2"
'=======================================================
Function UnescapeLineBreaks(SourceText As String) As String
    Dim Replacements As New Collection, i As Long
    Replacements.Add Array("\r\n", Chr(13) & Chr(10))
    Replacements.Add Array("\n", Chr(10))
    Replacements.Add Array("\r", Chr(13))
    UnescapeLineBreaks = SourceText
    For i = 1 To Replacements.Count
        UnescapeLineBreaks = Replace(UnescapeLineBreaks, Replacements(i)(0), Replacements(i)(1))
    Next
End Function

'-------------------------------------------------------
' Function: OrderFormat
' Purpose: Write a number as an English ordinal ("1st", "2nd", "3rd", "4th")
'
' Description:
'   11, 12 and 13 of every hundred take "th" ("111th", "212th").
'
' Parameters:
'   n    - the number. Required.
'   Pre  - text put before the result. Default "".
'   Suff - text put after the result. Default "".
'
' Returns:
'   String - Pre & n & suffix & Suff
'
' Usage:
'   OrderFormat(22)              ' "22nd"
'   OrderFormat(3, "the ", " row")  ' "the 3rd row"
'-------------------------------------------------------
Function OrderFormat(n As Long, Optional Pre As String, Optional Suff As String) As String
    Select Case Abs(n) Mod 100
    Case 11 To 13: OrderFormat = Pre & n & "th" & Suff
    Case Else
        Select Case Abs(n) Mod 10
        Case 1: OrderFormat = Pre & n & "st" & Suff
        Case 2: OrderFormat = Pre & n & "nd" & Suff
        Case 3: OrderFormat = Pre & n & "rd" & Suff
        Case Else: OrderFormat = Pre & n & "th" & Suff
        End Select
    End Select
End Function

'-------------------------------------------------------
' Function: CountInStr
' Purpose: Count how many times a substring occurs in a string
'
' Description:
'   Each search starts one character after the last match, so
'   overlapping matches are counted ("aaa" holds "aa" twice).
'   Case-insensitive (Option Compare Text).
'
' Parameters:
'   SearchIn - String: text to search
'   Find     - String: text to count; "" gives 0
'
' Returns:
'   Long - the number of occurrences, 0 if none
'
' Usage:
'   CountInStr("a,b,c", ",")    ' 2
'-------------------------------------------------------
Function CountInStr(ByVal SearchIn As String, ByVal Find As String) As Long
    Dim i As Long

    If Len(Find) = 0 Then Exit Function
    Do
        i = InStr(i + 1, SearchIn, Find)
        If i = 0 Then Exit Do Else CountInStr = CountInStr + 1
    Loop
End Function

'-------------------------------------------------------
' Function: InWrd
' Purpose: Position of a whole word in a string (InStr for words)
'
' Description:
'   Words are separated by single spaces. Tests in order: the string
'   is or starts with Wrd, Wrd stands between spaces, the string ends
'   with Wrd. Case-insensitive (Option Compare Text).
'
' Parameters:
'   s   - the string searched. Required.
'   Wrd - the word looked for. Required.
'
' Returns:
'   Long - 1 when s starts with the word; else the position of the
'          space before it ("a cat b" gives 2) or, for a word at the
'          end, the position of the word itself; 0 when not found
'
' Usage:
'   InWrd("cat sat", "cat")   ' 1
'   InWrd("a cat", "cat")     ' 3
'-------------------------------------------------------
Function InWrd(ByVal s As String, ByVal Wrd As String) As Long
    InWrd = IIf(s = Wrd Or s Like Wrd & " *", 1, 0)
    If InWrd = 0 Then InWrd = InStr(s, " " & Wrd & " ")
    If InWrd = 0 Then InWrd = IIf(s Like "* " & Wrd, Len(s) - Len(Wrd) + 1, 0)
End Function

'Private Function CountInStr(s as string, w as string) As Long
'    Dim i as long
'    i = InStr(s, w)
'    Do While i
'        CountInStr = CountInStr + 1
'        i = InStr(i + 1, s, w)
'    Loop
'End Function
'-------------------------------------------------------
' Function: Filler
' Purpose: Repeat a string n times
'
' Parameters:
'   n        - how many times. Required; 0 or less gives "".
'   FillChar - String: the fill character (default "0")
'
' Returns:
'   String - FillChar repeated n times ("" for n <= 0)
'
' Usage:
'   Filler(3)          ' "000"
'   Filler(2, "ab")    ' "abab"
'-------------------------------------------------------
Function Filler(ByVal n As Long, Optional ByVal FillChar As String = "0") As String
    If n <= 0 Then Exit Function
    Filler = Replace(Space$(n), " ", FillChar)
End Function

'-------------------------------------------------------
' Function: Format2
' Purpose: Format a value for fixed-width output (dates, times, phones, padding)
'
' Description:
'   Form "Date" returns InputVal as YYYYMMDD and "Time" as HHMMSS.
'   Otherwise Form is a code read for these parts:
'     T     - keep only the digits and write a 10-digit number as
'             999-999-9999 or a 15-digit one as 999-9999-9999-9999;
'             any other count gives "".
'     (n)   - the target width.
'     Z     - pad with "0" instead of a space.
'     RJ    - right-justify: padding goes before the value.
'     LJ    - left-justify: padding goes after the value.
'   The value comes back unpadded when Form has no (n), when it is n
'   characters long or longer, or when Form has neither RJ nor LJ.
'
' Parameters:
'   InputVal - the value to format. Required.
'   Form     - "Date", "Time" or a code as above. Required.
'
' Returns:
'   String - the formatted value
'
' Usage:
'   Format2("2026-10-20", "Date")   ' "20261020"
'   Format2("7", "Z(3)RJ")          ' "007"
'   Format2("ab", "(5)LJ")          ' "ab   "
'   Format2("5551234567", "T(12)")  ' "555-123-4567"
'-------------------------------------------------------
'@EntryPoint
Function Format2(ByVal InputVal As String, ByVal Form As String) As String
    Dim l As Long
    Dim i As Long
    Dim f As String

    If Form = "Date" Then
        Format2 = Format$(InputVal, "YYYYMMDD")
        Exit Function
    ElseIf Form = "Time" Then
        Format2 = Format$(InputVal, "HHMMSS")
        Exit Function
    ElseIf InStr(Form, "T") Then
        For i = 1 To Len(InputVal)
            If Mid$(InputVal, i, 1) Like "#" Then f = f & Mid$(InputVal, i, 1)
        Next
        Select Case Len(f)
            Case 10
                InputVal = Mid$(f, 1, 3) & "-" & Mid$(f, 4, 3) & "-" & Mid$(f, 7, 4)
            Case 15
                InputVal = Mid$(f, 1, 3) & "-" & Mid$(f, 4, 4) & "-" & Mid$(f, 8, 4) & "-" & Mid$(f, 12, 4)
            Case Else
                InputVal = vbNullString
        End Select
    End If
    ' Width: the digits between "(" and ")"; none, or a value already
    ' that wide or wider, returns the value unpadded
    Format2 = InputVal
    i = InStr(Form, "(")
    If i = 0 Or InStr(i + 1, Form, ")") = 0 Then Exit Function
    f = Mid$(Form, i + 1, InStr(i + 1, Form, ")") - i - 1)
    If Len(f) = 0 Or f Like "*[!0-9]*" Then Exit Function
    l = CLng(f) - Len(InputVal)
    If l <= 0 Then Exit Function
    If InStr(Form, "Z") Then f = "0" Else f = " "
    If InStr(Form, "RJ") Then
        Format2 = Filler(l, f) & InputVal          ' right-justified: padding first
    ElseIf InStr(Form, "LJ") Then
        Format2 = InputVal & Filler(l, f)          ' left-justified: padding after
    End If
End Function

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it, as one reached
'   through Application.Run could (tested 26-10-13). A project without
'   Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional compilation in
'   the banner) and the entries go to the Immediate window (Debug.Print).
'   There is no error trap: WriteLog handles its own errors. Read Err
'   before calling, as the usual "Error " & Err.Number argument does.
'
'   Its entries are marked as a library's (SourceIsLibrary:=True): with
'   Tools_Log's source filter at lsProjectOnly, their INFO lines are
'   left out.
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Dim LevelName As String

    Select Case Level
    Case LOG_INFO: LevelName = "INFO"
    Case LOG_WARNING: LevelName = "WARNING"
    Case Else: LevelName = "ERROR"
    End Select
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
