Attribute VB_Name = "Tools_Xl_Cells"
Option Explicit

'=======================================================
' Module: Tools_Xl_Cells
' Library: VBA-Utilities
' Purpose: Worksheet helpers: header columns, filters, comments, names, validation
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.1
' Platforms: Windows, Mac (untested)
'
' Description:
'   Excel helpers, grouped as:
'     Lookup              - XlMatch
'     Columns by header   - GetCol, GetValsOfCol, RequiredColumnsExist,
'                           KeepOnlyTheseColumns, RemoveDuplicateRows
'     Filters and layout  - RemoveFiltersFrom, ResetFilter, GetFiltersOfSh,
'                           HideUnusedColumns, HighlightIfMissing
'     Cell content        - AddComment, AddToCell, TrimAll,
'                           SetListValidation
'     Names               - GetRangeName, ListNames, ClearNamesLike,
'                           DeleteNames (NameKind)
'   Headers are read from the used range's first row unless a HeaderRow
'   is given (RequiredColumnsExist, KeepOnlyTheseColumns,
'   HideUnusedColumns); GetCol and GetValsOfCol take a sheet row.
'   Errors are logged through LogIt (Tools_Log) and the procedure returns
'   its "nothing" value (0, Empty, False, ""); none is raised.
'
' Usage:
'   i = XlMatch("Total", ws.Rows(1))             ' 1-based position, 0 = none
'   c = GetCol("Amount", ws)                     ' column of header "Amount"
'   ok = KeepOnlyTheseColumns(ws, Array("Name", "Amount"))
'   RemoveFiltersFrom ws.ListObjects("tblData")  ' that table only
'   AddToCell ws.Range("B2"), "checked"          ' append on a new line
'   SetListValidation ws.Range("C2:C100"), Array("Yes", "No")
'   Set gone = DeleteNames(nkBroken Or nkExternal, ListOnly:=True)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Excel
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
' Change Log:
'   v3.1 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v3.0 - 26-10-23
'       * ClearNamesLike matches its pattern against the bare name (no
'         "Sheet!"), ignoring case: "dash_*" now also clears Sheet1!dash_a
'         and Dash_A; a pattern written with the sheet no longer matches.
'       * nkQueryRanges covers ExternalData_* only; *!import_* names are
'         no kind's any more (DeleteNames(nkAny, "import_*") deletes them).
'       * Docs: SetListValidation's list text takes commas whatever the
'         Windows list separator; Sh in ClearNamesLike (where the range
'         lies) vs DeleteNames (the name's scope).
'   v2.0 - 26-10-23
'       * Renamed: Match -> XlMatch, RemoveDuplicates -> RemoveDuplicateRows,
'         AddValidationFromList -> SetListValidation (Range, array or list
'         text; False when it cannot be set), DeleteBadNames ->
'         DeleteNames (Public).
'       * Moved to Tools_Arrays 4.3: FindAll, MaxIfArr, MaxIfsArr.
'       * Removed: Sleep, Rs, MatchOld, MaxFEvent, getSheetByCodeName and
'         the unused GetUnique / getArrX / FEventsOrder. No Dictionary or
'         ShDash dependency left. Timestamp moved to Tools_Log 2.15 as
'         LogElapsed (off until EnableLogTimers).
'       * Public now: TrimAll (text constants only; FormulasToo), GetValsOfCol,
'         GetFiltersOfSh (Empty when no filter is on).
'       * DeleteNames: NameKind flags, NameLike pattern, Sh scope,
'         ListOnly preview; returns the names. ClearNamesLike deletes no
'         names and takes an optional Sh in place of ShDash.
'       * KeepOnlyTheseColumns works (it changed nothing): unwanted
'         columns deleted, the rest moved into the listed order;
'         ValuesOnly rewrites values in one pass. HeaderRow added to it,
'         RequiredColumnsExist and HideUnusedColumns.
'       * RemoveFiltersFrom / ResetFilter take a Worksheet, ListObject or
'         Range; every table, not only the first. AddComment Separator.
'       * Overrite -> Overwrite (AddComment, AddToCell).
'       * Fixes: AddComment's blank lines before a new comment, error cells
'         in AddToCell / HighlightIfMissing, GetCol leaving Err set and
'         AddIt's row, RemoveDuplicateRows' columns, HideUnusedColumns'
'         untitled-column test, ListNames ignoring Wb. Errors logged
'         through LogIt.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was CellsModule); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_Xl_Cells.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Xl_Cells"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Kinds of names DeleteNames deletes; combine them with Or
Public Enum NameKind
    nkAny = 0              ' no kind filter: the NameLike pattern decides (not with "*")
    nkBroken = 1           ' refers to #REF! (the default)
    nkExternal = 2         ' refers to another workbook ([Book.xlsx]...)
    nkErrorValue = 4       ' refers to an error constant other than #REF! (=#N/A)
    nkHidden = 8           ' Visible = False - can break add-ins (Solver's solver_*)
    nkQueryRanges = 16     ' ExternalData_* query-table names
    nkPrintSettings = 32   ' Print_Area / Print_Titles
    nkAll = 63
    nkUnused = 64          ' referenced nowhere searched; never hidden or print names alone
    nkAllWithUnused = 127
End Enum

'-------------------------------------------------------
' Function: XlMatch
' Purpose:  Position of a value in a list, with numeric and space fallbacks
'
' Description:
'   Application.Match with exact match (case-insensitive; * and ? in
'   text act as wildcards, as in MATCH). If that fails and What is
'   numeric, Val(What) is tried (so "2" finds 2). Otherwise, with
'   Untrimmed, What with a trailing, a leading, then both spaces is tried.
'
' Parameters:
'   What      - Value to find
'   Arr       - Array or range to search (one row or one column)
'   Untrimmed - Also try What padded with a space (default False)
'
' Returns:
'   Long - 1-based position, 0 if absent
'
' Usage:
'   i = XlMatch("2", Array(1, 2, 3))             ' 2
'   i = XlMatch("x", Array("a", " x"), True)     ' 2
'-------------------------------------------------------
Public Function XlMatch(ByVal What As Variant, ByRef Arr As Variant, _
    Optional ByVal Untrimmed As Boolean = False) As Long
    Const PROC_NAME As String = "XlMatch"

    On Error GoTo ErrorHandler

    XlMatch = MatchExact(What, Arr)
    If XlMatch = 0 Then
        If IsNumeric(What) Then
            XlMatch = MatchExact(Val(What), Arr)
        ElseIf Untrimmed Then
            XlMatch = MatchExact(What & " ", Arr)
            If XlMatch = 0 Then XlMatch = MatchExact(" " & What, Arr)
            If XlMatch = 0 Then XlMatch = MatchExact(" " & What & " ", Arr)
        End If
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    XlMatch = 0
End Function

'-------------------------------------------------------
' Sub: TrimAll
' Purpose:  Trims leading and trailing spaces from a sheet's text cells
'
' Description:
'   Only text constants are touched; numbers, dates and formulas keep
'   what they are. With FormulasToo, formulas whose result is text are
'   trimmed as well and are replaced by that trimmed value. Trim$ removes
'   spaces only (not tabs or non-breaking spaces). A trimmed text that
'   looks like a number (" 12") becomes a number in a General-formatted
'   cell, as when typed.
'
' Parameters:
'   Sh          - Worksheet to trim
'   FormulasToo - Also trim text results of formulas, replacing those
'                 formulas by their values (default False)
'
' Usage:
'   TrimAll ws
'   TrimAll ws, FormulasToo:=True
'-------------------------------------------------------
Public Sub TrimAll(ByVal Sh As Worksheet, Optional ByVal FormulasToo As Boolean = False)
    Const PROC_NAME As String = "TrimAll"

    On Error GoTo ErrorHandler

    TrimAreas SpecialCellsOrNothing(Sh.UsedRange, xlCellTypeConstants, xlTextValues)
    If FormulasToo Then TrimAreas SpecialCellsOrNothing(Sh.UsedRange, xlCellTypeFormulas, xlTextValues)
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Function: GetValsOfCol
' Purpose:  Values of a column found by its header
'
' Description:
'   The column is found with GetCol in sheet row Rs. Without Rng, the
'   rows from Rs + 1 to the last used row are read. With Rng, its rows
'   are read (one block; its columns do not matter).
'
' Parameters:
'   ColName - Header text to find
'   Sh      - Worksheet
'   Rs      - Header row (default 1)
'   Rng     - Rows to read (default: Rs + 1 to the last used row)
'
' Returns:
'   Variant - 1-based 2D array (rows, 1) of the column's values, also for
'             a single row; Empty if the header is missing, there are no
'             rows, or on error
'
' Usage:
'   v = GetValsOfCol("Amount", ws)
'-------------------------------------------------------
Public Function GetValsOfCol(ByVal ColName As String, ByVal Sh As Worksheet, _
    Optional ByVal Rs As Long = 1, Optional ByVal Rng As Range) As Variant
    Const PROC_NAME As String = "GetValsOfCol"
    Dim c As Long
    Dim LastRow As Long
    Dim Col As Range
    Dim One(1 To 1, 1 To 1) As Variant

    On Error GoTo ErrorHandler

    GetValsOfCol = Empty
    c = GetCol(ColName, Sh, Rs)
    If c = 0 Then Exit Function
    If Rng Is Nothing Then
        LastRow = Sh.UsedRange.Row + Sh.UsedRange.Rows.Count - 1
        If LastRow <= Rs Then Exit Function
        Set Rng = Sh.Range(Sh.Rows(Rs + 1), Sh.Rows(LastRow))
    End If
    Set Col = Application.Intersect(Rng.EntireRow, Sh.Columns(c))
    If Col Is Nothing Then Exit Function
    If Col.Cells.Count = 1 Then
        One(1, 1) = Col.Value
        GetValsOfCol = One
    Else
        GetValsOfCol = Col.Value
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    GetValsOfCol = Empty
End Function

'-------------------------------------------------------
' Function: GetCol
' Purpose:  Column number of a header, optionally adding the header
'
' Description:
'   Looks for an exact (case-insensitive) match in sheet row r. With
'   AddIt, a missing header is written in row r, in the first empty
'   column after the row's last filled cell.
'
' Parameters:
'   ColName - Header text
'   Sh      - Worksheet
'   r       - Header row (default 1)
'   AddIt   - Add the header when it is missing (default False)
'
' Returns:
'   Long - Column number, 0 if missing (and AddIt is False) or on error
'
' Usage:
'   c = GetCol("Amount", ws)
'   c = GetCol("Status", ws, AddIt:=True)
'-------------------------------------------------------
Public Function GetCol(ByVal ColName As String, ByVal Sh As Worksheet, _
    Optional ByVal r As Long = 1, Optional ByVal AddIt As Boolean = False) As Long
    Const PROC_NAME As String = "GetCol"
    Dim Last As Range

    On Error GoTo ErrorHandler

    GetCol = MatchExact(ColName, Sh.Rows(r))
    If GetCol = 0 And AddIt Then
        Set Last = Sh.Cells(r, Sh.Columns.Count).End(xlToLeft)
        If Last.Column = 1 And IsEmpty(Last.Value) Then GetCol = 1 Else GetCol = Last.Column + 1
        Sh.Cells(r, GetCol).Value = ColName
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    GetCol = 0
End Function

'-------------------------------------------------------
' Function: RequiredColumnsExist
' Purpose:  Whether every listed header is in the header row
'
' Description:
'   Whole-cell, case-insensitive comparison of the cells' text; * and ?
'   are plain characters. Hidden columns count.
'
' Parameters:
'   Sh        - Worksheet
'   Arr       - 1D array of header texts
'   HeaderRow - Sheet row of the headers; 0 = the used range's first row
'               (default 0)
'
' Returns:
'   Boolean - True if all are found
'
' Usage:
'   If Not RequiredColumnsExist(ws, Array("Name", "Amount")) Then Exit Sub
'-------------------------------------------------------
Public Function RequiredColumnsExist(ByVal Sh As Worksheet, ByRef Arr As Variant, _
    Optional ByVal HeaderRow As Long = 0) As Boolean
    Const PROC_NAME As String = "RequiredColumnsExist"
    Dim Hdr As Range
    Dim i As Long

    On Error GoTo ErrorHandler

    Set Hdr = HeaderRange(Sh, HeaderRow)
    If Hdr Is Nothing Then Exit Function
    For i = LBound(Arr) To UBound(Arr)
        If HeaderColumn(Hdr, Arr(i)) = 0 Then Exit Function
    Next i
    RequiredColumnsExist = True
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    RequiredColumnsExist = False
End Function

'-------------------------------------------------------
' Function: KeepOnlyTheseColumns
' Purpose:  Keeps only the listed columns, in the listed order
'
' Description:
'   Headers are matched as in RequiredColumnsExist. Every other column of
'   the used range is deleted, and the kept ones are moved into the
'   listed order, starting where the used range started.
'   Default method: one delete of the unwanted columns, then a cut and
'   insert for each column out of place. Formats, comments, validation
'   and widths go with the cells, and formulas pointing at moved cells
'   follow them, as with a manual cut.
'   ValuesOnly: the used range's values are read once, rearranged in
'   memory and written back once - faster on large data, but only values
'   move: formats, comments and widths stay where they were, and formulas
'   become values.
'   A header listed twice is kept once. With Mandatory, a missing header
'   leaves the sheet unchanged; without it, missing headers are skipped.
'   When none of the headers is found the sheet is left unchanged.
'
' Parameters:
'   Sh         - Worksheet
'   Arr        - 1D array of header texts, in the order wanted
'   Mandatory  - Change nothing unless every header is found (default True)
'   HeaderRow  - Sheet row of the headers; 0 = the used range's first row
'                (default 0)
'   ValuesOnly - Rearrange values only, in one pass (default False)
'
' Returns:
'   Boolean - True when every listed header was found (and the sheet was
'             rearranged); False otherwise or on error
'
' Usage:
'   ok = KeepOnlyTheseColumns(ws, Array("Name", "Amount"))
'   ok = KeepOnlyTheseColumns(ws, Array("Name", "Amount"), False, ValuesOnly:=True)
'-------------------------------------------------------
Public Function KeepOnlyTheseColumns(ByVal Sh As Worksheet, ByRef Arr As Variant, _
    Optional ByVal Mandatory As Boolean = True, Optional ByVal HeaderRow As Long = 0, _
    Optional ByVal ValuesOnly As Boolean = False) As Boolean
    Const PROC_NAME As String = "KeepOnlyTheseColumns"
    Dim Hdr As Range
    Dim Wanted() As Long
    Dim n As Long
    Dim i As Long
    Dim k As Long
    Dim c As Long
    Dim AllFound As Boolean
    Dim Dup As Boolean

    On Error GoTo ErrorHandler

    Set Hdr = HeaderRange(Sh, HeaderRow)
    If Hdr Is Nothing Then Exit Function
    AllFound = True
    ReDim Wanted(1 To UBound(Arr) - LBound(Arr) + 1)
    For i = LBound(Arr) To UBound(Arr)
        c = HeaderColumn(Hdr, Arr(i))
        If c = 0 Then
            AllFound = False
            If Mandatory Then Exit Function
        Else
            Dup = False
            For k = 1 To n
                If Wanted(k) = c Then Dup = True: Exit For
            Next k
            If Not Dup Then n = n + 1: Wanted(n) = c
        End If
    Next i
    If n = 0 Then Exit Function
    ReDim Preserve Wanted(1 To n)

    If ValuesOnly Then
        RearrangeValues Sh, Wanted
    Else
        RearrangeColumns Sh, Wanted
    End If
    KeepOnlyTheseColumns = AllFound
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    Application.CutCopyMode = False
    KeepOnlyTheseColumns = False
End Function

'-------------------------------------------------------
' Sub: RemoveDuplicateRows
' Purpose:  Removes duplicate rows of a range, comparing all its columns
'
' Parameters:
'   Rng        - Range to de-duplicate
'   HasHeaders - XlYesNoGuess: first row is a header (default xlGuess)
'
' Usage:
'   RemoveDuplicateRows ws.Range("B1:D500"), xlYes
'-------------------------------------------------------
Public Sub RemoveDuplicateRows(ByVal Rng As Range, Optional ByVal HasHeaders As XlYesNoGuess = xlGuess)
    Const PROC_NAME As String = "RemoveDuplicateRows"
    Dim Cols() As Variant
    Dim c As Long

    On Error GoTo ErrorHandler

    ReDim Cols(0 To Rng.Columns.Count - 1)
    For c = 0 To Rng.Columns.Count - 1
        Cols(c) = c + 1
    Next c
    Rng.RemoveDuplicates (Cols), HasHeaders
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Sub: AddComment
' Purpose:  Adds text to a cell's comment (note), or replaces the comment
'
' Description:
'   Without Overwrite, the text is added after Separator to the existing
'   comment, and nothing happens if the comment already contains it
'   (case-sensitive). A cell with no comment gets the text alone. Every
'   cell of the range is handled. The comment box is auto-sized.
'
' Parameters:
'   Cell      - Cell or range to comment
'   s         - Comment text; empty does nothing
'   Overwrite - Replace the existing comment (default False)
'   Separator - Put between the old text and the new (default two line
'               feeds: one blank line)
'
' Usage:
'   AddComment ws.Range("B2"), "Checked by AA"
'   AddComment ws.Range("B2"), "Re-checked", Separator:=vbLf & "---" & vbLf
'-------------------------------------------------------
Public Sub AddComment(ByVal Cell As Range, ByVal s As String, _
    Optional ByVal Overwrite As Boolean = False, Optional ByVal Separator As String = vbLf & vbLf)
    Const PROC_NAME As String = "AddComment"
    Dim c As Range
    Dim Old As String
    Dim NewText As String

    On Error GoTo ErrorHandler

    If Len(s) = 0 Then Exit Sub
    For Each c In Cell.Cells
        NewText = s
        If Not Overwrite And Not c.Comment Is Nothing Then
            Old = c.Comment.Text
            If InStr(1, Old, s, vbBinaryCompare) > 0 Then GoTo NextCell
            If Len(Old) > 0 Then NewText = Old & Separator & s
        End If
        c.ClearComments
        c.AddComment NewText
        c.Comment.Shape.TextFrame.AutoSize = True
NextCell:
    Next c
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Sub: AddToCell
' Purpose:  Appends text to the value of each cell of a range, or replaces it
'
' Description:
'   An empty cell, or one holding an error value, gets the text alone.
'   A formula cell's formula is replaced by the joined text.
'
' Parameters:
'   Cell        - Cell or range to write
'   s           - Text to add
'   Overwrite   - Replace the value (default False)
'   NewLineMode - Append on a new line (vbLf); False appends directly
'                 (default True)
'
' Usage:
'   AddToCell ws.Range("B2"), "second line"
'-------------------------------------------------------
Public Sub AddToCell(ByVal Cell As Range, ByVal s As String, _
    Optional ByVal Overwrite As Boolean = False, Optional ByVal NewLineMode As Boolean = True)
    Const PROC_NAME As String = "AddToCell"
    Dim c As Range
    Dim v As Variant

    On Error GoTo ErrorHandler

    For Each c In Cell.Cells
        v = c.Value
        If Overwrite Or IsError(v) Then
            c.Value = s
        ElseIf Len(v) = 0 Then
            c.Value = s
        ElseIf NewLineMode Then
            c.Value = v & vbLf & s
        Else
            c.Value = v & s
        End If
    Next c
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Sub: RemoveFiltersFrom
' Purpose:  Shows all rows hidden by filters, leaving the filters in place
'
' Description:
'   Target decides what is cleared:
'     Worksheet (or Nothing = ActiveSheet) - every table's filter and the
'                 sheet's own AutoFilter or advanced filter
'     ListObject - that table's filter only
'     Range      - the table it sits in; outside any table, the sheet's
'                  AutoFilter when the range overlaps it
'
' Parameters:
'   Target - Worksheet, ListObject or Range (default ActiveSheet)
'
' Usage:
'   RemoveFiltersFrom ws
'   RemoveFiltersFrom ws.ListObjects("tblData")
'-------------------------------------------------------
Public Sub RemoveFiltersFrom(Optional ByVal Target As Object)
    Const PROC_NAME As String = "RemoveFiltersFrom"
    Dim Sh As Worksheet
    Dim Lo As ListObject

    On Error GoTo ErrorHandler

    If Target Is Nothing Then Set Target = ActiveSheet
    Select Case TypeName(Target)
    Case "Worksheet"
        Set Sh = Target
        For Each Lo In Sh.ListObjects
            ClearTableFilter Lo
        Next Lo
        ClearSheetFilter Sh
    Case "ListObject"
        ClearTableFilter Target
    Case "Range"
        Set Lo = Target.Cells(1).ListObject
        If Not Lo Is Nothing Then
            ClearTableFilter Lo
        Else
            Set Sh = Target.Parent
            If Sh.AutoFilterMode Then
                If Not Application.Intersect(Target, Sh.AutoFilter.Range) Is Nothing Then ClearSheetFilter Sh
            End If
        End If
    Case Else
        LogIt LOG_ERROR, PROC_NAME, "Target must be a Worksheet, ListObject or Range, not " & TypeName(Target)
    End Select
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Sub: ResetFilter
' Purpose:  Turns filters off and on again, clearing their criteria
'
' Description:
'   Target decides what is reset:
'     Worksheet (or Nothing = ActiveSheet) - every table's filter buttons
'                 are turned off and on; the sheet's own AutoFilter is
'                 removed and set again on the same range. A sheet with
'                 no tables and no AutoFilter gets one on its used range.
'     ListObject - that table's filter buttons only
'     Range      - the table it sits in; outside any table, the sheet's
'                  AutoFilter is removed and a new one set on the range
'                  (its first row is the header)
'
' Parameters:
'   Target - Worksheet, ListObject or Range (default ActiveSheet)
'
' Usage:
'   ResetFilter ws
'   ResetFilter ws.Range("A1:F200")
'-------------------------------------------------------
Public Sub ResetFilter(Optional ByVal Target As Object)
    Const PROC_NAME As String = "ResetFilter"
    Dim Sh As Worksheet
    Dim Lo As ListObject
    Dim Rng As Range

    On Error GoTo ErrorHandler

    If Target Is Nothing Then Set Target = ActiveSheet
    Select Case TypeName(Target)
    Case "Worksheet"
        Set Sh = Target
        For Each Lo In Sh.ListObjects
            ToggleTableFilter Lo
        Next Lo
        If Sh.AutoFilterMode Then
            Set Rng = Sh.AutoFilter.Range
            Sh.AutoFilterMode = False
            Rng.AutoFilter
        ElseIf Sh.ListObjects.Count = 0 Then
            If Application.WorksheetFunction.CountA(Sh.UsedRange) > 0 Then Sh.UsedRange.AutoFilter
        End If
    Case "ListObject"
        ToggleTableFilter Target
    Case "Range"
        Set Lo = Target.Cells(1).ListObject
        If Not Lo Is Nothing Then
            ToggleTableFilter Lo
        Else
            Set Sh = Target.Parent
            If Sh.AutoFilterMode Then Sh.AutoFilterMode = False
            Target.AutoFilter
        End If
    Case Else
        LogIt LOG_ERROR, PROC_NAME, "Target must be a Worksheet, ListObject or Range, not " & TypeName(Target)
    End Select
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Function: GetFiltersOfSh
' Purpose:  Snapshot of a sheet's active AutoFilter criteria
'
' Description:
'   Reads the sheet's own AutoFilter (not tables' filters). A criterion
'   Excel cannot report (Criteria2 of a one-criterion filter, for
'   example) stays Empty.
'
' Parameters:
'   Sh - Worksheet
'
' Returns:
'   Variant - Array (0 To 3, 1 To n), one column per active filter:
'             field number, Criteria1, Operator, Criteria2; Empty when the
'             sheet has no AutoFilter or no filter is on, or on error
'
' Usage:
'   f = GetFiltersOfSh(ws)
'   If Not IsEmpty(f) Then Debug.Print UBound(f, 2) & " filters on"
'-------------------------------------------------------
Public Function GetFiltersOfSh(ByVal Sh As Worksheet) As Variant
    Const PROC_NAME As String = "GetFiltersOfSh"
    Dim Fltrs() As Variant
    Dim f As Long
    Dim i As Long

    On Error GoTo ErrorHandler

    GetFiltersOfSh = Empty
    If Not Sh.AutoFilterMode Then Exit Function
    With Sh.AutoFilter.Filters
        For f = 1 To .Count
            If .Item(f).On Then
                i = i + 1
                ReDim Preserve Fltrs(0 To 3, 1 To i)
                Fltrs(0, i) = f
                On Error Resume Next
                Fltrs(1, i) = .Item(f).Criteria1
                Fltrs(2, i) = .Item(f).Operator
                Fltrs(3, i) = .Item(f).Criteria2
                Err.Clear
                On Error GoTo ErrorHandler
            End If
        Next f
    End With
    If i > 0 Then GetFiltersOfSh = Fltrs
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    GetFiltersOfSh = Empty
End Function

'-------------------------------------------------------
' Sub: HideUnusedColumns
' Purpose:  Tidies a report sheet: hides columns right of the headers, filters, fonts, page setup
'
' Description:
'   Unhides all columns, optionally autofits them and deletes the used
'   columns right of the last header, hides every column right of the
'   last header, sets an AutoFilter on the header row when the sheet has
'   none (and no tables), sets the used range to Calibri 11 and autofits.
'   Page setup changes (A4 landscape, or one page wide) go through
'   App.PrintCommunication; they do not print.
'
' Parameters:
'   Sh                    - Worksheet
'   AutoFit               - Autofit columns first (default True)
'   DeleteUntitledColumns - Delete used columns right of the last
'                           header (default True)
'   PageOrientationToo    - Set A4 landscape (default True)
'   OnePageWidth          - Fit to one page wide, standard margins
'                           (default False)
'   App                   - Application for PrintCommunication and
'                           InchesToPoints (default Application)
'   HeaderRow             - Sheet row of the headers; 0 = the used
'                           range's first row (default 0)
'
' Usage:
'   HideUnusedColumns ws, PageOrientationToo:=False
'-------------------------------------------------------
Public Sub HideUnusedColumns(ByVal Sh As Worksheet, Optional ByVal AutoFit As Boolean = True, _
    Optional ByVal DeleteUntitledColumns As Boolean = True, _
    Optional ByVal PageOrientationToo As Boolean = True, _
    Optional ByVal OnePageWidth As Boolean = False, _
    Optional ByVal App As Application, _
    Optional ByVal HeaderRow As Long = 0)
    Const PROC_NAME As String = "HideUnusedColumns"
    Dim Hdr As Range
    Dim FirstHdr As Long
    Dim LastHdr As Long
    Dim LastUsed As Long

    On Error GoTo ErrorHandler

    If App Is Nothing Then Set App = Application
    Set Hdr = HeaderRange(Sh, HeaderRow)
    If Hdr Is Nothing Then
        LogIt LOG_WARNING, PROC_NAME, "No header row on " & Sh.Name
        Exit Sub
    End If
    LastHdr = LastFilledColumn(Hdr)
    If LastHdr = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "The header row of " & Sh.Name & " is empty"
        Exit Sub
    End If
    FirstHdr = Hdr.Column

    With Sh
        .Columns.Hidden = False
        If AutoFit Then .Columns.AutoFit
        LastUsed = .UsedRange.Column + .UsedRange.Columns.Count - 1
        If DeleteUntitledColumns And LastHdr < LastUsed Then
            .Range(.Columns(LastHdr + 1), .Columns(LastUsed)).Delete
        End If
        If LastHdr < .Columns.Count Then .Range(.Columns(LastHdr + 1), .Columns(.Columns.Count)).Hidden = True

        If Not .AutoFilterMode And .ListObjects.Count = 0 Then
            .Range(.Cells(Hdr.Row, FirstHdr), .Cells(Hdr.Row, LastHdr)).AutoFilter
        End If
        With .UsedRange.Font
            .Name = "Calibri"
            .Size = 11
        End With
        .Columns.AutoFit

        If PageOrientationToo Then
            App.PrintCommunication = False
            With .PageSetup
                .PaperSize = xlPaperA4
                .Orientation = xlLandscape
            End With
            App.PrintCommunication = True
        End If
        If OnePageWidth Then
            App.PrintCommunication = False
            With .PageSetup
                .PaperSize = xlPaperA4
                .LeftMargin = App.InchesToPoints(0.7)
                .RightMargin = App.InchesToPoints(0.7)
                .TopMargin = App.InchesToPoints(0.75)
                .BottomMargin = App.InchesToPoints(0.75)
                .HeaderMargin = App.InchesToPoints(0.3)
                .FooterMargin = App.InchesToPoints(0.3)
                .Zoom = False
                .FitToPagesWide = 1
                .FitToPagesTall = 0
            End With
            App.PrintCommunication = True
        End If
    End With
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    On Error Resume Next
    App.PrintCommunication = True
End Sub

'-------------------------------------------------------
' Sub: HighlightIfMissing
' Purpose:  Fills the empty cells of a range, clears the fill of the others
'
' Description:
'   A cell holding an error value counts as filled.
'
' Parameters:
'   Rng       - Range to check
'   FillColor - Fill color for empty cells (default vbRed)
'
' Usage:
'   HighlightIfMissing ws.Range("B2:B100"), RGB(255, 200, 200)
'-------------------------------------------------------
Public Sub HighlightIfMissing(ByVal Rng As Range, Optional ByVal FillColor As Variant = vbRed)
    Const PROC_NAME As String = "HighlightIfMissing"
    Dim Cell As Range
    Dim v As Variant

    On Error GoTo ErrorHandler

    For Each Cell In Rng.Cells
        v = Cell.Value
        If IsError(v) Then
            Cell.Interior.Pattern = xlNone
        ElseIf Len(v) > 0 Then
            Cell.Interior.Pattern = xlNone
        Else
            Cell.Interior.Color = FillColor
        End If
    Next Cell
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Function: SetListValidation
' Purpose:  Gives cells an in-cell drop-down list
'
' Description:
'   Source can be a Range in the same workbook (the list follows the
'   cells), a 1D array (joined with ",") or ready list text ("Yes,No").
'   List text always takes commas, whatever the Windows list separator:
'   with ";" set, "a;b" is one item, and Excel shows the list (and reads
'   Formula1 back) with ";" (measured 26-10-23). Excel limits list text
'   to 255 characters: a longer list is refused. Existing validation on
'   Target is replaced.
'
' Parameters:
'   Target     - Cells to validate
'   Source     - Range, 1D array or list text, items separated by ","
'   AllowBlank - Allow empty cells (default True)
'
' Returns:
'   Boolean - True when the validation was set; False (logged) for a
'             Range in another workbook, a list over 255 characters, or
'             an error
'
' Usage:
'   SetListValidation ws.Range("C2:C100"), "Yes,No"
'   SetListValidation ws.Range("C2"), Array("Low", "Medium", "High")
'   SetListValidation ws.Range("C2"), wsLists.Range("A1:A5")
'-------------------------------------------------------
Public Function SetListValidation(ByVal Target As Range, ByVal Source As Variant, _
    Optional ByVal AllowBlank As Boolean = True) As Boolean
    Const PROC_NAME As String = "SetListValidation"
    Dim ListText As String
    Dim i As Long

    On Error GoTo ErrorHandler

    If IsObject(Source) Then
        If TypeName(Source) <> "Range" Then
            LogIt LOG_ERROR, PROC_NAME, "Source must be a Range, an array or text, not " & TypeName(Source)
            Exit Function
        End If
        If Not Source.Parent.Parent Is Target.Parent.Parent Then
            LogIt LOG_ERROR, PROC_NAME, "Source " & Source.Address(External:=True) & " is in another workbook"
            Exit Function
        End If
        ListText = "='" & Replace(Source.Parent.Name, "'", "''") & "'!" & Source.Address
    Else
        If IsArray(Source) Then
            For i = LBound(Source) To UBound(Source)
                If i > LBound(Source) Then ListText = ListText & ","
                ListText = ListText & CStr(Source(i))
            Next i
        Else
            ListText = CStr(Source)
        End If
        If Len(ListText) = 0 Then
            LogIt LOG_ERROR, PROC_NAME, "The list is empty"
            Exit Function
        End If
        If Len(ListText) > 255 Then
            LogIt LOG_ERROR, PROC_NAME, "The list is " & Len(ListText) & " characters; Excel allows 255"
            Exit Function
        End If
    End If

    With Target.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=ListText
        .IgnoreBlank = AllowBlank
        .InCellDropdown = True
        .InputTitle = vbNullString
        .ErrorTitle = vbNullString
        .InputMessage = vbNullString
        .ErrorMessage = vbNullString
        .ShowInput = True
        .ShowError = True
    End With
    SetListValidation = True
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    SetListValidation = False
End Function

'-------------------------------------------------------
' Function: GetRangeName
' Purpose:  Name of the first named range that contains a cell
'
' Description:
'   Skips _xlfn.*, *Print_Area, Slicer_* and #REF names; the first
'   other name on the cell's sheet that intersects the cell wins.
'
' Parameters:
'   Cell - Cell to look up (default ActiveCell)
'   Wb   - Workbook whose names are searched (default the cell's)
'
' Returns:
'   String - The name (sheet-scoped ones as "Sheet!Name"), "" if none
'
' Usage:
'   s = GetRangeName(ws.Range("B5"))
'-------------------------------------------------------
Public Function GetRangeName(Optional ByVal Cell As Range, Optional ByVal Wb As Workbook) As String
    Const PROC_NAME As String = "GetRangeName"
    Dim Nm As Name
    Dim Rng As Range

    On Error GoTo ErrorHandler

    If Cell Is Nothing Then Set Cell = ActiveCell
    If Wb Is Nothing Then Set Wb = Cell.Parent.Parent
    For Each Nm In Wb.Names
        If Not Nm.Name Like "_xlfn.*" And Not Nm.Name Like "*Print_Area" And Not Nm.Name Like "Slicer_*" Then
            If InStr(Nm.RefersTo, "#REF") = 0 Then
                Set Rng = NameRange(Nm)
                If Not Rng Is Nothing Then
                    If Rng.Parent Is Cell.Parent Then
                        If Not Application.Intersect(Rng, Cell) Is Nothing Then
                            GetRangeName = Nm.Name
                            Exit For
                        End If
                    End If
                End If
            End If
        End If
    Next Nm
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    GetRangeName = vbNullString
End Function

'-------------------------------------------------------
' Sub: ListNames
' Purpose:  Lists a workbook's names to the Immediate window or a sheet
'
' Description:
'   Skips _xlfn.*, *Print_Area, *_FilterDatabase and #REF names. Each
'   name gives name, RefersTo (without "="), Visible and its parent's
'   name - on one Immediate-window line, or across four cells per row
'   from Cell down.
'
' Parameters:
'   Cell - First output cell; Nothing prints to the Immediate window
'          (default Nothing)
'   Wb   - Workbook (default the cell's workbook, or ActiveWorkbook
'          without Cell)
'
' Usage:
'   ListNames                                    ' Immediate window
'   ListNames wsOut.Range("A2"), ThisWorkbook
'-------------------------------------------------------
Public Sub ListNames(Optional ByVal Cell As Range, Optional ByVal Wb As Workbook)
    Const PROC_NAME As String = "ListNames"
    Dim Nm As Name

    On Error GoTo ErrorHandler

    If Wb Is Nothing Then
        If Cell Is Nothing Then Set Wb = ActiveWorkbook Else Set Wb = Cell.Parent.Parent
    End If
    For Each Nm In Wb.Names
        If Not Nm.Name Like "_xlfn.*" And Not Nm.Name Like "*Print_Area" And Not Nm.Name Like "*_FilterDatabase" Then
            If InStr(Nm.RefersTo, "#REF") = 0 Then
                If Cell Is Nothing Then
                    Debug.Print Nm.Name & " | " & Nm.RefersTo & " | " & Nm.Visible & " | " & Nm.Parent.Name
                Else
                    Cell.Value = Nm.Name
                    Cell.Offset(, 1).Value = Mid$(Nm.RefersTo, 2)
                    Cell.Offset(, 2).Value = Nm.Visible
                    Cell.Offset(, 3).Value = Nm.Parent.Name
                    Set Cell = Cell.Offset(1)
                End If
            End If
        End If
    Next Nm
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Sub: ClearNamesLike
' Purpose:  Clears the contents of named ranges whose name matches a pattern
'
' Description:
'   Every name of Wb whose bare name (without "Sheet!", so workbook
'   and sheet-scoped names alike) matches s, ignoring case, and that
'   refers to a range in Wb has that range's contents cleared. With Sh,
'   only ranges that lie on Sh, whatever the name's scope - unlike
'   DeleteNames, whose Sh is the scope. Skips _xlfn.*, *Print_Area,
'   Slicer_* and #REF names. No name is deleted.
'
' Parameters:
'   s  - Like pattern for the bare name, any case, e.g. "dash_*"
'   Sh - Only ranges that lie on this sheet (default: every sheet)
'   Wb - Workbook (default Sh's workbook, or ActiveWorkbook)
'
' Usage:
'   ClearNamesLike "dash_*"
'   ClearNamesLike "dash_*", wsDash
'-------------------------------------------------------
Public Sub ClearNamesLike(ByVal s As String, Optional ByVal Sh As Worksheet, Optional ByVal Wb As Workbook)
    Const PROC_NAME As String = "ClearNamesLike"
    Dim Nm As Name
    Dim Rng As Range
    Dim Pattern As String

    On Error GoTo ErrorHandler

    If Wb Is Nothing Then
        If Sh Is Nothing Then Set Wb = ActiveWorkbook Else Set Wb = Sh.Parent
    End If
    Pattern = LCase$(s)
    For Each Nm In Wb.Names
        If Not Nm.Name Like "_xlfn.*" And Not Nm.Name Like "*Print_Area" And Not Nm.Name Like "Slicer_*" Then
            If InStr(Nm.RefersTo, "#REF") = 0 Then
                If LCase$(Mid$(Nm.Name, InStrRev(Nm.Name, "!") + 1)) Like Pattern Then
                    Set Rng = NameRange(Nm)
                    If Not Rng Is Nothing Then
                        If Rng.Parent.Parent Is Wb Then
                            If Sh Is Nothing Then
                                Rng.ClearContents
                            ElseIf Rng.Parent Is Sh Then
                                Rng.ClearContents
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next Nm
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
End Sub

'-------------------------------------------------------
' Function: DeleteNames
' Purpose:  Deletes a workbook's names chosen by kind and/or pattern
'
' Description:
'   A name is deleted when it is of one of the Kinds (NameKind flags,
'   combined with Or) and its bare name (without "Sheet!") matches
'   NameLike, ignoring case. Excel's own names (_xlfn.*, _xlpm.*,
'   _xleta.*, _xlnm.*, _FilterDatabase, Slicer_*, NativeTimeline_*) are
'   never touched.
'   Sh selects by the name's scope (names made for that sheet), not by
'   where its range lies as ClearNamesLike's Sh does: a broken name has
'   no range left to place.
'   Print_Area / Print_Titles are deleted only through nkPrintSettings
'   (or nkAny). nkUnused deletes hidden names only with nkHidden too.
'   nkAny = no kind filter: the pattern alone decides; with the pattern
'   left at "*" that would be every name, so nothing is deleted and an
'   error is logged.
'   nkUnused searches, as text: cell formulas on every sheet, other
'   names, data validation, conditional formats, charts, pivot caches,
'   control and shape links, hyperlinks, Power Query code and the
'   workbook's VBA. A name found anywhere counts as used (a longer name
'   containing it counts too). It cannot see other workbooks, add-ins or
'   names built at run time. It needs "Trust access to the VBA project
'   object model"; without it nkUnused is skipped with a warning and
'   the other kinds still run. One pass: a name used only by another
'   unused name stays until the next call.
'
' Parameters:
'   Kinds    - NameKind flags (default nkBroken)
'   NameLike - Like pattern for the bare name, any case (default "*")
'   Sh       - Only names scoped to this sheet (default: every name)
'   Wb       - Workbook (default Sh's workbook, or ActiveWorkbook)
'   ListOnly - Return the names without deleting them (default False)
'
' Returns:
'   Collection - Full names (as Name.Name) deleted, or that would be
'                with ListOnly; empty when none, or on error
'
' Usage:
'   Set gone = DeleteNames                                  ' #REF! names
'   Set gone = DeleteNames(nkAll, ListOnly:=True)           ' preview
'   Set gone = DeleteNames(nkAny, "tmp_*", wsData)          ' by pattern
'-------------------------------------------------------
Public Function DeleteNames(Optional ByVal Kinds As NameKind = nkBroken, _
    Optional ByVal NameLike As String = "*", Optional ByVal Sh As Worksheet, _
    Optional ByVal Wb As Workbook, Optional ByVal ListOnly As Boolean = False) As Collection
    Const PROC_NAME As String = "DeleteNames"
    Dim Result As New Collection
    Dim Victims As New Collection
    Dim Nm As Name
    Dim Bare As String
    Dim Pattern As String
    Dim Corpus As String
    Dim FormulaCells As Collection
    Dim CheckUnused As Boolean
    Dim Hit As Boolean
    Dim v As Variant

    On Error GoTo ErrorHandler

    Set DeleteNames = Result
    If Kinds = nkAny And NameLike = "*" Then
        LogIt LOG_ERROR, PROC_NAME, "nkAny with the pattern ""*"" would delete every name; nothing deleted"
        Exit Function
    End If
    If Wb Is Nothing Then
        If Sh Is Nothing Then Set Wb = ActiveWorkbook Else Set Wb = Sh.Parent
    End If
    Pattern = LCase$(NameLike)

    If (Kinds And nkUnused) <> 0 Then
        If VbaProjectReadable(Wb) Then
            CheckUnused = True
            Corpus = UsageCorpus(Wb)
            Set FormulaCells = FormulaRanges(Wb)
        Else
            LogIt LOG_WARNING, PROC_NAME, "nkUnused skipped: access to the VBA project object model is not trusted"
        End If
    End If

    For Each Nm In Wb.Names
        Bare = LCase$(Mid$(Nm.Name, InStrRev(Nm.Name, "!") + 1))
        If IsExcelOwnName(Bare) Then GoTo NextName
        If Not Sh Is Nothing Then
            If Not TypeOf Nm.Parent Is Worksheet Then GoTo NextName
            If Not Nm.Parent Is Sh Then GoTo NextName
        End If
        If Not Bare Like Pattern Then GoTo NextName

        If Kinds = nkAny Then
            Hit = True
        ElseIf Bare = "print_area" Or Bare = "print_titles" Then
            Hit = (Kinds And nkPrintSettings) <> 0
        Else
            Hit = False
            If (Kinds And nkBroken) <> 0 Then Hit = InStr(1, Nm.RefersTo, "#REF!", vbTextCompare) > 0
            If Not Hit And (Kinds And nkExternal) <> 0 Then Hit = Nm.RefersTo Like "*[[]*.*]*!*"
            If Not Hit And (Kinds And nkErrorValue) <> 0 Then
                Hit = Nm.RefersTo Like "=[#]*" And InStr(1, Nm.RefersTo, "#REF!", vbTextCompare) = 0
            End If
            If Not Hit And (Kinds And nkHidden) <> 0 Then Hit = Not Nm.Visible
            If Not Hit And (Kinds And nkQueryRanges) <> 0 Then Hit = Bare Like "externaldata_*"
            If Not Hit And CheckUnused Then
                If Nm.Visible Or (Kinds And nkHidden) <> 0 Then Hit = Not NameIsUsed(Mid$(Nm.Name, InStrRev(Nm.Name, "!") + 1), Corpus, FormulaCells)
            End If
        End If
        If Hit Then Victims.Add Nm
NextName:
    Next Nm

    For Each v In Victims
        Set Nm = v
        Bare = Nm.Name
        If ListOnly Then
            Result.Add Bare
        ElseIf DeleteOneName(Nm) Then
            Result.Add Bare
        Else
            LogIt LOG_WARNING, PROC_NAME, "Could not delete the name " & Bare
        End If
    Next v
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, Err.Description
    Set DeleteNames = Result
End Function

'=======================================================
' Private helpers
'=======================================================

'-------------------------------------------------------
' Function: MatchExact
' Purpose:  Application.Match with exact match, 0 instead of an error
'
' Parameters:
'   What - Value to find
'   Arr  - Array or range to search (one row or one column)
'
' Returns:
'   Long - 1-based position, 0 if absent
'
' Usage:
'   i = MatchExact("Total", ws.Rows(1))
'-------------------------------------------------------
Private Function MatchExact(ByVal What As Variant, ByRef Arr As Variant) As Long
    Dim r As Variant

    r = Application.Match(What, Arr, 0)
    If Not IsError(r) Then MatchExact = CLng(r)
End Function

'-------------------------------------------------------
' Function: HeaderRange
' Purpose:  The header row's cells within the used range's columns
'
' Parameters:
'   Sh        - Worksheet
'   HeaderRow - Sheet row; 0 = the used range's first row
'
' Returns:
'   Range - The header cells, Nothing when the row is outside the used
'           range
'
' Usage:
'   Set Hdr = HeaderRange(Sh, 0)
'-------------------------------------------------------
Private Function HeaderRange(ByVal Sh As Worksheet, ByVal HeaderRow As Long) As Range
    If HeaderRow <= 0 Then
        Set HeaderRange = Sh.UsedRange.Rows(1)
    Else
        Set HeaderRange = Application.Intersect(Sh.UsedRange.EntireColumn, Sh.Rows(HeaderRow))
    End If
End Function

'-------------------------------------------------------
' Function: HeaderColumn
' Purpose:  Sheet column of a header text within the header cells
'
' Description:
'   Whole-cell, case-insensitive comparison of the cells' values as
'   text; * and ? are plain characters, error values never match.
'
' Parameters:
'   Hdr  - Header cells (one row)
'   Text - Header to find
'
' Returns:
'   Long - Sheet column number, 0 if absent
'
' Usage:
'   c = HeaderColumn(Hdr, "Amount")
'-------------------------------------------------------
Private Function HeaderColumn(ByVal Hdr As Range, ByVal Text As Variant) As Long
    Dim v As Variant
    Dim i As Long
    Dim Wanted As String

    Wanted = CStr(Text)
    v = Hdr.Value
    If Not IsArray(v) Then
        If Not IsError(v) Then
            If StrComp(CStr(v), Wanted, vbTextCompare) = 0 Then HeaderColumn = Hdr.Column
        End If
        Exit Function
    End If
    For i = 1 To UBound(v, 2)
        If Not IsError(v(1, i)) Then
            If StrComp(CStr(v(1, i)), Wanted, vbTextCompare) = 0 Then
                HeaderColumn = Hdr.Column + i - 1
                Exit Function
            End If
        End If
    Next i
End Function

'-------------------------------------------------------
' Function: LastFilledColumn
' Purpose:  Sheet column of the last non-empty header cell
'
' Parameters:
'   Hdr - Header cells (one row)
'
' Returns:
'   Long - Sheet column number, 0 when every cell is empty
'
' Usage:
'   LastHdr = LastFilledColumn(Hdr)
'-------------------------------------------------------
Private Function LastFilledColumn(ByVal Hdr As Range) As Long
    Dim v As Variant
    Dim i As Long

    v = Hdr.Value
    If Not IsArray(v) Then
        If Not IsEmpty(v) Then LastFilledColumn = Hdr.Column
        Exit Function
    End If
    For i = UBound(v, 2) To 1 Step -1
        If Not IsEmpty(v(1, i)) Then
            LastFilledColumn = Hdr.Column + i - 1
            Exit Function
        End If
    Next i
End Function

'-------------------------------------------------------
' Sub: RearrangeColumns
' Purpose:  KeepOnlyTheseColumns' default method: delete, then cut and insert
'
' Description:
'   Deletes every used column not in Wanted in one call (contiguous runs
'   joined with Union), then moves each kept column that is out of place
'   with Cut and Insert. The kept columns end up from the used range's
'   first column on, in Wanted's order.
'
' Parameters:
'   Sh     - Worksheet
'   Wanted - 1-based sheet column numbers, in the order wanted, no
'            duplicates
'
' Usage:
'   RearrangeColumns Sh, Wanted
'-------------------------------------------------------
Private Sub RearrangeColumns(ByVal Sh As Worksheet, ByRef Wanted() As Long)
    Dim FirstCol As Long
    Dim LastCol As Long
    Dim c As Long
    Dim RunStart As Long
    Dim Doomed As Range
    Dim Order() As Long
    Dim n As Long
    Dim k As Long
    Dim p As Long
    Dim t As Long

    FirstCol = Sh.UsedRange.Column
    LastCol = FirstCol + Sh.UsedRange.Columns.Count - 1
    n = UBound(Wanted)

    ' Unwanted columns, as contiguous runs, deleted in one call
    For c = FirstCol To LastCol + 1
        If c <= LastCol And Not InList(Wanted, c) Then
            If RunStart = 0 Then RunStart = c
        ElseIf RunStart > 0 Then
            If Doomed Is Nothing Then
                Set Doomed = Sh.Range(Sh.Columns(RunStart), Sh.Columns(c - 1))
            Else
                Set Doomed = Application.Union(Doomed, Sh.Range(Sh.Columns(RunStart), Sh.Columns(c - 1)))
            End If
            RunStart = 0
        End If
    Next c
    If Not Doomed Is Nothing Then Doomed.Delete

    ' What is left: the wanted columns in sheet order, from FirstCol on
    ReDim Order(1 To n)
    For k = 1 To n
        Order(k) = Wanted(k)
    Next k
    SortLongs Order

    For k = 1 To n
        If Order(k) <> Wanted(k) Then
            For p = k + 1 To n
                If Order(p) = Wanted(k) Then Exit For
            Next p
            Sh.Columns(FirstCol + p - 1).Cut
            Sh.Columns(FirstCol + k - 1).Insert Shift:=xlToRight
            t = Order(p)
            For c = p To k + 1 Step -1
                Order(c) = Order(c - 1)
            Next c
            Order(k) = t
        End If
    Next k
    Application.CutCopyMode = False
End Sub

'-------------------------------------------------------
' Sub: RearrangeValues
' Purpose:  KeepOnlyTheseColumns' ValuesOnly method: one read, one write
'
' Description:
'   Reads the used range's values, builds the wanted columns in order,
'   clears the used range's contents and writes the result from its
'   first cell. Formats stay where they were.
'
' Parameters:
'   Sh     - Worksheet
'   Wanted - 1-based sheet column numbers, in the order wanted
'
' Usage:
'   RearrangeValues Sh, Wanted
'-------------------------------------------------------
Private Sub RearrangeValues(ByVal Sh As Worksheet, ByRef Wanted() As Long)
    Dim Used As Range
    Dim Src As Variant
    Dim Dst() As Variant
    Dim r As Long
    Dim k As Long
    Dim c As Long

    Set Used = Sh.UsedRange
    Src = Used.Value
    If Not IsArray(Src) Then Exit Sub
    ReDim Dst(1 To UBound(Src, 1), 1 To UBound(Wanted))
    For k = 1 To UBound(Wanted)
        c = Wanted(k) - Used.Column + 1
        For r = 1 To UBound(Src, 1)
            Dst(r, k) = Src(r, c)
        Next r
    Next k
    Used.ClearContents
    Used.Cells(1, 1).Resize(UBound(Dst, 1), UBound(Dst, 2)).Value = Dst
End Sub

'-------------------------------------------------------
' Function: InList
' Purpose:  Whether a Long is in a 1-based Long array
'
' Parameters:
'   Arr - Array to search
'   x   - Value to find
'
' Returns:
'   Boolean - True when found
'
' Usage:
'   If InList(Wanted, c) Then ...
'-------------------------------------------------------
Private Function InList(ByRef Arr() As Long, ByVal x As Long) As Boolean
    Dim i As Long

    For i = LBound(Arr) To UBound(Arr)
        If Arr(i) = x Then InList = True: Exit Function
    Next i
End Function

'-------------------------------------------------------
' Sub: SortLongs
' Purpose:  Sorts a short Long array ascending in place (insertion sort)
'
' Parameters:
'   Arr - Array to sort
'
' Usage:
'   SortLongs Order
'-------------------------------------------------------
Private Sub SortLongs(ByRef Arr() As Long)
    Dim i As Long
    Dim j As Long
    Dim x As Long

    For i = LBound(Arr) + 1 To UBound(Arr)
        x = Arr(i)
        j = i - 1
        Do While j >= LBound(Arr)
            If Arr(j) <= x Then Exit Do
            Arr(j + 1) = Arr(j)
            j = j - 1
        Loop
        Arr(j + 1) = x
    Next i
End Sub

'-------------------------------------------------------
' Function: SpecialCellsOrNothing
' Purpose:  Range.SpecialCells, Nothing instead of error 1004 when none
'
' Parameters:
'   Rng   - Range to look in
'   CType - XlCellType
'   SpecialValue - XlSpecialCellsValue
'
' Returns:
'   Range - The cells found, or Nothing
'
' Usage:
'   Set Txt = SpecialCellsOrNothing(Sh.UsedRange, xlCellTypeConstants, xlTextValues)
'-------------------------------------------------------
Private Function SpecialCellsOrNothing(ByVal Rng As Range, ByVal CType As XlCellType, _
    ByVal SpecialValue As XlSpecialCellsValue) As Range
    On Error Resume Next
    Set SpecialCellsOrNothing = Rng.SpecialCells(CType, SpecialValue)
    Err.Clear
End Function

'-------------------------------------------------------
' Sub: TrimAreas
' Purpose:  Trims the text values of every area, writing back only changed areas
'
' Parameters:
'   TextCells - Text cells (from SpecialCells); Nothing does nothing
'
' Usage:
'   TrimAreas SpecialCellsOrNothing(Sh.UsedRange, xlCellTypeConstants, xlTextValues)
'-------------------------------------------------------
Private Sub TrimAreas(ByVal TextCells As Range)
    Dim Area As Range
    Dim v As Variant
    Dim i As Long
    Dim j As Long
    Dim Changed As Boolean

    If TextCells Is Nothing Then Exit Sub
    For Each Area In TextCells.Areas
        v = Area.Value
        Changed = False
        If IsArray(v) Then
            For i = 1 To UBound(v, 1)
                For j = 1 To UBound(v, 2)
                    If VarType(v(i, j)) = vbString Then
                        If Trim$(v(i, j)) <> v(i, j) Then v(i, j) = Trim$(v(i, j)): Changed = True
                    End If
                Next j
            Next i
        ElseIf VarType(v) = vbString Then
            If Trim$(v) <> v Then v = Trim$(v): Changed = True
        End If
        If Changed Then Area.Value = v
    Next Area
End Sub

'-------------------------------------------------------
' Sub: ClearTableFilter
' Purpose:  Shows all rows of a table's filter, if it filters anything
'
' Parameters:
'   Lo - Table
'
' Usage:
'   ClearTableFilter Sh.ListObjects(1)
'-------------------------------------------------------
Private Sub ClearTableFilter(ByVal Lo As ListObject)
    If Lo.AutoFilter Is Nothing Then Exit Sub
    If Lo.AutoFilter.FilterMode Then Lo.AutoFilter.ShowAllData
End Sub

'-------------------------------------------------------
' Sub: ClearSheetFilter
' Purpose:  Shows all rows of a sheet's own AutoFilter or advanced filter
'
' Parameters:
'   Sh - Worksheet
'
' Usage:
'   ClearSheetFilter Sh
'-------------------------------------------------------
Private Sub ClearSheetFilter(ByVal Sh As Worksheet)
    If Sh.AutoFilterMode Then
        If Sh.AutoFilter.FilterMode Then Sh.AutoFilter.ShowAllData
    ElseIf Sh.FilterMode Then
        Sh.ShowAllData
    End If
End Sub

'-------------------------------------------------------
' Sub: ToggleTableFilter
' Purpose:  Turns a table's filter buttons off and on, clearing its filter
'
' Parameters:
'   Lo - Table; one without a header row is left alone
'
' Usage:
'   ToggleTableFilter Sh.ListObjects(1)
'-------------------------------------------------------
Private Sub ToggleTableFilter(ByVal Lo As ListObject)
    If Not Lo.ShowHeaders Then Exit Sub
    Lo.ShowAutoFilter = False
    Lo.ShowAutoFilter = True
End Sub

'-------------------------------------------------------
' Function: NameRange
' Purpose:  A name's range, Nothing when it does not refer to one
'
' Parameters:
'   Nm - Name
'
' Returns:
'   Range - Nm.RefersToRange, or Nothing (constants, formulas, errors)
'
' Usage:
'   Set Rng = NameRange(Nm)
'-------------------------------------------------------
Private Function NameRange(ByVal Nm As Name) As Range
    On Error Resume Next
    Set NameRange = Nm.RefersToRange
    Err.Clear
End Function

'-------------------------------------------------------
' Function: DeleteOneName
' Purpose:  Deletes a name, reporting success instead of raising
'
' Parameters:
'   Nm - Name to delete
'
' Returns:
'   Boolean - True when deleted
'
' Usage:
'   If DeleteOneName(Nm) Then n = n + 1
'-------------------------------------------------------
Private Function DeleteOneName(ByVal Nm As Name) As Boolean
    On Error Resume Next
    Nm.Delete
    DeleteOneName = (Err.Number = 0)
    Err.Clear
End Function

'-------------------------------------------------------
' Function: IsExcelOwnName
' Purpose:  Whether a bare name is one Excel keeps for itself
'
' Parameters:
'   Bare - Lower-case name without "Sheet!"
'
' Returns:
'   Boolean - True for _xlfn.*, _xlpm.*, _xleta.*, _xlnm.*,
'             _filterdatabase, slicer_*, nativetimeline_*
'
' Usage:
'   If IsExcelOwnName(Bare) Then GoTo NextName
'-------------------------------------------------------
Private Function IsExcelOwnName(ByVal Bare As String) As Boolean
    IsExcelOwnName = Bare Like "_xlfn.*" Or Bare Like "_xlpm.*" Or Bare Like "_xleta.*" _
        Or Bare Like "_xlnm.*" Or Bare = "_filterdatabase" Or Bare Like "slicer_*" _
        Or Bare Like "nativetimeline_*"
End Function

'-------------------------------------------------------
' Function: VbaProjectReadable
' Purpose:  Whether the workbook's VBA project can be read
'
' Parameters:
'   Wb - Workbook
'
' Returns:
'   Boolean - False when access to the VBA project object model is not
'             trusted (or the project is locked)
'
' Usage:
'   If VbaProjectReadable(Wb) Then ...
'-------------------------------------------------------
Private Function VbaProjectReadable(ByVal Wb As Workbook) As Boolean
    Dim n As Long

    On Error Resume Next
    n = Wb.VBProject.VBComponents.Count
    VbaProjectReadable = (Err.Number = 0 And n > 0)
    Err.Clear
End Function

'-------------------------------------------------------
' Function: UsageCorpus
' Purpose:  Lower-case text of everything but cell formulas that can refer to a name
'
' Description:
'   Joins: every name's RefersTo, data validation formulas, conditional
'   format formulas, chart series formulas and titles, pivot cache
'   sources, control links (ListFillRange, LinkedCell), shape formulas,
'   hyperlink sub-addresses, Power Query code and the VBA code. Anything
'   Excel refuses to report is passed over.
'
' Parameters:
'   Wb - Workbook
'
' Returns:
'   String - The text, items separated by line feeds
'
' Usage:
'   Corpus = UsageCorpus(Wb)
'-------------------------------------------------------
Private Function UsageCorpus(ByVal Wb As Workbook) As String
    Dim Parts As New Collection
    Dim Nm As Name
    Dim Ws As Worksheet
    Dim Cell As Range
    Dim Valid As Range
    Dim Fc As Object
    Dim Co As Object
    Dim Ch As Object
    Dim Shp As Object
    Dim Ole As Object
    Dim Hl As Hyperlink
    Dim Pc As PivotCache
    Dim q As Object
    Dim Comp As Object
    Dim Coll As Object
    Dim Out() As String
    Dim i As Long
    Dim v As Variant

    On Error Resume Next
    For Each Nm In Wb.Names
        Parts.Add Nm.RefersTo
    Next Nm
    For Each Ws In Wb.Worksheets
        Set Valid = Nothing
        Set Valid = Ws.Cells.SpecialCells(xlCellTypeAllValidation)
        If Not Valid Is Nothing Then
            For Each Cell In Valid.Cells
                Parts.Add Cell.Validation.Formula1
                Parts.Add Cell.Validation.Formula2
            Next Cell
        End If
        Set Coll = Nothing: Set Coll = Ws.Cells.FormatConditions
        If Not Coll Is Nothing Then
            For Each Fc In Coll
                Parts.Add Fc.Formula1
                Parts.Add Fc.Formula2
            Next Fc
        End If
        For Each Co In Ws.ChartObjects
            AddChartText Parts, Co.Chart
        Next Co
        For Each Shp In Ws.Shapes
            Parts.Add Shp.ControlFormat.ListFillRange
            Parts.Add Shp.ControlFormat.LinkedCell
            Parts.Add Shp.DrawingObject.Formula
        Next Shp
        For Each Ole In Ws.OLEObjects
            Parts.Add Ole.ListFillRange
            Parts.Add Ole.LinkedCell
        Next Ole
        For Each Hl In Ws.Hyperlinks
            Parts.Add Hl.SubAddress
        Next Hl
    Next Ws
    For Each Ch In Wb.Charts
        AddChartText Parts, Ch
    Next Ch
    ' A For Each whose collection raises under Resume Next runs its body
    ' once with nothing set, so each collection is fetched first
    Set Coll = Nothing: Set Coll = Wb.PivotCaches
    If Not Coll Is Nothing Then
        For Each Pc In Coll
            Parts.Add Pc.SourceData
        Next Pc
    End If
    Set Coll = Nothing: Set Coll = Wb.Queries
    If Not Coll Is Nothing Then
        For Each q In Coll
            Parts.Add q.Formula
        Next q
    End If
    Set Coll = Nothing: Set Coll = Wb.VBProject.VBComponents
    If Not Coll Is Nothing Then
        For Each Comp In Coll
            If Comp.CodeModule.CountOfLines > 0 Then Parts.Add Comp.CodeModule.Lines(1, Comp.CodeModule.CountOfLines)
        Next Comp
    End If
    Err.Clear
    On Error GoTo 0

    If Parts.Count = 0 Then Exit Function
    ReDim Out(1 To Parts.Count)
    For Each v In Parts
        i = i + 1
        If Not IsError(v) And Not IsArray(v) And Not IsObject(v) Then Out(i) = CStr(v)
    Next v
    UsageCorpus = LCase$(Join(Out, vbLf))
End Function

'-------------------------------------------------------
' Sub: AddChartText
' Purpose:  Adds a chart's series formulas and linked title to UsageCorpus' parts
'
' Parameters:
'   Parts - Collection the text is added to
'   Ch    - Chart
'
' Usage:
'   AddChartText Parts, Co.Chart
'-------------------------------------------------------
Private Sub AddChartText(ByVal Parts As Collection, ByVal Ch As Object)
    Dim Sr As Object

    On Error Resume Next
    For Each Sr In Ch.SeriesCollection
        Parts.Add Sr.Formula
    Next Sr
    If Ch.HasTitle Then Parts.Add Ch.ChartTitle.Formula
    Err.Clear
End Sub

'-------------------------------------------------------
' Function: FormulaRanges
' Purpose:  The formula cells of every worksheet, for NameIsUsed
'
' Parameters:
'   Wb - Workbook
'
' Returns:
'   Collection - One Range per sheet that has formulas
'
' Usage:
'   Set FormulaCells = FormulaRanges(Wb)
'-------------------------------------------------------
Private Function FormulaRanges(ByVal Wb As Workbook) As Collection
    Dim Found As New Collection
    Dim Ws As Worksheet
    Dim Fm As Range

    For Each Ws In Wb.Worksheets
        Set Fm = SpecialCellsOrNothing(Ws.UsedRange, xlCellTypeFormulas, 23)
        If Not Fm Is Nothing Then Found.Add Fm
    Next Ws
    Set FormulaRanges = Found
End Function

'-------------------------------------------------------
' Function: NameIsUsed
' Purpose:  Whether a name appears in the corpus or in any cell formula
'
' Parameters:
'   Bare         - Name without "Sheet!", any case
'   Corpus       - Lower-case text from UsageCorpus
'   FormulaCells - Formula cells per sheet, from FormulaRanges
'
' Returns:
'   Boolean - True when found anywhere (a longer name containing it
'             counts too); True as well when a sheet cannot be searched
'
' Usage:
'   If Not NameIsUsed("Rate", Corpus, FormulaCells) Then ...
'-------------------------------------------------------
Private Function NameIsUsed(ByVal Bare As String, ByVal Corpus As String, _
    ByVal FormulaCells As Collection) As Boolean
    Dim Fm As Range

    If InStr(1, Corpus, LCase$(Bare), vbBinaryCompare) > 0 Then NameIsUsed = True: Exit Function
    For Each Fm In FormulaCells
        On Error Resume Next
        If Not Fm.Find(What:=Bare, LookIn:=xlFormulas, LookAt:=xlPart, MatchCase:=False) Is Nothing Then NameIsUsed = True
        If Err.Number <> 0 Then NameIsUsed = True
        Err.Clear
        On Error GoTo 0
        If NameIsUsed Then Exit Function
    Next Fm
End Function

'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_WARNING or LOG_ERROR
'   ProcName - Procedure the line is about
'   Text     - Message
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, Err.Description
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Dim LevelName As String

    If Level = LOG_WARNING Then LevelName = "WARNING" Else LevelName = "ERROR"
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
