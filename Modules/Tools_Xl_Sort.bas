Attribute VB_Name = "Tools_Xl_Sort"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Xl_Sort
' Library: VBA-Utilities
' Purpose: Sort a worksheet range on one or more key columns in one call
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.3
' Platforms: Windows, Mac (untested)
'
' Description:
'   Sorting wraps the Worksheet.Sort object: it clears the sheet's sort
'   fields, adds one per key (order and data option per key), sets the
'   range, header, case, orientation and method, and applies the sort.
'   The sort range defaults to the first key's CurrentRegion, cut so it
'   starts on the first key's row (its column, sorting left to right).
'   Every argument is checked before the sheet is touched; an error is
'   logged and raised to the caller. Plain Excel object model, no API.
'
' Usage:
'   Sorting ws.Range("B1")                                ' one key, ascending
'   Sorting Array(ws.Range("B1"), ws.Range("D1")), _
'           Array(xlAscending, xlDescending)              ' two keys
'   Sorting ws.Range("C2"), SortRange:=ws.Range("A2:F100"), _
'           WithHeaders:=xlNo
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
'   v1.3 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.2 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.1 - 26-10-21
'       * Orders / SortData pair with the keys by position, whatever their
'         bounds; a missing or Empty entry takes the default.
'       * Sorts the keys' sheet, not the ActiveSheet, when keys are an array.
'       * Left-to-right sorts cut the default range by column, not row.
'       * Arguments checked before the sheet's sort fields are cleared:
'         error 5 / 13 with a clear message instead of 9 or 1004.
'       * Errors logged through LogIt (Tools_Log) and raised again.
'       * Option Compare Text.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was SortingModule); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_Xl_Sort.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Xl_Sort"

' Log level, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'-------------------------------------------------------
' Sub: Sorting
' Purpose:  Sorts a range on one or more key columns
'
' Description:
'   The worksheet is the first key's sheet; every key and SortRange must
'   be on it. Orders and SortData pair with the keys by position (the
'   first entry with the first key), whatever their bounds; an entry that
'   is missing (list shorter than the keys) or Empty takes the default.
'   A SortRange that starts above the first key's row (left of its
'   column, sorting left to right) is cut to start there; SortRange is
'   ByRef, so a caller's variable passed for it can come back changed.
'   All of this is checked before the sheet's sort fields are cleared,
'   so a bad call leaves the sheet as it was. Errors are logged and
'   raised again: 13 for a key or list of the wrong type, 5 for a key
'   on another sheet or outside SortRange.
'
' Parameters:
'   SortFields      - Range, or array of Ranges: one cell (or column) per
'                     sort key, in priority order
'   Orders          - Optional array of XlSortOrder, one per key
'                     (default: xlAscending for each key or gap)
'   SortData        - Optional array of XlSortDataOption, one per key
'                     (default: xlSortTextAsNumbers for each key or gap)
'   MatchCase       - Case-sensitive sort (default False)
'   SortOrientation - xlTopToBottom (default) or xlLeftToRight
'   SortMethod      - XlSortMethod (default xlPinYin)
'   SortRange       - Range to sort (default: the first key's
'                     CurrentRegion from the key's row down)
'   WithHeaders     - XlYesNoGuess: first row is a header (default xlYes)
'
' Usage:
'   Sorting ws.Range("A1"), Array(xlDescending)           ' one key, descending
'-------------------------------------------------------
'@EntryPoint
Public Sub Sorting(SortFields As Variant, Optional Orders As Variant, Optional SortData As Variant, _
    Optional MatchCase As Boolean = False, _
    Optional SortOrientation As XlSortOrientation = xlTopToBottom, _
    Optional SortMethod As XlSortMethod = xlPinYin, _
    Optional SortRange As Range, _
    Optional WithHeaders As XlYesNoGuess = xlYes) 'xlGuess)
    Const PROC_NAME As String = "Sorting"
    Dim Sh As Worksheet
    Dim i As Long
    Dim n As Long
    Dim First As Long
    Dim Last As Long
    Dim ErrNum As Long
    Dim ErrDesc As String

    Dim SortDatasArr() As XlSortDataOption
    Dim OrdersArr() As XlSortOrder
    Dim SortFieldsArr() As Range

    On Error GoTo ErrHandler

    ' Keys, 1-based, all on the first key's sheet
    If TypeName(SortFields) = "Range" Then
        ReDim SortFieldsArr(1 To 1)
        Set SortFieldsArr(1) = SortFields
    ElseIf IsArray(SortFields) Then
        n = UBound(SortFields) - LBound(SortFields) + 1
        If n < 1 Then Err.Raise 5, , "SortFields is an empty array"
        ReDim SortFieldsArr(1 To n)
        For i = 1 To n
            If TypeName(SortFields(LBound(SortFields) + i - 1)) <> "Range" Then
                Err.Raise 13, , "SortFields item " & i & " is not a Range"
            End If
            Set SortFieldsArr(i) = SortFields(LBound(SortFields) + i - 1)
        Next
    Else
        Err.Raise 13, , "SortFields must be a Range or an array of Ranges"
    End If
    Set Sh = SortFieldsArr(1).Parent
    For i = 2 To UBound(SortFieldsArr)
        If Not SameSheet(SortFieldsArr(i).Parent, Sh) Then
            Err.Raise 5, , "SortFields item " & i & " is not on the first key's sheet"
        End If
    Next

    ' Orders and SortData by position; gaps take the default
    ReDim OrdersArr(1 To UBound(SortFieldsArr))
    ReDim SortDatasArr(1 To UBound(SortFieldsArr))
    For i = 1 To UBound(SortFieldsArr)
        OrdersArr(i) = ListItem(Orders, i, xlAscending, "Orders")
        SortDatasArr(i) = ListItem(SortData, i, xlSortTextAsNumbers, "SortData")
    Next

    ' Range: default, same sheet, cut to start on the first key
    If SortRange Is Nothing Then Set SortRange = SortFieldsArr(1).CurrentRegion
    If Not SameSheet(SortRange.Parent, Sh) Then
        Err.Raise 5, , "SortRange is not on the keys' sheet"
    End If
    If SortOrientation = xlLeftToRight Then
        For i = 1 To UBound(SortFieldsArr)
            If Application.Intersect(SortFieldsArr(i).EntireRow, SortRange) Is Nothing Then
                Err.Raise 5, , "SortFields item " & i & " is outside SortRange's rows"
            End If
        Next
        i = SortFieldsArr(1).Column
        First = SortRange.Column
        Last = First + SortRange.Columns.Count - 1
        If i > Last Then Err.Raise 5, , "The first key lies right of SortRange"
        If First < i Then
            Set SortRange = SortRange.Offset(0, i - First).Resize(, Last - i + 1)
        End If
    Else
        For i = 1 To UBound(SortFieldsArr)
            If Application.Intersect(SortFieldsArr(i).EntireColumn, SortRange) Is Nothing Then
                Err.Raise 5, , "SortFields item " & i & " is outside SortRange's columns"
            End If
        Next
        i = SortFieldsArr(1).Row
        First = SortRange.Row
        Last = First + SortRange.Rows.Count - 1
        If i > Last Then Err.Raise 5, , "The first key lies below SortRange"
        If First < i Then
            Set SortRange = SortRange.Offset(i - First).Resize(Last - i + 1)
        End If
    End If

    With Sh
        .Sort.SortFields.Clear
        For i = 1 To UBound(SortFieldsArr)
            .Sort.SortFields.Add SortFieldsArr(i), , OrdersArr(i), , SortDatasArr(i)
        Next
        .Sort.SetRange SortRange: .Sort.Header = WithHeaders
        .Sort.MatchCase = MatchCase: .Sort.Orientation = SortOrientation
        .Sort.SortMethod = SortMethod: .Sort.Apply
    End With
    Exit Sub

ErrHandler:
    ErrNum = Err.Number
    ErrDesc = Err.Description
    LogIt LOG_ERROR, PROC_NAME, "Error " & ErrNum & ": " & ErrDesc
    Err.Raise ErrNum, MODULE_NAME & "." & PROC_NAME, ErrDesc
End Sub

'-------------------------------------------------------
' Function: ListItem
' Purpose:  The entry of an Orders / SortData list for one key
'
' Description:
'   Reads the Pos-th entry counted from the list's lower bound. A
'   missing list, a position past its end, or an Empty entry gives the
'   default. Anything but an array (or a missing argument) is error 13.
'
' Parameters:
'   List         - Orders or SortData as the caller passed it (may be Missing)
'   Pos          - 1-based key position
'   DefaultValue - Value for a missing entry
'   ArgName      - Argument name, for the error message
'
' Returns:
'   Long - The entry, or DefaultValue
'
' Usage:
'   OrdersArr(i) = ListItem(Orders, i, xlAscending, "Orders")
'-------------------------------------------------------
Private Function ListItem(ByRef List As Variant, ByVal Pos As Long, _
    ByVal DefaultValue As Long, ByVal ArgName As String) As Long
    Dim Idx As Long

    ListItem = DefaultValue
    If IsMissing(List) Then Exit Function
    If Not IsArray(List) Then Err.Raise 13, , ArgName & " must be an array"
    Idx = LBound(List) + Pos - 1
    If Idx > UBound(List) Then Exit Function
    If IsEmpty(List(Idx)) Then Exit Function
    ListItem = List(Idx)
End Function

'-------------------------------------------------------
' Function: SameSheet
' Purpose:  Whether two worksheets are the same sheet of the same workbook
'
' Parameters:
'   A - First worksheet
'   B - Second worksheet
'
' Returns:
'   Boolean - True when both name the same sheet in the same workbook
'
' Usage:
'   If Not SameSheet(SortRange.Parent, Sh) Then ...
'-------------------------------------------------------
Private Function SameSheet(ByVal a As Worksheet, ByVal b As Worksheet) As Boolean
    SameSheet = (a.Name = b.Name) And (a.Parent.FullName = b.Parent.FullName)
End Function

'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Writes one log entry through Tools_Log, or to the Immediate window
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in can never
'   answer it. A project without Tools_Log defines NO_TOOLS_LOG = 1 (see
'   Conditional compilation in the banner) and the entries go to the
'   Immediate window (Debug.Print). There is no error trap: WriteLog
'   handles its own errors. Read Err before calling.
'
'   Its entries are marked as a library's (SourceIsLibrary:=True): with
'   Tools_Log's source filter at lsProjectOnly, their INFO lines are
'   left out.
'
' Parameters:
'   Level    - LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Error " & ErrNum & ": " & ErrDesc
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
