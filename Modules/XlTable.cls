VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XlTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

'=======================================================
' Module: XlTable
' Library: VBA-Utilities
' Purpose: A worksheet block under one header row, used as a table: columns by header, sort, find, delete rows
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows, Mac (untested; PreserveDateFilters reads the
'            workbook's XML on Windows only - on a Mac date-group filters
'            come back as day groups)
'
' Description:
'   GetVals reads the header row of a worksheet and makes one
'   XlTableColumn per non-empty header cell, keyed by header text
'   (repeated headers get keys "Name", "Name2", "Name3"...). rMax is the
'   lowest used row over all columns; AllData is the whole-row range
'   from the row under the header to rMax.
'   SetFiltersColumns picks the key columns (by header, "|"-separated)
'   and sorts AllData by them; FindVal then narrows AllData to the block
'   of rows matching one value per key column, which assumes AllData is
'   sorted by those columns. Remove deletes (or keeps only) that block.
'   InsertToCell and InsertFormula add or fill a column; RemoveDates and
'   RemoveDuplicates prune rows. Comparisons use Option Compare Text.
'
'   The sheet's AutoFilter: Find, Sort and Delete skip rows a filter hides, so every
'   procedure that reads or changes the table first reads the filter, shows all data,
'   does its work, and puts the filter back. Values, text, And / Or, top N (as the
'   threshold it read, such as ">=55"), cell and font colour, no fill, icons and dynamic
'   filters come back as they were. Date-group filters (the Year / Month tree) cannot be
'   read through Excel's object model: they come back as day groups built from the dates
'   that were visible, or - with PreserveDateFilters on, Windows only - exactly, read
'   from the XML of a copy of the workbook (or of the sheet, for .xlsb / .xls) saved in
'   %TEMP% and deleted at once. Only the sheet's own AutoFilter is handled, not a
'   ListObject's.
'
' Usage:
'   Dim Tbl As New XlTable
'   Tbl.GetVals Ws, 1, True                 ' header in row 1
'   Tbl.SetFiltersColumns "Name|City"       ' sort by Name, then City
'   Set Rng = Tbl.FindVal(Array("Bob", "*")) ' rows of Bob, any city
'   Tbl.Remove Array("Bob", "*")            ' delete those rows
'   Debug.Print Tbl("City").Column          ' Item is the default member
'   For Each Col In Tbl: Debug.Print Col.Value: Next
'   Tbl.PreserveDateFilters = True          ' date groups kept exactly
'
' Module Variables:
'   Sh           - Public: the worksheet read by GetVals
'   Cols         - Public: the XlTableColumn objects, keyed by header
'   SortFields   - Public: the XlTableColumn objects added as sort keys
'   rMax         - Public: the last used data row
'   mName        - the sheet name at the last GetVals
'   OrderColumns - key columns and orders of the last sort; "" when the
'                  data is not known to be sorted by the keys
'   c()          - worksheet column numbers of the key columns, 1-based
'   mKeyCount    - number of key columns in c()
'   mKeyOrders() - XlSortOrder of each key column, 1-based
'   mSortSpec    - Array(column number, order) of each sort field
'   Rs           - the header row
'   mPreserveDates - PreserveDateFilters
'   mWorkDepth   - nesting of BeginWork / EndWork
'   mFilterSaved - True while a filter read by SaveFilter waits to go back
'   mFilters     - the filters SaveFilter read, 1-based by field
'   mDatePlan    - how each date-group field goes back
'   mXmlPlan     - date groups last read from the XML
'   mDateSig     - the visible dates right after the last restore
'
' Dependencies:
'   - XlTableColumn: Columns, DataRange, Value, Column
'   - Tools_Log: WriteLog (LogIt; not with NO_TOOLS_LOG = 1, see
'     Conditional compilation)
'   - Reference: none - Shell.Application and Scripting.FileSystemObject
'     are late-bound (PreserveDateFilters, Windows only)
'   - Host: Excel (Worksheet, Range, Sort, AutoFilter, Application)
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile. Set it in Tools >
'                     <project> Properties > General > Conditional
'                     Compilation Arguments.
'
' Change Log:
'   v2.1 - 26-12-22
'       * PreserveDateFilters: the waits for the unzipped copy sleep 1 ms on
'         every pass; they kept a CPU core busy.
'   v2.0 - 26-11-19
'       * The user's AutoFilter is put back after every read or change
'         (GetVals dropped it); PreserveDateFilters added.
'       * For Each over the table and Tbl("City") work (NewEnum and Item
'         attributes).
'       * A column's range ends at its last used row (it ran past it).
'       * The header row is read to its last used cell, not all 16,384.
'       * No error is swallowed or left in Err: the error 9 after
'         SetFiltersColumns + Remove / Refresh is gone.
'       * Unknown column: error 5 from Item, AddSortField,
'         SetFiltersColumns, RemoveDates, RemoveDuplicates.
'       * FindVal no longer writes "*" into the caller's array; values
'         pair with key columns by position, whatever the lower bound.
'       * SearchWithin: PartialSort sorts by the given sheet column; a
'         number or an error cell no longer raises a type mismatch; Find
'         always ignores case.
'       * SetFiltersColumns accepts a Variant array of orders; without
'         ColsNames it re-sorts by the last keys.
'       * AddSortField: the same column twice updates its order.
'       * InsertToCell: parameter Val renamed NewValue; DefaultValue may
'         be left out. InsertFormula: header row and first data row from
'         rStart, FormulaToAdd no longer changed for the caller.
'       * Remove KeepMode, RemoveDates and RemoveDuplicates use rStart,
'         not row 1 / 2.
'       * RemoveDates deletes rows strictly before (after) the date and
'         keeps every row on it.
'       * RemoveDuplicates: "All", ExcludeMode and arrays work; Hdr
'         removed.
'       * Logs through LogIt (Tools_Log, or NO_TOOLS_LOG).
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was Table); house documentation added
'       * uses of class TableColumn retyped XlTableColumn (class renamed)
'   Full wording and older entries: ChangeLogs/XlTable.txt (VBA-Utilities repo)
'=======================================================

#If Mac Then
#ElseIf VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private Const MODULE_NAME As String = "XlTable"
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Public Sh As Worksheet
Public Cols As Collection
Public SortFields As Collection
Public rMax As Long

Private mName As String
Private OrderColumns As String
Private c() As Long
Private mKeyCount As Long
Private mKeyOrders() As Long
Private mSortSpec As Collection
Private Rs As Long

Private mPreserveDates As Boolean
Private mWorkDepth As Long
Private mFilterSaved As Boolean
Private mFilters As Variant
Private mDatePlan As Collection
Private mXmlPlan As Collection
Private mDateSig As String

'-------------------------------------------------------
' Property: rStart (Get)
' Purpose:  Returns the header row
'
' Parameters:
'   None
'
' Returns:
'   Long - the header row given to GetVals; 0 before any GetVals
'
' Usage:
'   Debug.Print Tbl.rStart
'-------------------------------------------------------
Public Property Get rStart() As Long
    rStart = Rs
End Property

'-------------------------------------------------------
' Property: Name (Get)
' Purpose:  Returns the name of the table's worksheet
'
' Parameters:
'   None
'
' Returns:
'   String - the sheet name at the last GetVals; "" before any GetVals
'
' Usage:
'   Debug.Print Tbl.Name
'-------------------------------------------------------
Public Property Get Name() As String
    If Not Sh Is Nothing Then Name = mName
End Property

'-------------------------------------------------------
' Property: PreserveDateFilters (Get)
' Purpose:  Tells whether date-group filters are read from the XML
'
' Parameters:
'   None
'
' Returns:
'   Boolean - see PreserveDateFilters (Let)
'
' Usage:
'   Debug.Print Tbl.PreserveDateFilters
'-------------------------------------------------------
Public Property Get PreserveDateFilters() As Boolean
    PreserveDateFilters = mPreserveDates
End Property

'-------------------------------------------------------
' Property: PreserveDateFilters (Let)
' Purpose:  Turns on reading date-group filters from the workbook's XML
'
' Description:
'   Off (the default), a date-group filter (the Year / Month tree of a
'   date column) comes back as day groups built from the dates that were
'   visible: the same rows show, but the filter list shows days ticked
'   instead of "March", and a row added later in March stays hidden.
'   On, the first filter read saves a copy of the workbook in %TEMP%
'   (.xlsx / .xlsm / .xlam / .xltx / .xltm), or of the sheet as .xlsx
'   (.xlsb, .xls, never-saved workbooks), reads the date groups from its
'   XML, deletes the copy and keeps what it read; it reads again only
'   when the visible dates no longer match the last restore. About half
'   a second per read on a small workbook (measured 26-11-19); more on a
'   big one. Windows only: on a Mac the day groups are used.
'
' Parameters:
'   NewValue - Boolean: True to read date groups from the XML
'
' Usage:
'   Tbl.PreserveDateFilters = True
'-------------------------------------------------------
Public Property Let PreserveDateFilters(ByVal NewValue As Boolean)
    mPreserveDates = NewValue
    If Not NewValue Then Set mXmlPlan = Nothing
End Property

'-------------------------------------------------------
' Function: AllData
' Purpose:  Returns the data rows as whole rows
'
' Parameters:
'   None
'
' Returns:
'   Range - rows rStart + 1 to rMax; Nothing when there is no data row
'
' Usage:
'   Debug.Print Tbl.AllData.Address         ' "$2:$50"
'-------------------------------------------------------
Public Function AllData() As Range
    If Sh Is Nothing Then Exit Function
    If rMax > Rs Then Set AllData = Sh.Rows(Rs + 1 & ":" & rMax)
End Function

'-------------------------------------------------------
' Function: NewEnum
' Purpose:  Returns the enumerator of Cols, so For Each works on the table
'
' Parameters:
'   None
'
' Returns:
'   IUnknown - Cols' enumerator
'
' Usage:
'   For Each Col In Tbl: Debug.Print Col.Value: Next
'-------------------------------------------------------
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    If Cols Is Nothing Then Set Cols = New Collection
    Set NewEnum = Cols.[_NewEnum]
End Function

'-------------------------------------------------------
' Property: Item (Get)
' Purpose:  Returns one column by header text or position (default member)
'
' Parameters:
'   NameOrNumber - Variant: header text (key), or the position in Cols
'
' Returns:
'   XlTableColumn - the column; error 5 when there is none
'
' Usage:
'   Debug.Print Tbl("City").Column
'-------------------------------------------------------
Public Property Get Item(NameOrNumber As Variant) As XlTableColumn
Attribute Item.VB_UserMemId = 0
    Set Item = ColumnOf(NameOrNumber)
End Property

'-------------------------------------------------------
' Sub: Class_Initialize
' Purpose:  Starts with no sort keys
'
' Parameters:
'   None
'
' Usage:
'   Dim Tbl As New XlTable                  ' runs on first use
'-------------------------------------------------------
Private Sub Class_Initialize()
    NewSorting
End Sub

'-------------------------------------------------------
' Sub: NewSorting
' Purpose:  Empties SortFields
'
' Parameters:
'   None
'
' Usage:
'   Tbl.NewSorting
'-------------------------------------------------------
Public Sub NewSorting()
    Set SortFields = New Collection
    Set mSortSpec = New Collection
End Sub

'-------------------------------------------------------
' Sub: Refresh
' Purpose:  Re-reads the same sheet and header row
'
' Parameters:
'   NewSortFieds - Boolean: True also forgets the sort keys (default False)
'
' Usage:
'   Tbl.Refresh                             ' after adding a column by hand
'-------------------------------------------------------
Public Sub Refresh(Optional NewSortFieds As Boolean = False)
    If Sh Is Nothing Then Err.Raise 5, MODULE_NAME & ".Refresh", "No table yet: call GetVals first"
    GetVals Sh, Rs, NewSortFieds
End Sub

'-------------------------------------------------------
' Sub: GetVals
' Purpose:  Loads the table from a worksheet's header row
'
' Description:
'   Makes one XlTableColumn per non-empty cell of row drs and sets rMax
'   to the lowest used row over those columns. A filter on the sheet is
'   shown in full for the reading and put back afterwards. The key
'   columns of SetFiltersColumns are kept unless NewSortFieds.
'
' Parameters:
'   pSh          - Worksheet: the sheet holding the table
'   drs          - Long: the header row (default 1)
'   NewSortFieds - Boolean: True forgets the sort keys and the last
'                  sort order (default False)
'
' Usage:
'   Tbl.GetVals ThisWorkbook.Worksheets("Data"), 1, True
'-------------------------------------------------------
Public Sub GetVals(pSh As Worksheet, Optional drs As Long = 1, Optional NewSortFieds As Boolean = False)
    Const PROC_NAME As String = "GetVals"

    On Error GoTo Fail
    If pSh Is Nothing Then Err.Raise 5, , "No worksheet given"
    If drs < 1 Then Err.Raise 5, , "Header row " & drs & " is not a row"
    If Not Sh Is pSh Then
        ' another sheet: what was read from the last one does not apply
        Set mXmlPlan = Nothing
        mDateSig = vbNullString
    End If
    Set Sh = pSh
    Rs = drs
    mName = pSh.Name
    BeginWork
    LoadColumns NewSortFieds
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Sub: LoadColumns
' Purpose:  Builds Cols and rMax from the header row; keeps or drops the keys
'
' Parameters:
'   ForgetKeys - Boolean: True drops the key columns and sort fields
'
' Usage:
'   LoadColumns False
'-------------------------------------------------------
Private Sub LoadColumns(ByVal ForgetKeys As Boolean)
    Dim LastCol As Long
    Dim LastRow As Long
    Dim Hdr As Variant
    Dim v As Variant
    Dim j As Long
    Dim n As Long
    Dim Key As String
    Dim Col As XlTableColumn

    Set Cols = New Collection
    rMax = Rs
    LastCol = Sh.Cells(Rs, Sh.Columns.Count).End(xlToLeft).Column
    If LastCol = 1 And IsEmpty(Sh.Cells(Rs, 1).Value) Then LastCol = 0
    If LastCol > 0 Then
        Hdr = Sh.Range(Sh.Cells(Rs, 1), Sh.Cells(Rs, LastCol)).Value
        For j = 1 To LastCol
            If IsArray(Hdr) Then v = Hdr(1, j) Else v = Hdr
            If IsError(v) Then
                LogIt LOG_WARNING, "LoadColumns", "Header " & Sh.Cells(Rs, j).Address(False, False) & _
                    " on " & mName & " holds an error value: column left out"
            ElseIf Len(CStr(v)) > 0 Then
                LastRow = Sh.Cells(Sh.Rows.Count, j).End(xlUp).Row
                If LastRow < Rs Then LastRow = Rs
                Set Col = New XlTableColumn
                Col.Value = CStr(v)
                Set Col.Columns = Sh.Range(Sh.Cells(Rs, j), Sh.Cells(LastRow, j))
                Key = CStr(v)
                n = 1
                Do While HasKey(Cols, Key)
                    n = n + 1
                    Key = CStr(v) & n
                Loop
                Cols.Add Col, Key
                If LastRow > rMax Then rMax = LastRow
            End If
        Next
    End If

    If ForgetKeys Then
        OrderColumns = vbNullString
        mKeyCount = 0
        Erase c
        Erase mKeyOrders
        NewSorting
    Else
        RebindKeys
    End If
End Sub

'-------------------------------------------------------
' Sub: RebindKeys
' Purpose:  After a reload, points SortFields at the new column objects and drops gone keys
'
' Parameters:
'   None
'
' Usage:
'   RebindKeys
'-------------------------------------------------------
Private Sub RebindKeys()
    Dim i As Long
    Dim Spec As Variant
    Dim OldSpec As Collection
    Dim Col As XlTableColumn

    For i = 1 To mKeyCount
        If ColumnAt(c(i)) Is Nothing Then
            LogIt LOG_WARNING, "RebindKeys", "Key column " & c(i) & " on " & mName & _
                " has no header any more: key columns dropped"
            mKeyCount = 0
            OrderColumns = vbNullString
            Exit For
        End If
    Next

    Set OldSpec = mSortSpec
    NewSorting
    For Each Spec In OldSpec
        Set Col = ColumnAt(Spec(0))
        If Not Col Is Nothing Then AddSpec Col, Spec(1)
    Next
End Sub

'-------------------------------------------------------
' Sub: InsertToCell
' Purpose:  Writes a value or formula into a column, adding the column if missing
'
' Description:
'   A missing column is added right of the last header cell, titled
'   ColName, its data rows set to DefaultValue when one is given, and the
'   table reloaded.
'
' Parameters:
'   NewValue     - Variant: the value or formula to write
'   ColName      - String: the column's header text
'   r            - Long: the sheet row to write; 0 writes every data row
'   DefaultValue - Variant: fills a newly added column first (optional;
'                  left out, the new column stays empty)
'
' Usage:
'   Tbl.InsertToCell "=B2*2", "Double", 0, ""   ' whole column
'   Tbl.InsertToCell 7, "Qty", 5                ' row 5 only
'-------------------------------------------------------
Public Sub InsertToCell(NewValue As Variant, ColName As String, r As Long, Optional DefaultValue As Variant)
    Const PROC_NAME As String = "InsertToCell"
    Dim Cn As Long

    On Error GoTo Fail
    BeginWork
    RequireTable
    Cn = ColumnNumberOf(ColName)
    If Cn = 0 Then
        Cn = NextFreeColumn()
        Sh.Cells(Rs, Cn).Value = ColName
        If Not IsMissing(DefaultValue) And rMax > Rs Then
            Sh.Range(Sh.Cells(Rs + 1, Cn), Sh.Cells(rMax, Cn)).Formula = DefaultValue
        End If
        LoadColumns False
    End If
    If r = 0 Then
        If rMax > Rs Then Sh.Range(Sh.Cells(Rs + 1, Cn), Sh.Cells(rMax, Cn)).Formula = NewValue
    Else
        Sh.Cells(r, Cn).Formula = NewValue
    End If
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Sub: InsertFormula
' Purpose:  Fills a column with a formula written in header names, then keeps the values
'
' Description:
'   In FormulaToAdd, ColOf(<header>) becomes the absolute address of
'   that column's data cells and CellOf(<header>) the relative address
'   of its cell in the first data row (rStart + 1); header names match
'   without case. The formula goes into every data row of ColumnTitle
'   (added right of the last column if missing) and is then replaced by
'   its values. CellMode writes the first data row only and leaves the
'   formula in place. The table is reloaded afterwards.
'
' Parameters:
'   ColumnTitle  - String: header of the column to fill
'   FormulaToAdd - String: the formula, with ColOf() / CellOf() tokens
'   CellMode     - Boolean: True writes the first data row only, as a
'                  formula (default False)
'
' Usage:
'   Tbl.InsertFormula "Total", "=CellOf(Qty)*CellOf(Price)"
'   Tbl.InsertFormula "Sum", "=SUM(ColOf(Qty))", True
'-------------------------------------------------------
Public Sub InsertFormula(ColumnTitle As String, ByVal FormulaToAdd As String, Optional CellMode As Boolean)
    Const PROC_NAME As String = "InsertFormula"
    Dim Col As XlTableColumn
    Dim Cn As Long
    Dim LastData As Long

    On Error GoTo Fail
    BeginWork
    RequireTable
    If CellMode Then LastData = Rs + 1 Else LastData = rMax
    If rMax > Rs Then
        For Each Col In Cols
            If InStr(1, FormulaToAdd, "ColOf(", vbTextCompare) + InStr(1, FormulaToAdd, "CellOf(", vbTextCompare) = 0 Then Exit For
            FormulaToAdd = Replace(FormulaToAdd, "ColOf(" & Col.Value & ")", _
                Sh.Range(Sh.Cells(Rs + 1, Col.Column), Sh.Cells(rMax, Col.Column)).Address(True, True), _
                1, -1, vbTextCompare)
            FormulaToAdd = Replace(FormulaToAdd, "CellOf(" & Col.Value & ")", _
                Sh.Cells(Rs + 1, Col.Column).Address(False, False), 1, -1, vbTextCompare)
        Next
        Cn = ColumnNumberOf(ColumnTitle)
        If Cn = 0 Then
            Cn = NextFreeColumn()
            Sh.Cells(Rs, Cn).Value = ColumnTitle
        End If
        With Sh.Range(Sh.Cells(Rs + 1, Cn), Sh.Cells(LastData, Cn))
            .Formula = FormulaToAdd
            If Not CellMode Then .Value = .Value
        End With
    End If
    LoadColumns False
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Sub: AddSortField
' Purpose:  Adds one column as a sort key, without sorting
'
' Description:
'   Adding a column that is a sort key already changes its order only.
'   The key also goes into the sheet's own Sort.SortFields.
'
' Parameters:
'   col   - Variant: header text or position in Cols
'   Order - Variant: xlAscending (default) or xlDescending
'
' Usage:
'   Tbl.AddSortField "City", xlDescending
'-------------------------------------------------------
Public Sub AddSortField(col As Variant, Optional Order As Variant = xlAscending)
    Dim Fld As XlTableColumn

    Set Fld = ColumnOf(col)
    AddSpec Fld, CLng(Order)
    Sh.Sort.SortFields.Add Key:=KeyRange(Fld.Column), Order:=CLng(Order)
End Sub

'-------------------------------------------------------
' Sub: AddSpec
' Purpose:  Records a sort field (column and order) and lists it in SortFields
'
' Parameters:
'   Fld   - XlTableColumn: the column
'   Order - Long: xlAscending or xlDescending
'
' Usage:
'   AddSpec Tbl.Item("City"), xlAscending
'-------------------------------------------------------
Private Sub AddSpec(Fld As XlTableColumn, ByVal Order As Long)
    Dim i As Long
    Dim Key As String
    Dim n As Long

    For i = 1 To mSortSpec.Count
        If mSortSpec(i)(0) = Fld.Column Then
            mSortSpec.Add Array(Fld.Column, Order), After:=i
            mSortSpec.Remove i
            Exit Sub
        End If
    Next
    mSortSpec.Add Array(Fld.Column, Order)
    Key = Fld.Value
    n = 1
    Do While HasKey(SortFields, Key)
        n = n + 1
        Key = Fld.Value & n
    Loop
    SortFields.Add Fld, Key
End Sub

'-------------------------------------------------------
' Sub: SetFiltersColumns
' Purpose:  Sets the key columns that FindVal searches, and sorts by them
'
' Description:
'   Does nothing when the keys and orders are the ones of the last sort.
'   Otherwise makes them the sort fields and the key columns for
'   FindVal; with UpdateOrderColumns the data is sorted and the keys
'   remembered. Without ColsNames the last keys are sorted again.
'
' Parameters:
'   ColsNames          - Variant: "|"-separated headers, an array of
'                        headers, or a Long position in Cols; missing
'                        re-sorts by the last keys
'   Orders             - Variant: array of XlSortOrder, one per key, any
'                        lower bound; missing, Empty or 0 is xlAscending
'   UpdateOrderColumns - Boolean: True sorts and remembers the keys
'                        (default True)
'
' Usage:
'   Tbl.SetFiltersColumns "Name|City"
'   Tbl.SetFiltersColumns Array("Qty"), Array(xlDescending)
'-------------------------------------------------------
Public Sub SetFiltersColumns(Optional ColsNames As Variant, Optional Orders As Variant, Optional UpdateOrderColumns As Boolean = True)
    Const PROC_NAME As String = "SetFiltersColumns"
    Dim ColsArr As Variant
    Dim NewC() As Long
    Dim NewOrders() As Long
    Dim n As Long
    Dim i As Long
    Dim Ord As Variant
    Dim Signature As String
    Dim Force As Boolean

    On Error GoTo Fail
    BeginWork
    RequireTable
    If IsMissing(ColsNames) Then
        If mKeyCount = 0 Then
            LogIt LOG_WARNING, PROC_NAME, "No key columns given and none set before: nothing sorted"
            EndWork
            Exit Sub
        End If
        n = mKeyCount
        ReDim NewC(1 To n)
        ReDim NewOrders(1 To n)
        For i = 1 To n
            NewC(i) = c(i)
            NewOrders(i) = mKeyOrders(i)
        Next
        Force = True
    Else
        If IsArray(ColsNames) Then
            ColsArr = ColsNames
        ElseIf VarType(ColsNames) = vbString Then
            ColsArr = Split(ColsNames, "|")
        Else
            ColsArr = Array(ColsNames)
        End If
        n = UBound(ColsArr) - LBound(ColsArr) + 1
        If n < 1 Then Err.Raise 5, , "No key columns given"
        ReDim NewC(1 To n)
        ReDim NewOrders(1 To n)
        For i = 1 To n
            NewC(i) = ColumnOf(ColsArr(LBound(ColsArr) + i - 1)).Column
            NewOrders(i) = xlAscending
            If Not IsMissing(Orders) Then
                If IsArray(Orders) Then
                    If LBound(Orders) + i - 1 <= UBound(Orders) Then
                        Ord = Orders(LBound(Orders) + i - 1)
                        If Not IsEmpty(Ord) Then
                            If Ord <> 0 Then NewOrders(i) = CLng(Ord)
                        End If
                    End If
                End If
            End If
        Next
    End If

    For i = 1 To n
        Signature = Signature & NewC(i) & ":" & NewOrders(i) & "|"
    Next
    If Not Force And Signature = OrderColumns Then
        EndWork
        Exit Sub
    End If

    mKeyCount = n
    ReDim c(1 To n)
    ReDim mKeyOrders(1 To n)
    NewSorting
    Sh.Sort.SortFields.Clear
    For i = 1 To n
        c(i) = NewC(i)
        mKeyOrders(i) = NewOrders(i)
        ' by column, not header text: a repeated header ("Name2") would find the first
        AddSpec ColumnAt(c(i)), NewOrders(i)
        Sh.Sort.SortFields.Add Key:=KeyRange(c(i)), Order:=NewOrders(i)
    Next
    If UpdateOrderColumns Then
        SortTable AllData
        OrderColumns = Signature
    End If
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Sub: SortTable
' Purpose:  Sorts a range by the table's sort fields
'
' Parameters:
'   SortRange - Range: the rows to sort (Nothing does nothing)
'
' Usage:
'   SortTable AllData
'-------------------------------------------------------
Private Sub SortTable(SortRange As Range)
    Dim Spec As Variant

    If SortRange Is Nothing Then Exit Sub
    If mSortSpec.Count = 0 Then Exit Sub
    Sh.Sort.SortFields.Clear
    For Each Spec In mSortSpec
        Sh.Sort.SortFields.Add Key:=Intersect(SortRange, Sh.Columns(Spec(0))), Order:=Spec(1)
    Next
    ApplySort SortRange
End Sub

'-------------------------------------------------------
' Sub: SortRangeBy
' Purpose:  Sorts a range by one sheet column, leaving the table's sort fields alone
'
' Parameters:
'   SortRange - Range: the rows to sort
'   Cn        - Long: the sheet column to sort by
'   Order     - Long: xlAscending (default) or xlDescending
'
' Usage:
'   SortRangeBy AllData, 3
'-------------------------------------------------------
Private Sub SortRangeBy(SortRange As Range, ByVal Cn As Long, Optional ByVal Order As Long = xlAscending)
    If SortRange Is Nothing Then Exit Sub
    Sh.Sort.SortFields.Clear
    Sh.Sort.SortFields.Add Key:=Intersect(SortRange, Sh.Columns(Cn)), Order:=Order
    ApplySort SortRange
End Sub

'-------------------------------------------------------
' Sub: ApplySort
' Purpose:  Applies the sheet's sort fields to a range with no header
'
' Parameters:
'   SortRange - Range: the rows to sort
'
' Usage:
'   ApplySort AllData
'-------------------------------------------------------
Private Sub ApplySort(SortRange As Range)
    With Sh.Sort
        .SetRange SortRange
        .Header = xlNo
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
End Sub

'-------------------------------------------------------
' Function: FindVal
' Purpose:  Returns the block of data rows matching one value per key column
'
' Description:
'   Narrows AllData column by column with SearchWithin, using the key
'   columns set by SetFiltersColumns: the first value goes with the
'   first key, whatever the array's lower bound. Assumes AllData is
'   sorted by those keys. An empty value or "*" matches anything. The
'   caller's array is not changed.
'
' Parameters:
'   dValues - Variant: array of values, one per key column (fewer is
'             fine; more raises error 5); a single value for one key
'   LookAts - Variant: array of xlWhole / xlPart, one per value;
'             missing or 0 is xlWhole
'
' Returns:
'   Range - whole rows of the matching block; Nothing when none match or
'           no key columns are set
'
' Usage:
'   Set Rng = Tbl.FindVal(Array("Bob", "*"))
'-------------------------------------------------------
Public Function FindVal(dValues As Variant, Optional LookAts As Variant) As Range
    Const PROC_NAME As String = "FindVal"
    Dim Vals As Variant
    Dim n As Long
    Dim i As Long
    Dim v As Variant
    Dim La As Long
    Dim Found As Range

    On Error GoTo Fail
    BeginWork
    RequireTable
    If IsArray(dValues) Then Vals = dValues Else Vals = Array(dValues)
    n = UBound(Vals) - LBound(Vals) + 1
    If mKeyCount = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "No key columns: call SetFiltersColumns first"
    ElseIf n > mKeyCount Then
        Err.Raise 5, , n & " values for " & mKeyCount & " key columns"
    Else
        Set Found = AllData
        For i = 1 To n
            If Found Is Nothing Then Exit For
            v = Vals(LBound(Vals) + i - 1)
            If IsEmpty(v) Then v = "*"
            La = xlWhole
            If Not IsMissing(LookAts) Then
                If IsArray(LookAts) Then
                    If LBound(LookAts) + i - 1 <= UBound(LookAts) Then
                        If Not IsEmpty(LookAts(LBound(LookAts) + i - 1)) Then
                            If LookAts(LBound(LookAts) + i - 1) <> 0 Then La = LookAts(LBound(LookAts) + i - 1)
                        End If
                    End If
                ElseIf Not IsEmpty(LookAts) Then
                    If LookAts <> 0 Then La = LookAts
                End If
            End If
            Set Found = SearchCore(Found, c(i), v, La, False)
        Next
    End If
    Set FindVal = Found
    EndWork
    Exit Function
Fail:
    FailWork PROC_NAME
End Function

'-------------------------------------------------------
' Function: SearchWithin
' Purpose:  Returns the rows from the first to the last match of a value in one column
'
' Description:
'   Looks down sheet column c of Rng for the first and the last cell
'   matching dValue and returns the whole rows between them, so the rows
'   in between are taken to match too (sorted data). Case is ignored.
'
' Parameters:
'   Rng         - Range: whole rows to search (Nothing returns Nothing)
'   c           - Long: the sheet column to search
'   dValue      - Variant: value to match; "*" returns Rng
'   LookAt      - XlLookAt: xlWhole (default) or xlPart
'   PartialSort - Boolean: True sorts Rng by that column first
'                 (default False); the table's key columns are untouched
'
' Returns:
'   Range - whole rows of the matching block; Nothing when none match
'
' Usage:
'   Set Rng = Tbl.SearchWithin(Tbl.AllData, 2, "Cairo")
'-------------------------------------------------------
Public Function SearchWithin(Rng As Range, c As Long, dValue As Variant, _
    Optional LookAt As XlLookAt = xlWhole, _
    Optional PartialSort As Boolean = False) As Range
    Const PROC_NAME As String = "SearchWithin"

    On Error GoTo Fail
    BeginWork
    Set SearchWithin = SearchCore(Rng, c, dValue, LookAt, PartialSort)
    EndWork
    Exit Function
Fail:
    FailWork PROC_NAME
End Function

'-------------------------------------------------------
' Function: SearchCore
' Purpose:  SearchWithin's work, with the filter already cleared
'
' Parameters:
'   Rng         - Range: whole rows to search
'   Cn          - Long: the sheet column to search
'   dValue      - Variant: value to match; "*" returns Rng
'   LookAt      - Long: xlWhole or xlPart
'   PartialSort - Boolean: True sorts Rng by that column first
'
' Returns:
'   Range - whole rows of the matching block; Nothing when none match
'
' Usage:
'   Set Rng = SearchCore(AllData, 2, "Cairo", xlWhole, False)
'-------------------------------------------------------
Private Function SearchCore(Rng As Range, ByVal Cn As Long, ByVal dValue As Variant, _
    ByVal LookAt As Long, ByVal PartialSort As Boolean) As Range
    Dim Fnd As Range
    Dim RowFirst As Long
    Dim RowLast As Long
    Dim ColCells As Range

    If Rng Is Nothing Then Exit Function
    If IsStar(dValue) Then
        Set SearchCore = Rng
        Exit Function
    End If
    If PartialSort Then
        SortRangeBy Rng, Cn
        ' the rows are no longer known to be sorted by the keys
        OrderColumns = vbNullString
    End If
    Set ColCells = Intersect(Rng, Rng.Parent.Columns(Cn))

    If CellMatches(ColCells.Cells(1).Value, dValue, LookAt) Then
        Set Fnd = ColCells.Cells(1)
    Else
        Set Fnd = ColCells.Find(What:=dValue, After:=ColCells.Cells(1), LookIn:=xlValues, LookAt:=LookAt, _
            SearchOrder:=xlByRows, SearchDirection:=xlNext, MatchCase:=False)
        If Fnd Is Nothing Then Exit Function
    End If
    RowFirst = Fnd.Row

    If CellMatches(ColCells.Cells(ColCells.Cells.Count).Value, dValue, LookAt) Then
        RowLast = ColCells.Cells(ColCells.Cells.Count).Row
    Else
        Set Fnd = ColCells.Find(What:=dValue, After:=Fnd, LookIn:=xlValues, LookAt:=LookAt, _
            SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
        If Fnd Is Nothing Then Exit Function
        RowLast = Fnd.Row
    End If
    If RowLast < RowFirst Then RowLast = RowFirst
    Set SearchCore = Rng.Parent.Rows(RowFirst & ":" & RowLast)
End Function

'-------------------------------------------------------
' Function: IsStar
' Purpose:  Tells whether a search value is the "match anything" "*"
'
' Parameters:
'   v - Variant: the search value
'
' Returns:
'   Boolean - True for the text "*"
'
' Usage:
'   If IsStar(v) Then ...
'-------------------------------------------------------
Private Function IsStar(ByVal v As Variant) As Boolean
    If VarType(v) = vbString Then IsStar = (v = "*")
End Function

'-------------------------------------------------------
' Function: CellMatches
' Purpose:  Compares one cell value with a search value, as Find would
'
' Parameters:
'   CellValue - Variant: the cell's value
'   dValue    - Variant: the search value
'   LookAt    - Long: xlWhole or xlPart
'
' Returns:
'   Boolean - True when they match; False for error values
'
' Usage:
'   If CellMatches(Cell.Value, "Bob", xlWhole) Then ...
'-------------------------------------------------------
Private Function CellMatches(ByVal CellValue As Variant, ByVal dValue As Variant, ByVal LookAt As Long) As Boolean
    If IsError(CellValue) Or IsError(dValue) Then Exit Function
    If LookAt = xlPart Then
        CellMatches = (CStr(CellValue) Like "*" & CStr(dValue) & "*")
    ElseIf VarType(CellValue) = vbString Or VarType(dValue) = vbString Then
        CellMatches = (CStr(CellValue) = CStr(dValue))
    Else
        CellMatches = (CellValue = dValue)
    End If
End Function

'-------------------------------------------------------
' Sub: Remove
' Purpose:  Deletes the rows FindVal matches, or keeps only them
'
' Parameters:
'   dValues  - Variant: array of values, as FindVal
'   LookAts  - Variant: array of xlWhole / xlPart, as FindVal
'   KeepMode - Boolean: True deletes every other data row instead
'              (default False)
'
' Usage:
'   Tbl.Remove Array("Bob", "*")            ' delete Bob's rows
'   Tbl.Remove Array("Bob", "*"), , True    ' keep only Bob's rows
'-------------------------------------------------------
Public Sub Remove(dValues As Variant, Optional LookAts As Variant, Optional KeepMode As Boolean = False)
    Const PROC_NAME As String = "Remove"
    Dim Fnd As Range
    Dim r As Long

    On Error GoTo Fail
    BeginWork
    RequireTable
    Set Fnd = FindVal(dValues, LookAts)
    If Not Fnd Is Nothing Then
        If KeepMode Then
            r = Fnd.Row + Fnd.Rows.Count - 1
            If r < rMax Then Sh.Rows(r + 1 & ":" & rMax).Delete
            r = Fnd.Row
            If r > Rs + 1 Then Sh.Rows(Rs + 1 & ":" & r - 1).Delete
        Else
            Fnd.Delete
        End If
    End If
    LoadColumns False
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Sub: RemoveDates
' Purpose:  Deletes the rows dated before (or after) a date
'
' Description:
'   Sorts the data rows by the date column, ascending, and deletes the
'   rows whose date is strictly before DateValue (BeforeDate) or strictly
'   after it; every row on DateValue itself stays, whatever its time.
'   Cells that hold no date (text, blanks) stay. The rows are left
'   sorted by the date column, so the next SetFiltersColumns sorts again.
'
' Parameters:
'   ColumnName - Variant: header text (or position) of the date column;
'                error 5 when there is none
'   DateValue  - Date: the cut-off date
'   BeforeDate - Boolean: True deletes earlier rows, False later rows
'                (default True)
'
' Usage:
'   Tbl.RemoveDates "Date", DateSerial(2026, 1, 1)
'-------------------------------------------------------
Public Sub RemoveDates(ColumnName As Variant, DateValue As Date, Optional BeforeDate As Boolean = True)
    Const PROC_NAME As String = "RemoveDates"
    Dim Cn As Long
    Dim Vals As Variant
    Dim Cut As Double
    Dim NumCount As Long
    Dim i As Long
    Dim FirstDel As Long
    Dim LastDel As Long
    Dim d As Double
    Dim One(1 To 1, 1 To 1) As Variant

    On Error GoTo Fail
    BeginWork
    RequireTable
    Cn = ColumnOf(ColumnName).Column
    If rMax > Rs Then
        SortRangeBy AllData, Cn
        OrderColumns = vbNullString
        Vals = Sh.Range(Sh.Cells(Rs + 1, Cn), Sh.Cells(rMax, Cn)).Value2
        If Not IsArray(Vals) Then
            One(1, 1) = Vals
            Vals = One
        End If
        ' sorted ascending: the numbers (dates) come first, then text, then blanks
        For i = 1 To UBound(Vals, 1)
            If Not IsNumber(Vals(i, 1)) Then Exit For
            NumCount = i
        Next
        Cut = Int(CDbl(DateValue))
        If BeforeDate Then
            For i = 1 To NumCount
                d = Int(CDbl(Vals(i, 1)))
                If d >= Cut Then Exit For
                LastDel = i
            Next
            FirstDel = 1
        Else
            For i = 1 To NumCount
                d = Int(CDbl(Vals(i, 1)))
                If d > Cut Then
                    FirstDel = i
                    LastDel = NumCount
                    Exit For
                End If
            Next
        End If
        If FirstDel > 0 And LastDel >= FirstDel Then
            Sh.Rows(Rs + FirstDel & ":" & Rs + LastDel).Delete
        End If
    End If
    LoadColumns False
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'-------------------------------------------------------
' Function: IsNumber
' Purpose:  Tells whether a Value2 is a number (a date reads as one)
'
' Parameters:
'   v - Variant: the value
'
' Returns:
'   Boolean - True for numbers; False for text, blanks, errors, booleans
'
' Usage:
'   If IsNumber(Vals(i, 1)) Then ...
'-------------------------------------------------------
Private Function IsNumber(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDate, vbDecimal, vbByte
            IsNumber = True
    End Select
End Function

'-------------------------------------------------------
' Sub: RemoveDuplicates
' Purpose:  Removes data rows that repeat on chosen columns
'
' Parameters:
'   ColArr      - Variant: "All" (default) for every column, or the
'                 headers to compare on - comma-separated text or an
'                 array; error 5 for a header the table lacks
'   ExcludeMode - Boolean: True compares on every column except those
'                 listed in ColArr (default False)
'
' Usage:
'   Tbl.RemoveDuplicates "Name,City"
'   Tbl.RemoveDuplicates Array("Qty"), True ' all columns but Qty
'-------------------------------------------------------
Public Sub RemoveDuplicates(Optional ColArr As Variant = "All", Optional ExcludeMode As Boolean = False)
    Const PROC_NAME As String = "RemoveDuplicates"
    Dim Names As Variant
    Dim Listed As Collection
    Dim Col As XlTableColumn
    Dim Idx() As Variant
    Dim n As Long
    Dim i As Long
    Dim All As Boolean
    Dim LastCol As Long

    On Error GoTo Fail
    BeginWork
    RequireTable
    If rMax > Rs And Cols.Count > 0 Then
        If IsArray(ColArr) Then
            Names = ColArr
        ElseIf CStr(ColArr) = "All" Then
            All = True
        Else
            Names = Split(CStr(ColArr), ",")
        End If

        Set Listed = New Collection
        If Not All Then
            For i = LBound(Names) To UBound(Names)
                Set Col = ColumnOf(Trim$(CStr(Names(i))))
                If Not HasKey(Listed, CStr(Col.Column)) Then Listed.Add Col.Column, CStr(Col.Column)
            Next
        End If

        ReDim Idx(0 To Cols.Count - 1)
        For Each Col In Cols
            If All Then
                Idx(n) = Col.Column: n = n + 1
            ElseIf ExcludeMode Xor HasKey(Listed, CStr(Col.Column)) Then
                Idx(n) = Col.Column: n = n + 1
            End If
            If Col.Column > LastCol Then LastCol = Col.Column
        Next
        If n = 0 Then
            LogIt LOG_WARNING, PROC_NAME, "No column left to compare on: nothing removed"
        Else
            ReDim Preserve Idx(0 To n - 1)
            Sh.Range(Sh.Cells(Rs + 1, 1), Sh.Cells(rMax, LastCol)).RemoveDuplicates Columns:=(Idx), Header:=xlNo
        End If
    End If
    LoadColumns False
    EndWork
    Exit Sub
Fail:
    FailWork PROC_NAME
End Sub

'=======================================================
' Columns
'=======================================================

'-------------------------------------------------------
' Function: ColumnOf
' Purpose:  Returns a column by header text or position, or raises error 5
'
' Parameters:
'   NameOrNumber - Variant: header text (key) or position in Cols
'
' Returns:
'   XlTableColumn - the column
'
' Usage:
'   Set Col = ColumnOf("City")
'-------------------------------------------------------
Private Function ColumnOf(NameOrNumber As Variant) As XlTableColumn
    Dim ErrNum As Long

    RequireTable
    On Error Resume Next
    Set ColumnOf = Cols(NameOrNumber)
    ErrNum = Err.Number
    On Error GoTo 0
    If ErrNum <> 0 Then
        Err.Raise 5, MODULE_NAME, "No column """ & CStr(NameOrNumber) & """ in the table on " & mName
    End If
End Function

'-------------------------------------------------------
' Function: ColumnAt
' Purpose:  Returns the column standing in a sheet column, or Nothing
'
' Parameters:
'   Cn - Long: the sheet column number
'
' Returns:
'   XlTableColumn - the column; Nothing when no header is there
'
' Usage:
'   Set Col = ColumnAt(3)
'-------------------------------------------------------
Private Function ColumnAt(ByVal Cn As Long) As XlTableColumn
    Dim Col As XlTableColumn

    For Each Col In Cols
        If Col.Column = Cn Then
            Set ColumnAt = Col
            Exit Function
        End If
    Next
End Function

'-------------------------------------------------------
' Function: ColumnNumberOf
' Purpose:  Returns the sheet column of a header, or 0 when there is none
'
' Parameters:
'   Header - String: the header text (key)
'
' Returns:
'   Long - the sheet column; 0 when the table has no such column
'
' Usage:
'   Cn = ColumnNumberOf("Note")
'-------------------------------------------------------
Private Function ColumnNumberOf(ByVal Header As String) As Long
    If HasKey(Cols, Header) Then ColumnNumberOf = Cols(Header).Column
End Function

'-------------------------------------------------------
' Function: NextFreeColumn
' Purpose:  Returns the sheet column right of the last header cell
'
' Parameters:
'   None
'
' Returns:
'   Long - the column for a new header
'
' Usage:
'   Cn = NextFreeColumn()
'-------------------------------------------------------
Private Function NextFreeColumn() As Long
    NextFreeColumn = Sh.Cells(Rs, Sh.Columns.Count).End(xlToLeft).Column
    If Not IsEmpty(Sh.Cells(Rs, NextFreeColumn).Value) Then NextFreeColumn = NextFreeColumn + 1
End Function

'-------------------------------------------------------
' Function: KeyRange
' Purpose:  Returns a column's data cells, as a sort key
'
' Parameters:
'   Cn - Long: the sheet column
'
' Returns:
'   Range - the column's cells from rStart + 1 to rMax (the first data
'           row when there is no data yet)
'
' Usage:
'   Sh.Sort.SortFields.Add Key:=KeyRange(2)
'-------------------------------------------------------
Private Function KeyRange(ByVal Cn As Long) As Range
    If rMax > Rs Then
        Set KeyRange = Sh.Range(Sh.Cells(Rs + 1, Cn), Sh.Cells(rMax, Cn))
    Else
        Set KeyRange = Sh.Cells(Rs + 1, Cn)
    End If
End Function

'-------------------------------------------------------
' Sub: RequireTable
' Purpose:  Raises error 5 when GetVals has not run
'
' Parameters:
'   None
'
' Usage:
'   RequireTable
'-------------------------------------------------------
Private Sub RequireTable()
    If Sh Is Nothing Or Cols Is Nothing Then Err.Raise 5, MODULE_NAME, "No table yet: call GetVals first"
End Sub

'-------------------------------------------------------
' Function: HasKey
' Purpose:  Tells whether a Collection has an item under a key
'
' Parameters:
'   Coll - Collection: the collection
'   Key  - String: the key
'
' Returns:
'   Boolean - True when the key is there
'
' Usage:
'   If HasKey(Cols, "City") Then ...
'-------------------------------------------------------
Private Function HasKey(Coll As Collection, ByVal Key As String) As Boolean
    Dim v As Variant

    If Coll Is Nothing Then Exit Function
    On Error Resume Next
    If IsObject(Coll(Key)) Then
        HasKey = (Err.Number = 0)
    Else
        v = Coll(Key)
        HasKey = (Err.Number = 0)
    End If
    On Error GoTo 0
End Function

'=======================================================
' The user's AutoFilter: read, cleared, put back
'=======================================================

'-------------------------------------------------------
' Sub: BeginWork
' Purpose:  On the outermost call, reads the sheet's filter and shows all data
'
' Parameters:
'   None
'
' Usage:
'   BeginWork
'-------------------------------------------------------
Private Sub BeginWork()
    mWorkDepth = mWorkDepth + 1
    If mWorkDepth = 1 Then SaveFilter
End Sub

'-------------------------------------------------------
' Sub: EndWork
' Purpose:  On the outermost call, puts the filter read by BeginWork back
'
' Parameters:
'   None
'
' Usage:
'   EndWork
'-------------------------------------------------------
Private Sub EndWork()
    If mWorkDepth > 0 Then mWorkDepth = mWorkDepth - 1
    If mWorkDepth = 0 Then RestoreFilter
End Sub

'-------------------------------------------------------
' Sub: FailWork
' Purpose:  Error path of a public procedure: puts the filter back, logs, raises again
'
' Description:
'   Called from a handler. Keeps the error, runs EndWork (whose own error
'   handling clears Err), logs it once - at the outermost procedure - and
'   raises it again to the caller.
'
' Parameters:
'   ProcName - String: the failing procedure
'
' Usage:
'   Fail: FailWork PROC_NAME
'-------------------------------------------------------
Private Sub FailWork(ByVal ProcName As String)
    Dim ErrNum As Long
    Dim ErrDesc As String

    ErrNum = Err.Number
    ErrDesc = Err.Description
    EndWork
    If mWorkDepth = 0 Then LogIt LOG_ERROR, ProcName, "Error " & ErrNum & ": " & ErrDesc
    Err.Raise ErrNum, MODULE_NAME & "." & ProcName, ErrDesc
End Sub

'-------------------------------------------------------
' Sub: SaveFilter
' Purpose:  Reads every filter of the sheet's AutoFilter, then shows all data
'
' Description:
'   Nothing to do when the sheet has no AutoFilter or nothing filtered.
'   Each Filter that is on is read (ReadFilter); date-group fields are
'   planned from the visible dates (VisibleDayPlan) or, with
'   PreserveDateFilters on Windows, from the XML (ReadXmlDatePlan, read
'   again only when the visible dates changed since the last restore).
'
' Parameters:
'   None
'
' Usage:
'   SaveFilter
'-------------------------------------------------------
Private Sub SaveFilter()
    Dim n As Long
    Dim i As Long
    Dim DayPlan As Collection
    Dim Entry As Variant
    Dim Sig As String
    Dim UseXml As Boolean

    mFilterSaved = False
    Set mDatePlan = New Collection
    If Sh Is Nothing Then Exit Sub
    If Not Sh.AutoFilterMode Then Exit Sub
    If Not Sh.FilterMode Then Exit Sub

    n = Sh.AutoFilter.Filters.Count
    ReDim mFilters(1 To n)
    Set DayPlan = New Collection
    For i = 1 To n
        mFilters(i) = ReadFilter(Sh.AutoFilter.Filters(i))
        If IsDateGroup(mFilters(i)) Then DayPlan.Add VisibleDayPlan(i), CStr(i)
    Next

    If DayPlan.Count > 0 Then
        If mPreserveDates Then
#If Mac Then
            LogIt LOG_INFO, "SaveFilter", "PreserveDateFilters: no XML on a Mac - date groups come back as days"
#Else
            Sig = DescPlan(DayPlan)
            If mXmlPlan Is Nothing Or Sig <> mDateSig Then Set mXmlPlan = ReadXmlDatePlan()
            UseXml = Not mXmlPlan Is Nothing
#End If
        End If
        For Each Entry In DayPlan
            If UseXml Then
                If HasKey(mXmlPlan, CStr(Entry(0))) Then
                    mDatePlan.Add mXmlPlan(CStr(Entry(0))), CStr(Entry(0))
                Else
                    mDatePlan.Add Entry, CStr(Entry(0))
                End If
            Else
                mDatePlan.Add Entry, CStr(Entry(0))
            End If
        Next
    End If

    Sh.ShowAllData
    mFilterSaved = True
End Sub

'-------------------------------------------------------
' Sub: RestoreFilter
' Purpose:  Puts back the filter SaveFilter read
'
' Description:
'   Re-applies each field on the sheet's current AutoFilter range (Excel
'   moves it with deleted rows). A field that cannot be applied is
'   logged and skipped; the others still go back.
'
' Parameters:
'   None
'
' Usage:
'   RestoreFilter
'-------------------------------------------------------
Private Sub RestoreFilter()
    Dim Rng As Range
    Dim i As Long
    Dim Msg As String

    If Not mFilterSaved Then Exit Sub
    mFilterSaved = False
    On Error GoTo Fail
    If Not Sh.AutoFilterMode Then
        LogIt LOG_WARNING, "RestoreFilter", "The AutoFilter on " & mName & " is gone: filter not put back"
        Exit Sub
    End If
    Set Rng = Sh.AutoFilter.Range
    For i = LBound(mFilters) To UBound(mFilters)
        If mFilters(i)(0) Then
            If HasKey(mDatePlan, CStr(i)) Then
                Msg = ApplyDateEntry(Rng, mDatePlan(CStr(i)))
            Else
                Msg = RestoreField(Rng, i, mFilters(i))
            End If
            If Len(Msg) > 0 Then
                LogIt LOG_WARNING, "RestoreFilter", "Field " & i & " on " & mName & " not put back: " & Msg
            End If
        End If
    Next
    If mPreserveDates And mDatePlan.Count > 0 Then mDateSig = DescPlan(CurrentDayPlan())
    Exit Sub
Fail:
    LogIt LOG_WARNING, "RestoreFilter", "Filter on " & mName & " not put back: error " & Err.Number & " " & Err.Description
End Sub

'-------------------------------------------------------
' Function: ReadFilter
' Purpose:  Reads one Filter, resolving object criteria before the filter is cleared
'
' Description:
'   Criteria2 raises 1004 whenever there is no second criterion, and
'   both criteria raise it for date groups, so every read is trapped.
'   A cell or font colour criterion is an Interior / Font object that is
'   stale after ShowAllData: its Color is read now. An icon is kept as
'   Array("icon", <XlIconSet>, <index>).
'
' Parameters:
'   f - Filter: the filter
'
' Returns:
'   Variant - Array(False) when off; else Array(True, Criteria1,
'             Operator, Criteria2), an unreadable criterion as Empty
'
' Usage:
'   Rec = ReadFilter(Sh.AutoFilter.Filters(1))
'-------------------------------------------------------
Private Function ReadFilter(f As Filter) As Variant
    Dim C1 As Variant
    Dim Op As Long
    Dim C2 As Variant
    Dim Obj As Object

    If Not f.On Then
        ReadFilter = Array(False)
        Exit Function
    End If
    On Error Resume Next
    Op = f.Operator
    Err.Clear
    Set Obj = f.Criteria1
    If Err.Number = 0 Then
        Select Case Op
            Case xlFilterCellColor, xlFilterFontColor
                C1 = Obj.Color
            Case xlFilterIcon
                C1 = Array("icon", Obj.Parent.ID, Obj.Index)
            Case Else
                C1 = Empty
        End Select
    Else
        Err.Clear
        C1 = f.Criteria1
        If Err.Number <> 0 Then C1 = Empty
    End If
    Err.Clear
    C2 = f.Criteria2
    If Err.Number <> 0 Then C2 = Empty
    On Error GoTo 0
    ReadFilter = Array(True, C1, Op, C2)
End Function

'-------------------------------------------------------
' Function: IsDateGroup
' Purpose:  Tells a date-group filter (or "(Blanks)") from what ReadFilter got
'
' Description:
'   Date groups give Operator 0 or xlFilterValues with Criteria2
'   unreadable and Criteria1 unreadable or "=" (with (Blanks) ticked).
'   "(Blanks)" alone reads the same; it is planned from the visible cells
'   too, which are then all blank.
'
' Parameters:
'   Rec - Variant: the ReadFilter record
'
' Returns:
'   Boolean - True for a field to plan from the visible dates or the XML
'
' Usage:
'   If IsDateGroup(mFilters(i)) Then ...
'-------------------------------------------------------
Private Function IsDateGroup(Rec As Variant) As Boolean
    If Not Rec(0) Then Exit Function
    If Not IsEmpty(Rec(3)) Then Exit Function
    If Rec(2) <> 0 And Rec(2) <> xlFilterValues Then Exit Function
    If IsEmpty(Rec(1)) Then
        IsDateGroup = True
    ElseIf Not IsArray(Rec(1)) Then
        IsDateGroup = (CStr(Rec(1)) = "=")
    End If
End Function

'-------------------------------------------------------
' Function: RestoreField
' Purpose:  Re-applies one field from its ReadFilter record
'
' Parameters:
'   Rng - Range: the AutoFilter range
'   i   - Long: the field
'   Rec - Variant: the ReadFilter record
'
' Returns:
'   String - "" when applied; else the error
'
' Usage:
'   Msg = RestoreField(Sh.AutoFilter.Range, 2, mFilters(2))
'-------------------------------------------------------
Private Function RestoreField(Rng As Range, ByVal i As Long, Rec As Variant) As String
    Dim Arg1 As Variant
    Dim Op As Long
    Dim C2 As Variant
    Dim IconArg As Object

    Op = Rec(2)
    C2 = Rec(3)
    Arg1 = Rec(1)
    On Error Resume Next
    Select Case Op
        Case xlFilterNoFill, xlFilterAutomaticFontColor, xlFilterNoIcon
            Rng.AutoFilter Field:=i, Operator:=Op
        Case xlTop10Items, xlTop10Percent, xlBottom10Items, xlBottom10Percent
            ' reads back as the threshold (">=55"), not the count
            Rng.AutoFilter Field:=i, Criteria1:=Arg1
        Case xlFilterIcon
            Set IconArg = Rng.Worksheet.Parent.IconSets(Arg1(1)).Item(Arg1(2))
            Rng.AutoFilter Field:=i, Criteria1:=IconArg, Operator:=Op
        Case 0
            Rng.AutoFilter Field:=i, Criteria1:=Arg1
        Case Else
            If IsEmpty(Arg1) And IsEmpty(C2) Then
                Rng.AutoFilter Field:=i, Operator:=Op
            ElseIf IsEmpty(Arg1) Then
                Rng.AutoFilter Field:=i, Operator:=Op, Criteria2:=C2
            ElseIf IsEmpty(C2) Then
                Rng.AutoFilter Field:=i, Criteria1:=Arg1, Operator:=Op
            Else
                Rng.AutoFilter Field:=i, Criteria1:=Arg1, Operator:=Op, Criteria2:=C2
            End If
    End Select
    If Err.Number <> 0 Then RestoreField = "error " & Err.Number & " " & Err.Description
    On Error GoTo 0
End Function

'-------------------------------------------------------
' Function: ApplyDateEntry
' Purpose:  Re-applies a date-group field from its plan entry
'
' Description:
'   (Blanks) with date groups needs Criteria1:=Array("=") - a plain "="
'   drops the blanks (measured 26-11-19).
'
' Parameters:
'   Rng   - Range: the AutoFilter range
'   Entry - Variant: Array(field, HasBlank, Criteria2 pairs or Empty)
'
' Returns:
'   String - "" when applied; else the error or why not
'
' Usage:
'   Msg = ApplyDateEntry(Sh.AutoFilter.Range, mDatePlan("3"))
'-------------------------------------------------------
Private Function ApplyDateEntry(Rng As Range, Entry As Variant) As String
    On Error Resume Next
    If IsEmpty(Entry(2)) Then
        If Entry(1) Then
            Rng.AutoFilter Field:=Entry(0), Criteria1:="="
        Else
            ApplyDateEntry = "no visible date to rebuild it from"
            Exit Function
        End If
    ElseIf Entry(1) Then
        Rng.AutoFilter Field:=Entry(0), Criteria1:=Array("="), Operator:=xlFilterValues, Criteria2:=Entry(2)
    Else
        Rng.AutoFilter Field:=Entry(0), Operator:=xlFilterValues, Criteria2:=Entry(2)
    End If
    If Err.Number <> 0 Then ApplyDateEntry = "error " & Err.Number & " " & Err.Description
    On Error GoTo 0
End Function

'-------------------------------------------------------
' Function: VisibleDayPlan
' Purpose:  Plans a date-group field as day groups from its visible cells
'
' Parameters:
'   Fld - Long: the field (column of the AutoFilter range)
'
' Returns:
'   Variant - Array(Fld, HasBlank, Array(2, "m/d/yyyy", 2, ...) or Empty)
'
' Usage:
'   Entry = VisibleDayPlan(3)
'-------------------------------------------------------
Private Function VisibleDayPlan(ByVal Fld As Long) As Variant
    Dim Rng As Range
    Dim Data As Range
    Dim Vis As Range
    Dim Area As Range
    Dim Vals As Variant
    Dim i As Long
    Dim Seen As New Collection
    Dim Pairs() As Variant
    Dim n As Long
    Dim HasBlank As Boolean

    Set Rng = Sh.AutoFilter.Range
    If Rng.Rows.Count > 1 Then
        Set Data = Rng.Columns(Fld).Offset(1).Resize(Rng.Rows.Count - 1)
        If Data.Cells.Count = 1 Then
            ' SpecialCells on one cell would look at the whole sheet
            If Not Data.EntireRow.Hidden Then Set Vis = Data
        Else
            On Error Resume Next
            Set Vis = Data.SpecialCells(xlCellTypeVisible)
            On Error GoTo 0
        End If
    End If
    If Not Vis Is Nothing Then
        For Each Area In Vis.Areas
            Vals = Area.Value
            If IsArray(Vals) Then
                For i = 1 To UBound(Vals, 1)
                    AddDay Vals(i, 1), Seen, Pairs, n, HasBlank
                Next
            Else
                AddDay Vals, Seen, Pairs, n, HasBlank
            End If
        Next
    End If
    If n = 0 Then
        VisibleDayPlan = Array(Fld, HasBlank, Empty)
    Else
        VisibleDayPlan = Array(Fld, HasBlank, Pairs)
    End If
End Function

'-------------------------------------------------------
' Sub: AddDay
' Purpose:  Adds one visible cell value to a day-group plan
'
' Description:
'   Dates are written m/d/yyyy by hand: Format's "/" is the local date
'   separator, and Criteria2 wants US dates.
'
' Parameters:
'   v        - Variant: the cell value
'   Seen     - Collection: days already added, keyed by their text
'   Pairs    - Variant(): the Criteria2 pairs so far
'   n        - Long: the number of entries in Pairs
'   HasBlank - Boolean: set True for a blank cell
'
' Usage:
'   AddDay Vals(i, 1), Seen, Pairs, n, HasBlank
'-------------------------------------------------------
Private Sub AddDay(ByVal v As Variant, Seen As Collection, Pairs() As Variant, n As Long, HasBlank As Boolean)
    Dim d As Date
    Dim s As String

    If IsEmpty(v) Then
        HasBlank = True
        Exit Sub
    End If
    If VarType(v) = vbDate Then
        d = v
    ElseIf IsNumber(v) Then
        d = CDate(v)
    Else
        Exit Sub
    End If
    s = Month(d) & "/" & Day(d) & "/" & Year(d)
    If HasKey(Seen, s) Then Exit Sub
    Seen.Add s, s
    ReDim Preserve Pairs(0 To n + 1)
    Pairs(n) = 2
    Pairs(n + 1) = s
    n = n + 2
End Sub

'-------------------------------------------------------
' Function: CurrentDayPlan
' Purpose:  Plans every date-group field of mDatePlan from what is visible now
'
' Parameters:
'   None
'
' Returns:
'   Collection - VisibleDayPlan entries keyed by field
'
' Usage:
'   mDateSig = DescPlan(CurrentDayPlan())
'-------------------------------------------------------
Private Function CurrentDayPlan() As Collection
    Dim Plan As New Collection
    Dim Entry As Variant

    For Each Entry In mDatePlan
        Plan.Add VisibleDayPlan(Entry(0)), CStr(Entry(0))
    Next
    Set CurrentDayPlan = Plan
End Function

'-------------------------------------------------------
' Function: DescPlan
' Purpose:  Describes a date plan as text, to compare two of them
'
' Parameters:
'   Plan - Collection: plan entries
'
' Returns:
'   String - "3:False:2,3/10/2024,2,7/10/2024;" and so on
'
' Usage:
'   If DescPlan(a) = DescPlan(b) Then ...
'-------------------------------------------------------
Private Function DescPlan(Plan As Collection) As String
    Dim Entry As Variant
    Dim s As String
    Dim j As Long

    For Each Entry In Plan
        s = s & Entry(0) & ":" & Entry(1) & ":"
        If IsArray(Entry(2)) Then
            For j = LBound(Entry(2)) To UBound(Entry(2))
                s = s & Entry(2)(j) & ","
            Next
        End If
        s = s & ";"
    Next
    DescPlan = s
End Function

'-------------------------------------------------------
' Function: ReadXmlDatePlan
' Purpose:  Reads the sheet's date-group filters from the XML of a saved copy
'
' Description:
'   Windows only. Saves a copy in a new folder in %TEMP% - the workbook
'   (SaveCopyAs) when it is an XML format and has been saved, else the
'   sheet alone copied to a new workbook saved as .xlsx - unzips it with
'   Shell.Application, finds the sheet's part through xl/workbook.xml and
'   its .rels, reads the date groups (ParseDateGroups), and deletes the
'   folder. Any failure is logged and returns Nothing (the caller then
'   uses the visible dates).
'
' Parameters:
'   None
'
' Returns:
'   Collection - entries Array(field, HasBlank, Criteria2 pairs) keyed
'                by field; Nothing on failure
'
' Usage:
'   Set mXmlPlan = ReadXmlDatePlan()
'-------------------------------------------------------
Private Function ReadXmlDatePlan() As Collection
#If Mac Then
    Exit Function
#Else
    Const PROC_NAME As String = "ReadXmlDatePlan"
    Dim Wb As Workbook
    Dim Nb As Workbook
    Dim TmpDir As String
    Dim ZipFile As String
    Dim Ext As String
    Dim SheetPos As Long
    Dim Shl As Object
    Dim T As Single
    Dim SheetPart As String
    Dim OldEvents As Boolean
    Dim OldAlerts As Boolean
    Dim OldScreen As Boolean
    Dim AppSaved As Boolean

    On Error GoTo Fail
    Set Wb = Sh.Parent
    TmpDir = Environ$("TEMP") & "\XlTable_" & Format$(Now, "yymmdd_hhnnss") & "_" & CStr(ObjPtr(Me))
    MkDir TmpDir
    ZipFile = TmpDir & "\copy.zip"
    If InStrRev(Wb.Name, ".") > 0 Then Ext = LCase$(Mid$(Wb.Name, InStrRev(Wb.Name, ".")))

    Select Case Ext
        Case ".xlsx", ".xlsm", ".xlam", ".xltx", ".xltm"
            If Len(Wb.Path) > 0 Then
                Wb.SaveCopyAs ZipFile
                SheetPos = Sh.Index
            End If
    End Select
    If SheetPos = 0 Then
        ' .xlsb, .xls or never saved: the sheet alone, as .xlsx
        OldEvents = Application.EnableEvents
        OldAlerts = Application.DisplayAlerts
        OldScreen = Application.ScreenUpdating
        AppSaved = True
        Application.EnableEvents = False
        Application.DisplayAlerts = False
        Application.ScreenUpdating = False
        Sh.Copy
        Set Nb = ActiveWorkbook
        Nb.SaveAs TmpDir & "\copy.xlsx", 51
        Nb.Close False
        Set Nb = Nothing
        Application.EnableEvents = OldEvents
        Application.DisplayAlerts = OldAlerts
        Application.ScreenUpdating = OldScreen
        AppSaved = False
        Name TmpDir & "\copy.xlsx" As ZipFile
        SheetPos = 1
    End If

    MkDir TmpDir & "\x"
    Set Shl = CreateObject("Shell.Application")
    Shl.Namespace(CVar(TmpDir & "\x")).CopyHere Shl.Namespace(CVar(ZipFile)).Items, 4 + 16 + 1024
    T = Timer
    Do Until FileReady(TmpDir & "\x\xl\_rels\workbook.xml.rels")
        DoEvents
        If Abs(Timer - T) > 30 Then Err.Raise 5, , "The copy was not unzipped within 30 s"
        PauseWait
    Loop
    SheetPart = SheetPartPath(TmpDir & "\x", SheetPos)
    T = Timer
    Do Until FileReady(SheetPart)
        DoEvents
        If Abs(Timer - T) > 30 Then Err.Raise 5, , "No " & SheetPart & " in the copy"
        PauseWait
    Loop
    Set ReadXmlDatePlan = ParseDateGroups(ReadAllText(SheetPart))
    DeleteFolder TmpDir
    Exit Function
Fail:
    LogIt LOG_WARNING, PROC_NAME, "Date groups on " & mName & " not read from the XML (they come back as days): error " & _
        Err.Number & " " & Err.Description
    On Error Resume Next
    If Not Nb Is Nothing Then Nb.Close False
    If AppSaved Then
        Application.EnableEvents = OldEvents
        Application.DisplayAlerts = OldAlerts
        Application.ScreenUpdating = OldScreen
    End If
    If Len(TmpDir) > 0 Then DeleteFolder TmpDir
    Set ReadXmlDatePlan = Nothing
#End If
End Function

'=======================================================
' Sub: PauseWait
' Purpose: Sleep one pass of a DoEvents wait (does nothing on a Mac)
'
' Usage:
'   PauseWait
'=======================================================
Private Sub PauseWait()
#If Mac Then
#Else
    Sleep WAIT_PAUSE_MS
#End If
End Sub

'-------------------------------------------------------
' Function: FileReady
' Purpose:  Tells whether a file exists and is not empty
'
' Parameters:
'   Path - String: the file
'
' Returns:
'   Boolean - True when the file is there with at least one byte
'
' Usage:
'   Do Until FileReady(p): DoEvents: Loop
'-------------------------------------------------------
Private Function FileReady(ByVal Path As String) As Boolean
    On Error Resume Next
    FileReady = (FileLen(Path) > 0)
    On Error GoTo 0
End Function

'-------------------------------------------------------
' Function: SheetPartPath
' Purpose:  Finds the XML part of the n-th sheet in an unzipped workbook
'
' Description:
'   The n-th <sheet> of xl/workbook.xml (tab order, as Sheets.Index)
'   gives an r:id; xl/_rels/workbook.xml.rels maps it to the part.
'
' Parameters:
'   Root     - String: the folder the workbook was unzipped into
'   SheetPos - Long: the sheet's position (Sheets index)
'
' Returns:
'   String - the full path of the sheet's XML
'
' Usage:
'   p = SheetPartPath(TmpDir & "\x", Sh.Index)
'-------------------------------------------------------
Private Function SheetPartPath(ByVal Root As String, ByVal SheetPos As Long) As String
    Dim Xml As String
    Dim p As Long
    Dim i As Long
    Dim Tag As String
    Dim RelId As String
    Dim Target As String

    Xml = ReadAllText(Root & "\xl\workbook.xml")
    p = InStr(1, Xml, "<sheets>", vbBinaryCompare)
    For i = 1 To SheetPos
        p = InStr(p + 1, Xml, "<sheet ", vbBinaryCompare)
        If p = 0 Then Err.Raise 5, , "Sheet " & SheetPos & " not in workbook.xml"
    Next
    Tag = Mid$(Xml, p, InStr(p, Xml, ">", vbBinaryCompare) - p + 1)
    RelId = XmlAttr(Tag, "r:id")

    Xml = ReadAllText(Root & "\xl\_rels\workbook.xml.rels")
    p = InStr(1, Xml, "Id=""" & RelId & """", vbBinaryCompare)
    If p = 0 Then Err.Raise 5, , "Relationship " & RelId & " not in workbook.xml.rels"
    p = InStrRev(Xml, "<", p, vbBinaryCompare)
    Tag = Mid$(Xml, p, InStr(p, Xml, ">", vbBinaryCompare) - p + 1)
    Target = XmlAttr(Tag, "Target")
    If Left$(Target, 4) = "/xl/" Then Target = Mid$(Target, 5)
    SheetPartPath = Root & "\xl\" & Replace(Target, "/", "\")
End Function

'-------------------------------------------------------
' Function: ParseDateGroups
' Purpose:  Reads the date groups of a sheet XML's autoFilter, with string functions only
'
' Description:
'   Finds every filterColumn of the sheet's autoFilter that holds
'   dateGroupItem tags, in the standard place (<filters><dateGroupItem>)
'   or in Excel's extension (<xlrd2:filters><xlrd2:dateGroupItem>), and
'   whether (Blanks) is ticked (blank="1" on filters, or an
'   <xlrd2:filter blank="1"/>). Both seen 26-11-19; matched MSXML's
'   reading in every lab case. No MSXML needed.
'
' Parameters:
'   Xml - String: the sheet's XML
'
' Returns:
'   Collection - Array(field, HasBlank, Criteria2 pairs) keyed by field
'
' Usage:
'   Set Plan = ParseDateGroups(ReadAllText(p))
'-------------------------------------------------------
Private Function ParseDateGroups(ByVal Xml As String) As Collection
    Dim Plan As New Collection
    Dim AfStart As Long
    Dim AfEnd As Long
    Dim p As Long
    Dim q As Long
    Dim ColEnd As Long
    Dim Block As String
    Dim ColTag As String
    Dim Tag As String
    Dim Pairs() As Variant
    Dim n As Long
    Dim Lvl As Long
    Dim Mo As Variant
    Dim Dy As Variant
    Dim t As Long
    Dim Fld As Long

    Set ParseDateGroups = Plan
    AfStart = InStr(1, Xml, "<autoFilter", vbBinaryCompare)
    If AfStart = 0 Then Exit Function
    AfEnd = InStr(AfStart, Xml, "</autoFilter>", vbBinaryCompare)
    If AfEnd = 0 Then Exit Function
    p = InStr(AfStart, Xml, "<filterColumn ", vbBinaryCompare)
    Do While p > 0 And p < AfEnd
        q = InStr(p, Xml, ">", vbBinaryCompare)
        ColTag = Mid$(Xml, p, q - p + 1)
        If Right$(ColTag, 2) = "/>" Then
            ColEnd = q
        Else
            ColEnd = InStr(q, Xml, "</filterColumn>", vbBinaryCompare)
        End If
        Block = Mid$(Xml, p, ColEnd - p)
        n = 0
        Erase Pairs
        t = InStr(1, Block, "dateGroupItem ", vbBinaryCompare)
        Do While t > 0
            Tag = Mid$(Block, t, InStr(t, Block, ">", vbBinaryCompare) - t + 1)
            Select Case XmlAttr(Tag, "dateTimeGrouping")
                Case "year": Lvl = 0
                Case "month": Lvl = 1
                Case "day": Lvl = 2
                Case "hour": Lvl = 3
                Case "minute": Lvl = 4
                Case Else: Lvl = 5
            End Select
            Mo = XmlAttr(Tag, "month"): If IsNull(Mo) Then Mo = 1
            Dy = XmlAttr(Tag, "day"): If IsNull(Dy) Then Dy = 1
            ReDim Preserve Pairs(0 To n + 1)
            Pairs(n) = Lvl
            Pairs(n + 1) = Mo & "/" & Dy & "/" & XmlAttr(Tag, "year")
            n = n + 2
            t = InStr(t + 1, Block, "dateGroupItem ", vbBinaryCompare)
        Loop
        If n > 0 Then
            Fld = CLng(XmlAttr(ColTag, "colId")) + 1
            Plan.Add Array(Fld, InStr(1, Block, " blank=""1""", vbBinaryCompare) > 0, Pairs), CStr(Fld)
        End If
        p = InStr(ColEnd, Xml, "<filterColumn ", vbBinaryCompare)
    Loop
End Function

'-------------------------------------------------------
' Function: XmlAttr
' Purpose:  Returns the value of name="..." inside one tag, or Null
'
' Parameters:
'   Tag      - String: the tag text, "<... >"
'   AttrName - String: the attribute
'
' Returns:
'   Variant - the value; Null when the tag has no such attribute
'
' Usage:
'   v = XmlAttr("<x a=""1""/>", "a")         ' "1"
'-------------------------------------------------------
Private Function XmlAttr(ByVal Tag As String, ByVal AttrName As String) As Variant
    Dim i As Long
    Dim j As Long

    i = InStr(1, Tag, " " & AttrName & "=""", vbBinaryCompare)
    If i = 0 Then
        XmlAttr = Null
        Exit Function
    End If
    i = i + Len(AttrName) + 3
    j = InStr(i, Tag, """", vbBinaryCompare)
    XmlAttr = Mid$(Tag, i, j - i)
End Function

'-------------------------------------------------------
' Function: ReadAllText
' Purpose:  Reads a file's bytes as a string with VBA's own file I/O
'
' Parameters:
'   Path - String: the file
'
' Returns:
'   String - the content (UTF-8 bytes as ANSI: fine for the ASCII tags read)
'
' Usage:
'   Xml = ReadAllText(p)
'-------------------------------------------------------
Private Function ReadAllText(ByVal Path As String) As String
    Dim f As Integer
    Dim s As String

    f = FreeFile
    Open Path For Binary Access Read As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f
    ReadAllText = s
End Function

'-------------------------------------------------------
' Sub: DeleteFolder
' Purpose:  Deletes a folder this class made in %TEMP%, with what is in it
'
' Parameters:
'   Path - String: the folder
'
' Usage:
'   DeleteFolder TmpDir
'-------------------------------------------------------
Private Sub DeleteFolder(ByVal Path As String)
    On Error Resume Next
    CreateObject("Scripting.FileSystemObject").DeleteFolder Path, True
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, "DeleteFolder", "Could not delete " & Path & ": " & Err.Description
    End If
    On Error GoTo 0
End Sub

'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly. A project without Tools_Log
'   defines NO_TOOLS_LOG = 1 (see Conditional compilation in the banner)
'   and the entries go to the Immediate window. No error trap: WriteLog
'   handles its own errors.
'
' Parameters:
'   Level    - Long: LOG_INFO, LOG_WARNING or LOG_ERROR
'   ProcName - String: name of the calling procedure
'   Text     - String: the message
'
' Usage:
'   LogIt LOG_WARNING, PROC_NAME, "No key columns"
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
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
