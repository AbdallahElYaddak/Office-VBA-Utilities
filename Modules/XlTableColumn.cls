VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XlTableColumn"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: XlTableColumn
' Library: VBA-Utilities
' Purpose: One column of an XlTable: header text, cell range, data range, unique values
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   XlTable creates one XlTableColumn for each non-empty cell of its
'   header row. Setting Columns (the header cell down to the column's last
'   used row) also sets Column and DataRange (the same range without the
'   header) and empties the Unique cache. Unique collects the distinct
'   values under the header on first read.
'
' Usage:
'   Dim Col As XlTableColumn
'   Set Col = Tbl("Amount")                 ' Tbl is a loaded XlTable
'   Debug.Print Col.Value, Col.Column       ' header text, column number
'   Debug.Print Col.DataRange.Address       ' the cells under the header
'   Debug.Print Col.Unique.Count            ' distinct values
'
' Module Variables:
'   Value      - Public: the header text
'   Column     - Public: the worksheet column number
'   mColumns   - header cell down to the column's last used row
'   mDataRange - mColumns without the header row; Nothing when empty
'   mUnique    - cache of distinct values, filled by Unique
'
' Dependencies:
'   - Host: Excel (Range)
'
' Change Log:
'   v2.0 - 26-11-19
'       * Field spelled Value (the project-wide spelling; was value).
'       * DataRange is Nothing when the column has no data row (no error
'         swallowed by On Error Resume Next any more).
'       * The Unique cache is emptied when Columns is set, not when it is
'         read: reading Columns no longer throws the cache away.
'       * Unique skips only repeated values, blanks and error values; any
'         other failure is raised, no longer swallowed.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was TableColumn); house documentation added
'   Full wording and older entries: ChangeLogs/XlTableColumn.txt (VBA-Utilities repo)
'=======================================================

Private mColumns As Range
Private mDataRange As Range
Private mUnique As Collection

Public Value As String
Public Column As Long

'-------------------------------------------------------
' Property: Columns (Get)
' Purpose:  Returns the column's range, header cell included
'
' Parameters:
'   None
'
' Returns:
'   Range - header cell down to the column's last used row; Nothing
'           before Columns is set
'
' Usage:
'   Debug.Print Col.Columns.Address
'-------------------------------------------------------
Property Get Columns() As Range
    Set Columns = mColumns
End Property

'-------------------------------------------------------
' Property: Columns (Set)
' Purpose:  Sets the column's range and derives Column and DataRange
'
' Description:
'   Also empties the Unique cache, so the next Unique read rebuilds it.
'
' Parameters:
'   ColumnRange - Range: header cell down to the last row of the column
'
' Usage:
'   Set Col.Columns = Ws.Range("B1:B20")    ' Column = 2, DataRange = B2:B20
'-------------------------------------------------------
Property Set Columns(ColumnRange As Range)
    Set mColumns = ColumnRange
    Column = mColumns.Column
    If mColumns.Rows.Count > 1 Then
        Set mDataRange = mColumns.Offset(1).Resize(mColumns.Rows.Count - 1)
    Else
        Set mDataRange = Nothing
    End If
    Set mUnique = Nothing
End Property

'-------------------------------------------------------
' Property: DataRange (Get)
' Purpose:  Returns the column's cells without the header
'
' Parameters:
'   None
'
' Returns:
'   Range - Columns without its first row; Nothing when Columns is the
'           header cell alone
'
' Usage:
'   If Not Col.DataRange Is Nothing Then Debug.Print Application.Sum(Col.DataRange)
'-------------------------------------------------------
Property Get DataRange() As Range
    Set DataRange = mDataRange
End Property

'-------------------------------------------------------
' Property: Unique (Get)
' Purpose:  Returns the distinct values under the header
'
' Description:
'   Built on first read and kept until Columns is set again (XlTable sets
'   it on every GetVals / Refresh). Each value is keyed by its text, so
'   keys compare without case, as Collection keys do: "Cairo" and "cairo"
'   count once, as do 5 and "5". Blank cells and error values (#N/A...)
'   are left out.
'
' Parameters:
'   None
'
' Returns:
'   Collection - one item per distinct value, in first-seen order; empty
'                when there is no data row
'
' Usage:
'   Dim v As Variant
'   For Each v In Col.Unique: Debug.Print v: Next
'-------------------------------------------------------
Property Get Unique() As Collection
    Dim Vals As Variant
    Dim v As Variant
    Dim i As Long

    If mUnique Is Nothing Then
        Set mUnique = New Collection
        If Not mDataRange Is Nothing Then
            Vals = mDataRange.Value
            If IsArray(Vals) Then
                For i = LBound(Vals, 1) To UBound(Vals, 1)
                    AddUnique Vals(i, 1)
                Next
            Else
                AddUnique Vals
            End If
        End If
    End If
    Set Unique = mUnique
End Property

'-------------------------------------------------------
' Sub: AddUnique
' Purpose:  Adds one value to the Unique cache unless it is there already
'
' Parameters:
'   v - Variant: the cell value; blanks and error values are skipped
'
' Usage:
'   AddUnique Vals(i, 1)
'-------------------------------------------------------
Private Sub AddUnique(ByVal v As Variant)
    Dim ErrNum As Long
    Dim ErrDesc As String

    If IsEmpty(v) Or IsError(v) Then Exit Sub
    If Len(CStr(v)) = 0 Then Exit Sub
    On Error Resume Next
    mUnique.Add v, CStr(v)
    ErrNum = Err.Number
    ErrDesc = Err.Description
    On Error GoTo 0
    ' 457: the key is there already - a repeated value
    If ErrNum <> 0 And ErrNum <> 457 Then Err.Raise ErrNum, "XlTableColumn.Unique", ErrDesc
End Sub
