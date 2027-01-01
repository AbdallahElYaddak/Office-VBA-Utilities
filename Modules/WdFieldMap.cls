VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WdFieldMap"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

'=======================================================
' Class: WdFieldMap
' Library: VBA-Utilities
' Purpose: Read fields from a Word document by control title, table label or paragraph label, or copy them into another's content controls
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.4
' Platforms: Windows, Mac (untested)
'
' Description:
'   A list of WdFieldMapItem fields. Each says where its value is in a
'   source document - a content control's title, or a label with the
'   value beside it (WdFieldLookup: right of or below it in a table,
'   every cell of its column, or the text after it in a paragraph; with
'   BelowTable, also the paragraphs after the label's table) - and
'   which content control of the destination it fills.
'   Values reads every field into a Dictionary; FillUsing writes them
'   into a destination document's content controls. Both go through the
'   fields in the order added and keep the first value found, so a field
'   added twice with other labels is a fallback, not an overwrite.
'   A cell counts as empty when it holds another label: a label of this
'   map, or text ending with ":" (IsLabel).
'   Values made of several lines or cells are joined with Separator.
'   The caller adds its own fields; the map knows no document layout.
'   Usable from another host (Excel with the Word reference): every
'   document is passed in.
'
' Usage:
'   Dim Map As New WdFieldMap
'   Map.Add "Patient Name", "PatientName", "Patient Name:", ""
'   Map.Add "Patient Name", "PatientName", "Name:", ""      ' fallback
'   Map.Add "Allergies", "Allergies", "", "Allergies"       ' cell below
'   Map.Add "Eyes", "", "Eyes", "", wflRight, Offset:=2, WholeCell:=True
'   Map.Add "NECK", "", "", "NECK", wflColumn, WholeCell:=True
'   Map.Add "Surgeon", "", "Surgeon:", "", wflParagraph
'   Map.Add "HPI", "", "HPI", "", WholeCell:=True, BelowTable:=True
'   Map.Separator = "|"
'   Set d = Map.Values(SourceDoc)                           ' name -> value
'   n = Map.FillUsing(SourceDoc, ActiveDocument)            ' controls filled
'   For Each f In Map: Debug.Print f.SummaryName: Next
'
' Module Variables:
'   mColl      - the WdFieldMapItem fields, in the order added (no keys: a
'                name may be added more than once)
'   mSeparator - what joins the lines and cells of one value
'   mPrepared  - True while Values / FillUsing read one document
'   mDocText   - that document's main text (Content.Text)
'   mCCNames   - that document's content control titles and tags
'   mTables    - that document's tables read so far (CacheCells)
'
' Dependencies:
'   - WdFieldMapItem: the fields
'   - Dictionary: Dictionary (Values, the control names)
'   - Tools_Wd_MappedControl: FindCCs (Prepare)
'   - Reference: Microsoft Word Object Library (Document; built in when
'     the host is Word)
'   - Host: Word (or another host with the Word reference)
'
' Change Log:
'   v2.4 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.3 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.2 - 26-10-24
'       * Add's optional BelowTable: a table field also takes the paragraphs
'         after its label's table (see WdFieldMapItem)
'   v2.1 - 26-10-23
'       * Values added: every field's value in a Dictionary, by SummaryName
'       * WdFieldLookup enum and Add's optional Lookup, Offset, Paragraphs,
'         After and WholeCell (see WdFieldMapItem)
'       * Separator added (default vbCr); StartsWithLabel added
'       * Values and FillUsing read the document's text and content control
'         names once (HasText, HasControl): a field whose label or control
'         is not in it is skipped without asking Word; a table's cells are
'         read once for all its column fields (CachedCells, CacheCells)
'   v2.0 - 26-10-23
'       * Into the library from Pending as WdFieldMap (was ReportFields, from
'         a client workbook). Initialize and its hard-coded medical mapping
'         removed (the caller adds its fields); the empty FillSummary removed
'       * FillUsing: the first field that finds a value fills a control;
'         later fields for it are skipped (they overwrote it). Returns the
'         number of controls filled
'       * Item and Remove by name work (items were unkeyed, so only numbers
'         did): Item gives the first field of that name, Remove removes
'         every field of that name
'       * IsLabel and Clear added
'   v1.0 - Original version (date unknown), as ReportFields
'   Full wording and older entries: ChangeLogs/WdFieldMap.txt (VBA-Utilities repo)
'=======================================================

' Where a field's value is, relative to its label (WdFieldMapItem.Lookup)
Public Enum WdFieldLookup
    wflRightOrBelow = 0     ' the cell right of Right, else the cell below Below (or below Right)
    wflRight = 1            ' only the cell right of Right (Offset cells along)
    wflBelow = 2            ' only the cell below Below (or below Right)
    wflParagraph = 3        ' the text after Right (or Below) at the start of a paragraph
    wflColumn = 4           ' every cell under Below (or Right), down to the end of its table
End Enum

Private mColl As Collection
Private mSeparator As String
Private mPrepared As Boolean
Private mDocText As String
Private mCCNames As Dictionary
Private mTables As Dictionary

'-------------------------------------------------------
' Sub: Class_Initialize
' Purpose:  Starts with an empty field list and vbCr as the separator
'
' Usage:
'   (runs on New WdFieldMap)
'-------------------------------------------------------
Private Sub Class_Initialize()
    Set mColl = New Collection
    mSeparator = vbCr
End Sub

'-------------------------------------------------------
' Sub: Class_Terminate
' Purpose:  Releases the fields
'
' Usage:
'   (runs when the map is released)
'-------------------------------------------------------
Private Sub Class_Terminate()
    Set mColl = Nothing
End Sub

'-------------------------------------------------------
' Property: Count (Get)
' Purpose:  Number of fields in the map
'
' Returns:
'   Long - the field count
'
' Usage:
'   n = Map.Count
'-------------------------------------------------------
Public Property Get Count() As Long
    Count = mColl.Count
End Property

'-------------------------------------------------------
' Property: Separator (Get)
' Purpose:  What joins the lines and cells of one value
'
' Description:
'   With the default vbCr a value keeps its own line breaks, as before
'   v2.1. Any other separator replaces every line break, paragraph mark
'   and end-of-cell mark inside a value; empty lines are dropped and each
'   line is trimmed. Values from several cells or paragraphs are joined
'   with it either way.
'
' Returns:
'   String - the separator
'
' Usage:
'   s = Map.Separator
'-------------------------------------------------------
Public Property Get Separator() As String
    Separator = mSeparator
End Property
'-------------------------------------------------------
' Property: Separator (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   s - String: the new separator ("" is taken as vbCr)
'
' Usage:
'   Map.Separator = "|"
'-------------------------------------------------------
Public Property Let Separator(ByVal s As String)
    If Len(s) = 0 Then s = vbCr
    mSeparator = s
End Property

'-------------------------------------------------------
' Function: NewEnum
' Purpose:  Lets For Each go through the fields
'
' Returns:
'   IUnknown - the collection's enumerator
'
' Usage:
'   For Each f In Map: Debug.Print f.SummaryName: Next
'-------------------------------------------------------
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = mColl.[_NewEnum]
End Function

'-------------------------------------------------------
' Property: Item (Get) - default member
' Purpose:  A field by position or by name
'
' Parameters:
'   NameOrNumber - Variant: 1-based position, or a SummaryName (the first
'                  field of that name)
'
' Returns:
'   WdFieldMapItem - the field; Nothing when no field has that name
'                    (a position out of range raises error 9)
'
' Usage:
'   Set f = Map(1)
'   Set f = Map("Patient Name")
'-------------------------------------------------------
Public Property Get Item(ByVal NameOrNumber As Variant) As WdFieldMapItem
Attribute Item.VB_UserMemId = 0
    Dim f As WdFieldMapItem

    If IsNumeric(NameOrNumber) And VarType(NameOrNumber) <> vbString Then
        Set Item = mColl(CLng(NameOrNumber))
        Exit Property
    End If
    For Each f In mColl
        If f.SummaryName = CStr(NameOrNumber) Then
            Set Item = f
            Exit Property
        End If
    Next
End Property

'-------------------------------------------------------
' Function: Add
' Purpose:  Adds a field to the end of the map
'
' Parameters:
'   SummaryName - String: the field's name (may repeat: alternatives)
'   CCName      - String: title of the content control read in the
'                 source and filled in the destination ("" none)
'   RightWord   - String: label whose right-hand cell holds the value,
'                 or (wflParagraph) the paragraph label ("" none)
'   BelowWord   - String: label whose cell below holds the value, or
'                 (wflColumn) the column heading ("" none: RightWord is
'                 used)
'   Lookup      - WdFieldLookup: where the value is. Default:
'                 wflRightOrBelow (the v2.0 behaviour)
'   Offset      - Long: which cell right of the label (1 = the next).
'                 Default: 1
'   Paragraphs  - Long: wflParagraph only - how many paragraphs of text
'                 to take; 0 = all up to the next label of the map or a
'                 table. Default: 1
'   After       - String: look for the label only after this text ("" the
'                 whole document). Default: ""
'   WholeCell   - Boolean: table lookups only take a label that is the
'                 whole text of its cell. Default: False
'   BelowTable  - Boolean: table lookups also take the paragraphs after
'                 the label's table, up to the next table, joined to the
'                 cell's value with Separator. Default: False
'
' Returns:
'   WdFieldMapItem - the new field
'
' Usage:
'   Map.Add "DOB", "DoB", "DOB:", ""
'   Map.Add "CARDIOVASCULAR", "", "", "CV", wflColumn, WholeCell:=True
'   Map.Add "HPI", "", "HPI", "", WholeCell:=True, BelowTable:=True
'-------------------------------------------------------
Public Function Add(ByVal SummaryName As String, ByVal CCName As String, _
    ByVal RightWord As String, ByVal BelowWord As String, _
    Optional ByVal Lookup As WdFieldLookup = wflRightOrBelow, _
    Optional ByVal Offset As Long = 1, _
    Optional ByVal Paragraphs As Long = 1, _
    Optional ByVal After As String = "", _
    Optional ByVal WholeCell As Boolean = False, _
    Optional ByVal BelowTable As Boolean = False) As WdFieldMapItem
    Dim f As WdFieldMapItem

    Set f = New WdFieldMapItem
    f.Initialize Me
    f.SummaryName = SummaryName
    f.ContentControlName = CCName
    f.Right = RightWord
    f.Below = BelowWord
    f.Lookup = Lookup
    f.Offset = Offset
    f.Paragraphs = Paragraphs
    f.After = After
    f.WholeCell = WholeCell
    f.BelowTable = BelowTable
    mColl.Add f
    Set Add = f
End Function

'-------------------------------------------------------
' Sub: Remove
' Purpose:  Removes a field by position, or every field of a name
'
' Parameters:
'   NameOrNumber - Variant: 1-based position, or a SummaryName
'
' Usage:
'   Map.Remove 2
'   Map.Remove "Patient Name"
'-------------------------------------------------------
Public Sub Remove(ByVal NameOrNumber As Variant)
    Dim i As Long

    If IsNumeric(NameOrNumber) And VarType(NameOrNumber) <> vbString Then
        mColl.Remove CLng(NameOrNumber)
        Exit Sub
    End If
    For i = mColl.Count To 1 Step -1
        If mColl(i).SummaryName = CStr(NameOrNumber) Then mColl.Remove i
    Next
End Sub

'-------------------------------------------------------
' Sub: Clear
' Purpose:  Removes every field
'
' Usage:
'   Map.Clear
'-------------------------------------------------------
Public Sub Clear()
    Set mColl = New Collection
End Sub

'-------------------------------------------------------
' Function: IsLabel
' Purpose:  Tells whether a text is a label rather than a value
'
' Description:
'   True when the text (spaces trimmed) is the Right or Below label of any
'   field in the map, or ends with ":". Fields use it to pass over a cell
'   that holds the next label instead of a value. Case-insensitive.
'
' Parameters:
'   Text - String: a cell's text
'
' Returns:
'   Boolean - True for a label
'
' Usage:
'   If Map.IsLabel("DOB:") Then ...
'-------------------------------------------------------
Public Function IsLabel(ByVal Text As String) As Boolean
    Dim f As WdFieldMapItem

    Text = Trim$(Text)
    If Len(Text) = 0 Then Exit Function
    If VBA.Right$(Text, 1) = ":" Then IsLabel = True: Exit Function
    For Each f In mColl
        If Len(f.Right) > 0 And Text = Trim$(f.Right) Then IsLabel = True: Exit Function
        If Len(f.Below) > 0 And Text = Trim$(f.Below) Then IsLabel = True: Exit Function
    Next
End Function

'-------------------------------------------------------
' Function: StartsWithLabel
' Purpose:  Tells whether a text begins with a label of the map
'
' Description:
'   True when the text (leading spaces trimmed) starts with the Right or
'   Below label of any field in the map. Paragraph fields use it to stop
'   at the next labelled paragraph. Case-insensitive.
'
' Parameters:
'   Text - String: a paragraph's text
'
' Returns:
'   Boolean - True when it starts with a label
'
' Usage:
'   If Map.StartsWithLabel("Surgeon: Jane Doe MD") Then ...
'-------------------------------------------------------
Public Function StartsWithLabel(ByVal Text As String) As Boolean
    Dim f As WdFieldMapItem
    Dim Lbl As String

    Text = LTrim$(Text)
    If Len(Text) = 0 Then Exit Function
    For Each f In mColl
        Lbl = Trim$(f.Right)
        If Len(Lbl) > 0 And VBA.Left$(Text, Len(Lbl)) = Lbl Then StartsWithLabel = True: Exit Function
        Lbl = Trim$(f.Below)
        If Len(Lbl) > 0 And VBA.Left$(Text, Len(Lbl)) = Lbl Then StartsWithLabel = True: Exit Function
    Next
End Function

'-------------------------------------------------------
' Function: Values
' Purpose:  Every field's value in a source document, by SummaryName
'
' Description:
'   Goes through the fields in the order added. Each SummaryName gets
'   the first value one of its fields finds; later fields of that name
'   are not looked up once it has one. Every SummaryName of the map is a
'   key, with "" when none of its fields found anything. Keys are
'   case-insensitive. Nothing is written to the document. The document's
'   text and control names are read once first (Prepare), so a field
'   whose label or control it lacks costs no call to Word.
'
' Parameters:
'   SDoc - Document: the source document
'
' Returns:
'   Dictionary - SummaryName -> String value
'
' Usage:
'   Set d = Map.Values(Doc)
'   Debug.Print d.Item("Patient Name")
'-------------------------------------------------------
Public Function Values(ByVal SDoc As Document) As Dictionary
    Dim f As WdFieldMapItem
    Dim d As Dictionary
    Dim s As String
    Dim ErrNum As Long, ErrSrc As String, ErrDesc As String

    Set d = New Dictionary
    d.CompareMode = vbTextCompare
    On Error GoTo Failed
    Prepare SDoc
    For Each f In mColl
        If Not d.Exists(f.SummaryName) Then d.Add f.SummaryName, ""
        If Len(d.Item(f.SummaryName)) = 0 Then
            s = f.FindValue(SDoc)
            If Len(s) Then d.Item(f.SummaryName) = s
        End If
    Next
    Unprepare
    Set Values = d
    Exit Function
Failed:
    ErrNum = Err.Number: ErrSrc = Err.Source: ErrDesc = Err.Description
    Unprepare
    Err.Raise ErrNum, ErrSrc, ErrDesc
End Function

'-------------------------------------------------------
' Function: HasText
' Purpose:  Tells whether a text can be in the document being read
'
' Description:
'   While Values or FillUsing reads a document: True when the text occurs
'   in its main text (case-sensitive, as labels are matched). At any
'   other time True, so a field used on its own looks it up as before.
'
' Parameters:
'   Text - String: a label
'
' Returns:
'   Boolean - False only when the document certainly lacks it
'
' Usage:
'   If Not Map.HasText("DOB:") Then Exit Function
'-------------------------------------------------------
Public Function HasText(ByVal Text As String) As Boolean
    If Not mPrepared Then HasText = True: Exit Function
    HasText = (InStr(1, mDocText, Text, vbBinaryCompare) > 0)
End Function

'-------------------------------------------------------
' Function: HasControl
' Purpose:  Tells whether the document being read has a content control
'           of a title or tag
'
' Description:
'   While Values or FillUsing reads a document: True when one of its
'   content controls (body, shapes, headers and footers, as FindCCs
'   searches) has that title or tag, case-sensitive. At any other time
'   True.
'
' Parameters:
'   CCName - String: the title or tag
'
' Returns:
'   Boolean - False only when the document certainly lacks it
'
' Usage:
'   If Map.HasControl("PatientName") Then ...
'-------------------------------------------------------
Public Function HasControl(ByVal CCName As String) As Boolean
    If Not mPrepared Then HasControl = True: Exit Function
    HasControl = mCCNames.Exists(CCName)
End Function

'-------------------------------------------------------
' Sub: Prepare
' Purpose:  Reads a source document's text and content control names
'
' Description:
'   One call for the text, and one pass over the controls FindCCs finds,
'   instead of a search per field. If reading fails, nothing is cached and
'   every field looks the document up as it would without Prepare.
'
' Parameters:
'   SDoc - Document: the source document
'
' Usage:
'   Prepare SDoc
'-------------------------------------------------------
Private Sub Prepare(ByVal SDoc As Document)
    Dim Ccs As Collection
    Dim cc As Object

    Unprepare
    On Error GoTo Failed
    mDocText = SDoc.Content.Text
    Set mTables = New Dictionary
    Set mCCNames = New Dictionary
    Set Ccs = Tools_Wd_MappedControl.FindCCs("", SDoc)
    If Not Ccs Is Nothing Then
        For Each cc In Ccs
            AddName cc.Title
            AddName cc.Tag
        Next
    End If
    mPrepared = True
    Exit Sub
Failed:
    Unprepare
End Sub

'-------------------------------------------------------
' Sub: AddName
' Purpose:  Adds a control title or tag to the cached names
'
' Parameters:
'   CCName - String: the title or tag ("" is ignored)
'
' Usage:
'   AddName cc.Title
'-------------------------------------------------------
Private Sub AddName(ByVal CCName As String)
    If Len(CCName) = 0 Then Exit Sub
    If Not mCCNames.Exists(CCName) Then mCCNames.Add CCName, True
End Sub

'-------------------------------------------------------
' Sub: Unprepare
' Purpose:  Drops what Prepare read
'
' Usage:
'   Unprepare
'-------------------------------------------------------
Private Sub Unprepare()
    mPrepared = False
    mDocText = vbNullString
    Set mCCNames = Nothing
    Set mTables = Nothing
End Sub

'-------------------------------------------------------
' Function: CachedCells
' Purpose:  A table's cells as a field read them earlier in this document
'
' Description:
'   For WdFieldMapItem: while Values or FillUsing reads a document, the
'   cells a column field read from a table are kept (CacheCells), so the
'   next column field in that table does not read them again. Outside
'   that, nothing is kept and this returns False.
'
' Parameters:
'   Key   - String: the table's key (its range start and end)
'   Cells - Variant: out - the cells, when found
'
' Returns:
'   Boolean - True when the table was read before
'
' Usage:
'   If mParent.CachedCells(Key, v) Then ...
'-------------------------------------------------------
Public Function CachedCells(ByVal Key As String, ByRef Cells As Variant) As Boolean
    If Not mPrepared Then Exit Function
    If Not mTables.Exists(Key) Then Exit Function
    Cells = mTables.Item(Key)
    CachedCells = True
End Function

'-------------------------------------------------------
' Sub: CacheCells
' Purpose:  Keeps a table's cells for the rest of this document
'
' Description:
'   For WdFieldMapItem; does nothing outside Values and FillUsing.
'
' Parameters:
'   Key   - String: the table's key (its range start and end)
'   Cells - Variant: the cells (WdFieldMapItem's layout)
'
' Usage:
'   mParent.CacheCells Key, v
'-------------------------------------------------------
Public Sub CacheCells(ByVal Key As String, ByVal Cells As Variant)
    If Not mPrepared Then Exit Sub
    If Not mTables.Exists(Key) Then mTables.Add Key, Cells
End Sub

'-------------------------------------------------------
' Function: FillUsing
' Purpose:  Fills the destination's content controls from a source document
'
' Description:
'   Goes through the fields in the order added. The first field that finds
'   a value for a content control writes it; later fields for the same
'   control are skipped. A field that finds nothing leaves the control for
'   the next one.
'
' Parameters:
'   SDoc    - Document: the source document
'   ThisDoc - Document: the document whose content controls are filled
'
' Returns:
'   Long - how many content controls were filled
'
' Usage:
'   n = Map.FillUsing(Documents("Report.docx"), ActiveDocument)
'-------------------------------------------------------
Public Function FillUsing(ByVal SDoc As Document, ByVal ThisDoc As Document) As Long
    Dim f As WdFieldMapItem
    Dim Done As Collection
    Dim Key As String
    Dim Already As Boolean

    Set Done = New Collection
    Prepare SDoc
    For Each f In mColl
        Key = LCase$(f.ContentControlName)
        Already = False
        On Error Resume Next
        Already = (Done(Key) = Key)
        On Error GoTo 0
        If Not Already Then
            If f.FillUsing(SDoc, ThisDoc) Then
                Done.Add Key, Key
                FillUsing = FillUsing + 1
            End If
        End If
    Next
    Unprepare
End Function
