VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WdFieldMapItem"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

'=======================================================
' Class: WdFieldMapItem
' Library: VBA-Utilities
' Purpose: One field of a WdFieldMap - where its value is in a source Word document and which content control it fills
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.5
' Platforms: Windows, Mac (untested)
'
' Description:
'   A field's value is a content control titled ContentControlName that
'   holds a value; failing that, it is found beside a label, as Lookup
'   says:
'     wflRightOrBelow - the cell Offset cells RIGHT of the label Right,
'                       else the cell BELOW the label Below (below Right
'                       when Below is empty). The v2.0 behaviour.
'     wflRight        - only the cell Offset cells right of Right.
'     wflBelow        - only the cell below Below (or below Right).
'     wflParagraph    - the text after the label Right (or Below) at the
'                       start of a paragraph. Outside tables the next
'                       paragraphs are added, up to Paragraphs in all
'                       (0: up to the next label of the map or a table);
'                       in a table cell ("Date of Visit:06-Sep-22") only
'                       the rest of that paragraph is taken.
'     wflColumn       - every cell under the heading Below (or Right),
'                       down to the end of its table: the cells that
'                       start within the heading's width, so a heading
'                       over two cells takes both, and a row merged
'                       across the table goes to the heading it starts
'                       under. A cell holding checkboxes (read from the
'                       box symbols) counts only when one is ticked, and
'                       then without the boxes. The column ends at a
'                       cell that holds a label.
'   BelowTable (table lookups): the paragraphs after the label's table
'   are added too, up to the next table - for text typed under a table
'   instead of into its cell. A value from the content control is taken
'   as it is - unless the control sits inside the cell the label lookup
'   reads: then that cell's whole text is the value, so text typed after
'   the control in the cell is kept.
'   A table cell is passed over when the label is not found, the cell is
'   empty, or the cell holds another label (WdFieldMap.IsLabel: a label of
'   the map, or text ending with ":").
'   Labels are matched case-sensitively, and only after the text After
'   when it is set. Table lookups take the first match inside a table
'   (with WholeCell, one that is its cell's whole text); wflParagraph the
'   first at the start of a paragraph.
'   Lines and cells of one value are joined with the map's Separator.
'   FillUsing writes the value into the destination's content control
'   titled ContentControlName. Created by WdFieldMap.Add; not used on
'   its own.
'
' Usage:
'   Set f = Map.Add("Patient Name", "PatientName", "Patient Name:", "")
'   s = f.FindValue(SourceDoc)          ' "" when nothing usable is found
'   If f.FillUsing(SourceDoc, ThisDoc) Then ...
'   f.Offset = 2: f.WholeCell = True
'   f.BelowTable = True                 ' also the text under the table
'
' Module Variables:
'   mParent      - the WdFieldMap holding this field (IsLabel, Separator)
'   mRight       - label whose right-hand cell holds the value (or the
'                  paragraph label)
'   mBelow       - label whose cell below holds the value (or the column
'                  heading)
'   mSummaryName - the field's name in the map
'   mCC          - title of the content control read and filled
'   mLookup      - where the value is relative to the label
'   mOffset      - which cell right of the label (1 = the next)
'   mParagraphs  - wflParagraph: paragraphs to take (0 = up to a label)
'   mAfter       - text the label must come after ("" anywhere)
'   mWholeCell   - table label must be its cell's whole text
'   mBelowTable  - table lookups also take the paragraphs after the table,
'                  up to the next table
'
' Dependencies:
'   - Tools_Wd_MappedControl: GetContentControl, FindCCs
'   - WdFieldMap: IsLabel, StartsWithLabel, Separator (the parent map);
'     WdFieldLookup
'   - Reference: Microsoft Word Object Library (Document, Range, Table,
'     Cell, Paragraph, ContentControl; built in when the host is Word)
'   - Host: Word (or another host with the Word reference)
'
' Change Log:
'   v2.5 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.4 - 26-10-25
'       * A content control inside the label's value cell gives that cell's
'         whole text, so text typed after the control is kept
'         (ControlInLabelCell, LabelValue)
'   v2.3 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.2 - 26-10-24
'       * BelowTable added: a table lookup also takes the paragraphs after
'         the label's table, up to the next table (text typed under the
'         table, cell left empty)
'   v2.1 - 26-10-23
'       * Lookup (wflRightOrBelow, wflRight, wflBelow, wflParagraph,
'         wflColumn), Offset, Paragraphs, After and WholeCell added
'       * A table lookup takes the first match of its label that is inside
'         a table (it gave up when the first match was outside one)
'       * Values with several lines or cells are joined with the map's
'         Separator
'       * Labels, After texts and controls the map knows are absent from
'         the document are not looked up (WdFieldMap.HasText, HasControl)
'       * A label search that stops moving forward ends (it could loop
'         forever after a match at a cell end)
'       * wflColumn reads a table's cells once per document and tells
'         ticked boxes by their symbols, not their controls
'   v2.0 - 26-10-23
'       * Into the library from Pending as WdFieldMapItem (was ReportField,
'         from a client workbook)
'       * Right falls back to the cell below when its label is missing, its
'         cell is empty or holds another label (Below no longer overrides
'         Right)
'       * Content controls read and written through Tools_Wd_MappedControl
'         (source: one with a real value, not its placeholder)
'       * FindValue added; FillUsing returns True when it filled the control
'       * A label outside a table is skipped instead of raising; cells are
'         reached with Table.Cell, so merged cells no longer raise
'   v1.0 - Original version (date unknown), as ReportField
'   Full wording and older entries: ChangeLogs/WdFieldMapItem.txt (VBA-Utilities repo)
'=======================================================

' How far (points) a cell may stick out of a heading's width and still be under it
Private Const COLUMN_TOLERANCE As Single = 1.5

Private mParent As WdFieldMap
Private mRight As String
Private mBelow As String
Private mSummaryName As String
Private mCC As String
Private mLookup As WdFieldLookup
Private mOffset As Long
Private mParagraphs As Long
Private mAfter As String
Private mWholeCell As Boolean
Private mBelowTable As Boolean

'-------------------------------------------------------
' Sub: Class_Initialize
' Purpose:  Sets the defaults: wflRightOrBelow, Offset 1, Paragraphs 1
'
' Usage:
'   (runs on New WdFieldMapItem)
'-------------------------------------------------------
Private Sub Class_Initialize()
    mLookup = wflRightOrBelow
    mOffset = 1
    mParagraphs = 1
End Sub

'-------------------------------------------------------
' Property: ContentControlName (Get / Let) - default member
' Purpose:  Title of the content control the value is read from (source)
'           and written to (destination)
'
' Returns:
'   String - the current value
'
' Usage:
'   f.ContentControlName = "PatientName"
'-------------------------------------------------------
Public Property Get ContentControlName() As String
Attribute ContentControlName.VB_UserMemId = 0
    ContentControlName = mCC
End Property
'-------------------------------------------------------
' Property: ContentControlName (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - String: the new value
'
' Usage:
'   f.ContentControlName = "..."
'-------------------------------------------------------
Public Property Let ContentControlName(ByVal v As String)
    mCC = v
End Property

'-------------------------------------------------------
' Property: Right (Get / Let)
' Purpose:  Label whose right-hand table cell holds the value; for
'           wflParagraph, the paragraph label
'
' Returns:
'   String - the current value
'
' Usage:
'   f.Right = "Patient Name:"
'-------------------------------------------------------
Public Property Get Right() As String
    Right = mRight
End Property
'-------------------------------------------------------
' Property: Right (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   s - String: the new value
'
' Usage:
'   f.Right = "..."
'-------------------------------------------------------
Public Property Let Right(ByVal s As String)
    mRight = s
End Property

'-------------------------------------------------------
' Property: Below (Get / Let)
' Purpose:  Label whose table cell below holds the value; for wflColumn,
'           the column heading. When empty, Right is used instead
'
' Returns:
'   String - the current value
'
' Usage:
'   f.Below = "Allergies"
'-------------------------------------------------------
Public Property Get Below() As String
    Below = mBelow
End Property
'-------------------------------------------------------
' Property: Below (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   s - String: the new value
'
' Usage:
'   f.Below = "..."
'-------------------------------------------------------
Public Property Let Below(ByVal s As String)
    mBelow = s
End Property

'-------------------------------------------------------
' Property: SummaryName (Get / Let)
' Purpose:  The field's name in the map (WdFieldMap.Item / Remove by
'           name, the key in WdFieldMap.Values)
'
' Returns:
'   String - the current value
'
' Usage:
'   Debug.Print f.SummaryName
'-------------------------------------------------------
Public Property Get SummaryName() As String
    SummaryName = mSummaryName
End Property
'-------------------------------------------------------
' Property: SummaryName (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   s - String: the new value
'
' Usage:
'   f.SummaryName = "..."
'-------------------------------------------------------
Public Property Let SummaryName(ByVal s As String)
    mSummaryName = s
End Property

'-------------------------------------------------------
' Property: Lookup (Get / Let)
' Purpose:  Where the value is relative to its label (see the banner)
'
' Returns:
'   WdFieldLookup - the current value
'
' Usage:
'   f.Lookup = wflColumn
'-------------------------------------------------------
Public Property Get Lookup() As WdFieldLookup
    Lookup = mLookup
End Property
'-------------------------------------------------------
' Property: Lookup (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - WdFieldLookup: the new value
'
' Usage:
'   f.Lookup = wflParagraph
'-------------------------------------------------------
Public Property Let Lookup(ByVal v As WdFieldLookup)
    mLookup = v
End Property

'-------------------------------------------------------
' Property: Offset (Get / Let)
' Purpose:  Which cell right of the label holds the value (1 = the next)
'
' Returns:
'   Long - the current value
'
' Usage:
'   n = f.Offset
'-------------------------------------------------------
Public Property Get Offset() As Long
    Offset = mOffset
End Property
'-------------------------------------------------------
' Property: Offset (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - Long: the new value (below 1 is taken as 1)
'
' Usage:
'   f.Offset = 2
'-------------------------------------------------------
Public Property Let Offset(ByVal v As Long)
    If v < 1 Then v = 1
    mOffset = v
End Property

'-------------------------------------------------------
' Property: Paragraphs (Get / Let)
' Purpose:  wflParagraph: how many paragraphs of text to take; 0 = all up
'           to the next label of the map or a table
'
' Returns:
'   Long - the current value
'
' Usage:
'   n = f.Paragraphs
'-------------------------------------------------------
Public Property Get Paragraphs() As Long
    Paragraphs = mParagraphs
End Property
'-------------------------------------------------------
' Property: Paragraphs (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - Long: the new value (below 0 is taken as 0)
'
' Usage:
'   f.Paragraphs = 0
'-------------------------------------------------------
Public Property Let Paragraphs(ByVal v As Long)
    If v < 0 Then v = 0
    mParagraphs = v
End Property

'-------------------------------------------------------
' Property: After (Get / Let)
' Purpose:  Text the label must come after ("" = anywhere); when the
'           text is not in the document, the label is not looked for
'
' Returns:
'   String - the current value
'
' Usage:
'   f.After = "Physical Exam"
'-------------------------------------------------------
Public Property Get After() As String
    After = mAfter
End Property
'-------------------------------------------------------
' Property: After (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   s - String: the new value
'
' Usage:
'   f.After = "..."
'-------------------------------------------------------
Public Property Let After(ByVal s As String)
    mAfter = s
End Property

'-------------------------------------------------------
' Property: WholeCell (Get / Let)
' Purpose:  Table lookups only take a label that is its cell's whole text
'
' Returns:
'   Boolean - the current value
'
' Usage:
'   b = f.WholeCell
'-------------------------------------------------------
Public Property Get WholeCell() As Boolean
    WholeCell = mWholeCell
End Property
'-------------------------------------------------------
' Property: WholeCell (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - Boolean: the new value
'
' Usage:
'   f.WholeCell = True
'-------------------------------------------------------
Public Property Let WholeCell(ByVal v As Boolean)
    mWholeCell = v
End Property

'-------------------------------------------------------
' Property: BelowTable (Get / Let)
' Purpose:  Table lookups also take the paragraphs after the label's
'           table, up to the next table
'
' Returns:
'   Boolean - the current value
'
' Usage:
'   b = f.BelowTable
'-------------------------------------------------------
Public Property Get BelowTable() As Boolean
    BelowTable = mBelowTable
End Property
'-------------------------------------------------------
' Property: BelowTable (Let)
' Purpose:  Sets the value above
'
' Parameters:
'   v - Boolean: the new value
'
' Usage:
'   f.BelowTable = True
'-------------------------------------------------------
Public Property Let BelowTable(ByVal v As Boolean)
    mBelowTable = v
End Property

'-------------------------------------------------------
' Property: Parent (Get / Set)
' Purpose:  The WdFieldMap holding this field
'
' Returns:
'   WdFieldMap - the current value
'
' Usage:
'   Set m = f.Parent
'-------------------------------------------------------
Public Property Get Parent() As WdFieldMap
    Set Parent = mParent
End Property
'-------------------------------------------------------
' Property: Parent (Set)
' Purpose:  Sets the value above
'
' Parameters:
'   ParentObject - WdFieldMap: the new value
'
' Usage:
'   Set f.Parent = Map
'-------------------------------------------------------
Public Property Set Parent(ByVal ParentObject As WdFieldMap)
    Set mParent = ParentObject
End Property

'-------------------------------------------------------
' Sub: Initialize
' Purpose:  Links the field to its map (called by WdFieldMap.Add)
'
' Parameters:
'   ParentObject - WdFieldMap: the map holding this field
'
' Usage:
'   f.Initialize Me
'-------------------------------------------------------
Public Sub Initialize(ByVal ParentObject As WdFieldMap)
    Set mParent = ParentObject
End Sub

'-------------------------------------------------------
' Function: FindValue
' Purpose:  The field's value in a source document, or "" when there is
'           no usable one
'
' Description:
'   The content control first, then the label lookup Lookup names - see
'   the class banner - and, with BelowTable, the paragraphs after the
'   label's table. When the control sits inside the label's value cell
'   (ControlInLabelCell), that cell's whole text is taken instead of the
'   control's: text typed after the control in the cell ("95" in the
'   control, "%" after it) is kept. End-of-cell and paragraph marks are
'   trimmed from the end; lines and cells are joined with the map's
'   Separator.
'
' Parameters:
'   SDoc - Document: the source document
'
' Returns:
'   String - the value; "" when none is found
'
' Usage:
'   s = f.FindValue(SourceDoc)
'-------------------------------------------------------
Public Function FindValue(ByVal SDoc As Document) As String
    Dim v As Variant
    Dim s As String
    Dim CellText As String

    If SDoc Is Nothing Then Exit Function
    If Len(mCC) > 0 And ControlMayExist(mCC) Then
        v = Tools_Wd_MappedControl.GetContentControl(mCC, SDoc)
        If Not IsEmpty(v) Then
            s = Tidy(CStr(v))
            If Len(s) Then
                If ControlInLabelCell(SDoc) Then
                    CellText = LabelValue(SDoc)
                    If Len(CellText) Then s = CellText
                End If
                FindValue = s
                Exit Function
            End If
        End If
    End If
    FindValue = LabelValue(SDoc)
End Function

'-------------------------------------------------------
' Function: LabelValue
' Purpose:  The value the label lookup finds (Lookup, and BelowTable)
'
' Parameters:
'   SDoc - Document: the source document
'
' Returns:
'   String - the value; "" when none is found
'
' Usage:
'   s = LabelValue(SourceDoc)
'-------------------------------------------------------
Private Function LabelValue(ByVal SDoc As Document) As String
    Dim s As String
    Dim Lbl As String
    Dim Extra As String

    Select Case mLookup
    Case wflParagraph
        Lbl = FirstOf(mRight, mBelow)
        If Len(Lbl) Then LabelValue = ParagraphText(Lbl, SDoc)
        Exit Function
    Case wflColumn
        Lbl = FirstOf(mBelow, mRight)
        If Len(Lbl) Then s = ColumnText(Lbl, SDoc)
    Case wflRight
        Lbl = mRight
        If Len(Lbl) Then s = UsableCell(Lbl, 1, SDoc)
    Case wflBelow
        Lbl = FirstOf(mBelow, mRight)
        If Len(Lbl) Then s = UsableCell(Lbl, 2, SDoc)
    Case Else
        Lbl = mRight
        If Len(Lbl) Then s = UsableCell(Lbl, 1, SDoc)
        If Len(s) = 0 Then
            Lbl = FirstOf(mBelow, mRight)
            If Len(Lbl) Then s = UsableCell(Lbl, 2, SDoc)
        End If
    End Select
    If mBelowTable And Len(Lbl) > 0 Then
        Extra = BelowTableText(Lbl, SDoc)
        If Len(Extra) Then s = JoinValue(s, Extra)
    End If
    LabelValue = s
End Function

'-------------------------------------------------------
' Function: ControlInLabelCell
' Purpose:  Tells whether the field's content control sits inside the
'           cell its label lookup reads
'
' Description:
'   Only for the cell lookups (wflRightOrBelow, wflRight, wflBelow) of a
'   field with a label: the cell right of Right and / or the cell below
'   Below (or Right), as Lookup says. True when a control titled or
'   tagged ContentControlName lies wholly inside one of them. Any error
'   counts as False (the control's own text is then kept).
'
' Parameters:
'   SDoc - Document: the source document
'
' Returns:
'   Boolean - True when the control is in the label's value cell
'
' Usage:
'   If ControlInLabelCell(SDoc) Then s = LabelValue(SDoc)
'-------------------------------------------------------
Private Function ControlInLabelCell(ByVal SDoc As Document) As Boolean
    Dim Targets(1 To 2) As Word.Range
    Dim Ccs As Collection
    Dim Cc As Object
    Dim i As Long

    On Error GoTo Done
    Select Case mLookup
    Case wflRight
        If Len(mRight) Then Set Targets(1) = FindCellRange(mRight, 1, SDoc)
    Case wflBelow
        If Len(FirstOf(mBelow, mRight)) Then Set Targets(2) = FindCellRange(FirstOf(mBelow, mRight), 2, SDoc)
    Case wflRightOrBelow
        If Len(mRight) Then Set Targets(1) = FindCellRange(mRight, 1, SDoc)
        If Len(FirstOf(mBelow, mRight)) Then Set Targets(2) = FindCellRange(FirstOf(mBelow, mRight), 2, SDoc)
    Case Else
        Exit Function
    End Select
    If Targets(1) Is Nothing And Targets(2) Is Nothing Then Exit Function
    Set Ccs = Tools_Wd_MappedControl.FindCCs(mCC, SDoc)
    If Ccs Is Nothing Then Exit Function
    For Each Cc In Ccs
        For i = 1 To 2
            If Not Targets(i) Is Nothing Then
                If Cc.Range.Start >= Targets(i).Start And Cc.Range.End <= Targets(i).End Then
                    ControlInLabelCell = True
                    Exit Function
                End If
            End If
        Next
    Next
Done:
End Function

'-------------------------------------------------------
' Function: FillUsing
' Purpose:  Copies the field's value from a source document into the
'           destination's content control
'
' Parameters:
'   SDoc    - Document: the source document
'   ThisDoc - Document: the document whose content control is filled
'
' Returns:
'   Boolean - True when a value was found and written
'
' Usage:
'   If f.FillUsing(SourceDoc, ActiveDocument) Then n = n + 1
'-------------------------------------------------------
Public Function FillUsing(ByVal SDoc As Document, ByVal ThisDoc As Document) As Boolean
    Dim s As String
    Dim Ccs As Collection

    If ThisDoc Is Nothing Or Len(mCC) = 0 Then Exit Function
    Set Ccs = Tools_Wd_MappedControl.FindCCs(mCC, ThisDoc)
    If Ccs Is Nothing Then Exit Function
    If Ccs.Count = 0 Then Exit Function
    s = FindValue(SDoc)
    If Len(s) = 0 Then Exit Function
    On Error GoTo Failed
    Ccs(1).Range.Text = s
    FillUsing = True
    Exit Function
Failed:
    FillUsing = False
End Function

'-------------------------------------------------------
' Function: FirstOf
' Purpose:  The first of two texts that is not empty
'
' Parameters:
'   a - String: tried first
'   b - String: used when a is empty
'
' Returns:
'   String - a, or b when a is ""
'
' Usage:
'   lbl = FirstOf(mBelow, mRight)
'-------------------------------------------------------
Private Function FirstOf(ByVal a As String, ByVal b As String) As String
    If Len(a) Then FirstOf = a Else FirstOf = b
End Function

'-------------------------------------------------------
' Function: UsableCell
' Purpose:  Text of the cell right of / below a label, when it is usable
'
' Parameters:
'   Label - String: text to find (case-sensitive, in a table)
'   Mode  - Long: 1 the cell Offset cells to the right, 2 the cell below
'   Doc   - Document: where to look
'
' Returns:
'   String - the cell's text; "" when the label or cell is missing, the
'            cell is empty, or it holds a label (WdFieldMap.IsLabel)
'
' Usage:
'   s = UsableCell("DOB:", 1, Doc)
'-------------------------------------------------------
Private Function UsableCell(ByVal Label As String, ByVal Mode As Long, ByVal Doc As Document) As String
    Dim Rng As Word.Range
    Dim s As String

    Set Rng = FindCellRange(Label, Mode, Doc)
    If Rng Is Nothing Then Exit Function
    s = Tidy(Rng.Text)
    If Len(s) = 0 Then Exit Function
    If IsLabelText(s) Then Exit Function
    UsableCell = s
End Function

'-------------------------------------------------------
' Function: ParagraphText
' Purpose:  wflParagraph: the text after a paragraph label, and the
'           paragraphs that follow it
'
' Description:
'   The rest of the label's paragraph (leading spaces and ":" dropped)
'   counts as the first paragraph when it is not empty. A label inside a
'   table cell gives only that. Outside tables, further paragraphs are
'   added until Paragraphs are taken (0: no limit), and never past a
'   table or a paragraph that starts with a label of the map. Empty
'   paragraphs are skipped and not counted.
'
' Parameters:
'   Label - String: the paragraph label
'   Doc   - Document: where to look
'
' Returns:
'   String - the text, paragraphs joined with Separator; "" when the
'            label is not found or nothing follows it
'
' Usage:
'   s = ParagraphText("Surgeon:", Doc)
'-------------------------------------------------------
Private Function ParagraphText(ByVal Label As String, ByVal Doc As Document) As String
    Dim Rng As Word.Range
    Dim Para As Word.Paragraph
    Dim s As String
    Dim Out As String
    Dim n As Long

    Set Rng = FindLabel(Label, Doc, False)
    If Rng Is Nothing Then Exit Function
    Set Para = Rng.Paragraphs(1)
    s = Tidy(StripLead(Doc.Range(Rng.End, Para.Range.End).Text))
    If Len(s) Then Out = s: n = 1
    If Rng.Tables.Count > 0 Then ParagraphText = Out: Exit Function
    Do While mParagraphs = 0 Or n < mParagraphs
        Set Para = NextParagraph(Para)
        If Para Is Nothing Then Exit Do
        If Para.Range.Tables.Count > 0 Then Exit Do
        s = Tidy(Para.Range.Text)
        If Len(s) Then
            If StartsWithLabelText(s) Then Exit Do
            Out = JoinValue(Out, s)
            n = n + 1
        End If
    Loop
    ParagraphText = Out
End Function

'-------------------------------------------------------
' Function: BelowTableText
' Purpose:  BelowTable: the paragraphs after the table that holds a label
'
' Description:
'   Starts at the paragraph right after the table of the label's first
'   suitable match (FindLabel, as the table lookup found it) and takes
'   every paragraph up to the next table (the end of the document when
'   none follows). Labels of the map do not stop it: free text often
'   starts with one ("Neurology records..." starts with "Neuro").
'   Empty paragraphs are skipped. Paragraphs is not a limit here.
'
' Parameters:
'   Label - String: the table label
'   Doc   - Document: where to look
'
' Returns:
'   String - the paragraphs joined with Separator; "" when the label is
'            not found in a table or no text follows the table
'
' Usage:
'   s = BelowTableText("HPI", Doc)
'-------------------------------------------------------
Private Function BelowTableText(ByVal Label As String, ByVal Doc As Document) As String
    Dim Rng As Word.Range
    Dim TableEnd As Long
    Dim Para As Word.Paragraph
    Dim s As String
    Dim Out As String

    Set Rng = FindLabel(Label, Doc, True)
    If Rng Is Nothing Then Exit Function
    TableEnd = Rng.Tables(1).Range.End
    If TableEnd >= Doc.Content.End Then Exit Function
    Set Para = Doc.Range(TableEnd, TableEnd).Paragraphs(1)
    Do Until Para Is Nothing
        If Para.Range.Tables.Count > 0 Then Exit Do
        s = Tidy(Para.Range.Text)
        If Len(s) Then Out = JoinValue(Out, s)
        Set Para = NextParagraph(Para)
    Loop
    BelowTableText = Out
End Function

'-------------------------------------------------------
' Function: ColumnText
' Purpose:  wflColumn: every usable cell under a heading, to the end of
'           its table
'
' Description:
'   The heading's left and right edges are measured by adding up the
'   widths of the cells before it in its row. In each row below, a cell
'   is taken when it starts within those edges (COLUMN_TOLERANCE points
'   of slack), so a heading merged over two cells takes both, and a row
'   merged across the table goes to the heading it starts under (the
'   first). Empty cells and cells with only
'   unticked checkboxes are skipped (CellValue); a cell holding a label
'   ends the column. The table's cells are read once per document and
'   shared by every column field (TableCells).
'
' Parameters:
'   Label - String: the column heading
'   Doc   - Document: where to look
'
' Returns:
'   String - the cells' text joined with Separator; "" when the heading
'            is not found or nothing is under it
'
' Usage:
'   s = ColumnText("NECK", Doc)
'-------------------------------------------------------
Private Function ColumnText(ByVal Label As String, ByVal Doc As Document) As String
    Dim Rng As Word.Range
    Dim Grid As Variant
    Dim R0 As Long, K0 As Long, i As Long
    Dim X0 As Single, x1 As Single
    Dim Found As Boolean
    Dim s As String
    Dim Out As String

    Set Rng = FindLabel(Label, Doc, True)
    If Rng Is Nothing Then Exit Function
    With Rng.Cells(1)
        R0 = .RowIndex
        K0 = .ColumnIndex
    End With
    Grid = TableCells(Rng.Tables(1))
    If Not IsArray(Grid) Then Exit Function
    For i = LBound(Grid) To UBound(Grid)
        If Grid(i)(0) = R0 And Grid(i)(1) = K0 Then
            X0 = Grid(i)(2)
            x1 = X0 + Grid(i)(3)
            Found = True
            Exit For
        End If
    Next
    If Not Found Then Exit Function
    For i = LBound(Grid) To UBound(Grid)
        If Grid(i)(0) > R0 Then
            If Grid(i)(2) >= X0 - COLUMN_TOLERANCE And Grid(i)(2) < x1 - COLUMN_TOLERANCE Then
                s = Grid(i)(4)
                If Len(s) Then
                    If IsLabelText(s) Then Exit For
                    Out = JoinValue(Out, s)
                End If
            End If
        End If
    Next
    ColumnText = Out
End Function

'-------------------------------------------------------
' Function: TableCells
' Purpose:  A table's cells, read once per document
'
' Description:
'   While the map reads a document (WdFieldMap.CachedCells / CacheCells)
'   a table is read the first time a column field needs it; later fields
'   get the copy. Otherwise it is read every time.
'
' Parameters:
'   T - Word.Table: the table
'
' Returns:
'   Variant - ReadTableCells' array; Empty for a table without cells
'
' Usage:
'   Grid = TableCells(Rng.Tables(1))
'-------------------------------------------------------
Private Function TableCells(ByVal t As Word.Table) As Variant
    Dim Key As String
    Dim v As Variant

    Key = CStr(t.Range.Start) & "-" & CStr(t.Range.End)
    If Not mParent Is Nothing Then
        If mParent.CachedCells(Key, v) Then TableCells = v: Exit Function
    End If
    v = ReadTableCells(t)
    If Not mParent Is Nothing Then mParent.CacheCells Key, v
    TableCells = v
End Function

'-------------------------------------------------------
' Function: ReadTableCells
' Purpose:  Every cell of a table: where it is and what it holds
'
' Description:
'   Row by row, cell by cell (Table.Cell, so merged cells do not raise).
'   A cell's left edge is the summed width of the cells before it in its
'   row. Its value is CellValue's (checkbox cells only when ticked).
'
' Parameters:
'   T - Word.Table: the table
'
' Returns:
'   Variant - 0-based array of Array(row, cell index, left, width, value),
'             in reading order; Empty when the table has no cells
'
' Usage:
'   v = ReadTableCells(T)
'-------------------------------------------------------
Private Function ReadTableCells(ByVal t As Word.Table) As Variant
    Dim Coll As Collection
    Dim c As Word.Cell
    Dim r As Long, k As Long, n As Long, i As Long
    Dim x As Single, w As Single
    Dim Arr() As Variant

    Set Coll = New Collection
    n = t.Rows.Count
    For r = 1 To n
        x = 0
        k = 1
        Set c = TableCell(t, r, k)
        Do While Not c Is Nothing
            w = c.Width
            Coll.Add Array(r, k, x, w, CellValue(c))
            x = x + w
            k = k + 1
            Set c = TableCell(t, r, k)
        Loop
    Next
    If Coll.Count = 0 Then Exit Function
    ReDim Arr(0 To Coll.Count - 1)
    For i = 1 To Coll.Count
        Arr(i - 1) = Coll(i)
    Next
    ReadTableCells = Arr
End Function

'-------------------------------------------------------
' Function: CellValue
' Purpose:  A cell's text for wflColumn, honouring its checkboxes
'
' Description:
'   Checkboxes are read from the symbols a box shows, which is one call
'   to Word per cell instead of one per control: an empty box (U+2610)
'   is unticked; a ticked one shows U+2611, U+2612, U+229E or U+22A0
'   (checkbox content controls and typed boxes alike). A cell with a box
'   counts only when one is ticked, and then without the symbols. A cell
'   without boxes gives its text.
'
' Parameters:
'   c - Word.Cell: the cell
'
' Returns:
'   String - the text (Tidy); "" for an empty cell or only unticked boxes
'
' Usage:
'   s = CellValue(T.Cell(2, 1))
'-------------------------------------------------------
Private Function CellValue(ByVal c As Word.Cell) As String
    Dim s As String
    Dim Sym As Variant
    Dim HasBox As Boolean
    Dim Ticked As Boolean

    s = c.Range.Text
    For Each Sym In Array(&H2610, &H2611, &H2612, &H229E, &H22A0)
        If InStr(1, s, ChrW$(Sym), vbBinaryCompare) > 0 Then
            HasBox = True
            If Sym <> &H2610 Then Ticked = True
            s = Replace(s, ChrW$(Sym), "")
        End If
    Next
    If HasBox And Not Ticked Then Exit Function
    CellValue = Tidy(s)
End Function

'-------------------------------------------------------
' Function: TableCell
' Purpose:  A table's cell, or Nothing when the row has no such cell
'
' Parameters:
'   T   - Word.Table: the table
'   Row - Long: the row
'   Col - Long: the cell's index in that row
'
' Returns:
'   Word.Cell - the cell; Nothing when there is none
'
' Usage:
'   Set c = TableCell(T, 2, 5)
'-------------------------------------------------------
Private Function TableCell(ByVal t As Word.Table, ByVal Row As Long, ByVal Col As Long) As Word.Cell
    On Error Resume Next
    Set TableCell = t.Cell(Row, Col)
    If Err.Number <> 0 Then Set TableCell = Nothing
    On Error GoTo 0
End Function

'-------------------------------------------------------
' Function: NextParagraph
' Purpose:  The paragraph after another, or Nothing at the end
'
' Parameters:
'   Para - Word.Paragraph: the current paragraph
'
' Returns:
'   Word.Paragraph - the next one; Nothing when there is none
'
' Usage:
'   Set Para = NextParagraph(Para)
'-------------------------------------------------------
Private Function NextParagraph(ByVal Para As Word.Paragraph) As Word.Paragraph
    On Error Resume Next
    Set NextParagraph = Para.Next
    If Err.Number <> 0 Then Set NextParagraph = Nothing
    On Error GoTo 0
End Function

'-------------------------------------------------------
' Function: IsLabelText
' Purpose:  WdFieldMap.IsLabel, or False when the field has no map
'
' Parameters:
'   s - String: the text
'
' Returns:
'   Boolean - True for a label
'
' Usage:
'   If IsLabelText(s) Then Exit Function
'-------------------------------------------------------
Private Function IsLabelText(ByVal s As String) As Boolean
    If Not mParent Is Nothing Then IsLabelText = mParent.IsLabel(s)
End Function

'-------------------------------------------------------
' Function: StartsWithLabelText
' Purpose:  WdFieldMap.StartsWithLabel, or False when the field has no map
'
' Parameters:
'   s - String: the text
'
' Returns:
'   Boolean - True when it starts with a label of the map
'
' Usage:
'   If StartsWithLabelText(s) Then Exit Do
'-------------------------------------------------------
Private Function StartsWithLabelText(ByVal s As String) As Boolean
    If Not mParent Is Nothing Then StartsWithLabelText = mParent.StartsWithLabel(s)
End Function

'-------------------------------------------------------
' Function: Separator
' Purpose:  The map's Separator, or vbCr when the field has no map
'
' Returns:
'   String - the separator
'
' Usage:
'   sep = Separator
'-------------------------------------------------------
Private Function Separator() As String
    If mParent Is Nothing Then Separator = vbCr Else Separator = mParent.Separator
End Function

'-------------------------------------------------------
' Function: JoinValue
' Purpose:  Appends a piece to a value with the separator between
'
' Parameters:
'   a - String: the value so far ("" none)
'   b - String: the piece to add
'
' Returns:
'   String - a & Separator & b, or b when a is ""
'
' Usage:
'   Out = JoinValue(Out, s)
'-------------------------------------------------------
Private Function JoinValue(ByVal a As String, ByVal b As String) As String
    If Len(a) Then JoinValue = a & Separator & b Else JoinValue = b
End Function

'-------------------------------------------------------
' Function: Tidy
' Purpose:  A raw cell, control or paragraph text as a value
'
' Description:
'   Trailing end-of-cell and paragraph marks and outer spaces go
'   (CleanCellText). With a Separator other than vbCr, every line
'   break, paragraph mark and end-of-cell mark inside becomes the
'   separator, each line is trimmed and empty lines are dropped.
'
' Parameters:
'   s - String: raw text
'
' Returns:
'   String - the value
'
' Usage:
'   s = Tidy(Rng.Text)
'-------------------------------------------------------
Private Function Tidy(ByVal s As String) As String
    Dim Parts() As String
    Dim i As Long
    Dim Out As String

    s = CleanCellText(s)
    If Separator = vbCr Then Tidy = s: Exit Function
    s = Replace(s, vbCrLf, vbCr)
    s = Replace(s, vbLf, vbCr)
    s = Replace(s, Chr$(11), vbCr)
    s = Replace(s, Chr$(7), vbCr)
    Parts = Split(s, vbCr)
    For i = LBound(Parts) To UBound(Parts)
        If Len(Trim$(Parts(i))) Then Out = JoinValue(Out, Trim$(Parts(i)))
    Next
    Tidy = Out
End Function

'-------------------------------------------------------
' Function: StripLead
' Purpose:  A text without the spaces, tabs and ":" it starts with
'
' Parameters:
'   s - String: the text after a paragraph label
'
' Returns:
'   String - the text from its first other character
'
' Usage:
'   s = StripLead(": Jane Doe MD")      ' "Jane Doe MD"
'-------------------------------------------------------
Private Function StripLead(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case VBA.Left$(s, 1)
        Case " ", ":", vbTab, Chr$(160)
            s = Mid$(s, 2)
        Case Else
            Exit Do
        End Select
    Loop
    StripLead = s
End Function

'-------------------------------------------------------
' Function: CleanCellText
' Purpose:  A cell's or control's text without end-of-cell marks,
'           paragraph marks and outer spaces
'
' Parameters:
'   s - String: raw text
'
' Returns:
'   String - the cleaned text
'
' Usage:
'   s = CleanCellText(Rng.Text)
'-------------------------------------------------------
Private Function CleanCellText(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case VBA.Right$(s, 1)
        Case Chr$(7), Chr$(13), Chr$(10)
            s = VBA.Left$(s, Len(s) - 1)
        Case Else
            Exit Do
        End Select
    Loop
    CleanCellText = Trim$(s)
End Function

'-------------------------------------------------------
' Function: FindCellRange
' Purpose:  The table cell right of, or below, a label
'
' Parameters:
'   What - String: the label
'   Mode - Long: 1 Offset cells right, 2 below
'   Doc  - Document: where to look
'
' Returns:
'   Word.Range - the cell's range; Nothing when the label is not found
'                in a table, or there is no such cell
'
' Usage:
'   Set Rng = FindCellRange("DOB:", 2, Doc)
'-------------------------------------------------------
Private Function FindCellRange(ByVal What As String, ByVal Mode As Long, ByVal Doc As Document) As Word.Range
    Dim Rng As Word.Range

    Set Rng = FindLabel(What, Doc, True)
    If Rng Is Nothing Then Exit Function
    On Error GoTo NoCell
    If Mode = 1 Then
        Set FindCellRange = MoveRight(Rng)
    Else
        Set FindCellRange = MoveDown(Rng)
    End If
    Exit Function
NoCell:
    Set FindCellRange = Nothing
End Function

'-------------------------------------------------------
' Function: FindLabel
' Purpose:  The first match of a label that suits the lookup
'
' Description:
'   Searches case-sensitively from the end of the first match of After
'   (the whole document when After is ""; nothing when After is not
'   found). InTable: the first match inside a table - with WholeCell, one
'   that is its cell's whole text. Otherwise the first match that starts
'   its paragraph (only spaces and tabs before it), in a table or not.
'   Each search starts afresh after the last match, and the loop stops
'   when a match does not move past the previous one (a collapsed range
'   at a cell end can find the same text again). A label the map knows
'   is absent (WdFieldMap.HasText) is not searched for.
'
' Parameters:
'   Label   - String: the label
'   Doc     - Document: where to look
'   InTable - Boolean: True for table lookups, False for wflParagraph
'
' Returns:
'   Word.Range - the match; Nothing when none suits
'
' Usage:
'   Set Rng = FindLabel("DOB:", Doc, True)
'-------------------------------------------------------
Private Function FindLabel(ByVal Label As String, ByVal Doc As Document, ByVal InTable As Boolean) As Word.Range
    Dim Rng As Word.Range
    Dim Pos As Long
    Dim DocEnd As Long
    Dim Suits As Boolean

    If Not TextMayExist(Label) Then Exit Function
    Pos = SearchStart(Doc)
    If Pos < 0 Then Exit Function
    DocEnd = Doc.Content.End
    Do While Pos < DocEnd
        Set Rng = Doc.Range(Pos, DocEnd)
        With Rng.Find
            .ClearFormatting
            .Text = Label
            .Forward = True
            .Wrap = wdFindStop
            .MatchCase = True
            .MatchWildcards = False
            If Not .Execute Then Exit Function
        End With
        If Rng.End <= Pos Then Exit Function
        If InTable Then
            Suits = (Rng.Tables.Count > 0)
            If Suits And mWholeCell Then
                Suits = (CleanCellText(Rng.Cells(1).Range.Text) = Trim$(Label))
            End If
        Else
            Suits = AtParagraphStart(Rng)
        End If
        If Suits Then
            Set FindLabel = Rng
            Exit Function
        End If
        Pos = Rng.End
    Loop
End Function

'-------------------------------------------------------
' Function: TextMayExist
' Purpose:  WdFieldMap.HasText, or True when the field has no map
'
' Parameters:
'   s - String: a label
'
' Returns:
'   Boolean - False only when the document being read lacks it
'
' Usage:
'   If Not TextMayExist(Label) Then Exit Function
'-------------------------------------------------------
Private Function TextMayExist(ByVal s As String) As Boolean
    If mParent Is Nothing Then TextMayExist = True Else TextMayExist = mParent.HasText(s)
End Function

'-------------------------------------------------------
' Function: ControlMayExist
' Purpose:  WdFieldMap.HasControl, or True when the field has no map
'
' Parameters:
'   s - String: a content control title
'
' Returns:
'   Boolean - False only when the document being read lacks it
'
' Usage:
'   If ControlMayExist(mCC) Then ...
'-------------------------------------------------------
Private Function ControlMayExist(ByVal s As String) As Boolean
    If mParent Is Nothing Then ControlMayExist = True Else ControlMayExist = mParent.HasControl(s)
End Function

'-------------------------------------------------------
' Function: SearchStart
' Purpose:  Where label searches begin: after the first match of After
'
' Parameters:
'   Doc - Document: where to look
'
' Returns:
'   Long - 0 when After is ""; the end of its first match; -1 when After
'          is not found
'
' Usage:
'   StartAt = SearchStart(Doc)
'-------------------------------------------------------
Private Function SearchStart(ByVal Doc As Document) As Long
    Dim Rng As Word.Range

    If Len(mAfter) = 0 Then Exit Function
    SearchStart = -1
    If Not TextMayExist(mAfter) Then Exit Function
    Set Rng = Doc.Content
    With Rng.Find
        .ClearFormatting
        .Text = mAfter
        .Forward = True
        .Wrap = wdFindStop
        .MatchCase = True
        .MatchWildcards = False
        If .Execute Then SearchStart = Rng.End
    End With
End Function

'-------------------------------------------------------
' Function: AtParagraphStart
' Purpose:  Tells whether a range starts its paragraph
'
' Parameters:
'   Rng - Word.Range: the match
'
' Returns:
'   Boolean - True when only spaces and tabs come before it in its
'             paragraph
'
' Usage:
'   If AtParagraphStart(Rng) Then ...
'-------------------------------------------------------
Private Function AtParagraphStart(ByVal Rng As Word.Range) As Boolean
    Dim s As String

    s = Rng.Document.Range(Rng.Paragraphs(1).Range.Start, Rng.Start).Text
    s = Replace(s, vbTab, "")
    AtParagraphStart = (Len(Trim$(s)) = 0)
End Function

'-------------------------------------------------------
' Function: MoveRight
' Purpose:  The cell Offset cells to the right of a range in a table
'
' Description:
'   Table.Cell(row, cell index) with the range's RowIndex / ColumnIndex:
'   works in tables with merged cells, where Rows(n) and Columns(n)
'   raise.
'
' Parameters:
'   Rng - Word.Range: inside a table cell
'
' Returns:
'   Word.Range - that cell in the row (raises when there is none)
'
' Usage:
'   Set c = MoveRight(Rng)
'-------------------------------------------------------
Private Function MoveRight(ByVal Rng As Word.Range) As Word.Range
    With Rng.Cells(1)
        Set MoveRight = Rng.Tables(1).Cell(.RowIndex, .ColumnIndex + mOffset).Range
    End With
End Function

'-------------------------------------------------------
' Function: MoveDown
' Purpose:  The cell below a range in a table (same cell index, next row)
'
' Parameters:
'   Rng - Word.Range: inside a table cell
'
' Returns:
'   Word.Range - the cell in the next row (raises when there is none)
'
' Usage:
'   Set c = MoveDown(Rng)
'-------------------------------------------------------
Private Function MoveDown(ByVal Rng As Word.Range) As Word.Range
    With Rng.Cells(1)
        Set MoveDown = Rng.Tables(1).Cell(.RowIndex + 1, .ColumnIndex).Range
    End With
End Function
