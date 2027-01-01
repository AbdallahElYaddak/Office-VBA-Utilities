Attribute VB_Name = "Tools_Xl_Links"
Option Explicit

'=======================================================
' Module: Tools_Xl_Links
' Library: VBA-Utilities
' Purpose: List a workbook's links to other workbooks: where each one is and what it points to
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   ListLinks returns every link from a workbook to another workbook as
'   a 2-D array, one row per link under a header row. It looks in the
'   places LinkScope names: cell formulas, defined names, data
'   validation, conditional formats, chart series and titles, and
'   hyperlinks. WriteLinks writes that array to a sheet.
'
'   Formulas are matched against Workbook.LinkSources: only workbooks
'   Excel itself counts as link sources are listed, each reference to
'   one gets its own row (two in one formula give two rows; the same
'   reference twice gives one), and text inside a string literal, such
'   as ="[x]!", is never taken for a link. Hyperlinks are not link
'   sources: HyperlinkKind chooses which of them to list, by target. A
'   hyperlink to a place in the same workbook is never listed.
'
'   Excel 16 refuses to set a validation formula or a conditional format
'   formula that refers to another workbook (a validation list through a
'   name that does is refused too; measured 26-11-23), so lsValidation
'   and lsConditionalFormats find links only in files that already hold
'   such formulas.
'
'   Columns of the array (row 0 holds these headers):
'     0 Place            Cell, Name, Validation, Conditional format,
'                        Chart or Hyperlink
'     1 Sheet            sheet that holds it ("" for a workbook-level
'                        name)
'     2 Item             cell or range address, name, "Chart 1, series 2",
'                        "Chart 1, title"
'     3 Linked workbook  full path; for a hyperlink its address as Excel
'                        stores it, which may be relative
'     4 Linked sheet     "" for a link to a workbook-level name
'     5 Linked range     address or name in the linked workbook
'     6 Formula          the whole formula; for a hyperlink
'                        Address#SubAddress
'
'   Not covered (no LinkScope member): pivot caches, the linked cells and
'   fill ranges of form controls and ActiveX controls, shape formulas (a
'   picture or text box linked to a cell), query tables and
'   connections, the text inside a HYPERLINK() formula, and OLE/DDE
'   links. To delete names that point to other workbooks, see
'   Tools_Xl_Cells.DeleteNames with nkExternal.
'
' Usage:
'   v = ListLinks()                                 ' active workbook, every place, hyperlinks to workbooks
'   v = ListLinks(Wb, lsCells Or lsNames)           ' cell formulas and names only
'   v = ListLinks(Wb, lsHyperlinks, hkAll)          ' every hyperlink that leaves the workbook
'   For r = 1 To UBound(v, 1): Debug.Print v(r, 2), v(r, 3): Next   ' row 0 is the header
'   WriteLinks                                      ' list on a new sheet "Links" of the active workbook
'   WriteLinks Target:=Report.Range("B2"), Wb:=Wb   ' list Wb's links from B2 of another sheet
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
'   v1.0 - 26-11-23
'       * Original version: rewrite of File Path Extraction2
'         (ListSheetLinksX, from Pending), which listed the active
'         sheet's cell formulas only and misread several of them.
'   Full wording and older entries: ChangeLogs/Tools_Xl_Links.txt (VBA-Utilities repo)
'=======================================================

' Where ListLinks looks. Combine with Or.
Public Enum LinkScope
    lsCells = 1                 ' cell formulas
    lsNames = 2                 ' defined names (RefersTo)
    lsValidation = 4            ' data validation formulas
    lsConditionalFormats = 8    ' conditional format formulas
    lsCharts = 16               ' chart series formulas and chart titles
    lsHyperlinks = 32           ' hyperlinks; which ones: HyperlinkKind
    lsAll = 63
End Enum

' Which hyperlinks ListLinks lists, by target. Combine with Or. A
' hyperlink to a place in the same workbook is never listed.
Public Enum HyperlinkKind
    hkWorkbooks = 1     ' Excel workbooks: .xls .xlsx .xlsm .xlsb .xlt .xltx .xltm .xla .xlam
    hkFiles = 2         ' any other file: a local, UNC or relative path, or file:
    hkWeb = 4           ' http:, https:, ftp:
    hkMail = 8          ' mailto:
    hkOther = 16        ' any other scheme (news:, tel:, an application's own)
    hkAll = 31
End Enum

Private Const MODULE_NAME As String = "Tools_Xl_Links"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private Const COL_COUNT As Long = 7

' Characters that end a reference in a formula; DELIMITERS adds ":",
' which may stand before a reference but also joins the two ends of a range
Private Const STOPS As String = " =+-*/^&,;(){}<>%@" & vbCr & vbLf
Private Const DELIMITERS As String = STOPS & ":"

Private Const WORKBOOK_EXTENSIONS As String = "|xls|xlsx|xlsm|xlsb|xlt|xltx|xltm|xla|xlam|"
'=======================================================
' Function: ListLinks
' Purpose: List a workbook's links to other workbooks
'
' Description:
'   Looks in the places Scope names and returns one row per link. Cell,
'   name, validation, conditional format and chart formulas are read
'   only when Wb has Excel link sources at all. An error in one place
'   (a sheet, a name, a chart) is logged and the rest is still listed.
'
' Parameters:
'   Wb         - the workbook to look in. Default: the active workbook.
'   Scope      - where to look, LinkScope members combined with Or.
'                Default lsAll.
'   Hyperlinks - which hyperlinks to list when Scope has lsHyperlinks,
'                HyperlinkKind members combined with Or. Default
'                hkWorkbooks.
'
' Returns:
'   Variant - a 2-D array (0 To n, 0 To 6): row 0 the column headers,
'             rows 1 To n the links (columns in the module banner).
'             With no links, or no workbook open, row 0 alone.
'
' Usage:
'   v = ListLinks(ThisWorkbook, lsAll, hkWorkbooks Or hkFiles)
'   If UBound(v, 1) = 0 Then MsgBox "No links"
'=======================================================
Public Function ListLinks(Optional ByVal Wb As Workbook = Nothing, _
    Optional ByVal Scope As LinkScope = lsAll, _
    Optional ByVal Hyperlinks As HyperlinkKind = hkWorkbooks) As Variant
    Const PROC_NAME As String = "ListLinks"
    Dim Found As Collection
    Dim Paths As Variant
    Dim FileNames() As String
    Dim i As Long

    Set Found = New Collection
    On Error GoTo ErrorHandler
    If Wb Is Nothing Then Set Wb = ActiveWorkbook
    If Wb Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No workbook given and none is active"
    Else
        Paths = Wb.LinkSources(xlExcelLinks)
        If IsArray(Paths) Then
            ReDim FileNames(LBound(Paths) To UBound(Paths))
            For i = LBound(Paths) To UBound(Paths)
                FileNames(i) = LCase$(FileNameOf(CStr(Paths(i))))
            Next i
            If (Scope And lsCells) <> 0 Then ScanCells Wb, Paths, FileNames, Found
            If (Scope And lsNames) <> 0 Then ScanNames Wb, Paths, FileNames, Found
            If (Scope And lsValidation) <> 0 Then ScanValidation Wb, Paths, FileNames, Found
            If (Scope And lsConditionalFormats) <> 0 Then ScanConditionalFormats Wb, Paths, FileNames, Found
            If (Scope And lsCharts) <> 0 Then ScanCharts Wb, Paths, FileNames, Found
        End If
        If (Scope And lsHyperlinks) <> 0 Then ScanHyperlinks Wb, Hyperlinks, Found
    End If
    ListLinks = RowsToArray(Found)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    ListLinks = RowsToArray(Found)
End Function
'=======================================================
' Sub: WriteLinks
' Purpose: Write ListLinks' list to a sheet
'
' Description:
'   Writes the header row and one row per link from Target, as text
'   (the cells get the "@" number format, so a formula column stays
'   text and links nothing), bolds the header and fits the column
'   widths. With no Target it adds a sheet at the end of Wb, named
'   "Links" when that name is free (otherwise Excel's own name), and
'   writes from its A1; adding the sheet makes it the active sheet.
'   Errors are logged.
'
' Parameters:
'   Target     - the top-left cell to write from. Default: A1 of a new
'                sheet in Wb.
'   Wb         - the workbook whose links to list. Default: the active
'                workbook (not Target's workbook).
'   Scope      - as ListLinks. Default lsAll.
'   Hyperlinks - as ListLinks. Default hkWorkbooks.
'
' Usage:
'   WriteLinks                                          ' new sheet "Links" in the active workbook
'   WriteLinks Report.Range("A3"), Wb, lsCells Or lsNames
'=======================================================
Public Sub WriteLinks(Optional ByVal Target As Range = Nothing, _
    Optional ByVal Wb As Workbook = Nothing, _
    Optional ByVal Scope As LinkScope = lsAll, _
    Optional ByVal Hyperlinks As HyperlinkKind = hkWorkbooks)
    Const PROC_NAME As String = "WriteLinks"
    Dim Data As Variant
    Dim Block As Range
    Dim Ws As Worksheet

    On Error GoTo ErrorHandler
    If Wb Is Nothing Then Set Wb = ActiveWorkbook
    If Wb Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No workbook given and none is active"
        Exit Sub
    End If
    Data = ListLinks(Wb, Scope, Hyperlinks)
    If Target Is Nothing Then
        Set Ws = Wb.Worksheets.Add(After:=Wb.Sheets(Wb.Sheets.Count))
        On Error Resume Next
        Ws.Name = "Links"           ' taken: Excel's own name stays
        On Error GoTo ErrorHandler
        Set Target = Ws.Range("A1")
    End If
    Set Block = Target.Cells(1, 1).Resize(UBound(Data, 1) + 1, COL_COUNT)
    Block.NumberFormat = "@"
    Block.Value = Data
    Block.Rows(1).Font.Bold = True
    Block.Columns.AutoFit
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub
'-------------------------------------------------------
' Sub: ScanCells
' Purpose: Add the links in every worksheet's cell formulas
'
' Parameters:
'   Wb        - workbook to look in
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Found     - collection the rows are added to
'
' Usage:
'   ScanCells Wb, Paths, FileNames, Found
'-------------------------------------------------------
Private Sub ScanCells(ByVal Wb As Workbook, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal Found As Collection)
    Const PROC_NAME As String = "ScanCells"
    Dim Ws As Worksheet
    Dim Formulas As Range
    Dim Area As Range
    Dim F As Variant
    Dim SheetName As String
    Dim r As Long
    Dim c As Long

    On Error GoTo ErrorHandler
    For Each Ws In Wb.Worksheets
        SheetName = Ws.Name
        Set Formulas = SpecialCellsOrNothing(Ws.UsedRange, xlCellTypeFormulas)
        If Not Formulas Is Nothing Then
            For Each Area In Formulas.Areas
                F = Area.Formula
                If IsArray(F) Then
                    For r = 1 To UBound(F, 1)
                        For c = 1 To UBound(F, 2)
                            AddFormulaLinks Found, Paths, FileNames, "Cell", SheetName, _
                                Area.Cells(r, c).Address(False, False), CStr(F(r, c))
                        Next c
                    Next r
                Else
                    AddFormulaLinks Found, Paths, FileNames, "Cell", SheetName, _
                        Area.Address(False, False), CStr(F)
                End If
            Next Area
        End If
NextSheet:
    Next Ws
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Sheet """ & SheetName & """, error " & Err.Number & ": " & Err.Description
    Resume NextSheet
End Sub
'-------------------------------------------------------
' Sub: ScanNames
' Purpose: Add the links in every defined name's RefersTo, hidden names
'          included
'
' Parameters:
'   Wb        - workbook to look in
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Found     - collection the rows are added to
'
' Usage:
'   ScanNames Wb, Paths, FileNames, Found
'-------------------------------------------------------
Private Sub ScanNames(ByVal Wb As Workbook, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal Found As Collection)
    Const PROC_NAME As String = "ScanNames"
    Dim Nm As Name
    Dim NameText As String
    Dim SheetName As String

    On Error GoTo ErrorHandler
    For Each Nm In Wb.Names
        NameText = Nm.Name
        SheetName = vbNullString
        If TypeOf Nm.Parent Is Worksheet Then SheetName = Nm.Parent.Name
        AddFormulaLinks Found, Paths, FileNames, "Name", SheetName, _
            Mid$(NameText, InStrRev(NameText, "!") + 1), Nm.RefersTo
NextName:
    Next Nm
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Name """ & NameText & """, error " & Err.Number & ": " & Err.Description
    Resume NextName
End Sub
'-------------------------------------------------------
' Sub: ScanValidation
' Purpose: Add the links in every worksheet's data validation formulas
'
' Description:
'   One row per block of cells that share a validation (an area of
'   SpecialCells(xlCellTypeAllValidation)); an area whose cells differ
'   is read cell by cell.
'
' Parameters:
'   Wb        - workbook to look in
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Found     - collection the rows are added to
'
' Usage:
'   ScanValidation Wb, Paths, FileNames, Found
'-------------------------------------------------------
Private Sub ScanValidation(ByVal Wb As Workbook, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal Found As Collection)
    Const PROC_NAME As String = "ScanValidation"
    Dim Ws As Worksheet
    Dim Checked As Range
    Dim Area As Range
    Dim Cell As Range
    Dim SheetName As String

    On Error GoTo ErrorHandler
    For Each Ws In Wb.Worksheets
        SheetName = Ws.Name
        Set Checked = SpecialCellsOrNothing(Ws.Cells, xlCellTypeAllValidation)
        If Not Checked Is Nothing Then
            For Each Area In Checked.Areas
                If IsOneValidation(Area) Then
                    AddValidationLinks Found, Paths, FileNames, SheetName, Area
                Else
                    For Each Cell In Area.Cells
                        AddValidationLinks Found, Paths, FileNames, SheetName, Cell
                    Next Cell
                End If
            Next Area
        End If
NextSheet:
    Next Ws
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Sheet """ & SheetName & """, error " & Err.Number & ": " & Err.Description
    Resume NextSheet
End Sub
'-------------------------------------------------------
' Sub: AddValidationLinks
' Purpose: Add the links in one block's validation Formula1 and Formula2
'
' Parameters:
'   Found     - collection the rows are added to
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   SheetName - sheet of Rng
'   Rng       - cells that share one validation
'
' Usage:
'   AddValidationLinks Found, Paths, FileNames, Ws.Name, Area
'-------------------------------------------------------
Private Sub AddValidationLinks(ByVal Found As Collection, ByRef Paths As Variant, _
    ByRef FileNames() As String, ByVal SheetName As String, ByVal Rng As Range)
    Dim Item As String

    Item = Rng.Address(False, False)
    AddFormulaLinks Found, Paths, FileNames, "Validation", SheetName, Item, PropertyText(Rng.Validation, "Formula1")
    AddFormulaLinks Found, Paths, FileNames, "Validation", SheetName, Item, PropertyText(Rng.Validation, "Formula2")
End Sub
'-------------------------------------------------------
' Function: IsOneValidation
' Purpose: Tell whether every cell of an area has the same validation
'
' Parameters:
'   Area - cells that all have some validation
'
' Returns:
'   Boolean - True when all share the first cell's validation
'
' Usage:
'   If IsOneValidation(Area) Then ...
'-------------------------------------------------------
Private Function IsOneValidation(ByVal Area As Range) As Boolean
    Dim Same As Range
    Dim Both As Range

    If Area.CountLarge = 1 Then
        IsOneValidation = True
        Exit Function
    End If
    Set Same = SpecialCellsOrNothing(Area.Cells(1, 1), xlCellTypeSameValidation)
    If Same Is Nothing Then Exit Function
    Set Both = Application.Intersect(Area, Same)
    If Both Is Nothing Then Exit Function
    IsOneValidation = (Both.CountLarge = Area.CountLarge)
End Function
'-------------------------------------------------------
' Sub: ScanConditionalFormats
' Purpose: Add the links in every worksheet's conditional format
'          formulas (Formula1 and Formula2 of each rule that has them)
'
' Parameters:
'   Wb        - workbook to look in
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Found     - collection the rows are added to
'
' Usage:
'   ScanConditionalFormats Wb, Paths, FileNames, Found
'-------------------------------------------------------
Private Sub ScanConditionalFormats(ByVal Wb As Workbook, ByRef Paths As Variant, _
    ByRef FileNames() As String, ByVal Found As Collection)
    Const PROC_NAME As String = "ScanConditionalFormats"
    Dim Ws As Worksheet
    Dim Rule As Object
    Dim Item As String
    Dim SheetName As String

    On Error GoTo ErrorHandler
    For Each Ws In Wb.Worksheets
        SheetName = Ws.Name
        For Each Rule In Ws.Cells.FormatConditions
            Item = Rule.AppliesTo.Address(False, False)
            AddFormulaLinks Found, Paths, FileNames, "Conditional format", SheetName, Item, _
                PropertyText(Rule, "Formula1")
            AddFormulaLinks Found, Paths, FileNames, "Conditional format", SheetName, Item, _
                PropertyText(Rule, "Formula2")
        Next Rule
NextSheet:
    Next Ws
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Sheet """ & SheetName & """, error " & Err.Number & ": " & Err.Description
    Resume NextSheet
End Sub
'-------------------------------------------------------
' Sub: ScanCharts
' Purpose: Add the links in the charts of every worksheet and every
'          chart sheet
'
' Parameters:
'   Wb        - workbook to look in
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Found     - collection the rows are added to
'
' Usage:
'   ScanCharts Wb, Paths, FileNames, Found
'-------------------------------------------------------
Private Sub ScanCharts(ByVal Wb As Workbook, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal Found As Collection)
    Const PROC_NAME As String = "ScanCharts"
    Dim Ws As Worksheet
    Dim Co As ChartObject
    Dim Ch As Chart
    Dim Where As String

    On Error GoTo ErrorHandler
    For Each Ws In Wb.Worksheets
        For Each Co In Ws.ChartObjects
            Where = Ws.Name & ", " & Co.Name
            AddChartLinks Found, Paths, FileNames, Ws.Name, Co.Name, Co.Chart
NextChartObject:
        Next Co
    Next Ws
    For Each Ch In Wb.Charts
        Where = Ch.Name
        AddChartLinks Found, Paths, FileNames, Ch.Name, Ch.Name, Ch
NextChart:
    Next Ch
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Chart """ & Where & """, error " & Err.Number & ": " & Err.Description
    If Ch Is Nothing Then Resume NextChartObject
    Resume NextChart
End Sub
'-------------------------------------------------------
' Sub: AddChartLinks
' Purpose: Add the links in one chart's series formulas and title
'
' Parameters:
'   Found     - collection the rows are added to
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   SheetName - sheet that holds the chart (a chart sheet: its name)
'   Label     - chart's name, the start of the Item column
'   Ch        - the chart
'
' Usage:
'   AddChartLinks Found, Paths, FileNames, Ws.Name, Co.Name, Co.Chart
'-------------------------------------------------------
Private Sub AddChartLinks(ByVal Found As Collection, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal SheetName As String, ByVal Label As String, ByVal Ch As Chart)
    Dim i As Long

    For i = 1 To Ch.SeriesCollection.Count
        AddFormulaLinks Found, Paths, FileNames, "Chart", SheetName, Label & ", series " & i, _
            PropertyText(Ch.SeriesCollection(i), "Formula")
    Next i
    If Ch.HasTitle Then
        AddFormulaLinks Found, Paths, FileNames, "Chart", SheetName, Label & ", title", _
            PropertyText(Ch.ChartTitle, "Formula")
    End If
End Sub
'-------------------------------------------------------
' Sub: ScanHyperlinks
' Purpose: Add every worksheet hyperlink whose target is of a kind in
'          Kinds; a hyperlink with no Address (a place in this
'          workbook) is skipped
'
' Parameters:
'   Wb    - workbook to look in
'   Kinds - HyperlinkKind members combined with Or
'   Found - collection the rows are added to
'
' Usage:
'   ScanHyperlinks Wb, hkWorkbooks Or hkFiles, Found
'-------------------------------------------------------
Private Sub ScanHyperlinks(ByVal Wb As Workbook, ByVal Kinds As HyperlinkKind, ByVal Found As Collection)
    Const PROC_NAME As String = "ScanHyperlinks"
    Dim Ws As Worksheet
    Dim Hl As Hyperlink
    Dim Address As String
    Dim SubAddress As String
    Dim Item As String
    Dim LinkSheet As String
    Dim LinkRange As String
    Dim Formula As String
    Dim SheetName As String

    On Error GoTo ErrorHandler
    For Each Ws In Wb.Worksheets
        SheetName = Ws.Name
        For Each Hl In Ws.Hyperlinks
            Address = Hl.Address
            If Len(Address) > 0 Then
                If (Kinds And HyperlinkKindOf(Address)) <> 0 Then
                    If Hl.Type = 0 Then             ' msoHyperlinkRange
                        Item = Hl.Range.Address(False, False)
                    Else                            ' msoHyperlinkShape
                        Item = Hl.Shape.Name
                    End If
                    SubAddress = Hl.SubAddress
                    SplitSubAddress SubAddress, LinkSheet, LinkRange
                    Formula = Address
                    If Len(SubAddress) > 0 Then Formula = Formula & "#" & SubAddress
                    Found.Add Array("Hyperlink", SheetName, Item, Address, LinkSheet, LinkRange, Formula)
                End If
            End If
        Next Hl
NextSheet:
    Next Ws
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Sheet """ & SheetName & """, error " & Err.Number & ": " & Err.Description
    Resume NextSheet
End Sub
'-------------------------------------------------------
' Function: HyperlinkKindOf
' Purpose: Classify a hyperlink address
'
' Description:
'   A scheme of two letters or more decides first (mailto:, http:,
'   https:, ftp:, file:, any other); an address with no scheme (a drive
'   letter, UNC or relative path) or file: is a file, and a workbook
'   when its extension is a workbook's.
'
' Parameters:
'   Address - Hyperlink.Address, not empty
'
' Returns:
'   HyperlinkKind - one member
'
' Usage:
'   If (Kinds And HyperlinkKindOf(Hl.Address)) <> 0 Then ...
'-------------------------------------------------------
Private Function HyperlinkKindOf(ByVal Address As String) As HyperlinkKind
    Dim Scheme As String
    Dim FilePart As String
    Dim Colon As Long
    Dim Cut As Long

    Colon = InStr(Address, ":")
    If Colon > 2 Then
        Scheme = LCase$(Left$(Address, Colon - 1))
        If Not (Scheme Like "[a-z]*" And Not Scheme Like "*[!a-z0-9+.-]*") Then Scheme = vbNullString
    End If
    Select Case Scheme
    Case "mailto"
        HyperlinkKindOf = hkMail
    Case "http", "https", "ftp"
        HyperlinkKindOf = hkWeb
    Case "file", vbNullString
        FilePart = Address
        Cut = InStr(FilePart, "#")
        If Cut > 0 Then FilePart = Left$(FilePart, Cut - 1)
        Cut = InStr(FilePart, "?")
        If Cut > 0 Then FilePart = Left$(FilePart, Cut - 1)
        FilePart = FileNameOf(FilePart)
        Cut = InStrRev(FilePart, ".")
        If Cut > 0 And InStr(WORKBOOK_EXTENSIONS, "|" & LCase$(Mid$(FilePart, Cut + 1)) & "|") > 0 Then
            HyperlinkKindOf = hkWorkbooks
        Else
            HyperlinkKindOf = hkFiles
        End If
    Case Else
        HyperlinkKindOf = hkOther
    End Select
End Function
'-------------------------------------------------------
' Sub: SplitSubAddress
' Purpose: Split a hyperlink's SubAddress into sheet and range
'
' Parameters:
'   SubAddress - "Data!A1", "'My Data'!A1", a name, or ""
'   LinkSheet  - set to the sheet, unquoted ("" when none)
'   LinkRange  - set to the range or name
'
' Usage:
'   SplitSubAddress Hl.SubAddress, LinkSheet, LinkRange
'-------------------------------------------------------
Private Sub SplitSubAddress(ByVal SubAddress As String, ByRef LinkSheet As String, ByRef LinkRange As String)
    Dim Bang As Long

    Bang = InStrRev(SubAddress, "!")
    If Bang = 0 Then
        LinkSheet = vbNullString
        LinkRange = SubAddress
    Else
        LinkSheet = Left$(SubAddress, Bang - 1)
        LinkRange = Mid$(SubAddress, Bang + 1)
        If Len(LinkSheet) > 1 And Left$(LinkSheet, 1) = "'" And Right$(LinkSheet, 1) = "'" Then
            LinkSheet = Replace(Mid$(LinkSheet, 2, Len(LinkSheet) - 2), "''", "'")
        End If
    End If
End Sub
'-------------------------------------------------------
' Sub: AddFormulaLinks
' Purpose: Add one row per reference in a formula to a link source
'
' Description:
'   Looks for each source's file name outside string literals and reads
'   the reference around it (ReadReference). A reference already added
'   for this formula is not added twice.
'
' Parameters:
'   Found     - collection the rows are added to
'   Paths     - Wb.LinkSources(xlExcelLinks)
'   FileNames - file names of Paths, lower case
'   Place     - text for the Place column
'   SheetName - text for the Sheet column
'   Item      - text for the Item column
'   Formula   - the formula; one not starting with "=" is skipped
'
' Usage:
'   AddFormulaLinks Found, Paths, FileNames, "Cell", Ws.Name, "B1", Cell.Formula
'-------------------------------------------------------
Private Sub AddFormulaLinks(ByVal Found As Collection, ByRef Paths As Variant, ByRef FileNames() As String, _
    ByVal Place As String, ByVal SheetName As String, ByVal Item As String, ByVal Formula As String)
    Dim LCode As String
    Dim Seen As String
    Dim Key As String
    Dim LinkPath As String
    Dim LinkSheet As String
    Dim LinkRange As String
    Dim i As Long
    Dim k As Long

    If Left$(Formula, 1) <> "=" Then Exit Sub
    For i = LBound(FileNames) To UBound(FileNames)
        If InStr(1, Formula, FileNames(i), vbTextCompare) > 0 Then
            If Len(LCode) = 0 Then LCode = LCase$(BlankStrings(Formula))
            k = InStr(1, LCode, FileNames(i), vbBinaryCompare)
            Do While k > 0
                If ReadReference(Formula, LCode, k, Len(FileNames(i)), CStr(Paths(i)), _
                    LinkPath, LinkSheet, LinkRange) Then
                    Key = vbNullChar & LCase$(LinkPath & vbTab & LinkSheet & vbTab & LinkRange) & vbNullChar
                    If InStr(1, Seen, Key, vbBinaryCompare) = 0 Then
                        Seen = Seen & Key
                        Found.Add Array(Place, SheetName, Item, LinkPath, LinkSheet, LinkRange, Formula)
                    End If
                End If
                k = InStr(k + 1, LCode, FileNames(i), vbBinaryCompare)
            Loop
        End If
    Next i
End Sub
'-------------------------------------------------------
' Function: ReadReference
' Purpose: Read the reference around a link source's file name
'
' Description:
'   Two forms are read. A sheet reference: [F]Sheet!Ref,
'   '[F]My Sheet'!Ref or 'C:\Dir\[F]Sheet'!Ref (the path is there when
'   the source is closed). A workbook-level name: F!Name or
'   'C:\Dir\F'!Name. Anything else (the file name inside a longer word,
'   a bracket with no sheet) is not a reference.
'
' Parameters:
'   Formula    - the formula
'   LCode      - Formula in lower case with string literals blanked
'   k          - where the file name starts in LCode
'   n          - length of the file name
'   SourcePath - the link source's full path
'   LinkPath   - set to the linked workbook's full path: the path
'                written in the formula, else the open workbook's,
'                else SourcePath
'   LinkSheet  - set to the sheet ("" for a name)
'   LinkRange  - set to the range or name
'
' Returns:
'   Boolean - True when a reference was read
'
' Usage:
'   If ReadReference(Formula, LCode, k, n, Path, LinkPath, LinkSheet, LinkRange) Then ...
'-------------------------------------------------------
Private Function ReadReference(ByVal Formula As String, ByVal LCode As String, ByVal k As Long, _
    ByVal n As Long, ByVal SourcePath As String, ByRef LinkPath As String, ByRef LinkSheet As String, _
    ByRef LinkRange As String) As Boolean
    Dim After As String
    Dim Before As String
    Dim Written As String
    Dim OpenPath As String
    Dim Quoted As Boolean
    Dim p As Long

    After = Mid$(LCode, k + n, 1)
    If k > 1 Then Before = Mid$(LCode, k - 1, 1)
    LinkSheet = vbNullString
    If Before = "[" And After = "]" Then
        If Not ReadPrefix(Formula, LCode, k - 2, Written, Quoted) Then Exit Function
        p = k + n + 1
        If Quoted Then
            If Not ReadQuotedSheet(Formula, p, LinkSheet) Then Exit Function
        Else
            If Not ReadPlainSheet(Formula, LCode, p, LinkSheet) Then Exit Function
        End If
    ElseIf After = "!" Or (After = "'" And Mid$(LCode, k + n + 1, 1) = "!") Then
        If Not ReadPrefix(Formula, LCode, k - 1, Written, Quoted) Then Exit Function
        If Quoted <> (After = "'") Then Exit Function
        p = k + n
        If Quoted Then p = p + 1
    Else
        Exit Function
    End If
    If Mid$(LCode, p, 1) <> "!" Then Exit Function
    LinkRange = ReadRefToken(Formula, LCode, p + 1)
    If Len(LinkRange) = 0 Then Exit Function

    If Len(Written) > 0 Then
        LinkPath = Written & Mid$(Formula, k, n)
    Else
        OpenPath = OpenWorkbookPath(Mid$(Formula, k, n))
        If Len(OpenPath) > 0 Then LinkPath = OpenPath Else LinkPath = SourcePath
    End If
    ReadReference = True
End Function
'-------------------------------------------------------
' Function: ReadPrefix
' Purpose: Read what stands before a reference's file name or bracket
'
' Parameters:
'   Formula - the formula
'   LCode   - Formula in lower case with string literals blanked
'   p       - position of the character just before it (0: none)
'   Written - set to the folder path written there ("" when none),
'             ending in \ or /
'   Quoted  - set to True when the reference opens with a quote
'
' Returns:
'   Boolean - False when the character is not one a reference can
'             follow (the file name is part of a longer word)
'
' Usage:
'   If Not ReadPrefix(Formula, LCode, k - 2, Written, Quoted) Then Exit Function
'-------------------------------------------------------
Private Function ReadPrefix(ByVal Formula As String, ByVal LCode As String, ByVal p As Long, _
    ByRef Written As String, ByRef Quoted As Boolean) As Boolean
    Dim c As String
    Dim q As Long

    Written = vbNullString
    Quoted = False
    If p < 1 Then
        ReadPrefix = True
        Exit Function
    End If
    c = Mid$(LCode, p, 1)
    Select Case c
    Case "'"
        Quoted = True
    Case "\", "/"
        ' the opening quote is the last one before p that is not half of
        ' an escaped pair ('')
        q = InStrRev(LCode, "'", p)
        Do While q > 1
            If Mid$(LCode, q - 1, 1) <> "'" Then Exit Do
            If q < 3 Then
                q = 0
                Exit Do
            End If
            q = InStrRev(LCode, "'", q - 2)
        Loop
        If q = 0 Then Exit Function
        Written = Replace(Mid$(Formula, q + 1, p - q), "''", "'")
        Quoted = True
    Case Else
        If InStr(DELIMITERS, c) = 0 Then Exit Function
    End Select
    ReadPrefix = True
End Function
'-------------------------------------------------------
' Function: ReadQuotedSheet
' Purpose: Read a sheet name up to its closing quote ('' is one quote)
'
' Parameters:
'   Formula - the formula
'   p       - first character of the name; set to the character after
'             the closing quote
'   Sheet   - set to the name
'
' Returns:
'   Boolean - True when a closing quote ended a name that is not empty
'
' Usage:
'   If Not ReadQuotedSheet(Formula, p, LinkSheet) Then Exit Function
'-------------------------------------------------------
Private Function ReadQuotedSheet(ByVal Formula As String, ByRef p As Long, ByRef Sheet As String) As Boolean
    Dim c As String

    Sheet = vbNullString
    Do While p <= Len(Formula)
        c = Mid$(Formula, p, 1)
        If c = "'" Then
            If Mid$(Formula, p + 1, 1) <> "'" Then
                p = p + 1
                ReadQuotedSheet = (Len(Sheet) > 0)
                Exit Function
            End If
            p = p + 1
        End If
        Sheet = Sheet & c
        p = p + 1
    Loop
End Function
'-------------------------------------------------------
' Function: ReadPlainSheet
' Purpose: Read an unquoted sheet name (or Sheet1:Sheet3) up to "!"
'
' Parameters:
'   Formula - the formula
'   LCode   - Formula in lower case with string literals blanked
'   p       - first character of the name; set to the "!"
'   Sheet   - set to the name
'
' Returns:
'   Boolean - True when a "!" ended a name that is not empty
'
' Usage:
'   If Not ReadPlainSheet(Formula, LCode, p, LinkSheet) Then Exit Function
'-------------------------------------------------------
Private Function ReadPlainSheet(ByVal Formula As String, ByVal LCode As String, ByRef p As Long, _
    ByRef Sheet As String) As Boolean
    Dim Start As Long
    Dim c As String

    Start = p
    Do While p <= Len(LCode)
        c = Mid$(LCode, p, 1)
        If c = "!" Then
            Sheet = Mid$(Formula, Start, p - Start)
            ReadPlainSheet = (Len(Sheet) > 0)
            Exit Function
        End If
        If InStr(STOPS, c) > 0 Then Exit Function
        p = p + 1
    Loop
End Function
'-------------------------------------------------------
' Function: ReadRefToken
' Purpose: Read the range or name after a reference's "!"
'
' Description:
'   Reads up to the first character that ends a reference (STOPS), or
'   an unmatched "]"; brackets of a structured reference
'   (Table1[[#This Row],[Qty]]) are read whole. #REF! is read as is.
'
' Parameters:
'   Formula - the formula
'   LCode   - Formula in lower case with string literals blanked
'   p       - first character after the "!"
'
' Returns:
'   String - the range or name; "" when there is none
'
' Usage:
'   LinkRange = ReadRefToken(Formula, LCode, p + 1)
'-------------------------------------------------------
Private Function ReadRefToken(ByVal Formula As String, ByVal LCode As String, ByVal p As Long) As String
    Dim Start As Long
    Dim Depth As Long
    Dim Bang As Long
    Dim c As String

    Start = p
    If Mid$(LCode, p, 1) = "#" Then
        Bang = InStr(p, LCode, "!")
        If Bang > 0 Then ReadRefToken = Mid$(Formula, Start, Bang - Start + 1)
        Exit Function
    End If
    Do While p <= Len(LCode)
        c = Mid$(LCode, p, 1)
        If c = "[" Then
            Depth = Depth + 1
        ElseIf c = "]" Then
            If Depth = 0 Then Exit Do
            Depth = Depth - 1
        ElseIf Depth = 0 Then
            If InStr(STOPS, c) > 0 Then Exit Do
        End If
        p = p + 1
    Loop
    ReadRefToken = Mid$(Formula, Start, p - Start)
End Function
'-------------------------------------------------------
' Function: BlankStrings
' Purpose: Replace a formula's string literals, quotes included, with
'          spaces, keeping its length
'
' Parameters:
'   Formula - the formula
'
' Returns:
'   String - the formula with every "..." blanked
'
' Usage:
'   LCode = LCase$(BlankStrings(Formula))      ' =A1&"[x]!" -> =A1&     
'-------------------------------------------------------
Private Function BlankStrings(ByVal Formula As String) As String
    Dim InString As Boolean
    Dim i As Long

    For i = 1 To Len(Formula)
        If Mid$(Formula, i, 1) = """" Then
            InString = Not InString
            Mid$(Formula, i, 1) = " "
        ElseIf InString Then
            Mid$(Formula, i, 1) = " "
        End If
    Next i
    BlankStrings = Formula
End Function
'-------------------------------------------------------
' Function: OpenWorkbookPath
' Purpose: Full path of an open workbook, by file name
'
' Parameters:
'   FileName - the workbook's file name
'
' Returns:
'   String - its FullName; "" when no workbook of that name is open
'            (Workbooks() then raises an error, which is the answer)
'
' Usage:
'   OpenPath = OpenWorkbookPath("LinkSrc.xlsx")
'-------------------------------------------------------
Private Function OpenWorkbookPath(ByVal FileName As String) As String
    Dim Wb As Workbook

    On Error Resume Next
    Set Wb = Application.Workbooks(FileName)
    If Not Wb Is Nothing Then OpenWorkbookPath = Wb.FullName
End Function
'-------------------------------------------------------
' Function: PropertyText
' Purpose: Read a property that some objects of a type do not have
'
' Description:
'   Validation.Formula1 of a validation with no formula, Formula2 of a
'   condition with one formula, and Series.Formula of some newer chart
'   types raise an error; that error means "no formula" and gives "".
'
' Parameters:
'   Obj      - the object
'   PropName - the property's name
'
' Returns:
'   String - the property's value; "" when the object has none
'
' Usage:
'   f = PropertyText(Rng.Validation, "Formula1")
'-------------------------------------------------------
Private Function PropertyText(ByVal Obj As Object, ByVal PropName As String) As String
    On Error Resume Next
    PropertyText = CStr(CallByName(Obj, PropName, VbGet))
End Function
'-------------------------------------------------------
' Function: FileNameOf
' Purpose: The part of a path after its last \ or /
'
' Parameters:
'   Path - a path or URL
'
' Returns:
'   String - the file name
'
' Usage:
'   FileNameOf("D:\Dir\LinkSrc.xlsx")             ' LinkSrc.xlsx
'-------------------------------------------------------
Private Function FileNameOf(ByVal Path As String) As String
    Dim Cut As Long

    Cut = InStrRev(Path, "\")
    If InStrRev(Path, "/") > Cut Then Cut = InStrRev(Path, "/")
    FileNameOf = Mid$(Path, Cut + 1)
End Function
'-------------------------------------------------------
' Function: SpecialCellsOrNothing
' Purpose: Range.SpecialCells that gives Nothing instead of the error
'          it raises when no cell qualifies
'
' Parameters:
'   Rng   - range to look in
'   CType - XlCellType
'
' Returns:
'   Range - the cells, or Nothing
'
' Usage:
'   Set Formulas = SpecialCellsOrNothing(Ws.UsedRange, xlCellTypeFormulas)
'-------------------------------------------------------
Private Function SpecialCellsOrNothing(ByVal Rng As Range, ByVal CType As XlCellType) As Range
    On Error Resume Next
    Set SpecialCellsOrNothing = Rng.SpecialCells(CType)
End Function
'-------------------------------------------------------
' Function: RowsToArray
' Purpose: Turn the collected rows into ListLinks' 2-D array
'
' Parameters:
'   Found - collection of 7-item arrays
'
' Returns:
'   Variant - (0 To Found.Count, 0 To 6), headers in row 0
'
' Usage:
'   ListLinks = RowsToArray(Found)
'-------------------------------------------------------
Private Function RowsToArray(ByVal Found As Collection) As Variant
    Dim Out() As Variant
    Dim Headers As Variant
    Dim Row As Variant
    Dim r As Long
    Dim c As Long

    ReDim Out(0 To Found.Count, 0 To COL_COUNT - 1)
    Headers = Array("Place", "Sheet", "Item", "Linked workbook", "Linked sheet", "Linked range", "Formula")
    For c = 0 To COL_COUNT - 1
        Out(0, c) = Headers(c)
    Next c
    For Each Row In Found
        r = r + 1
        For c = 0 To COL_COUNT - 1
            Out(r, c) = Row(c)
        Next c
    Next Row
    RowsToArray = Out
End Function
'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_ERROR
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
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
