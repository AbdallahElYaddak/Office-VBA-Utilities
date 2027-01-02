VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "XlMultiSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: XlMultiSelect
' Library: VBA-Utilities
' Purpose: Double-clicking a worksheet cell opens a tick list, and the cell takes the ticked options
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows (frmMultiSelect is Windows only)
'
' Description:
'   Attach ties a range to a list of options. Double-clicking a cell of the
'   range opens frmMultiSelect with the cell's current values ticked; OK
'   writes the ticked ones into that cell, joined by Separator (a line break
'   unless set). One object serves one range: for more ranges, sheets or
'   lists, use more objects.
'   - Options in a range are read again at every double-click, so a change to
'     them shows at once. A whole column gives its filled cells after the
'     first one, its header; any other range gives exactly its cells
'   - A value already in the cell that is not among the options stays listed
'     and ticked, so it is not lost
'   - Excel's own double-click is left alone when there are no options (a
'     warning is logged), when the cell may not be edited on a protected
'     sheet, and when it holds a formula or an error
'   - A text Excel would change on entry (001, 1/2, =x) is stored as text
'
' Usage:
'   ' In ThisWorkbook. Keep the object in a module variable: the double-click
'   ' works for as long as it lives
'   Private Picker As XlMultiSelect
'
'   Private Sub Workbook_Open()
'       Set Picker = New XlMultiSelect
'       Picker.Attach ShReferrals.Columns(2), ShOptions.Columns(7)
'       Picker.Separator = ", "              ' optional
'       Picker.Title = "Pick the referrals"  ' optional
'   End Sub
'
' Module Variables:
'   mSheet     - the worksheet of the attached range (WithEvents)
'   mCells     - the attached range
'   mOptions   - the options as given to Attach
'   mSeparator - Separator
'   mTitle     - Title
'
' Dependencies:
'   - frmMultiSelect: Display (version 2.0 or later)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: UserFormStyler (through frmMultiSelect)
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
'                     the Office file: importing this class never sets it.
'
' Change Log:
'   v1.0 - 27-01-02
'       * New: the worksheet part of frmMultiSelect 1.0, now a class of its
'         own. SetRngOptions is Attach, and Seperator is Separator, which
'         can now be set.
'       * OK writes to the cell that was double-clicked (was: the active cell).
'       * All the columns and the first filled row of an options block are
'         read (was: the first column, without the first used row).
'   Full wording and older entries: ChangeLogs/XlMultiSelect.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONSTANTS
'=======================================================

' Name this class logs under
Private Const MODULE_NAME As String = "XlMultiSelect"
' Tools_Log's LogLevel values, so LogIt compiles without Tools_Log
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
' Message box when the cell could not be written
Private Const SAVE_ERROR As String = "The selections could not be saved: "

'=======================================================
' MODULE-LEVEL VARIABLES
'=======================================================

Private WithEvents mSheet As Worksheet
Attribute mSheet.VB_VarHelpID = -1
Private mCells As Range
Private mOptions As Variant
Private mSeparator As String
Private mTitle As String

'=======================================================
' PROPERTIES
'=======================================================

'-------------------------------------------------------
' Property: Separator (Get)
' Purpose: The text between two values in a cell
' Returns:
'   String - a line break (vbLf) unless set
' Usage:
'   s = Picker.Separator
'-------------------------------------------------------
Public Property Get Separator() As String
    Separator = mSeparator
End Property

'-------------------------------------------------------
' Property: Separator (Let)
' Purpose: Sets the text between two values in a cell
'
' Description:
'   Reading a cell, spaces around the separator do not matter: with ", "
'   the cell "a,b" holds a and b. An option that itself contains the
'   separator would be read back as several values.
'
' Parameters:
'   NewSeparator - the text. An empty one is refused and logged
'
' Usage:
'   Picker.Separator = ", "
'-------------------------------------------------------
Public Property Let Separator(ByVal NewSeparator As String)
    If Len(NewSeparator) = 0 Then
        LogIt LOG_ERROR, "Separator", "An empty separator was refused"
    Else
        mSeparator = NewSeparator
    End If
End Property

'-------------------------------------------------------
' Property: Title (Get)
' Purpose: The title of the tick list
' Returns:
'   String - "" when it was not set (the form then shows its own)
' Usage:
'   s = Picker.Title
'-------------------------------------------------------
Public Property Get Title() As String
    Title = mTitle
End Property

'-------------------------------------------------------
' Property: Title (Let)
' Purpose: Sets the title of the tick list
' Parameters:
'   NewTitle - the title; "" for the form's own
' Usage:
'   Picker.Title = "Pick the referrals"
'-------------------------------------------------------
Public Property Let Title(ByVal NewTitle As String)
    mTitle = NewTitle
End Property

'=======================================================
' PUBLIC METHODS
'=======================================================

'-------------------------------------------------------
' Sub: Attach
' Purpose: Ties a range to its options; a second call replaces the first
'
' Parameters:
'   TargetCells - the cells that open the tick list
'   Options     - the options: a Range (read at each double-click), an
'                 array, a Collection, or a String split on Separator. Any
'                 other object is logged and raises error 5
'
' Usage:
'   Picker.Attach Sheet1.Columns(2), Sheet2.Columns(7)
'   Picker.Attach Sheet1.Range("B2:B50"), Array("Red", "Green", "Blue")
'-------------------------------------------------------
Public Sub Attach(ByVal TargetCells As Range, ByVal Options As Variant)
    If IsObject(Options) Then
        If Not (TypeOf Options Is Range Or TypeOf Options Is Collection) Then
            LogIt LOG_ERROR, "Attach", "Options cannot be a " & TypeName(Options)
            Err.Raise 5, MODULE_NAME, "Options must be a Range, an array, a Collection or a String"
        End If
        Set mOptions = Options
    Else
        mOptions = Options
    End If
    Set mCells = TargetCells
    Set mSheet = TargetCells.Worksheet
End Sub

'=======================================================
' EVENT HANDLERS
'=======================================================

'-------------------------------------------------------
' Sub: Class_Initialize
' Purpose: Sets the separator to a line break
' Usage:
'   (event handler - VBA raises it)
'-------------------------------------------------------
Private Sub Class_Initialize()
    mSeparator = vbLf
End Sub

'-------------------------------------------------------
' Sub: mSheet_BeforeDoubleClick
' Purpose: Opens the tick list for a cell of the attached range and writes
'          the choice into it
' Parameters:
'   Target - the double-clicked cell
'   Cancel - set True to stop Excel's own double-click
' Usage:
'   (event handler - the worksheet raises it)
'-------------------------------------------------------
Private Sub mSheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim Cell As Range
    Dim Options As Collection
    Dim Picked As Variant
    Dim Saving As Boolean
    Dim ErrText As String

    On Error GoTo ErrorHandler

    Set Cell = Target.Cells(1, 1)
    If Intersect(Cell, mCells) Is Nothing Then Exit Sub
    If Not Cell.AllowEdit Then Exit Sub
    If Cell.HasFormula Or IsError(Cell.Value) Then Exit Sub

    Set Options = ReadOptions()
    If Options.Count = 0 Then
        LogIt LOG_WARNING, "mSheet_BeforeDoubleClick", "No options for " & _
            mSheet.Name & "!" & Cell.Address(False, False)
        Exit Sub
    End If

    Cancel = True
    Picked = frmMultiSelect.Display(Options, SplitText(CStr(Cell.Value)), mTitle)
    If IsEmpty(Picked) Then Exit Sub
    Saving = True
    WriteText Cell, Join(Picked, mSeparator)
    Exit Sub

ErrorHandler:
    ErrText = Err.Description
    LogIt LOG_ERROR, "mSheet_BeforeDoubleClick", "Error " & Err.Number & ": " & ErrText
    If Saving Then MsgBox SAVE_ERROR & ErrText, vbExclamation
End Sub

'=======================================================
' READING AND WRITING
'=======================================================

'-------------------------------------------------------
' Function: ReadOptions
' Purpose: The options given to Attach, as they are now
'
' Returns:
'   Collection - the values that are not blank; empty when there are none
'
' Usage:
'   Set Options = ReadOptions()
'-------------------------------------------------------
Private Function ReadOptions() As Collection
    Dim Found As Collection
    Dim Source As Range
    Dim Area As Range
    Dim Value As Variant

    Set Found = New Collection
    If IsObject(mOptions) Then
        If TypeOf mOptions Is Range Then
            Set Source = mOptions
            For Each Area In Source.Areas
                AddArea Found, Area
            Next Area
        Else
            For Each Value In mOptions
                AddOption Found, Value
            Next Value
        End If
    ElseIf IsArray(mOptions) Then
        For Each Value In mOptions
            AddOption Found, Value
        Next Value
    Else
        For Each Value In SplitText(CStr(mOptions))
            AddOption Found, Value
        Next Value
    End If
    Set ReadOptions = Found
End Function

'-------------------------------------------------------
' Sub: AddArea
' Purpose: Adds the options of one block of cells, column by column
'
' Parameters:
'   Found - the options so far
'   Area  - the block. A whole column loses its first filled cell, the
'           header; any other block is taken as it is
'
' Usage:
'   AddArea Found, Sheet2.Columns(7)
'-------------------------------------------------------
Private Sub AddArea(ByVal Found As Collection, ByVal Area As Range)
    Dim Used As Range
    Dim Vals As Variant
    Dim HeaderDone As Boolean
    Dim r As Long
    Dim c As Long

    Set Used = Intersect(Area, Area.Worksheet.UsedRange)
    If Used Is Nothing Then Exit Sub
    If Used.CountLarge = 1 Then
        ReDim Vals(1 To 1, 1 To 1)
        Vals(1, 1) = Used.Value
    Else
        Vals = Used.Value
    End If
    For c = 1 To UBound(Vals, 2)
        HeaderDone = (Area.Rows.Count < Area.Worksheet.Rows.Count)
        For r = 1 To UBound(Vals, 1)
            If HeaderDone Then
                AddOption Found, Vals(r, c)
            Else
                HeaderDone = Not IsBlank(Vals(r, c))
            End If
        Next r
    Next c
End Sub

'-------------------------------------------------------
' Sub: AddOption
' Purpose: Adds one option unless it is blank or an error value
'
' Parameters:
'   Found - the options so far
'   Value - the option
'
' Usage:
'   AddOption Found, "Red"
'-------------------------------------------------------
Private Sub AddOption(ByVal Found As Collection, ByVal Value As Variant)
    If IsBlank(Value) Then Exit Sub
    If IsError(Value) Then
        LogIt LOG_WARNING, "AddOption", "Left out an error value: " & CStr(Value)
        Exit Sub
    End If
    If InStr(CStr(Value), mSeparator) > 0 Then
        LogIt LOG_WARNING, "AddOption", "The option """ & CStr(Value) & _
            """ contains the separator: a cell holding it reads as several values"
    End If
    Found.Add Value
End Sub

'-------------------------------------------------------
' Function: IsBlank
' Purpose: Whether a value has nothing to show
'
' Parameters:
'   Value - a cell's value, or an item of an array or a Collection
'
' Returns:
'   Boolean - True for Empty, Null and text of spaces only
'
' Usage:
'   If IsBlank(Value) Then
'-------------------------------------------------------
Private Function IsBlank(ByVal Value As Variant) As Boolean
    If IsEmpty(Value) Or IsNull(Value) Then
        IsBlank = True
    ElseIf Not IsError(Value) Then
        IsBlank = (Len(Trim$(CStr(Value))) = 0)
    End If
End Function

'-------------------------------------------------------
' Function: SplitText
' Purpose: Splits text on the separator
'
' Parameters:
'   Text - a cell's text, or the options given as a String
'
' Returns:
'   Collection - the parts without the spaces around them, blank ones too
'
' Usage:
'   Set Values = SplitText(CStr(Cell.Value))
'-------------------------------------------------------
Private Function SplitText(ByVal Text As String) As Collection
    Dim Parts As Collection
    Dim Part As Variant
    Dim Delimiter As String

    Set Parts = New Collection
    ' ", " also splits "a,b"; a separator of spaces only is used as it is
    Delimiter = Trim$(mSeparator)
    If Len(Delimiter) = 0 Then Delimiter = mSeparator
    For Each Part In Split(PlainBreaks(Text), PlainBreaks(Delimiter))
        Parts.Add Trim$(CStr(Part))
    Next Part
    Set SplitText = Parts
End Function

'-------------------------------------------------------
' Function: PlainBreaks
' Purpose: Makes every line break a line feed, as in a cell
'
' Parameters:
'   Text - the text
'
' Returns:
'   String - the text with vbLf for vbCrLf and vbCr
'
' Usage:
'   s = PlainBreaks(s)
'-------------------------------------------------------
Private Function PlainBreaks(ByVal Text As String) As String
    PlainBreaks = Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf)
End Function

'-------------------------------------------------------
' Sub: WriteText
' Purpose: Writes the joined values into the cell, unless it holds them already
'
' Description:
'   Excel turns some texts into something else on entry: 001 into 1, 1/2
'   into a date, =x into a formula. Those are written again as text, so the
'   cell reads back as the same options.
'
' Parameters:
'   Cell - the cell
'   Text - the text; "" empties the cell
'
' Usage:
'   WriteText Cell, Join(Picked, mSeparator)
'-------------------------------------------------------
Private Sub WriteText(ByVal Cell As Range, ByVal Text As String)
    If CStr(Cell.Value) = Text Then Exit Sub
    If Len(Text) = 0 Then
        Cell.Value = Empty
    ElseIf Left$(Text, 1) = "=" Then
        Cell.Value = "'" & Text
    Else
        Cell.Value = Text
        If Not HoldsText(Cell, Text) Then Cell.Value = "'" & Text
    End If
End Sub

'-------------------------------------------------------
' Function: HoldsText
' Purpose: Whether a cell reads back as the text written into it
'
' Parameters:
'   Cell - the cell
'   Text - the text written
'
' Returns:
'   Boolean - False when Excel turned it into something else
'
' Usage:
'   If Not HoldsText(Cell, Text) Then
'-------------------------------------------------------
Private Function HoldsText(ByVal Cell As Range, ByVal Text As String) As Boolean
    If Cell.HasFormula Then Exit Function
    If IsError(Cell.Value) Then Exit Function
    HoldsText = (CStr(Cell.Value) = PlainBreaks(Text))
End Function

'=======================================================
' LOGGING
'=======================================================

'-------------------------------------------------------
' Sub: LogIt
' Purpose: Writes a line to Tools_Log, or to the Immediate window when the
'          project defines NO_TOOLS_LOG = 1
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR
'   ProcName - the procedure the line is about
'   Text     - the message
'
' Usage:
'   LogIt LOG_WARNING, "AddOption", "Left out an error value"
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

'=======================================================
' END OF CLASS
'=======================================================
