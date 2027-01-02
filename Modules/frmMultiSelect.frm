VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMultiSelect 
   Caption         =   "Add/Remove Selections"
   ClientHeight    =   6060
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   4710
   OleObjectBlob   =   "frmMultiSelect.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmMultiSelect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Form: frmMultiSelect
' Library: VBA-Utilities
' Purpose: A dialog with a tick list: several items can be picked from a list
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows (UserFormStyler's Win32 window styling)
'
' Description:
'   Display shows the list modally, with the current values ticked, and
'   returns the ticked items, or Empty when the user cancels. What is done
'   with them is the caller's business; XlMultiSelect opens this form from
'   an Excel cell and writes them into it.
'   - A current value that is not among the options is listed after them,
'     ticked, so OK does not lose it
'   - Items are compared whole, ignoring capitals; * and ? are ordinary
'     characters. Blank items are left out, and a repeated one is listed once
'   - The search box narrows the list to the items containing its text,
'     ignoring capitals. A tick is kept while its item is hidden, and OK
'     returns it. Escape empties the box; with an empty box it cancels
'   - Select All ticks or unticks the items shown, and shows ticked,
'     unticked or mixed for them
'
' Controls:
'   - lbSearch, tbSearch: the search box and its label
'   - ckSelectAll: CheckBox, Select All
'   - liOptions: ListBox with a check box for each item
'   - btnOk, btnCancel: CommandButtons
'
' Usage:
'   Picked = frmMultiSelect.Display(Array("Red", "Green", "Blue"), "Green")
'   If Not IsEmpty(Picked) Then Debug.Print Join(Picked, ", ")   ' not cancelled
'   Picked = frmMultiSelect.Display(OptionsColl, CurrentColl, "Pick the colours")
'
' Module Variables:
'   mItems     - the items' texts, 1 to mCount
'   mTicked    - whether each item is ticked, 1 to mCount
'   mCount     - number of items
'   mIndex     - each item's number, keyed by its text (keys ignore capitals)
'   mRows      - the item's number for each row of liOptions, from 0
'   mBusy      - set while code changes the controls, to ignore their events
'   mAccepted  - OK was pressed
'   FormStyler - UserFormStyler giving the form its look
'
' Dependencies:
'   - UserFormStyler: FormatUserForm
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: CtrlEvents (through UserFormStyler)
'   - Indirectly: CtrlEvent (through UserFormStyler)
'   - Indirectly: Tools_Colors (through UserFormStyler)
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
'                     the Office file: importing this form never sets it.
'
' Change Log:
'   v2.0 - 27-01-02
'       * Rebuilt as a picker for any Office application: Display takes the
'         options and the current values and returns the ticked items. The
'         double-click and the writing to a cell moved to XlMultiSelect;
'         SetRngOptions, Sh and Seperator are gone.
'       * Modal, with a Cancel button.
'       * Search box; ticks are kept while their items are hidden.
'       * A current value missing from the options is kept (was: lost on OK).
'       * * and ? in a value match only themselves (was: as wildcards), and
'         a number matches the same number.
'       * Errors go to the log through LogIt.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb; house documentation added
'   Full wording and older entries: ChangeLogs/frmMultiSelect.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONSTANTS
'=======================================================

' Name this form logs under
Private Const MODULE_NAME As String = "frmMultiSelect"
' Tools_Log's LogLevel values, so LogIt compiles without Tools_Log
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
' Places added to the item arrays each time they are full
Private Const GROW_BY As Long = 64

'=======================================================
' MODULE-LEVEL VARIABLES
'=======================================================

Private mItems() As String
Private mTicked() As Boolean
Private mCount As Long
Private mIndex As Collection
Private mRows() As Long
Private mBusy As Boolean
Private mAccepted As Boolean
Private FormStyler As New UserFormStyler

'=======================================================
' PUBLIC METHODS
'=======================================================

'-------------------------------------------------------
' Function: Display
' Purpose: Shows the tick list modally and returns the ticked items
'
' Description:
'   The items come back in the order of the list: the options as given,
'   then the current values that are not among them. An item is returned
'   as the options spell it. The form is unloaded before Display returns.
'   With nothing to list the form is not shown, and a warning is logged.
'
' Parameters:
'   Options - the items to offer: an array (any dimensions), a Collection
'             or a single value
'   Current - the items to tick, in the same forms (optional; default none)
'   Title   - the form's title (optional; default "Add/Remove Selections")
'
' Returns:
'   Variant - a String array from 0 of the ticked items (UBound is -1 when
'             none is ticked); Empty on Cancel, Escape or the close button,
'             when there is nothing to list, and on an error (logged)
'
' Usage:
'   Picked = frmMultiSelect.Display(Array("Red", "Green"), "Green")
'-------------------------------------------------------
Public Function Display(ByVal Options As Variant, Optional ByVal Current As Variant, _
        Optional ByVal Title As String) As Variant
    On Error GoTo ErrorHandler

    mAccepted = False
    mCount = 0
    Set mIndex = New Collection
    ReDim mItems(1 To GROW_BY)
    ReDim mTicked(1 To GROW_BY)

    AddValues Options, False
    If Not IsMissing(Current) Then AddValues Current, True

    If mCount = 0 Then
        LogIt LOG_WARNING, "Display", "No options to show"
    Else
        If Len(Title) > 0 Then Me.Caption = Title
        FillList
        Me.Show vbModal
        If mAccepted Then Display = TickedItems()
    End If

CleanUp:
    On Error Resume Next
    Unload Me
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description
    Display = Empty
    Resume CleanUp
End Function

'=======================================================
' ITEMS
'=======================================================

'-------------------------------------------------------
' Sub: AddValues
' Purpose: Adds every value of a source to the items
'
' Parameters:
'   Values - an array, a Collection or a single value; Empty and Null add
'            nothing. Any other object raises error 5
'   Ticked - True to tick them
'
' Usage:
'   AddValues Options, False
'-------------------------------------------------------
Private Sub AddValues(ByVal Values As Variant, ByVal Ticked As Boolean)
    Dim Value As Variant

    If IsObject(Values) Then
        If Not TypeOf Values Is Collection Then
            Err.Raise 5, MODULE_NAME, "A " & TypeName(Values) & _
                " was given: pass an array, a Collection or a single value"
        End If
        For Each Value In Values
            AddItem Value, Ticked
        Next Value
    ElseIf IsArray(Values) Then
        If HasBounds(Values) Then
            For Each Value In Values
                AddItem Value, Ticked
            Next Value
        End If
    Else
        AddItem Values, Ticked
    End If
End Sub

'-------------------------------------------------------
' Sub: AddItem
' Purpose: Adds one value to the items, or ticks the item it already is
'
' Parameters:
'   Value  - the value; spaces around its text are dropped. A blank one is
'            ignored; an error value is ignored and logged
'   Ticked - True to tick the item
'
' Usage:
'   AddItem "Red", True
'-------------------------------------------------------
Private Sub AddItem(ByVal Value As Variant, ByVal Ticked As Boolean)
    Dim ItemText As String
    Dim i As Long

    If IsNull(Value) Or IsEmpty(Value) Then Exit Sub
    If IsError(Value) Then
        LogIt LOG_WARNING, "AddItem", "Left out an error value: " & CStr(Value)
        Exit Sub
    End If
    ItemText = Trim$(CStr(Value))
    If Len(ItemText) = 0 Then Exit Sub

    i = FindItem(ItemText)
    If i = 0 Then
        If mCount = UBound(mItems) Then
            ReDim Preserve mItems(1 To mCount * 2)
            ReDim Preserve mTicked(1 To mCount * 2)
        End If
        mCount = mCount + 1
        i = mCount
        mItems(i) = ItemText
        mIndex.Add i, ItemText
    End If
    If Ticked Then mTicked(i) = True
End Sub

'-------------------------------------------------------
' Function: FindItem
' Purpose: The number of the item with this text
'
' Parameters:
'   ItemText - the text to look for, ignoring capitals
'
' Returns:
'   Long - the item's number, 0 when there is none
'
' Usage:
'   i = FindItem("Red")
'-------------------------------------------------------
Private Function FindItem(ByVal ItemText As String) As Long
    On Error Resume Next
    FindItem = mIndex(ItemText)
    Err.Clear
End Function

'-------------------------------------------------------
' Function: HasBounds
' Purpose: Whether an array has been given its size
'
' Parameters:
'   Values - the array
'
' Returns:
'   Boolean - False for a dynamic array that was never sized
'
' Usage:
'   If HasBounds(Values) Then
'-------------------------------------------------------
Private Function HasBounds(ByVal Values As Variant) As Boolean
    Dim Upper As Long

    On Error Resume Next
    Upper = UBound(Values)
    HasBounds = (Err.Number = 0)
    Err.Clear
End Function

'-------------------------------------------------------
' Function: TickedItems
' Purpose: The texts of the ticked items, in the order of the list
'
' Returns:
'   String() - from 0; UBound is -1 when none is ticked
'
' Usage:
'   Display = TickedItems()
'-------------------------------------------------------
Private Function TickedItems() As String()
    Dim Picked() As String
    Dim n As Long
    Dim i As Long

    ReDim Picked(0 To mCount - 1)
    For i = 1 To mCount
        If mTicked(i) Then
            Picked(n) = mItems(i)
            n = n + 1
        End If
    Next i
    If n = 0 Then
        Picked = Split(vbNullString)
    Else
        ReDim Preserve Picked(0 To n - 1)
    End If
    TickedItems = Picked
End Function

'=======================================================
' THE LIST
'=======================================================

'-------------------------------------------------------
' Sub: FillList
' Purpose: Shows the items that contain the search text, ticked as kept
'
' Usage:
'   FillList
'-------------------------------------------------------
Private Sub FillList()
    Dim Wanted As String
    Dim Shown As Long
    Dim i As Long

    mBusy = True
    Wanted = Trim$(tbSearch.Text)
    ReDim mRows(0 To mCount)
    With liOptions
        .Clear
        For i = 1 To mCount
            If Len(Wanted) = 0 Or InStr(1, mItems(i), Wanted, vbTextCompare) > 0 Then
                .AddItem mItems(i)
                mRows(Shown) = i
                If mTicked(i) Then .Selected(Shown) = True
                Shown = Shown + 1
            End If
        Next i
        If Shown > 0 Then .TopIndex = 0
    End With
    mBusy = False
    UpdateSelectAll
End Sub

'-------------------------------------------------------
' Function: ShownTicked
' Purpose: How many of the items shown are ticked
'
' Returns:
'   Long - the count
'
' Usage:
'   n = ShownTicked()
'-------------------------------------------------------
Private Function ShownTicked() As Long
    Dim i As Long

    For i = 0 To liOptions.ListCount - 1
        If mTicked(mRows(i)) Then ShownTicked = ShownTicked + 1
    Next i
End Function

'-------------------------------------------------------
' Sub: UpdateSelectAll
' Purpose: Shows Select All as ticked, unticked or mixed for the items
'          shown, and greys it out when none is shown
'
' Usage:
'   UpdateSelectAll
'-------------------------------------------------------
Private Sub UpdateSelectAll()
    Dim n As Long

    n = ShownTicked()
    mBusy = True
    If n = 0 Then
        ckSelectAll.Value = False
    ElseIf n = liOptions.ListCount Then
        ckSelectAll.Value = True
    Else
        ckSelectAll.Value = Null
    End If
    ckSelectAll.Enabled = (liOptions.ListCount > 0)
    mBusy = False
End Sub

'=======================================================
' EVENT HANDLERS
'=======================================================

'-------------------------------------------------------
' Sub: UserForm_Initialize
' Purpose: Gives the form its look and centres it on the application window
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler

    FormStyler.FormatUserForm Me
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "UserForm_Initialize", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: UserForm_QueryClose
' Purpose: The close button hides the form, as Cancel does, so that Display
'          can go on and unload it
' Parameters:
'   Cancel    - set True to keep the form loaded
'   CloseMode - how the close was asked for (vbFormControlMenu = the X button)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub

'-------------------------------------------------------
' Sub: liOptions_Change
' Purpose: Keeps the ticks of the items shown, and updates Select All
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub liOptions_Change()
    Dim i As Long

    On Error GoTo ErrorHandler

    If mBusy Then Exit Sub
    For i = 0 To liOptions.ListCount - 1
        mTicked(mRows(i)) = liOptions.Selected(i)
    Next i
    UpdateSelectAll
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "liOptions_Change", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: ckSelectAll_Change
' Purpose: Ticks every item shown, or unticks them when all were ticked
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub ckSelectAll_Change()
    Dim TickThem As Boolean
    Dim i As Long

    On Error GoTo ErrorHandler

    If mBusy Then Exit Sub
    mBusy = True
    TickThem = (ShownTicked() < liOptions.ListCount)
    For i = 0 To liOptions.ListCount - 1
        mTicked(mRows(i)) = TickThem
        liOptions.Selected(i) = TickThem
    Next i
    UpdateSelectAll
    Exit Sub

ErrorHandler:
    mBusy = False
    LogIt LOG_ERROR, "ckSelectAll_Change", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: tbSearch_Change
' Purpose: Narrows the list to the items containing the text typed
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub tbSearch_Change()
    On Error GoTo ErrorHandler

    FillList
    Exit Sub

ErrorHandler:
    mBusy = False
    LogIt LOG_ERROR, "tbSearch_Change", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: tbSearch_KeyDown
' Purpose: Escape empties a search box that holds text, instead of cancelling
' Parameters:
'   KeyCode - the key; set to 0 to swallow it
'   Shift   - Shift, Ctrl and Alt (not used)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub tbSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyEscape And Len(tbSearch.Text) > 0 Then
        KeyCode = 0
        tbSearch.Text = vbNullString
    End If
End Sub

'-------------------------------------------------------
' Sub: btnOk_Click
' Purpose: Accepts the ticks and closes the form
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub btnOk_Click()
    mAccepted = True
    Me.Hide
End Sub

'-------------------------------------------------------
' Sub: btnCancel_Click
' Purpose: Closes the form without accepting the ticks (Escape does the same)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub btnCancel_Click()
    Me.Hide
End Sub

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
'   LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description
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
' END OF FORM
'=======================================================

