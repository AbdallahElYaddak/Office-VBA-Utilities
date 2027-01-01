VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CtrlEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

'=======================================================
' Module: CtrlEvents
' Library: VBA-Utilities
' Purpose: Collection manager for UserForm control events and validation handling
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 4.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   Manages a collection of CtrlEvent objects, one for every control on a
'   UserForm (MultiPage pages included). It provides:
'   - Automatic control event registration (Set Parent = Me)
'   - Required field validation with visual indicators. A field still to be
'     filled in, or filled in wrongly, is pale red with a red border until
'     it is valid; a ListView, or a check box or option button outside a
'     Frame, gets a red box around it. Required fields that follow each
'     other share a thin dark red frame titled "REQUIRED", which stays; a
'     required field on its own has none
'   - Related control grouping for validation: same base name, the parent
'     containers, or the same OptionButton GroupName
'   - OK button state management based on validity (CheckOk)
'   - Date/time parsing from, and writing to, groups of controls
'   A control's base name is its name with the leading lowercase prefix
'   removed ("tbhStart" -> "Start"), so tbdStart, tbhStart, tbmStart and
'   cbttStart form one "Start" group.
'   Errors are trapped per procedure and logged through LogIt: Tools_Log's
'   WriteLog, or the Immediate window with NO_TOOLS_LOG = 1.
'
'   Host form events: declare the collection Private WithEvents and handle
'   only the events you need; an event with no handler is simply not
'   raised to anyone.
'   - Browse(CtrlName) - every CommandButton click, OK and Cancel included
'   - CBUpdated(CtrlName) - every ComboBox change
'   - CtrlKeyDown(CtrlName, KeyCode, Shift) - every key pressed in a
'     TextBox; set KeyCode = 0 to swallow the key
'   - CtrlMouseDown / CtrlMouseUp(CtrlName, Button, Shift, x, y) - a mouse
'     button pressed / released over an Image
'   - SpecialValidations() - at the end of CheckOk, to apply the form's own
'     rules after the standard ones
'   - OpenLink(Ev, Link, Handled) - a WebBrowser's help link clicked
'     (CtrlEvent with WEBBROWSER = 1); the handler opens the link.
'     Handled is kept for the handlers' signature; nothing reads it now
'   They fire for every such control, so a handler filters by name, and they reach the
'   form for a control inside a Frame too (measured; MultiPage pages not tested). A
'   handler traps its own errors: an error it lets out is shown by VBA in the handler,
'   as "Run-time error", and never reaches this class, CtrlEvent or the code that
'   changed the control, whatever On Error that code has (measured on a UserForm in
'   Excel; and in Word).
'
'   The old late-bound form hooks are no longer called (3.0): a form's
'   Public Sub SpecialValidations(), and CtrlEvent's Browse, CBUpdated,
'   CtrlKeyDown, CtrlMouseDown, CtrlMouseUp and CtrlEventOpenLink. A form
'   that still has one moves it to the event of the same name.
'
' Control Naming Convention:
'   Controls should follow a prefix convention:
'   - tb = TextBox, cb = ComboBox, lb = ListBox/Label
'   - op = OptionButton, fr = Frame, sp = SpinButton
'   - btn = CommandButton, ck = CheckBox
'   Date/Time controls use additional identifiers:
'   - tbd = Date textbox, tbh = Hours, tbm = Minutes
'   - cbtt/sptt = AM/PM selector
'
' Usage:
'   Private WithEvents Evs As CtrlEvents      ' module level in the UserForm
'   Set Evs = New CtrlEvents
'   Set Evs.Parent = Me                        ' wrap every control on the form
'   Evs.AddOkButton btnOk                      ' enabled only while required fields are valid
'   Evs.MakeRequired "tbName,cbType"           ' mark controls required
'   Evs.MakeRequired "tbdStart", "Date"        ' required, must hold a date
'   Evs.SetDateNTime "Start", Now              ' fill tbdStart/tbhStart/tbmStart/cbttStart
'   v = Evs.GetDateNTime("Start")              ' read them back as one Date (Empty if blank)
'   Evs.DateFormat = "m/d/yyyy"               ' date text in a fixed layout, not the PC's
'   Evs.CalendarShowTime = False              ' the date picker without its clock
'
'   Private Sub Evs_Browse(ByVal CtrlName As String)   ' a handler in the form
'       On Error GoTo ErrorHandler                      ' traps its own errors
'       If CtrlName = "btnPick" Then PickFile
'       Exit Sub
'   ErrorHandler:
'       LogIt LOG_ERROR, "Evs_Browse", "Error " & Err.Number & ": " & Err.Description
'   End Sub
'
' Module Variables:
'   UserForm - (Public) the parent UserForm, set through Property Set Parent
'   mOkBtns - OK buttons that CheckOk enables and disables
'   mRequiredFields - required controls, one Collection per group name
'   mColl - the CtrlEvent objects, keyed by control name
'   mUnits, mUnitCount - each required field as the user sees it, for its mark
'   mFrameNames, mFrameParents - the labels RefreshRequiredFrames drew
'   mDateFormat - layout of the date controls' text (DateFormat); "" = PC's rules
'   mCalendarNoTime - True when the date picker shows no clock
'                     (CalendarShowTime False); False by default
'
' Dependencies:
'   - CtrlEvent: one wrapper per control; Parent, Control, BaseName,
'     Related, MakeRequired, IsValid, MarkAsValid, GrayOut (version 6.0
'     or later)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.Control, MSForms.CommandButton, Control)
'   - Host: Any
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). Set it in Tools >
'                     <project> Properties > General > Conditional
'                     Compilation Arguments; it needs no reference.
'
' Change Log:
'   v4.0 - 26-12-28
'       * The red "*" (label req<Name>, or " *" in a Frame's caption) is gone.
'         A required field is pale red with a red border until it is valid,
'         from the moment the form opens; needs CtrlEvent 6.0.
'       * Required fields that follow each other get a dark red frame titled
'         "REQUIRED" (labels reqBox<n>, reqTag<n>), drawn by MakeRequired.
'         New RefreshRequiredFrames draws them again after a layout change.
'       * Each text box and combo box of a group is marked by its own value;
'         the OK buttons still go by the group.
'       * InvalidBackColor defaults to CtrlEvent's pale red (it was vbRed).
'   v3.1 - 26-12-18
'       * SetDate, SetTime, SetDateNTime and GetDateNTime take a control as
'         a date or time part only when its 3rd letter is lowercase
'         (PartPrefix). A label beside the date box (lbDueDate) was written
'         as the date and raised 438, leaving the box empty.
'   v3.0 - 26-12-18
'       * The deprecated form hook SpecialValidations is no longer called;
'         handle the SpecialValidations event. Needs CtrlEvent 5.0, which
'         drops its own hooks (Browse, CBUpdated, CtrlKeyDown,
'         CtrlMouseDown, CtrlMouseUp, CtrlEventOpenLink).
'       * OpenLink's Handled no longer stops anything (no hook follows).
'   v2.8 - 26-12-18
'       * Typed events for a WithEvents owner: Browse, CBUpdated,
'         CtrlKeyDown, CtrlMouseDown, CtrlMouseUp, SpecialValidations and
'         OpenLink, raised by Friend Raise* procedures that CtrlEvent 4.2
'         calls; SpecialValidations is raised by CheckOk.
'       * The late-bound form hooks are deprecated, still called after
'         their event; removal comes with the next major version. Unlike
'         CtrlEvent's hooks, the events reach the form for controls inside
'         a Frame.
'   v2.7 - 26-12-03
'       * Errors go to Tools_Log's WriteLog through a private LogIt (the
'         Immediate window with NO_TOOLS_LOG = 1), not Debug.Print only.
'         Needs Tools_Log, or NO_TOOLS_LOG = 1.
'       * GetDateNTime returns Empty, with a warning, for a date or time
'         it cannot read (was 30-12-1899 plus the time, or the date at
'         midnight).
'   v2.6 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.5 - 26-10-24
'       * CalendarShowTime property added (default True): False opens
'         CtrlEvent's date picker without its clock (frmETRcalendar 3.1)
'   v2.4 - 26-10-22
'       * Required "*" label is transparent: no grey box on a coloured form,
'         and it no longer hides the label text it overlaps
'   v2.3 - 26-10-15
'       * DateFormat property added: when set, dates are written in that layout
'         and read back in its day/month order (ParseDateText), not the PC's
'   v2.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   Full wording and older entries: ChangeLogs/CtrlEvents.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONTROL EVENT VALIDATION CONSTANTS
'=======================================================
' Constants used by CtrlEvents class for form validation
' Added: November 2025
'=======================================================

Private Const MODULE_NAME As String = "CtrlEvents"

' Log levels, numbered as Tools_Log's LogLevel enum - named here so the class
' compiles without Tools_Log (NO_TOOLS_LOG = 1)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Default control type prefixes for required validation
' tb=TextBox, cb=ComboBox, lb=ListBox, op=OptionButton
Private Const CTRL_DEFAULT_REQUIRED_TYPES As String = "tb,cb,lb,op"

' Validation type constants
Private Const VALIDATION_NOT_EMPTY As String = "NotEmpty"
Private Const VALIDATION_DATE As String = "Date"
Private Const VALIDATION_MINUTES As String = "Minutes"
Private Const VALIDATION_HOURS As String = "Hours"
Private Const VALIDATION_NUMBERS As String = "Numbers"
Private Const VALIDATION_DECIMALS As String = "Decimals"
Private Const VALIDATION_EMAIL As String = "Email"

' InvalidBackColor left out: CtrlEvent's own fill
Private Const DEFAULT_FILL As Long = -1

' The red box around a required ListView, check box or option button, in the
' colour of CtrlEvent's border
Private Const MARK_COLOR As Long = &H5A40C0        ' #c0405a, red
Private Const MARK_PAD As Single = 1.5
Private Const MARK_PREFIX As String = "reqMark"

' The titled frame around required fields that follow each other
Private Const FRAME_COLOR As Long = &H1F0464       ' #64041f, dark red
Private Const FRAME_TITLE As String = "REQUIRED"
Private Const FRAME_TITLE_SIZE As Long = 7
Private Const FRAME_TITLE_INDENT As Single = 9
Private Const FRAME_PAD As Single = 4
Private Const FRAME_PAD_TOP As Single = 6
Private Const FRAME_BOX_PREFIX As String = "reqBox"
Private Const FRAME_TAG_PREFIX As String = "reqTag"

' ASCII range for lowercase letters (a-z)
' Used by GetBaseName to extract control prefix
Private Const ASCII_LOWERCASE_START As Long = 97
Private Const ASCII_LOWERCASE_END As Long = 122

' Date/Time control prefix identifiers
' Used to identify control purpose by 3rd character, when lowercase (PartPrefix)
Private Const DATETIME_PREFIX_DATE As String = "d"
Private Const DATETIME_PREFIX_HOURS As String = "h"
Private Const DATETIME_PREFIX_MINUTES As String = "m"
Private Const DATETIME_PREFIX_AMPM As String = "t"
Private Const DATETIME_PREFIX_NUMBERS As String = "n"

' Control type prefixes
Private Const CTRL_PREFIX_SPINBUTTON As String = "sp"
' Format string for parsing time into components (hour:minute:AM/PM)
Private Const TIME_PARSE_FORMAT As String = "h:m:AM/PM"

' Separator used in time format parsing
Private Const TIME_SEPARATOR As String = ":"

' AM/PM string constants
Private Const TIME_AM As String = "AM"
Private Const TIME_PM As String = "PM"

'=======================================================
' TYPES
'=======================================================

' One required field as the user sees it: the controls sharing a base name,
' or an option group. Box is the red box drawn around it, if it needed one
Private Type RequiredUnit
    Key As String
    Members As Collection
    Box As MSForms.Control
End Type

' Where a unit sits: its container and its edges there
Private Type FieldArea
    Container As Object
    X1 As Single
    Y1 As Single
    X2 As Single
    Y2 As Single
End Type

'=======================================================
' MODULE-LEVEL VARIABLES
'=======================================================

' Reference to the Parent UserForm
Public UserForm As Object ' MSForms.UserForm

' Collection of OK buttons to enable/disable based on validation
Private mOkBtns As New Collection

' Collection of required field groups for validation
Private mRequiredFields As New Collection

' Internal collection of CtrlEvent objects
Private mColl As Collection

' Layout of the date controls' text ("m/d/yyyy"); empty = the PC's own rules
Private mDateFormat As String

' True when the date picker shows no clock (CalendarShowTime False). Kept
' the other way round so a new collection starts at CalendarShowTime True
Private mCalendarNoTime As Boolean

' The required fields, for their marks (AddUnit)
Private mUnits() As RequiredUnit
Private mUnitCount As Long

' The labels RefreshRequiredFrames drew: their names, and the containers
Private mFrameNames As New Collection
Private mFrameParents As New Collection

'=======================================================
' EVENTS - for the owner: Private WithEvents Evs As CtrlEvents
'=======================================================
' Raised by the Friend Raise* procedures below, which each CtrlEvent calls
' on its parent; SpecialValidations is raised by CheckOk. A handler traps
' its own errors: one it lets out is shown by VBA and never reaches this
' class (see "Host form events" in the banner).

' A CommandButton was clicked (OK and Cancel included)
Public Event Browse(ByVal CtrlName As String)
' A ComboBox changed
Public Event CBUpdated(ByVal CtrlName As String)
' A key was pressed in a TextBox; set KeyCode = 0 to swallow it
Public Event CtrlKeyDown(ByVal CtrlName As String, ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
' A mouse button was pressed over an Image
Public Event CtrlMouseDown(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
' A mouse button was released over an Image
Public Event CtrlMouseUp(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
' CheckOk has applied the standard rules; the owner applies its own
Public Event SpecialValidations()
' A WebBrowser's help link was clicked (WEBBROWSER = 1); the handler opens it.
' Handled is kept so handlers keep their signature; nothing reads it now
Public Event OpenLink(ByVal Ev As CtrlEvent, ByVal Link As String, ByRef Handled As Boolean)

'Private FormStyler As New UserFormStyler

'=======================================================
' ENUMERATOR SUPPORT
'=======================================================
' Enables For Each iteration over the collection
'=======================================================

'=======================================================
' Function: NewEnum
' Purpose: Returns the enumerator that lets For Each walk the CtrlEvent objects
'
' Description:
'   Hidden member (VB_UserMemId = -4, VB_MemberFlags "40"). Those Attribute lines
'   live only in the exported file, so export with VBComponent.Export, not CodeModule.Lines.
'
' Returns:
'   IUnknown - enumerator over the internal collection
'
' Usage:
'   Dim Ev As CtrlEvent
'   For Each Ev In Evs: Debug.Print Ev.Name: Next Ev
'=======================================================
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = mColl.[_NewEnum]
End Function

'=======================================================
' COLLECTION PROPERTIES AND METHODS
'=======================================================

'=======================================================
' Property Get: Item
' Purpose: Returns one CtrlEvent by control name or index
'
' Description:
'   The class's default member (VB_UserMemId = 0), so Evs("tbName") is Evs.Item("tbName").
'
' Parameters:
'   NameOrNumber - control name (String) or 1-based index (Long). Required.
'
' Returns:
'   CtrlEvent - the wrapper; run-time error 5 when there is no such key
'
' Usage:
'   Evs("tbName").GrayOut True, True
'=======================================================
Property Get Item(NameOrNumber As Variant) As CtrlEvent
Attribute Item.VB_UserMemId = 0
    Set Item = mColl(NameOrNumber)
End Property

'=======================================================
' Property Get: Count
' Purpose: Returns the number of controls in the collection
'
' Returns:
'   Long - number of registered CtrlEvent objects (0 if the collection is missing)
'
' Usage:
'   Debug.Print Evs.Count
'=======================================================
Public Property Get Count() As Long
    On Error Resume Next
    Count = mColl.Count
End Property

'=======================================================
' Sub: Remove
' Purpose: Removes a control's CtrlEvent from the collection by name
'
' Description:
'   The argument is declared String, so a number is taken as a key, not an index.
'   An unknown name is ignored.
'
' Parameters:
'   NameOrNumber - name of the control to drop. Required.
'
' Usage:
'   Evs.Remove "tbName"
'=======================================================
Public Sub Remove(ByVal NameOrNumber As String)
    On Error Resume Next
    mColl.Remove NameOrNumber
End Sub

'=======================================================
' Property Get: Controls
' Purpose: Returns the internal collection of CtrlEvent objects
'
' Returns:
'   Collection - the live collection (not a copy), keyed by control name
'
' Usage:
'   Debug.Print Evs.Controls.Count
'=======================================================
Public Property Get Controls() As Collection
    Set Controls = mColl
End Property

'=======================================================
' CLASS LIFECYCLE
'=======================================================

'=======================================================
' Sub: Class_Initialize
' Purpose: Creates the empty internal collection
'
' Usage:
'   Set Evs = New CtrlEvents                  ' runs automatically
'=======================================================
Private Sub Class_Initialize()
    Set mColl = New Collection
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Releases the collections and the UserForm reference
'
' Description:
'   Each registered CtrlEvent holds a reference back to this object (its Parent),
'   so while any are registered the cycle keeps both alive and this does not run.
'
' Usage:
'   Set Evs = Nothing                         ' runs automatically on the last release
'=======================================================
Private Sub Class_Terminate()
'    Dim Ev As CtrlEvent
'    For Each Ev In mColl
'        Set Ev = Nothing
'    Next
    Set mColl = Nothing
    Set mOkBtns = Nothing
    Set mRequiredFields = Nothing
    Set mFrameNames = Nothing
    Set mFrameParents = Nothing
    Erase mUnits
    Set UserForm = Nothing
End Sub

'=======================================================
' CONTROL REGISTRATION
'=======================================================

'=======================================================
' Function: Add
' Purpose: Wraps one control in a new CtrlEvent and registers it under the control's name
'
' Description:
'   Sets the wrapper's Parent (this collection), Control and BaseName.
'   Returns Nothing when the name is already
'   registered or the control cannot be wrapped.
'
' Parameters:
'   Ctrl - the MSForms control to register. Required.
'
' Returns:
'   CtrlEvent - the new wrapper, or Nothing on failure
'
' Usage:
'   Set Ev = Evs.Add(Me.Controls.Add("Forms.TextBox.1", "tbNote", True))
'=======================================================
Public Function Add(ByVal Ctrl As Control) As CtrlEvent
    On Error GoTo ErrorHandler
    
    Set Add = New CtrlEvent
    
    With Add
        Set .Parent = Me
        Set .Control = Ctrl
        .BaseName = GetBaseName(Ctrl.Name)
    End With
    
    mColl.Add Add, Ctrl.Name
    Exit Function
    
ErrorHandler:
    Set Add = Nothing
End Function

'=======================================================
' Sub: AddOkButton
' Purpose: Registers an OK button to be enabled/disabled based on validation state
'
' Parameters:
'   OkBtn - the CommandButton to manage. Required.
'
' Usage:
'   Evs.AddOkButton btnOk
'=======================================================
Public Sub AddOkButton(ByVal OkBtn As MSForms.CommandButton)
    On Error Resume Next
    mOkBtns.Add OkBtn
End Sub

'=======================================================
' Property Set: parent
' Purpose: Attaches the UserForm and registers every control on it
'
' Description:
'   Stores the form in UserForm and calls CollectAllControls, which starts a fresh
'   collection (anything registered before is dropped). Errors are printed to the
'   Immediate window.
'
' Parameters:
'   Parent - the UserForm to manage, normally Me. Required.
'
' Usage:
'   Set Evs.Parent = Me
'=======================================================
Property Set Parent(ByVal Parent As Object)
    On Error GoTo ErrorHandler
    
'    FormStyler.CenterUserForm Parent
    Set UserForm = Parent
    CollectAllControls
    Exit Property
    
ErrorHandler:
    ' Log error but continue
    LogIt LOG_ERROR, "Parent", "Error " & Err.Number & ": " & Err.Description
End Property

'=======================================================
' Sub: CollectAllControls
' Purpose: Registers every control on the UserForm, plus each Page of a MultiPage
'
' Description:
'   UserForm.Controls already lists controls inside frames and pages, so only the
'   Page objects themselves are added separately.
'
' Usage:
'   CollectAllControls                        ' called by Property Set Parent
'=======================================================
Private Sub CollectAllControls()
    On Error GoTo ErrorHandler
    
    Dim Ctrl As Control
    Dim PageCtrl As Control
    
    Set mColl = New Collection
    
    For Each Ctrl In UserForm.Controls
        Add Ctrl
        
        ' Handle MultiPage controls - register page controls
        If TypeName(Ctrl) = "MultiPage" Then
            For Each PageCtrl In Ctrl.Pages
                Add PageCtrl
            Next PageCtrl
        End If
    Next Ctrl
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "CollectAllControls", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' REQUIRED FIELD MANAGEMENT
'=======================================================

'=======================================================
' Sub: MakeAllRequired
' Purpose: Makes every registered control whose name starts with one of the prefixes required
'
' Parameters:
'   Typs - comma-separated name prefixes. Default: "tb,cb,lb,op", that is
'     tb - TextBox
'     cb - ComboBox
'     Lb - ListBox
'     op - OptionButton
'   ValidationType - rule to apply (see CtrlEvent.IsValid): "NotEmpty", "Date",
'     "Minutes", "Hours", "Numbers", "Decimals", "Email", or a Like pattern.
'     Default: "NotEmpty".
'   InvalidBackColor - fill of an invalid control. Default: CtrlEvent's pale red.
'
' Usage:
'   Evs.MakeAllRequired                       ' every tb/cb/lb/op control
'   Evs.MakeAllRequired "tb,cb"
'=======================================================
Public Sub MakeAllRequired(Optional ByVal Typs As String = "tb,cb,lb,op", _
    Optional ByVal ValidationType As String = "NotEmpty", _
    Optional ByVal InvalidBackColor As Long = DEFAULT_FILL)
    On Error GoTo ErrorHandler
    
    Dim Prefixes() As String
    Dim i As Long
    Dim j As Long
    
    Prefixes = Split(Typs, ",")
    
    For i = 0 To UBound(Prefixes)
        For j = 1 To mColl.Count
            If mColl(j).Control.Name Like Trim(Prefixes(i)) & "*" Then
                MakeEvRequired mColl(j).Control.Name, ValidationType, InvalidBackColor
            End If
        Next j
    Next i

    RefreshMarks
    RefreshRequiredFrames
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "MakeAllRequired", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: MakeRequired
' Purpose: Makes the specified control(s) required for validation
'
' Parameters:
'   Ctrls - one of: a String of comma-separated control names, a Collection of
'     controls, or a single control object. Required.
'   ValidationType - rule to apply (see MakeAllRequired). Default: "NotEmpty".
'   InvalidBackColor - fill of an invalid control. Default: CtrlEvent's pale red.
'
' Usage:
'   Evs.MakeRequired "tbName,cbType"
'   Evs.MakeRequired tbEmail, "Email"
'=======================================================
Public Sub MakeRequired(ByVal Ctrls As Variant, _
    Optional ByVal ValidationType As String = "NotEmpty", _
    Optional ByVal InvalidBackColor As Long = DEFAULT_FILL)
    On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim ControlNames() As String
    
    Select Case TypeName(Ctrls)
        Case "String"
            ControlNames = Split(Ctrls, ",")
            For i = 0 To UBound(ControlNames)
                MakeEvRequired Trim(ControlNames(i)), ValidationType, InvalidBackColor
            Next i
            
        Case "Collection"
            For i = 1 To Ctrls.Count
                MakeRequired Ctrls(i), ValidationType, InvalidBackColor
            Next i
            
        Case Else
            ' Assume it's a control object
            MakeEvRequired Ctrls.Name, ValidationType, InvalidBackColor
    End Select

    RefreshMarks
    RefreshRequiredFrames
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "MakeRequired", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: MakeEvRequired
' Purpose: Makes one control, and every control related to it, required
'
' Description:
'   Collects the related controls (GetRelated), names the group after a related
'   Frame or else the base name, then configures each related control, adds it to
'   mRequiredFields and disables the OK buttons if it starts out invalid. The
'   field is also listed for its mark (AddUnit).
'
' Parameters:
'   CtrlName - name of the control. Required.
'   ValidationType - rule to apply. Default: "NotEmpty".
'   InvalidBackColor - fill of an invalid control. Default: CtrlEvent's pale red.
'
' Usage:
'   MakeEvRequired "tbName", "NotEmpty"           ' from MakeRequired / MakeAllRequired
'=======================================================
Private Sub MakeEvRequired(ByVal CtrlName As String, _
    Optional ByVal ValidationType As String = "NotEmpty", _
    Optional ByVal InvalidBackColor As Long = DEFAULT_FILL)
    On Error GoTo ErrorHandler
    
    Dim XCtrl As Control
    Dim XCtrls As Collection
    Dim ReqGroupName As String
    Dim i As Long
    
    ' Get All related controls
    Set XCtrls = GetRelated(CtrlName)
    
    ' Find frame to use as group name
    ReqGroupName = FindFrameGroupName(XCtrls)
    If Len(ReqGroupName) = 0 Then ReqGroupName = GetBaseName(CtrlName)
    ' Configure each related control
    For Each XCtrl In XCtrls
        ConfigureRequiredControl XCtrl, XCtrls, ValidationType, InvalidBackColor, ReqGroupName
        AddReq XCtrl.Name, ReqGroupName
        UpdateOkButtonsForControl XCtrl
    Next XCtrl

    AddUnit CtrlName, XCtrls
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "MakeEvRequired", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: FindFrameGroupName
' Purpose: Finds a frame among related controls to use as the validation group name
'
' Parameters:
'   Controls - collection of related controls. Required.
'
' Returns:
'   String - base name of the first Frame found, or "" when there is none
'
' Usage:
'   ReqGroupName = FindFrameGroupName(GetRelated("tbName"))
'=======================================================
Private Function FindFrameGroupName(ByVal Controls As Collection) As String
    On Error Resume Next
    
    Dim XCtrl As Control
    
    For Each XCtrl In Controls
        If TypeName(XCtrl) = "Frame" Then
            FindFrameGroupName = GetBaseName(XCtrl.Name)
            Exit Function
        End If
    Next XCtrl
    
    FindFrameGroupName = vbNullString
End Function

'=======================================================
' Sub: ConfigureRequiredControl
' Purpose: Makes one control's CtrlEvent required and gives it its related controls
'
' Parameters:
'   XCtrl - control to configure. Required.
'   RelatedCtrls - collection of related controls. Required.
'   ValidationType - rule to apply. Required.
'   InvalidBackColor - back colour of an invalid control. Required.
'   ReqGroupName - name of the validation group. Required.
'
' Usage:
'   ConfigureRequiredControl XCtrl, XCtrls, "NotEmpty", -1, "Name"
'=======================================================
Private Sub ConfigureRequiredControl(ByVal XCtrl As Control, _
    ByVal RelatedCtrls As Collection, _
    ByVal ValidationType As String, _
    ByVal InvalidBackColor As Long, _
    ByVal ReqGroupName As String)
    On Error Resume Next
    
    With mColl(XCtrl.Name)
        .MakeRequired ValidationType, InvalidBackColor, ReqGroupName
        Set .Related = RelatedCtrls
    End With
End Sub

'=======================================================
' Sub: UpdateOkButtonsForControl
' Purpose: Disables every enabled OK button when the given control is currently invalid
'
' Parameters:
'   XCtrl - control that was just made required. Required.
'
' Usage:
'   UpdateOkButtonsForControl XCtrl           ' from MakeEvRequired
'=======================================================
Private Sub UpdateOkButtonsForControl(ByVal XCtrl As Control)
    On Error Resume Next
    
    Dim i As Long
    
    For i = 1 To mOkBtns.Count
        If mOkBtns(i).Enabled Then
            If mColl(XCtrl.Name).IsValid(, -1) = 0 Then
                mOkBtns(i).Enabled = False
            End If
        End If
    Next i
End Sub

'=======================================================
' Sub: AddReq
' Purpose: Adds a control's CtrlEvent to its group in the required fields collection
'
' Description:
'   Groups are Collections keyed by group name. CheckOk treats a group as valid
'   when any one member is valid, as with a set of option buttons.
'
' Parameters:
'   CtrlName - name of the control to add. Required.
'   GroupName - group to add it to. Default: "", meaning the control's own name.
'
' Usage:
'   AddReq "tbName", "Name"
'=======================================================
Private Sub AddReq(ByVal CtrlName As String, _
    Optional ByVal GroupName As String = vbNullString)
    On Error Resume Next
    
    Dim ReqGroup As Collection
    
    ' Default group name to control name if not specified
    If Len(GroupName) = 0 Then GroupName = CtrlName
    
    ' Get or create the group collection
    Set ReqGroup = mRequiredFields(GroupName)
    If ReqGroup Is Nothing Then Set ReqGroup = New Collection
    
    ' Add control to group
    ReqGroup.Add mColl(CtrlName), CtrlName
    
    ' Update the required fields collection
    mRequiredFields.Remove GroupName
    mRequiredFields.Add ReqGroup, GroupName
End Sub

'=======================================================
' REQUIRED FIELD VISUAL MARKERS
'=======================================================

'=======================================================
' Sub: AddUnit
' Purpose: Lists one required field for its mark
'
' Description:
'   The field is the controls sharing CtrlName's base name, or its option
'   group; the containers GetRelated adds are left out. A field listed before
'   is updated, not listed twice. The field's label (lb<Name>) gets the height
'   its text needs at its width.
'
' Parameters:
'   CtrlName - name of the control made required. Required.
'   Related - GetRelated's controls for it. Required.
'
' Usage:
'   AddUnit "tbName", GetRelated("tbName")    ' from MakeEvRequired
'=======================================================
Private Sub AddUnit(ByVal CtrlName As String, ByVal Related As Collection)
    Dim XCtrl As MSForms.Control
    Dim Members As Collection
    Dim UnitKey As String
    Dim IsOption As Boolean
    Dim i As Long

    If Related.Count = 0 Then Exit Sub

    Set Members = New Collection
    UnitKey = GetBaseName(CtrlName)
    IsOption = (TypeName(Related(1)) = "OptionButton")
    If IsOption Then UnitKey = "OptionGroup:" & Related(1).GroupName

    For Each XCtrl In Related
        If IsOption Then
            Members.Add XCtrl
        ElseIf GetBaseName(XCtrl.Name) = UnitKey Then
            Members.Add XCtrl
            If TypeName(XCtrl) = "Label" Then FitLabel XCtrl
        End If
    Next XCtrl

    For i = 1 To mUnitCount
        If mUnits(i).Key = UnitKey Then Exit For
    Next i
    If i > mUnitCount Then
        mUnitCount = i
        ReDim Preserve mUnits(1 To mUnitCount)
        mUnits(i).Key = UnitKey
    End If
    Set mUnits(i).Members = Members
End Sub

'=======================================================
' Sub: FitLabel
' Purpose: Gives a label the height its text needs, keeping its width
'
' Parameters:
'   XCtrl - the label. Required.
'
' Usage:
'   FitLabel Me.lbName                        ' from AddUnit
'=======================================================
Private Sub FitLabel(ByVal XCtrl As MSForms.Control)
    Dim LabelCtrl As MSForms.Label
    Dim OldWidth As Single

    Set LabelCtrl = XCtrl
    OldWidth = XCtrl.Width
    LabelCtrl.AutoSize = True
    LabelCtrl.AutoSize = False
    XCtrl.Width = OldWidth
End Sub

'=======================================================
' Function: KindOf
' Purpose: Says how a control of a required field is marked
'
' Parameters:
'   Ctrl - the control. Required.
'
' Returns:
'   String - "Text" (TextBox, ComboBox), "List" (ListBox), "ListView",
'     "Tick" (CheckBox, OptionButton, ToggleButton), "Frame", or "" for a
'     control the user does not fill in
'
' Usage:
'   If KindOf(XCtrl) = "Text" Then ...
'=======================================================
Private Function KindOf(ByVal Ctrl As Object) As String
    Select Case TypeName(Ctrl)
        Case "TextBox", "ComboBox"
            KindOf = "Text"
        Case "ListBox"
            KindOf = "List"
        Case "CheckBox", "OptionButton", "ToggleButton"
            KindOf = "Tick"
        Case "Frame"
            KindOf = "Frame"
        Case Else
            ' The type name may carry a version ("ListView4")
            If TypeName(Ctrl) Like "ListView*" Then KindOf = "ListView"
    End Select
End Function

'=======================================================
' Sub: RefreshMarks
' Purpose: Brings the mark of every required field up to date
'
' Usage:
'   RefreshMarks                              ' from MakeRequired and CheckOk
'=======================================================
Private Sub RefreshMarks()
    On Error GoTo ErrorHandler

    Dim i As Long

    For i = 1 To mUnitCount
        MarkUnit i
    Next i
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "RefreshMarks", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: MarkUnit
' Purpose: Marks one required field, or takes its mark off
'
' Description:
'   - fr<Name> itself required: the Frame is marked until any control inside
'     it is valid. A form with a stricter rule marks it itself in
'     SpecialValidations: Evs("frWhen").MarkAsValid False
'   - Each TextBox and ComboBox: by its own value
'   - Lists, check boxes and option buttons: together, valid when any one is.
'     Beside a list a check box only switches it on, so it does not count
'
' Parameters:
'   Index - the field's place in mUnits. Required.
'
' Usage:
'   MarkUnit 1                                ' from RefreshMarks
'=======================================================
Private Sub MarkUnit(ByVal Index As Long)
    Dim XCtrl As MSForms.Control
    Dim FrameCtrl As MSForms.Control
    Dim Picks As Collection
    Dim HasList As Boolean
    Dim PickValid As Boolean
    Dim NeedsBox As Boolean

    For Each XCtrl In mUnits(Index).Members
        Select Case KindOf(XCtrl)
            Case "Frame"
                Set FrameCtrl = XCtrl
            Case "List", "ListView"
                HasList = True
        End Select
    Next XCtrl

    If Not FrameCtrl Is Nothing Then
        mColl(FrameCtrl.Name).MarkAsValid AnyValid(FrameCtrl.Controls)
        Exit Sub
    End If

    Set Picks = New Collection
    For Each XCtrl In mUnits(Index).Members
        Select Case KindOf(XCtrl)
            Case "Text"
                mColl(XCtrl.Name).MarkAsValid (mColl(XCtrl.Name).IsValid <> 0)
            Case "List", "ListView"
                Picks.Add XCtrl
            Case "Tick"
                If Not HasList Then Picks.Add XCtrl
        End Select
    Next XCtrl
    If Picks.Count = 0 Then Exit Sub

    PickValid = AnyValid(Picks)
    For Each XCtrl In Picks
        If KindOf(XCtrl) = "List" Then
            mColl(XCtrl.Name).MarkAsValid PickValid
        ElseIf KindOf(XCtrl) = "Tick" And TypeName(XCtrl.Parent) = "Frame" Then
            mColl(XCtrl.Parent.Name).MarkAsValid PickValid
        ElseIf XCtrl.Visible And XCtrl.Enabled Then
            NeedsBox = NeedsBox Or Not PickValid
        End If
    Next XCtrl
    ShowBox Index, Picks, NeedsBox
End Sub

'=======================================================
' Function: AnyValid
' Purpose: Tells whether any of the controls holds a valid value
'
' Parameters:
'   Ctrls - a Collection, or a container's Controls. Required.
'
' Returns:
'   Boolean - True when at least one is valid
'
' Usage:
'   Ok = AnyValid(frWhen.Controls)
'=======================================================
Private Function AnyValid(ByVal Ctrls As Object) As Boolean
    Dim XCtrl As MSForms.Control

    For Each XCtrl In Ctrls
        If Len(KindOf(XCtrl)) > 0 Then
            If mColl(XCtrl.Name).IsValid = 1 Then
                AnyValid = True
                Exit Function
            End If
        End If
    Next XCtrl
End Function

'=======================================================
' Sub: ShowBox
' Purpose: Shows or hides the red box around controls that cannot be coloured
'
' Description:
'   A transparent label with a red border, behind the controls and MARK_PAD
'   points outside them, made the first time it is needed.
'
' Parameters:
'   Index - the field's place in mUnits. Required.
'   Ctrls - the controls to go around; hidden ones and ListBoxes are left out. Required.
'   ShowIt - True to show the box, False to hide it. Required.
'
' Usage:
'   ShowBox 2, Picks, True                    ' from MarkUnit
'=======================================================
Private Sub ShowBox(ByVal Index As Long, ByVal Ctrls As Collection, ByVal ShowIt As Boolean)
    Dim XCtrl As MSForms.Control
    Dim Area As FieldArea

    If Not ShowIt Then
        If Not mUnits(Index).Box Is Nothing Then mUnits(Index).Box.Visible = False
        Exit Sub
    End If

    For Each XCtrl In Ctrls
        If XCtrl.Visible And KindOf(XCtrl) <> "List" Then GrowArea Area, XCtrl
    Next XCtrl

    If mUnits(Index).Box Is Nothing Then
        Set mUnits(Index).Box = AddOutline(Area.Container, MARK_PREFIX & Index, MARK_COLOR)
    End If
    PlaceOutline mUnits(Index).Box, Area, MARK_PAD, MARK_PAD
    mUnits(Index).Box.Visible = True
End Sub

'=======================================================
' Function: AddOutline
' Purpose: Adds a transparent label with a single border, behind the controls
'
' Parameters:
'   Container - the form, Frame or Page to add it to. Required.
'   LabelName - the label's name. Required.
'   LineColor - colour of the border. Required.
'
' Returns:
'   MSForms.Control - the label
'
' Usage:
'   Set Box = AddOutline(Page1, "reqBox1", FRAME_COLOR)
'=======================================================
Private Function AddOutline(ByVal Container As Object, ByVal LabelName As String, _
    ByVal LineColor As Long) As MSForms.Control

    Set AddOutline = Container.Controls.Add("Forms.Label.1", LabelName, True)
    With AddOutline
        .Caption = vbNullString
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = LineColor
        .ZOrder fmZOrderBack
    End With
End Function

'=======================================================
' Sub: PlaceOutline
' Purpose: Puts an outline around an area, kept inside its container
'
' Parameters:
'   Box - the label from AddOutline. Required.
'   Area - the area to go around. Required.
'   Pad - room left at the sides and below, in points. Required.
'   PadTop - room left above, in points. Required.
'
' Usage:
'   PlaceOutline Box, Area, FRAME_PAD, FRAME_PAD_TOP
'=======================================================
Private Sub PlaceOutline(ByVal Box As MSForms.Control, ByRef Area As FieldArea, _
    ByVal Pad As Single, ByVal PadTop As Single)
    Dim X1 As Single
    Dim Y1 As Single
    Dim X2 As Single
    Dim Y2 As Single
    Dim Limit As Single

    X1 = Area.X1 - Pad
    Y1 = Area.Y1 - PadTop
    X2 = Area.X2 + Pad
    Y2 = Area.Y2 + Pad
    If X1 < 0 Then X1 = 0
    If Y1 < 0 Then Y1 = 0
    Limit = InsideSize(Area.Container, True)
    If Limit > Area.X2 And X2 > Limit Then X2 = Limit
    Limit = InsideSize(Area.Container, False)
    If Limit > Area.Y2 And Y2 > Limit Then Y2 = Limit

    Box.Left = X1
    Box.Top = Y1
    Box.Width = X2 - X1
    Box.Height = Y2 - Y1
End Sub

'=======================================================
' Function: InsideSize
' Purpose: The inside width or height of a container
'
' Parameters:
'   Container - the form, Frame or Page. Required.
'   ForWidth - True for the width, False for the height. Required.
'
' Returns:
'   Single - the size in points; 0 when the container does not say
'
' Usage:
'   w = InsideSize(Page1, True)
'=======================================================
Private Function InsideSize(ByVal Container As Object, ByVal ForWidth As Boolean) As Single
    On Error Resume Next
    If ForWidth Then
        InsideSize = Container.InsideWidth
    Else
        InsideSize = Container.InsideHeight
    End If
    Err.Clear
End Function

'=======================================================
' Sub: GrowArea
' Purpose: Widens an area so that it takes in one more control
'
' Description:
'   The first control sets the area's container; one from another container
'   is ignored.
'
' Parameters:
'   Area - the area; a new one has no container yet. Required (ByRef).
'   Ctrl - the control. Required.
'
' Usage:
'   GrowArea Area, XCtrl
'=======================================================
Private Sub GrowArea(ByRef Area As FieldArea, ByVal Ctrl As MSForms.Control)
    Dim Part As FieldArea

    Set Part.Container = Ctrl.Parent
    Part.X1 = Ctrl.Left
    Part.Y1 = Ctrl.Top
    Part.X2 = Ctrl.Left + Ctrl.Width
    Part.Y2 = Ctrl.Top + Ctrl.Height

    If Area.Container Is Nothing Then
        Area = Part
    ElseIf Area.Container.Name = Part.Container.Name Then
        Area = JoinAreas(Area, Part)
    End If
End Sub

'=======================================================
' Function: JoinAreas
' Purpose: The smallest area that holds two areas of the same container
'
' Parameters:
'   a - the first area. Required.
'   b - the second area. Required.
'
' Returns:
'   FieldArea - the area holding both, in a's container
'
' Usage:
'   Joined = JoinAreas(Run, NextArea)
'=======================================================
Private Function JoinAreas(ByRef a As FieldArea, ByRef b As FieldArea) As FieldArea
    JoinAreas = a
    If b.X1 < a.X1 Then JoinAreas.X1 = b.X1
    If b.Y1 < a.Y1 Then JoinAreas.Y1 = b.Y1
    If b.X2 > a.X2 Then JoinAreas.X2 = b.X2
    If b.Y2 > a.Y2 Then JoinAreas.Y2 = b.Y2
End Function

'=======================================================
' Sub: RefreshRequiredFrames
' Purpose: Draws the frames titled "REQUIRED" around the required fields
'
' Description:
'   Required fields of one container that follow each other, top to bottom,
'   share a frame. A control that is not required and lies between them ends
'   it, and the next one starts below. A field left alone gets no frame.
'   Only visible controls count, and none is moved: leave FRAME_PAD (4) points
'   beside and below the fields, and 11 above for the title.
'   MakeRequired and MakeAllRequired call it. Call it again after moving,
'   showing or hiding controls. The old frames are removed first.
'
' Usage:
'   Evs.RefreshRequiredFrames                 ' after the form's layout changed
'=======================================================
Public Sub RefreshRequiredFrames()
    On Error GoTo ErrorHandler

    Dim Areas() As FieldArea
    Dim Run As FieldArea
    Dim Joined As FieldArea
    Dim AreaCount As Long
    Dim First As Long
    Dim i As Long

    ClearFrames
    AreaCount = CollectAreas(Areas)
    If AreaCount < 2 Then Exit Sub

    First = 1
    Run = Areas(1)
    For i = 2 To AreaCount
        Joined = Run
        If Areas(i).Container.Name = Run.Container.Name Then
            Joined = JoinAreas(Run, Areas(i))
            If IsBlocked(Joined, Areas, First, i) Then Joined = Run
        End If
        If Areas(i).Container.Name <> Run.Container.Name Or _
            Not Holds(Joined, Areas(i)) Then
            If i - First > 1 Then DrawFrame Run
            First = i
            Run = Areas(i)
        Else
            Run = Joined
        End If
    Next i
    If AreaCount - First > 0 Then DrawFrame Run
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "RefreshRequiredFrames", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: ClearFrames
' Purpose: Removes the frames drawn earlier
'
' Usage:
'   ClearFrames                               ' from RefreshRequiredFrames
'=======================================================
Private Sub ClearFrames()
    Dim i As Long

    For i = 1 To mFrameNames.Count
        mFrameParents(i).Controls.Remove mFrameNames(i)
    Next i
    Set mFrameNames = New Collection
    Set mFrameParents = New Collection
End Sub

'=======================================================
' Function: CollectAreas
' Purpose: Lists where each visible required field sits
'
' Description:
'   A field's area takes in its label (lb<Name>) and its buttons. Sorted by
'   container, then top, then left.
'
' Parameters:
'   Areas - receives the areas, from 1. Required (ByRef).
'
' Returns:
'   Long - how many there are
'
' Usage:
'   n = CollectAreas(Areas)
'=======================================================
Private Function CollectAreas(ByRef Areas() As FieldArea) As Long
    Dim XCtrl As MSForms.Control
    Dim Area As FieldArea
    Dim NoArea As FieldArea
    Dim i As Long
    Dim j As Long
    Dim n As Long

    For i = 1 To mUnitCount
        Area = NoArea
        ' The controls to fill in first: they decide the container
        For Each XCtrl In mUnits(i).Members
            If XCtrl.Visible And Len(KindOf(XCtrl)) > 0 Then GrowArea Area, XCtrl
        Next XCtrl
        If Not Area.Container Is Nothing Then
            For Each XCtrl In mUnits(i).Members
                If XCtrl.Visible Then GrowArea Area, XCtrl
            Next XCtrl

            ' Insert in order
            n = n + 1
            ReDim Preserve Areas(1 To n)
            For j = n To 2 Step -1
                If Not ComesBefore(Area, Areas(j - 1)) Then Exit For
                Areas(j) = Areas(j - 1)
            Next j
            Areas(j) = Area
        End If
    Next i
    CollectAreas = n
End Function

'=======================================================
' Function: ComesBefore
' Purpose: Tells whether one area comes before another
'
' Parameters:
'   a - the first area. Required.
'   b - the second area. Required.
'
' Returns:
'   Boolean - True when a comes first, by container name, top, then left
'
' Usage:
'   If ComesBefore(Area, Areas(j - 1)) Then ...
'=======================================================
Private Function ComesBefore(ByRef a As FieldArea, ByRef b As FieldArea) As Boolean
    If a.Container.Name <> b.Container.Name Then
        ComesBefore = (a.Container.Name < b.Container.Name)
    ElseIf a.Y1 <> b.Y1 Then
        ComesBefore = (a.Y1 < b.Y1)
    Else
        ComesBefore = (a.X1 < b.X1)
    End If
End Function

'=======================================================
' Function: Holds
' Purpose: Tells whether one area lies wholly inside another
'
' Parameters:
'   Outer - the area that may hold the other. Required.
'   Inner - the area that may lie inside. Required.
'
' Returns:
'   Boolean - True when Inner is inside Outer, edges included
'
' Usage:
'   If Holds(Joined, Areas(i)) Then ...
'=======================================================
Private Function Holds(ByRef Outer As FieldArea, ByRef Inner As FieldArea) As Boolean
    Holds = Outer.X1 <= Inner.X1 And Outer.Y1 <= Inner.Y1 And _
        Outer.X2 >= Inner.X2 And Outer.Y2 >= Inner.Y2
End Function

'=======================================================
' Function: IsBlocked
' Purpose: Tells whether a control that is not required lies in an area
'
' Description:
'   Left out: hidden controls, the class's own labels, a control whose middle
'   is inside one of the fields (an icon in a text box), and one that holds
'   the whole area (a background).
'
' Parameters:
'   Area - the area to check. Required.
'   Areas - the required fields' areas. Required.
'   First - the first field in the area. Required.
'   Last - the last field in the area. Required.
'
' Returns:
'   Boolean - True when such a control is in the way
'
' Usage:
'   If IsBlocked(Joined, Areas, First, i) Then ...
'=======================================================
Private Function IsBlocked(ByRef Area As FieldArea, ByRef Areas() As FieldArea, _
    ByVal First As Long, ByVal Last As Long) As Boolean
    Dim XCtrl As MSForms.Control
    Dim Part As FieldArea
    Dim Middle As FieldArea
    Dim NoArea As FieldArea
    Dim InField As Boolean
    Dim i As Long

    For Each XCtrl In Area.Container.Controls
        ' A container's Controls also lists what its Frames hold
        If XCtrl.Visible And XCtrl.Parent.Name = Area.Container.Name And _
            Not IsOwnLabel(XCtrl.Name) Then
            Part = NoArea
            GrowArea Part, XCtrl
            If Part.X1 < Area.X2 And Part.X2 > Area.X1 And _
                Part.Y1 < Area.Y2 And Part.Y2 > Area.Y1 Then
                Middle.X1 = (Part.X1 + Part.X2) / 2
                Middle.X2 = Middle.X1
                Middle.Y1 = (Part.Y1 + Part.Y2) / 2
                Middle.Y2 = Middle.Y1
                InField = Holds(Part, Area)
                For i = First To Last
                    InField = InField Or Holds(Areas(i), Middle)
                Next i
                If Not InField Then
                    IsBlocked = True
                    Exit Function
                End If
            End If
        End If
    Next XCtrl
End Function

'=======================================================
' Function: IsOwnLabel
' Purpose: Tells whether a control is one of the labels this class draws
'
' Parameters:
'   CtrlName - the control's name. Required.
'
' Returns:
'   Boolean - True for reqMark<n>, reqBox<n> and reqTag<n>
'
' Usage:
'   If Not IsOwnLabel(XCtrl.Name) Then ...
'=======================================================
Private Function IsOwnLabel(ByVal CtrlName As String) As Boolean
    IsOwnLabel = CtrlName Like MARK_PREFIX & "#*" Or _
        CtrlName Like FRAME_BOX_PREFIX & "#*" Or _
        CtrlName Like FRAME_TAG_PREFIX & "#*"
End Function

'=======================================================
' Sub: DrawFrame
' Purpose: Draws one frame titled "REQUIRED" around an area
'
' Description:
'   Two labels: the outline, and the title, which breaks the outline's top
'   line with the container's own colour behind it.
'
' Parameters:
'   Area - the area to go around. Required.
'
' Usage:
'   DrawFrame Run                             ' from RefreshRequiredFrames
'=======================================================
Private Sub DrawFrame(ByRef Area As FieldArea)
    Dim Box As MSForms.Control
    Dim TitleLabel As MSForms.Control
    Dim Number As Long

    Number = mFrameNames.Count \ 2 + 1
    Set Box = AddOutline(Area.Container, FRAME_BOX_PREFIX & Number, FRAME_COLOR)
    mFrameNames.Add Box.Name
    mFrameParents.Add Area.Container
    PlaceOutline Box, Area, FRAME_PAD, FRAME_PAD_TOP

    Set TitleLabel = Area.Container.Controls.Add("Forms.Label.1", FRAME_TAG_PREFIX & Number, True)
    mFrameNames.Add TitleLabel.Name
    mFrameParents.Add Area.Container
    With TitleLabel
        .WordWrap = False
        .Font.Name = UserForm.Font.Name
        .Font.Size = FRAME_TITLE_SIZE
        .Font.Bold = True
        .Caption = " " & FRAME_TITLE & " "
        .ForeColor = FRAME_COLOR
        .BackStyle = fmBackStyleOpaque
        .BackColor = ColorBehind(Area.Container)
        .AutoSize = True
        .Left = Box.Left + FRAME_TITLE_INDENT
        .Top = Box.Top - .Height / 2
        If .Top < 0 Then .Top = 0
        .ZOrder fmZOrderFront
    End With
End Sub

'=======================================================
' Function: ColorBehind
' Purpose: The colour a container shows behind its controls
'
' Parameters:
'   Container - the form, Frame or Page. Required.
'
' Returns:
'   Long - its back colour; a Page has none, so its MultiPage's
'
' Usage:
'   TitleLabel.BackColor = ColorBehind(Page1)
'=======================================================
Private Function ColorBehind(ByVal Container As Object) As Long
    If TypeName(Container) = "Page" Then
        ColorBehind = Container.Parent.BackColor
    Else
        ColorBehind = Container.BackColor
    End If
End Function

'=======================================================
' VALIDATION STATE MANAGEMENT
'=======================================================

'=======================================================
' Sub: MarkInvalid
' Purpose: Shows a control's group as invalid and disables every OK button
'
' Description:
'   For checks the class cannot make itself, such as a duplicate value. A
'   control that is not required changes colour only once the user has edited
'   it (CtrlEvent.MarkAsValid).
'   The next CheckOk recomputes the state.
'
' Parameters:
'   CtrlName - any control name in the group; the prefix is stripped. Required.
'
' Usage:
'   Evs.MarkInvalid "tbEmail"
'=======================================================
Public Sub MarkInvalid(ByVal CtrlName As String)
    On Error GoTo ErrorHandler
    
    Dim XCtrl As Control
    Dim i As Long
    
    CtrlName = GetBaseName(CtrlName)
    
    ' Mark All related controls as invalid
    For Each XCtrl In GetRelated(CtrlName)
        mColl(XCtrl.Name).MarkAsValid False
    Next XCtrl
    
    ' Disable All OK buttons
    For i = 1 To mOkBtns.Count
        mOkBtns(i).Enabled = False
    Next i
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "MarkInvalid", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: GrayOut
' Purpose: Grays out, or restores, a control and its related controls
'
' Parameters:
'   CtrlName - any control name in the group; the prefix is stripped. Required.
'   Activate - True restores the normal colours, False grays out. Default: False.
'   Enabled - True keeps the controls enabled while grayed. Default: False.
'
' Usage:
'   Evs.GrayOut "tbNotes"                     ' gray out and disable
'   Evs.GrayOut "tbNotes", True               ' restore
'=======================================================
Public Sub GrayOut(ByVal CtrlName As String, _
    Optional ByVal Activate As Boolean = False, _
    Optional ByVal Enabled As Boolean = False)
    On Error GoTo ErrorHandler
    
    Dim XCtrl As Control
    
    CtrlName = GetBaseName(CtrlName)
    
    For Each XCtrl In GetRelated(CtrlName)
        mColl(XCtrl.Name).GrayOut Activate, Enabled
    Next XCtrl

    RefreshMarks
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "GrayOut", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: IsValid
' Purpose: Checks whether a control and all its related controls are valid
'
' Parameters:
'   CtrlName - any control name in the group; the prefix is stripped. Required.
'
' Returns:
'   Boolean - True when every related control is valid or not applicable
'
' Usage:
'   If Evs.IsValid("tbEmail") Then SaveEmail
'=======================================================
Public Function IsValid(ByVal CtrlName As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim XCtrl As Control
    
    CtrlName = GetBaseName(CtrlName)
    IsValid = True
    
    For Each XCtrl In GetRelated(CtrlName)
        IsValid = IsValid And (mColl(XCtrl.Name).IsValid <> 0)
        If Not IsValid Then Exit Function
    Next XCtrl
    
    Exit Function
    
ErrorHandler:
    IsValid = False
    LogIt LOG_ERROR, "IsValid", "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: CheckOk
' Purpose: Validates all required groups and updates the OK buttons' enabled state
'
' Description:
'   A group is valid when at least one member's CtrlEvent.IsValid returns 1 (-1,
'   not applicable, is ignored). The OK buttons are enabled only when every
'   group is valid. The marks are brought up to date (RefreshMarks), and last
'   the SpecialValidations event is raised for the owner's own rules.
'
' Usage:
'   Evs.CheckOk                               ' CtrlEvent also calls it on each change
'=======================================================
Public Sub CheckOk()
    On Error GoTo ErrorHandler
    
    Dim i As Long
    Dim j As Long
    Dim GroupCount As Long
    Dim OkEnabled As Boolean
    Dim GroupValid As Boolean
    Dim ValidResult As Long
    
    OkEnabled = True
    
    ' Check each required field group
    For i = 1 To mRequiredFields.Count
        GroupValid = False
        GroupCount = mRequiredFields(i).Count
        
        ' Check if at least one control in the group is valid
        For j = 1 To GroupCount
            With mRequiredFields(i)(j)
                ValidResult = .IsValid
                ' Valid if result is 1, or -1 (not applicable) and single control
                If ValidResult <> -1 Then
                    GroupValid = GroupValid Or (ValidResult = 1) 'Or (ValidResult = -1 And GroupCount = 1)
                End If
            End With
        Next j
        
        OkEnabled = OkEnabled And GroupValid
    Next i
    
    ' Update All OK buttons
    For i = 1 To mOkBtns.Count
        mOkBtns(i).Enabled = OkEnabled
    Next i

    RefreshMarks

    ' The owner's handler traps its own errors (see the EVENTS block)
    RaiseEvent SpecialValidations
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "CheckOk", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' EVENT RAISERS - called by each CtrlEvent on its parent
'=======================================================

'=======================================================
' Sub: RaiseBrowse
' Purpose: Raises Browse for a clicked CommandButton
'
' Description:
'   No error trap: an error the owner's handler lets out is shown by VBA in the handler
'   and never comes back here.
'
' Parameters:
'   CtrlName - the button's name. Required.
'
' Usage:
'   mParent.RaiseBrowse Name                  ' from CtrlEvent
'=======================================================
Friend Sub RaiseBrowse(ByVal CtrlName As String)
    RaiseEvent Browse(CtrlName)
End Sub

'=======================================================
' Sub: RaiseCBUpdated
' Purpose: Raises CBUpdated for a changed ComboBox
'
' Parameters:
'   CtrlName - the combo box's name. Required.
'
' Usage:
'   mParent.RaiseCBUpdated Name               ' from CtrlEvent
'=======================================================
Friend Sub RaiseCBUpdated(ByVal CtrlName As String)
    RaiseEvent CBUpdated(CtrlName)
End Sub

'=======================================================
' Sub: RaiseCtrlKeyDown
' Purpose: Raises CtrlKeyDown for a key pressed in a TextBox
'
' Parameters:
'   CtrlName - the text box's name. Required.
'   KeyCode  - the key; a handler may set it to 0 to swallow the key. Required.
'   Shift    - Shift / Ctrl / Alt state. Required.
'
' Usage:
'   mParent.RaiseCtrlKeyDown Name, KeyCode, Shift   ' from CtrlEvent
'=======================================================
Friend Sub RaiseCtrlKeyDown(ByVal CtrlName As String, ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
    RaiseEvent CtrlKeyDown(CtrlName, KeyCode, Shift)
End Sub

'=======================================================
' Sub: RaiseCtrlMouseDown
' Purpose: Raises CtrlMouseDown for a mouse button pressed over an Image
'
' Parameters:
'   CtrlName - the image's name. Required.
'   Button   - the mouse button. Required.
'   Shift    - Shift / Ctrl / Alt state. Required.
'   x, y     - pointer position. Required.
'
' Usage:
'   mParent.RaiseCtrlMouseDown Name, Button, Shift, X, Y   ' from CtrlEvent
'=======================================================
Friend Sub RaiseCtrlMouseDown(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    RaiseEvent CtrlMouseDown(CtrlName, Button, Shift, x, y)
End Sub

'=======================================================
' Sub: RaiseCtrlMouseUp
' Purpose: Raises CtrlMouseUp for a mouse button released over an Image
'
' Parameters:
'   CtrlName - the image's name. Required.
'   Button   - the mouse button. Required.
'   Shift    - Shift / Ctrl / Alt state. Required.
'   x, y     - pointer position. Required.
'
' Usage:
'   mParent.RaiseCtrlMouseUp Name, Button, Shift, X, Y     ' from CtrlEvent
'=======================================================
Friend Sub RaiseCtrlMouseUp(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    RaiseEvent CtrlMouseUp(CtrlName, Button, Shift, x, y)
End Sub

'=======================================================
' Sub: RaiseOpenLink
' Purpose: Raises OpenLink for a clicked WebBrowser help link
'
' Parameters:
'   Ev      - the CtrlEvent of the WebBrowser. Required.
'   Link    - the control's "HelpLink". Required.
'   Handled - set True by a handler that opened the link; the caller then
'             skips the old CtrlEventOpenLink hook. Required.
'
' Usage:
'   mParent.RaiseOpenLink Me, Link, Handled   ' from CtrlEvent (WEBBROWSER)
'=======================================================
Friend Sub RaiseOpenLink(ByVal Ev As CtrlEvent, ByVal Link As String, ByRef Handled As Boolean)
    RaiseEvent OpenLink(Ev, Link, Handled)
End Sub

'=======================================================
' RELATED CONTROLS
'=======================================================

'=======================================================
' Function: GetRelated
' Purpose: Gets all controls related to the specified control
'
' Description:
'   For an OptionButton: every option button with the same GroupName. For any
'   other control: its parent containers up to the form, plus every control whose
'   base name matches.
'
' Parameters:
'   CtrlName - full control name, or a base name. Required.
'
' Returns:
'   Collection - the related controls, keyed by name (empty on error)
'
' Usage:
'   For Each c In Evs.GetRelated("tbhStart"): Debug.Print c.Name: Next c
'=======================================================
Public Function GetRelated(ByVal CtrlName As String) As Collection
    
    Dim RelatedColl As New Collection
    Dim XCtrl As Control
    Dim BaseName As String
    Dim ParentObj As Object
    On Error Resume Next
    Set XCtrl = UserForm.Controls(CtrlName)
    On Error GoTo ErrorHandler
    
    ' Handle OptionButtons specially - group by GroupName property
    If TypeName(XCtrl) = "OptionButton" Then
        BaseName = XCtrl.GroupName
        For Each XCtrl In UserForm.Controls
            If TypeName(XCtrl) = "OptionButton" Then
                If XCtrl.GroupName = BaseName Then
                    RelatedColl.Add XCtrl, XCtrl.Name
                End If
            End If
        Next XCtrl
    Else
        If Not XCtrl Is Nothing Then
            ' Add Parent containers up to the UserForm
            Set ParentObj = XCtrl.Parent
            
            Do Until ParentObj Is UserForm
                On Error Resume Next
                RelatedColl.Add ParentObj, ParentObj.Name
                Set ParentObj = ParentObj.Parent
                If ParentObj Is Nothing Then Exit Do
                On Error GoTo ErrorHandler
            Loop
        End If
        ' Group by base name suffix
        BaseName = GetBaseName(CtrlName)
        For Each XCtrl In UserForm.Controls
            If GetBaseName(XCtrl.Name) = BaseName Then
                RelatedColl.Add XCtrl, XCtrl.Name
            End If
        Next XCtrl
    End If
    
    
    Set GetRelated = RelatedColl
    Exit Function
    
ErrorHandler:
    Set GetRelated = New Collection
    LogIt LOG_ERROR, "GetRelated", "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' UTILITY FUNCTIONS
'=======================================================

'=======================================================
' Function: GetBaseName
' Purpose: Extracts the base name from a control name by removing the lowercase prefix
'
' Parameters:
'   CtrlName - full control name with prefix. Required.
'
' Returns:
'   String - the name from the first non-lowercase character on
'
' Usage:
'   s = GetBaseName("tbhStart")               ' "Start"
'=======================================================
Private Function GetBaseName(ByVal CtrlName As String) As String
    Dim i As Long, j As Long
    Dim CharCode As Long
    
    For i = 1 To Len(CtrlName)
        CharCode = Asc(Mid$(CtrlName, i, 1))
        If CharCode < ASCII_LOWERCASE_START Or CharCode > ASCII_LOWERCASE_END Then
            Exit For
        End If
    Next i
    j = Len(CtrlName)
'    For j = j To i Step -1
'        CharCode = Asc(Mid$(CtrlName, j, 1))
'        If CharCode < 48 Or CharCode > 57 Then
'            Exit For
'        End If
'    Next
    GetBaseName = Mid$(CtrlName, i, j - i + 1)
End Function

'=======================================================
' Function: PartPrefix
' Purpose: The letter that names a control's date or time part
'
' Description:
'   The 3rd letter of the name, when it is lowercase and so still part of
'   the prefix (tbdStart, tbhStart): d date, h hours, m minutes, t AM/PM.
'   An uppercase 3rd letter starts the base name (lbStart, cbDueDate), so
'   the control is no part. Compared in binary, since the class runs under
'   Option Compare Text, where "D" would equal "d".
'
' Parameters:
'   CtrlName - the control's name. Required.
'
' Returns:
'   String - the lowercase 3rd letter, or "" when it is not lowercase
'
' Usage:
'   Select Case PartPrefix(XCtrl.Name)
'=======================================================
Private Function PartPrefix(ByVal CtrlName As String) As String
    Dim Letter As String

    Letter = Mid$(CtrlName, 3, 1)
    If StrComp(Letter, LCase$(Letter), vbBinaryCompare) = 0 Then PartPrefix = Letter
End Function

'=======================================================
' Sub: ReadDateTimeComponents
' Purpose: Splits a Date into date, hour, minute and AM/PM strings
'
' Description:
'   Formats the value as "mm/dd/yyyy hh:mm am/pm" and reads fixed positions. The
'   date comes back in the DateFormat property's layout, or, while that is
'   empty, as a DateSerial in the locale's short-date form. The AM/PM part
'   is in lower case, as the format string produces it.
'
' Parameters:
'   DateNTime - the value to split. Required.
'   DatePart - (ByRef, out) the date.
'   HourPart - (ByRef, out) the 12-hour hour, "01" to "12".
'   MinutePart - (ByRef, out) the minutes, "00" to "59".
'   AmpmPart - (ByRef, out) "am" or "pm".
'
' Usage:
'   ReadDateTimeComponents Now, d, h, m, t
'=======================================================
Private Sub ReadDateTimeComponents(ByVal DateNTime As Date, _
    ByRef DatePart As String, _
    ByRef HourPart As String, _
    ByRef MinutePart As String, _
    ByRef AmpmPart As String)
    On Error Resume Next
    
'    Dim XCtrl As MSForms.Control
'    Dim RelatedControls As Collection
    Dim DateNTimeStr As String
    
    ' Initialize with sentinel values
    DateNTimeStr = Format(DateNTime, "mm/dd/yyyy hh:mm am/pm")
    DatePart = DateSerial(Mid$(DateNTimeStr, 7, 4), Mid$(DateNTimeStr, 1, 2), Mid$(DateNTimeStr, 4, 2))
    If Len(mDateFormat) > 0 Then DatePart = Format(DateNTime, mDateFormat)
    HourPart = Mid$(DateNTimeStr, 12, 2)
    MinutePart = Mid$(DateNTimeStr, 15, 2)
    AmpmPart = Mid$(DateNTimeStr, 18, 2)
End Sub

'=======================================================
' Sub: SetTime
' Purpose: Writes the time of a Date into a group's hour, minute and AM/PM controls
'
' Description:
'   Controls are told apart by the 3rd character of their names: h, m and t,
'   lowercase only (PartPrefix; spin buttons excluded for t). The date control is left alone.
'
' Parameters:
'   FldName - any control name in the group, or its base name. Required.
'   DateNTime - the value whose time is written. Required.
'
' Usage:
'   Evs.SetTime "Start", Now
'=======================================================
Public Sub SetTime(ByVal FldName As String, ByVal DateNTime As Date)
    Dim XCtrl As MSForms.Control
    Dim RelatedControls As Collection
    Dim CtrlPrefix As String
    Dim HourPart As String
    Dim MinutePart As String
    Dim AmpmPart As String
    Dim DatePart As String
    
    ' Initialize with sentinel values
    ReadDateTimeComponents DateNTime, DatePart, HourPart, MinutePart, AmpmPart
    
    Set RelatedControls = GetRelated(GetBaseName(FldName))
    
    For Each XCtrl In RelatedControls
        CtrlPrefix = PartPrefix(XCtrl.Name)
        
        Select Case CtrlPrefix
            Case DATETIME_PREFIX_HOURS
                XCtrl.Value = HourPart
                
            Case DATETIME_PREFIX_MINUTES
                XCtrl.Value = MinutePart
                
            Case DATETIME_PREFIX_AMPM
                ' Exclude spinbuttons, only use combobox/textbox
                If Not XCtrl.Name Like CTRL_PREFIX_SPINBUTTON & "*" Then
                    XCtrl.Value = AmpmPart
                End If
        End Select
    Next XCtrl
End Sub


'=======================================================
' Sub: SetDate
' Purpose: Writes the date of a Date into a group's date control(s)
'
' Description:
'   Only controls whose 3rd name character is a lowercase d are written
'   (PartPrefix): a label beside the box, such as lbDueDate, is not.
'
' Parameters:
'   FldName - any control name in the group, or its base name. Required.
'   DateNTime - the value whose date is written. Required.
'
' Usage:
'   Evs.SetDate "Start", Date
'=======================================================
Public Sub SetDate(ByVal FldName As String, ByVal DateNTime As Date)
    Dim XCtrl As MSForms.Control
    Dim RelatedControls As Collection
    Dim CtrlPrefix As String
    Dim HourPart As String
    Dim MinutePart As String
    Dim AmpmPart As String
    Dim DatePart As String
    
    ' Initialize with sentinel values
    ReadDateTimeComponents DateNTime, DatePart, HourPart, MinutePart, AmpmPart
    
    Set RelatedControls = GetRelated(GetBaseName(FldName))
    
    For Each XCtrl In RelatedControls
        CtrlPrefix = PartPrefix(XCtrl.Name)
        
        Select Case CtrlPrefix
            Case DATETIME_PREFIX_DATE
                XCtrl.Value = DatePart
        End Select
    Next XCtrl
End Sub


'=======================================================
' Sub: SetDateNTime
' Purpose: Writes a Date into a group's date, hour, minute and AM/PM controls
'
' Parameters:
'   FldName - any control name in the group, or its base name. Required.
'   DateNTime - the value to write. Required.
'
' Usage:
'   Evs.SetDateNTime "Start", Now
'=======================================================
Public Sub SetDateNTime(ByVal FldName As String, ByVal DateNTime As Date)
    Dim XCtrl As MSForms.Control
    Dim RelatedControls As Collection
    Dim CtrlPrefix As String
    Dim DatePart As String
    Dim HourPart As String
    Dim MinutePart As String
    Dim AmpmPart As String
    
    ' Initialize with sentinel values
    ReadDateTimeComponents DateNTime, DatePart, HourPart, MinutePart, AmpmPart
    
    Set RelatedControls = GetRelated(GetBaseName(FldName))
    
    For Each XCtrl In RelatedControls
        CtrlPrefix = PartPrefix(XCtrl.Name)
        
        Select Case CtrlPrefix
            Case DATETIME_PREFIX_DATE
                XCtrl.Value = DatePart
                
            Case DATETIME_PREFIX_HOURS
                XCtrl.Value = HourPart
                
            Case DATETIME_PREFIX_MINUTES
                XCtrl.Value = MinutePart
                
            Case DATETIME_PREFIX_AMPM
                ' Exclude spinbuttons, only use combobox/textbox
                If Not XCtrl.Name Like CTRL_PREFIX_SPINBUTTON & "*" Then
                    XCtrl.Value = AmpmPart
                End If
        End Select
    Next XCtrl
End Sub

'=======================================================
' DATE/TIME PARSING
'=======================================================

'=======================================================
' Property: DateFormat (Let/Get)
' Purpose: The layout of the text in the date controls
'
' Description:
'   Empty (the default): dates are written in the PC's short-date form and
'   read back with DateValue, by the PC's own day/month order.
'   Set (e.g. "m/d/yyyy"): SetDate and SetDateNTime write dates with
'   Format(d, DateFormat), and GetDateNTime reads the date control's digit
'   groups in this layout's day/month/year order, whatever the PC's own
'   order or separator. Set it when the date text is written in a fixed
'   layout, e.g. by a calendar picker: DateValue would read "10/5/2026"
'   as 10 May on a day/month PC.
'
' Parameters:
'   Value - (Let) the layout: d/dd, m/mm and yy/yyyy, any separator; ""
'           for the PC's own rules. Default "".
'
' Returns:
'   String - (Get) the layout in use, "" for the PC's own rules
'
' Usage:
'   Evs.DateFormat = "m/d/yyyy"               ' before filling the controls
'=======================================================
Public Property Let DateFormat(ByVal Value As String)
    mDateFormat = Value
End Property

'=======================================================
' Property: DateFormat (Get)
' Purpose: The layout set with DateFormat (Let); see the block above
' Returns: String - the layout in use, "" for the PC's own rules
' Usage:
'   f = Evs.DateFormat
'=======================================================
Public Property Get DateFormat() As String
    DateFormat = mDateFormat
End Property

'=======================================================
' Property: CalendarShowTime (Let/Get)
' Purpose: Whether the date picker shows its clock
'
' Description:
'   CtrlEvent's date picker (DATEPICKER = 1) passes it to
'   frmETRcalendar.Display as ShowTime: True shows the ticking clock in
'   the calendar's title bar, False hides it and starts no timer.
'
' Parameters:
'   Value - (Let) True for the clock, False for none. Default True.
'
' Returns:
'   Boolean - (Get) the setting in use
'
' Usage:
'   Evs.CalendarShowTime = False              ' before a date box is clicked
'=======================================================
Public Property Let CalendarShowTime(ByVal Value As Boolean)
    mCalendarNoTime = Not Value
End Property

'=======================================================
' Property: CalendarShowTime (Get)
' Purpose: The setting made with CalendarShowTime (Let); see the block above
' Returns: Boolean - True (the default) when the date picker shows its clock
' Usage:
'   If Evs.CalendarShowTime Then ...
'=======================================================
Public Property Get CalendarShowTime() As Boolean
    CalendarShowTime = Not mCalendarNoTime
End Property

'=======================================================
' Function: ParseDateText
' Purpose: Reads a date written in a given layout, whatever the PC's settings
'
' Description:
'   Takes the three groups of digits in Text (any other characters
'   separate them, so the PC's own date separator is accepted too) and
'   assigns them day, month and year in the order the d, m and y letters
'   first appear in Layout. A month outside 1-12 or a day the month does
'   not have (31 Apr) is rejected rather than rolled over.
'
' Parameters:
'   Text - the date text, e.g. "10/5/2026" or "10.5.2026". Required.
'   Layout - its layout, e.g. "m/d/yyyy". Required.
'
' Returns:
'   Variant - the Date, or Empty when Text is not a whole date in Layout
'
' Usage:
'   v = ParseDateText("10/5/2026", "m/d/yyyy")    ' 5 Oct 2026
'=======================================================
Private Function ParseDateText(ByVal Text As String, ByVal Layout As String) As Variant
    On Error GoTo ErrorHandler

    Dim Order As String
    Dim Groups(1 To 3) As String
    Dim GroupCount As Long
    Dim InGroup As Boolean
    Dim Ch As String
    Dim i As Long
    Dim Yr As Long
    Dim Mo As Long
    Dim Da As Long
    Dim Result As Date

    ParseDateText = Empty

    ' Order of the parts in the layout, e.g. "mdy"
    For i = 1 To Len(Layout)
        Ch = LCase$(Mid$(Layout, i, 1))
        If InStr(1, "dmy", Ch, vbBinaryCompare) > 0 Then
            If InStr(1, Order, Ch, vbBinaryCompare) = 0 Then Order = Order & Ch
        End If
    Next i
    If Len(Order) <> 3 Then Exit Function

    ' The digit groups of the text: exactly three
    For i = 1 To Len(Text)
        Ch = Mid$(Text, i, 1)
        If Ch Like "#" Then
            If Not InGroup Then
                GroupCount = GroupCount + 1
                If GroupCount > 3 Then Exit Function
                InGroup = True
            End If
            Groups(GroupCount) = Groups(GroupCount) & Ch
        Else
            InGroup = False
        End If
    Next i
    If GroupCount <> 3 Then Exit Function

    For i = 1 To 3
        Select Case Mid$(Order, i, 1)
            Case "d": Da = CLng(Groups(i))
            Case "m": Mo = CLng(Groups(i))
            Case "y": Yr = CLng(Groups(i))
        End Select
    Next i

    If Mo < 1 Or Mo > 12 Or Da < 1 Or Da > 31 Then Exit Function
    Result = DateSerial(Yr, Mo, Da)
    If Day(Result) <> Da Then Exit Function

    ParseDateText = Result
    Exit Function

ErrorHandler:
    ParseDateText = Empty
    LogIt LOG_ERROR, "ParseDateText", "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: GetDateNTime
' Purpose: Reads a group of date/time controls back as one Date value
'
' Description:
'   Expected control naming convention:
'     tbd[Name] - Date textbox
'     tbh[Name] - Hours textbox
'     tbm[Name] - Minutes textbox
'     cbt[Name] / cbtt[Name] - AM/PM combobox (spin buttons are skipped)
'
' Parameters:
'   FldName - any control name in the group, or its base name. Required.
'
' Returns:
'   Variant - the combined Date, or Empty when date, hours and minutes are all
'   blank, or when a part cannot be read (logged as a warning)
'
' Usage:
'   v = Evs.GetDateNTime("Start")
'   If Not IsEmpty(v) Then Debug.Print Format(v, "yyyy-mm-dd hh:nn")
'=======================================================
Public Function GetDateNTime(ByVal FldName As String) As Variant
    On Error GoTo ErrorHandler
    
    Dim DatePart As String
    Dim HourPart As String
    Dim MinutePart As String
    Dim AmpmPart As String
    
    ' Get component values from related controls
    ExtractDateTimeComponents FldName, DatePart, HourPart, MinutePart, AmpmPart
    
    ' Validate components - if All empty, return Empty
    If Not ValidateDateTimeComponents(DatePart, HourPart, MinutePart, AmpmPart) Then
        GetDateNTime = Empty
        Exit Function
    End If
    
    ' Build the date/time value
    GetDateNTime = BuildDateTime(DatePart, HourPart, MinutePart, AmpmPart)
    Exit Function
    
ErrorHandler:
    GetDateNTime = Empty
    LogIt LOG_ERROR, "GetDateNTime", "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: ExtractDateTimeComponents
' Purpose: Reads the raw date, hour, minute and AM/PM values from a group's controls
'
' Description:
'   A part with no control in the group comes back as "".
'
' Parameters:
'   FldName - any control name in the group, or its base name. Required.
'   DatePart - (ByRef, out) the date control's value.
'   HourPart - (ByRef, out) the hour control's value.
'   MinutePart - (ByRef, out) the minute control's value.
'   AmpmPart - (ByRef, out) the AM/PM control's value.
'
' Usage:
'   ExtractDateTimeComponents "Start", d, h, m, t
'=======================================================
Private Sub ExtractDateTimeComponents(ByVal FldName As String, _
    ByRef DatePart As String, _
    ByRef HourPart As String, _
    ByRef MinutePart As String, _
    ByRef AmpmPart As String)
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    Dim RelatedControls As Collection
    Dim CtrlPrefix As String
    
    ' Initialize with sentinel values
    DatePart = "Null"
    HourPart = "Null"
    MinutePart = "Null"
    AmpmPart = "Null"
    
    Set RelatedControls = GetRelated(GetBaseName(FldName))
    
    For Each XCtrl In RelatedControls
        CtrlPrefix = PartPrefix(XCtrl.Name)
        
        Select Case CtrlPrefix
            Case DATETIME_PREFIX_DATE
                DatePart = XCtrl.Value
                
            Case DATETIME_PREFIX_HOURS
                HourPart = XCtrl.Value
                
            Case DATETIME_PREFIX_MINUTES
                MinutePart = XCtrl.Value
                
            Case DATETIME_PREFIX_AMPM
                ' Exclude spinbuttons, only use combobox/textbox
                If Not XCtrl.Name Like CTRL_PREFIX_SPINBUTTON & "*" Then
                    AmpmPart = XCtrl.Value
                End If
        End Select
    Next XCtrl
    
    ' Convert sentinel values to empty strings
    If DatePart = "Null" Then DatePart = vbNullString
    If HourPart = "Null" Then HourPart = vbNullString
    If MinutePart = "Null" Then MinutePart = vbNullString
    If AmpmPart = "Null" Then AmpmPart = vbNullString
End Sub

'=======================================================
' Function: ValidateDateTimeComponents
' Purpose: Checks that at least one date/time component has a value
'
' Parameters:
'   DatePart - date value. Required.
'   HourPart - hour value. Required.
'   MinutePart - minute value. Required.
'   AmpmPart - AM/PM value; not checked. Required.
'
' Returns:
'   Boolean - True when the date, hour or minute part is non-empty
'
' Usage:
'   If ValidateDateTimeComponents(d, h, m, t) Then v = BuildDateTime(d, h, m, t)
'=======================================================
Private Function ValidateDateTimeComponents(ByVal DatePart As String, _
    ByVal HourPart As String, _
    ByVal MinutePart As String, _
    ByVal AmpmPart As String) As Boolean
    ' If any component is empty string (user cleared it), fail validation
    ' But if component was never present (Null -> empty), that's OK
    
    ' At least one component must have a value
    If Len(DatePart) = 0 And Len(HourPart) = 0 And Len(MinutePart) = 0 Then
        ValidateDateTimeComponents = False
        Exit Function
    End If
    
    ValidateDateTimeComponents = True
End Function

'=======================================================
' Function: BuildDateTime
' Purpose: Combines date/time components into a single Date value
'
' Description:
'   The date is read in the DateFormat property's layout (ParseDateText), or
'   with DateValue (locale rules) while that is empty. The time is added only when
'   both hour and minute are present, converting 12-hour to 24-hour with the AM/PM
'   part. A part that cannot be read makes the result Empty, logged as a
'   warning: a bad date used to come back as 30-12-1899 plus the time, and a
'   bad time as the date at midnight, and was sent on as if valid.
'
' Parameters:
'   DatePart - date string, or "" for a time only. Required.
'   HourPart - hour string, 1 to 12. Required.
'   MinutePart - minute string, 0 to 59. Required.
'   AmpmPart - "AM" or "PM" (compared case-insensitively). Required.
'
' Returns:
'   Variant - the combined Date value, or Empty when a part cannot be read
'
' Usage:
'   v = BuildDateTime("09/24/2026", "3", "30", "PM")
'=======================================================
Private Function BuildDateTime(ByVal DatePart As String, _
    ByVal HourPart As String, _
    ByVal MinutePart As String, _
    ByVal AmpmPart As String) As Variant
    On Error Resume Next
    
    Dim Result As Variant
    Dim AdjustedHour As Long
    
    ' Parse date part: in the DateFormat layout when one is set, else by locale rules
    If Len(DatePart) > 0 Then
        If Len(mDateFormat) > 0 Then
            Result = ParseDateText(DatePart, mDateFormat)
        Else
            Result = DateValue(DatePart)
        End If
        If Err.Number <> 0 Or IsEmpty(Result) Then
            LogIt LOG_WARNING, "BuildDateTime", "Date '" & DatePart & _
                "' not read (" & IIf(Len(mDateFormat) > 0, "layout " & mDateFormat, "PC's date rules") & _
                "): no date returned. Error " & Err.Number & ": " & Err.Description
            BuildDateTime = Empty
            Exit Function
        End If
    End If
    
    ' Parse time part
    If Len(HourPart) > 0 And Len(MinutePart) > 0 Then
        AdjustedHour = CLng(HourPart)
        
        ' Convert 12-hour to 24-hour format
        If AmpmPart = TIME_PM Then
            If AdjustedHour <> 12 Then AdjustedHour = AdjustedHour + 12
        ElseIf AdjustedHour = 12 Then
            AdjustedHour = 0
        End If
        
        Result = Result + TimeSerial(AdjustedHour, CLng(MinutePart), 0)
        If Err.Number <> 0 Then
            LogIt LOG_WARNING, "BuildDateTime", "Time '" & HourPart & ":" & MinutePart & _
                " " & AmpmPart & "' not read: no date returned. Error " & Err.Number & _
                ": " & Err.Description
            BuildDateTime = Empty
            Exit Function
        End If
    End If
    
    BuildDateTime = Result
End Function

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in this
'   project, so a WriteLog in another loaded add-in can never answer it. A
'   project without Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional
'   compilation in the banner) and the entries go to the Immediate window.
'   No error trap: WriteLog handles its own errors. Read Err before calling.
'   Entries are marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "CheckOk", "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments)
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

