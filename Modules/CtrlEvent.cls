VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CtrlEvent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: CtrlEvent
' Library: VBA-Utilities
' Purpose: Wraps one MSForms control for event handling, validation and required-field feedback
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 6.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   One CtrlEvent is created by CtrlEvents.Add for every control on a
'   UserForm. It hooks the control's events through a WithEvents variable of
'   the right MSForms type and provides a unified interface across control
'   types. It supports:
'   - Required field validation with visual feedback: a TextBox, ComboBox
'     or ListBox still to be filled in, or filled in wrongly, is pale red
'     with a red border; a Frame gets the red border
'   - Date picker integration: a click on a date text box opens
'     frmETRcalendar on its date, in the collection's DateFormat, with
'     its clock unless the collection's CalendarShowTime is False
'     (DATEPICKER, see Conditional compilation)
'   - SVG images in a WebBrowser control, and a click on one opening its
'     "HelpLink" (WEBBROWSER, see Conditional compilation)
'   - Time picker controls (hours, minutes, AM/PM)
'   - Numeric input validation
'   - Gray-out functionality for disabled states
'   Every change to a required control marks it manually edited and calls
'   the parent CtrlEvents.CheckOk.
'
'   Events: each control event below raises the matching event of the
'   parent CtrlEvents (Browse, CBUpdated, CtrlKeyDown, CtrlMouseDown,
'   CtrlMouseUp, OpenLink), which a form handles through
'   Private WithEvents Evs As CtrlEvents; see "Host form events" there.
'   They fire for every such control, so a handler filters by name; they
'   are what lets a form handle controls it adds at run time. The old
'   late-bound form hooks (Browse, CBUpdated, CtrlKeyDown, CtrlMouseDown,
'   CtrlMouseUp on the form, CtrlEventOpenLink in the project) are no
'   longer called (5.0).
'   The form's Name must start with "frm": Property Set Control walks up the
'   Parent chain until it finds such a name, and fails otherwise.
'   Errors go to LogControlError, which logs them through LogIt: Tools_Log's
'   WriteLog, or the Immediate window with NO_TOOLS_LOG = 1.
'
' Supported Control Types:
'   - CheckBox, TextBox, ComboBox, SpinButton
'   - ListBox, ListView, MultiPage, Frame
'   - Image, Label, OptionButton, ScrollBar
'   - TabStrip, ToggleButton, CommandButton
'   - WebBrowser (with WEBBROWSER = 1)
'
' Naming Conventions for Controls:
'   Prefix (2 chars) + Type indicator (1 char) + BaseName
'   Type indicators:
'     d = Date, m = Minutes, h = Hours, n = Numbers, c = Decimals, t = AM/PM
'
' Usage:
'   ' Created and driven by CtrlEvents; a form rarely touches one directly.
'   Dim Ev As CtrlEvent
'   Set Ev = Evs.Add(Me.tbName)                ' Evs is the form's CtrlEvents
'   Ev.MakeRequired "NotEmpty"                 ' normally via Evs.MakeRequired
'   If Ev.IsValid = 0 Then Ev.MarkAsValid False
'
' Module Variables:
'   mParent - the owning CtrlEvents collection
'   mRelatedCtrls - controls grouped with this one (same base name)
'   mUserForm - the form found by walking up the Parent chain
'   mCtrl, mCtrlName, mBaseName, mCtrlType - the wrapped control and its identity
'   mTempPath - the SVG copy LoadSVG shows, deleted on terminate (WEBBROWSER)
'   mDisableEvents - suppresses RequiredUpdated while the class changes a control
'   mManuallyEdited - True once the user has changed the control
'   mMPLastPage, mMPThisPage - MultiPage page tracking
'   mForeColor, mValidBackColor, mValidForeColor - original colours
'   mValidationType, mInvalidBackColor, mReqGroupName - required-field settings
'   mMarkOn - True while the red mark is on the control
'   mGrayed - True while GrayOut has grayed the control; it then has no mark
'   mOldBackColor, mOldBackStyle, mOldBorderStyle, mOldBorderColor, mOldSpecialEffect - the
'     look the mark replaced
'   mCheckBox ... mToggleButton - WithEvents hooks, one per control type/role
'   mListView - ListView hook (MSCOMCTL)
'   mWebBrowser, HTMLDOC - WebBrowser and its document's click (WEBBROWSER)
'
' Dependencies:
'   - CtrlEvents: the owning collection; UserForm, CheckOk, Item (default
'     member), DateFormat, CalendarShowTime, RaiseBrowse, RaiseCBUpdated,
'     RaiseCtrlKeyDown, RaiseCtrlMouseDown, RaiseCtrlMouseUp, RaiseOpenLink
'     (version 3.0 or later)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms control types and WithEvents hooks)
'   - Tools_Rounding: RoundDownx (spin-button wrap)
'   - Tools_FileFolder: GetFileName, GetFileExtension (only with WEBBROWSER = 1)
'   - Tools_FileSystem: FileExists (only with WEBBROWSER = 1)
'   - Tools_Colors: FullColor (only with WEBBROWSER = 1)
'   - frmETRcalendar: Display, version 3.1 or later (only with
'     DATEPICKER = 1)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: Tools_Arrays (through Tools_FileFolder)
'   - Reference: Microsoft Windows Common Controls 6.0 (only with MSCOMCTL = 1)
'   - Reference: Microsoft Internet Controls, Microsoft HTML Object Library,
'     Microsoft XML v6.0 (only with WEBBROWSER = 1)
'   - Host: Any
'
' Conditional compilation:
'   Three parts of this class need things a project may not have. Each is
'   compiled only when the project switches it on; left off, the class
'   still compiles and that part does nothing.
'   To switch one on:
'     1. Tools > References: tick the reference(s) it needs (below).
'     2. Tools > <project> Properties > General > Conditional Compilation
'        Arguments: add its name = 1, several separated by " : ", e.g.
'          MSCOMCTL = 1 : WEBBROWSER = 1 : DATEPICKER = 1
'     3. Debug > Compile, then save the file.
'   The arguments are stored in the Office file, not in any module, so
'   importing this class never sets them: set them once in each file.
'
'   MSCOMCTL = 1    ListView events: ticking an item updates a required
'                   field (ItemCheck).
'                   Needs: Microsoft Windows Common Controls 6.0 (SP6)
'   WEBBROWSER = 1  A WebBrowser control: SVG images (LoadSVG, TrimControl,
'                   SetDoc), and a click on the image raises the parent's
'                   OpenLink event with its "HelpLink" property; the
'                   owner's handler opens it (UserFormStyler does).
'                   Needs: Microsoft Internet Controls (SHDocVw),
'                          Microsoft HTML Object Library (MSHTML) and
'                          Microsoft XML, v6.0 (MSXML2)
'   DATEPICKER = 1  A click on a date text box opens the project's calendar
'                   form and writes back the date picked (PickDate);
'                   closing the calendar leaves the date as it was.
'                   Needs: frmETRcalendar 3.1 or later (VBA-Utilities), or
'                          a form of that name with a Display(OldDate,
'                          DateFormat, ShowTime) As String function
'
'   NO_TOOLS_LOG works the other way round: it leaves something out.
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). Set it as in
'                     step 2; it needs no reference.
'
' Change Log:
'   v6.0 - 26-12-28
'       * An invalid control shows a pale red fill and a red border (a Frame
'         the border only), and gets its old look back once valid.
'       * A required control is marked before the user has edited it; one
'         that is disabled or grayed out is not marked.
'       * InvalidBackColor defaults to the pale red (it was vbRed); a colour
'         passed in still sets the fill.
'       * A ListBox also keeps its scroll position when it is recoloured.
'   v5.2 - 26-12-23
'       * TrimControl waits PAGE_WAIT_SEC (0.5 s) at most, not until the page
'         is ready: a picture that never loads is left untrimmed, with a
'         WARNING in the log, and no longer keeps the form from opening.
'   v5.1 - 26-12-23
'       * LoadSVG and TrimControl wait for the page with a 1 ms Sleep on each
'         pass (new private WaitForPage): no busy CPU if it never loads.
'       * LoadSVG's wait ends after PAGE_WAIT_SEC (0.5 s), not after 1,000
'         passes. TrimControl still waits until the page is ready.
'   v5.0 - 26-12-18
'       * The deprecated late-bound hooks are gone: the form's Browse,
'         CBUpdated, CtrlKeyDown, CtrlMouseDown, CtrlMouseUp and the
'         project's CtrlEventOpenLink are no longer called; handle the
'         parent CtrlEvents' events. Needs CtrlEvents 3.0.
'       * Property Set UserForm removed (it only served the hooks).
'   v4.2 - 26-12-18
'       * Each control event raises the parent CtrlEvents' typed event first
'         (Browse, CBUpdated, CtrlKeyDown, CtrlMouseDown, CtrlMouseUp,
'         OpenLink), then calls the old form hook. Needs CtrlEvents 2.8.
'       * OpenLink: a handler that sets Handled stops the CtrlEventOpenLink
'         hook from opening the link again.
'       * The form hooks and CtrlEventOpenLink are deprecated; removal comes
'         with the next major version.
'   v4.1 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v4.0 - 26-10-24
'       * DATEPICKER = 1: PickDate passes the collection's CalendarShowTime
'         to frmETRcalendar.Display as ShowTime (False: no clock, no
'         timer). Needs frmETRcalendar 3.1; a project's own calendar form
'         needs Display's third parameter, ShowTime.
'       * Dependencies lists frmETRcalendar (it was under Project supplies).
'   v3.0 - 26-10-24
'       * DATEPICKER = 1: PickDate calls frmETRcalendar.Display(OldDate,
'         DateFormat) with the collection's DateFormat - the calendar
'         opens on the box's date read in that format and returns the date
'         in it, and closing the calendar keeps the date (it cleared the
'         box). Needs frmETRcalendar 3.0 (VBA-Utilities); a project's own
'         calendar form needs a Display function.
'   v2.10 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.9 - 26-10-20
'       * Errors go to Tools_Log's WriteLog through a private LogIt (the
'         Immediate window with NO_TOOLS_LOG = 1), no longer only to the
'         Immediate window under DEBUG_MODE. Needs Tools_Log, or
'         NO_TOOLS_LOG = 1.
'   Full wording and older entries: ChangeLogs/CtrlEvent.txt (VBA-Utilities repo)
'=======================================================

'===============================================================================
' PRIVATE MEMBER VARIABLES
'===============================================================================

' Parent reference and related controls
Private mParent As CtrlEvents
Private mRelatedCtrls As Collection
Private mUserForm As MSForms.UserForm


' Control identity
Private mCtrl As MSForms.Control
Private mCtrlName As String
Private mBaseName As String
Private mCtrlType As String
Private mTempPath As String

' State flags
Private mDisableEvents As Boolean
Private mManuallyEdited As Boolean

' MultiPage tracking
Private mMPLastPage As Long
Private mMPThisPage As Long

' Visual properties
Private mForeColor As Long
Private mValidationType As String
Private mInvalidBackColor As Long
Private mValidBackColor As Long
Private mValidForeColor As Long
Private mReqGroupName As String

' The red mark, and the look it replaced
Private mMarkOn As Boolean
Private mGrayed As Boolean
Private mOldBackColor As Long
Private mOldBackStyle As Long
Private mOldBorderStyle As Long
Private mOldBorderColor As Long
Private mOldSpecialEffect As Long

'===============================================================================
' WITHEVENTS CONTROL DECLARATIONS
'===============================================================================

' CheckBox controls
Private WithEvents mCheckBox As MSForms.CheckBox
Attribute mCheckBox.VB_VarHelpID = -1
Private WithEvents mAMPMCheckBox As MSForms.CheckBox
Attribute mAMPMCheckBox.VB_VarHelpID = -1

' TextBox controls
Private WithEvents mTextBox As MSForms.TextBox
Attribute mTextBox.VB_VarHelpID = -1
Private WithEvents mDateTextbox As MSForms.TextBox
Attribute mDateTextbox.VB_VarHelpID = -1
Private WithEvents mMinutesTextBox As MSForms.TextBox
Attribute mMinutesTextBox.VB_VarHelpID = -1
Private WithEvents mHoursTextBox As MSForms.TextBox
Attribute mHoursTextBox.VB_VarHelpID = -1
Private WithEvents mNumbersTextBox As MSForms.TextBox
Attribute mNumbersTextBox.VB_VarHelpID = -1
Private WithEvents mDecimalsTextBox As MSForms.TextBox
Attribute mDecimalsTextBox.VB_VarHelpID = -1

' ComboBox controls
Private WithEvents mComboBox As MSForms.ComboBox
Attribute mComboBox.VB_VarHelpID = -1
Private WithEvents mAMPMComboBox As MSForms.ComboBox
Attribute mAMPMComboBox.VB_VarHelpID = -1

' SpinButton controls
Private WithEvents mSpinButton As MSForms.SpinButton
Attribute mSpinButton.VB_VarHelpID = -1
Private WithEvents mMinutesSpinButton As MSForms.SpinButton
Attribute mMinutesSpinButton.VB_VarHelpID = -1
Private WithEvents mHoursSpinButton As MSForms.SpinButton
Attribute mHoursSpinButton.VB_VarHelpID = -1
Private WithEvents mNumbersSpinButton As MSForms.SpinButton
Attribute mNumbersSpinButton.VB_VarHelpID = -1
Private WithEvents mDecimalsSpinButton As MSForms.SpinButton
Attribute mDecimalsSpinButton.VB_VarHelpID = -1
Private WithEvents mAMPMSpinButton As MSForms.SpinButton
Attribute mAMPMSpinButton.VB_VarHelpID = -1

' List controls
Private WithEvents mListBox As MSForms.ListBox
Attribute mListBox.VB_VarHelpID = -1
#If MSCOMCTL Then
' MSCOMCTL branch - compiled only when the project defines MSCOMCTL = 1
' (Tools > <project> Properties > Conditional Compilation Arguments) and has
' the reference Microsoft Windows Common Controls 6.0.
' See "Conditional compilation" in the banner.
Private WithEvents mListView As MSComctlLib.ListView
#End If

' Container and navigation controls
Private WithEvents mMultiPage As MSForms.MultiPage
Attribute mMultiPage.VB_VarHelpID = -1
Private WithEvents mFrame As MSForms.Frame
Attribute mFrame.VB_VarHelpID = -1

' Other controls
Private WithEvents mCommandButton As MSForms.CommandButton
Attribute mCommandButton.VB_VarHelpID = -1
Private WithEvents mImage As MSForms.Image
Attribute mImage.VB_VarHelpID = -1
Private WithEvents mLabel As MSForms.label
Attribute mLabel.VB_VarHelpID = -1
Private WithEvents mOptionButton As MSForms.OptionButton
Attribute mOptionButton.VB_VarHelpID = -1
Private WithEvents mScrollBar As MSForms.ScrollBar
Attribute mScrollBar.VB_VarHelpID = -1
Private WithEvents mTabStrip As MSForms.TabStrip
Attribute mTabStrip.VB_VarHelpID = -1
Private WithEvents mToggleButton As MSForms.ToggleButton
Attribute mToggleButton.VB_VarHelpID = -1

#If WEBBROWSER Then
' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
' (Tools > <project> Properties > Conditional Compilation Arguments) and has
' the references Microsoft Internet Controls, Microsoft HTML Object Library
' and Microsoft XML, v6.0. See "Conditional compilation" in the banner.
Private WithEvents mWebBrowser As SHDocVw.WebBrowser
Private WithEvents HTMLDOC As MSHTML.HTMLDocument

' WaitForPage: the pause on each pass, and the limit in seconds
#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If
Private Const WAIT_PAUSE_MS As Long = 1
Private Const PAGE_WAIT_SEC As Double = 0.5
#End If

Private Const MODULE_NAME As String = "CtrlEvent"

' The mark of a control still to be filled in, or filled in wrongly
Private Const REQUIRED_FILL_COLOR As Long = &HE8E8FD     ' #fde8e8, pale red
Private Const REQUIRED_BORDER_COLOR As Long = &H5A40C0   ' #c0405a, red
' InvalidBackColor left out: the class's own fill
Private Const DEFAULT_FILL As Long = -1

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Default validation - field must not be empty
Private Const VALIDATION_TYPE_NOT_EMPTY As String = "NotEmpty"

' Date validation - field must contain a valid date
Private Const VALIDATION_TYPE_DATE As String = "Date"

' Minutes validation - field must be 0-59
Private Const VALIDATION_TYPE_MINUTES As String = "Minutes"

' Hours validation - field must be 1-12 (12-hour format)
Private Const VALIDATION_TYPE_HOURS As String = "Hours"

' Whole number validation - field must be an integer
Private Const VALIDATION_TYPE_NUMBERS As String = "Numbers"

' Decimal validation - field must be a numeric value
Private Const VALIDATION_TYPE_DECIMALS As String = "Decimals"

' Email validation - field must match pattern *@*.*
Private Const VALIDATION_TYPE_EMAIL As String = "Email"
Private Const COMBOBOX_PLACEHOLDER As String = "-- Choose "

'===============================================================================
' PUBLIC PROPERTIES
'===============================================================================

'=======================================================
' Property Set: parent
' Purpose: Sets the parent CtrlEvents collection that owns this control
'
' Description:
'   Also takes the collection's UserForm as this wrapper's form.
'
' Parameters:
'   Parent - the owning CtrlEvents. Required.
'
' Usage:
'   Set Ev.Parent = Evs                       ' done by CtrlEvents.Add
'=======================================================
Property Set Parent(ByVal Parent As CtrlEvents)
    Set mParent = Parent
    Set mUserForm = Parent.UserForm
End Property

'=======================================================
' Property Set: Related
' Purpose: Sets the collection of related controls (same base name)
'
' Parameters:
'   Related - the related controls, as returned by CtrlEvents.GetRelated. Required.
'
' Usage:
'   Set Ev.Related = Evs.GetRelated("tbhStart")
'=======================================================
Property Set Related(ByVal Related As Collection)
    Set mRelatedCtrls = Related
End Property

'=======================================================
' Property Get: Related
' Purpose: Returns the collection of related controls (same base name)
'
' Returns:
'   Collection - the related controls, or Nothing if never set
'
' Usage:
'   Debug.Print Ev.Related.Count
'=======================================================
Property Get Related() As Collection
    Set Related = mRelatedCtrls
End Property

'=======================================================
' Property Get: Name
' Purpose: Returns the name of the wrapped control
'
' Returns:
'   String - the control's Name
'
' Usage:
'   Debug.Print Ev.Name
'=======================================================
Property Get Name() As String
    Name = mCtrl.Name
End Property

'=======================================================
' Property Let: BaseName
' Purpose: Sets the base name (control name without its lowercase prefix)
'
' Parameters:
'   BaseName - the base name, e.g. "Start" for tbhStart. Required.
'
' Usage:
'   Ev.BaseName = "Start"                     ' done by CtrlEvents.Add
'=======================================================
Property Let BaseName(ByVal BaseName As String)
    mBaseName = BaseName
End Property

'=======================================================
' Property Get: BaseName
' Purpose: Returns the base name (control name without its lowercase prefix)
'
' Returns:
'   String - the base name
'
' Usage:
'   Debug.Print Ev.BaseName
'=======================================================
Property Get BaseName() As String
    BaseName = mBaseName
End Property

'=======================================================
' Property Let: ManuallyEdited
' Purpose: Sets whether the user has edited this control
'
' Parameters:
'   ManuallyEdited - True once edited; MarkAsValid colours a control that is not
'     required only once it is edited. Required.
'
' Usage:
'   Ev.ManuallyEdited = True
'=======================================================
Property Let ManuallyEdited(ByVal ManuallyEdited As Boolean)
    mManuallyEdited = ManuallyEdited
End Property

'=======================================================
' Property Get: ManuallyEdited
' Purpose: Returns whether the user has edited this control
'
' Description:
'   For a container, also True when any control directly inside it was edited.
'
' Returns:
'   Boolean - True if this control, or a child, was edited
'
' Usage:
'   If Ev.ManuallyEdited Then Ev.MarkAsValid False
'=======================================================
Property Get ManuallyEdited() As Boolean
    ManuallyEdited = mManuallyEdited
    
    If ManuallyEdited Then Exit Property
    
    ' Check child controls for containers
    ManuallyEdited = CheckChildrenManuallyEdited()
End Property

'=======================================================
' Property Let: InvalidBackColor
' Purpose: Sets the background colour used for the invalid state
'
' Parameters:
'   InvalidBackColor - the colour, e.g. RGB(255, 200, 200). Required.
'
' Usage:
'   Ev.InvalidBackColor = RGB(255, 200, 200)
'=======================================================
Property Let InvalidBackColor(ByVal InvalidBackColor As Long)
    mInvalidBackColor = InvalidBackColor
End Property

'=======================================================
' Property Get: InvalidBackColor
' Purpose: Returns the background colour used for the invalid state
'
' Returns:
'   Long - the colour
'
' Usage:
'   c = Ev.InvalidBackColor
'=======================================================
Property Get InvalidBackColor() As Long
    InvalidBackColor = mInvalidBackColor
End Property

'=======================================================
' Property Get: ValidBackColor
' Purpose: Returns the original background colour (valid state)
'
' Returns:
'   Long - the control's back colour when it was wrapped
'
' Usage:
'   c = Ev.ValidBackColor
'=======================================================
Property Get ValidBackColor() As Long
    ValidBackColor = mValidBackColor
End Property

'=======================================================
' Property Let: ValidationType
' Purpose: Sets the validation type for this control
'
' Description:
'   MakeRequired overwrites it, and a TextBox named with a d/m/h/n/c type
'   indicator gets its type from the name.
'
' Parameters:
'   ValidationType - "NotEmpty", "Date", "Minutes", "Hours", "Numbers",
'     "Decimals", "Email", or a Like pattern. Required.
'
' Usage:
'   Ev.ValidationType = "Email"
'=======================================================
Property Let ValidationType(ByVal ValidationType As String)
    mValidationType = ValidationType
End Property

'=======================================================
' Property Get: Control
' Purpose: Returns the wrapped MSForms control
'
' Returns:
'   MSForms.Control - the control
'
' Usage:
'   Evs("tbName").Control.SetFocus
'=======================================================
Property Get Control() As MSForms.Control
    Set Control = mCtrl
End Property

'=======================================================
' Property Set: Control
' Purpose: Wraps a control: reads its properties and hooks its events
'
' Description:
'   Walks up .Parent until an object whose Name starts with "frm" (the form),
'   then reads colours, name and type, hooks the matching WithEvents variable
'   and stores the fore colour. On any error, such as a form not named frm*,
'   the error goes to LogControlError and the control is left unhooked.
'
' Parameters:
'   Ctrl - the MSForms control to wrap. Required.
'
' Usage:
'   Set Ev.Control = Me.tbName                ' done by CtrlEvents.Add
'=======================================================
Property Set Control(ByVal Ctrl As MSForms.Control)
    On Error GoTo ErrorHandler
    Dim XObj As Object
    Set mCtrl = Ctrl
    Set XObj = mCtrl
    Do
        Set XObj = XObj.Parent
    Loop Until XObj.Name Like "frm*"
    Set mUserForm = XObj
    InitializeControlProperties
    AssignControlByType
    StoreForeColor
    Exit Property
    
ErrorHandler:
    LogControlError "Control_Set", Err.Number, Err.Description
End Property

'===============================================================================
' PRIVATE INITIALIZATION HELPERS
'===============================================================================

'=======================================================
' Sub: InitializeControlProperties
' Purpose: Initializes common control properties (colours, name, type)
'
' Description:
'   Normalises a versioned ListView type name to "ListView" and defaults the
'   validation type to "NotEmpty".
'
' Usage:
'   InitializeControlProperties               ' from Property Set Control
'=======================================================
Private Sub InitializeControlProperties()
    On Error Resume Next
    
    mValidBackColor = mCtrl.BackColor
    mValidForeColor = mCtrl.ForeColor
    mInvalidBackColor = REQUIRED_FILL_COLOR
    mCtrlName = mCtrl.Name
    mCtrlType = TypeName(mCtrl)
    
    ' Normalize ListView type name (may have version suffix)
    If mCtrlType Like "ListView*" Then mCtrlType = "ListView"
    
    ' Set default validation type
    If Len(mValidationType) = 0 Then mValidationType = VALIDATION_TYPE_NOT_EMPTY
End Sub

'=======================================================
' Sub: AssignControlByType
' Purpose: Routes the control to the WithEvents variable for its type
'
' Usage:
'   AssignControlByType                       ' from Property Set Control
'=======================================================
Private Sub AssignControlByType()
    Select Case mCtrlType
        Case "CheckBox"
            Set mCheckBox = mCtrl
        Case "TextBox"
            AssignTextBoxControl
        Case "ComboBox"
            AssignComboBoxControl
        Case "SpinButton"
            AssignSpinButtonControl
        Case "Frame"
            Set mFrame = mCtrl
        Case "Image"
            Set mImage = mCtrl
        Case "Label"
            Set mLabel = mCtrl
        Case "ListBox"
            Set mListBox = mCtrl
#If MSCOMCTL Then
        ' MSCOMCTL branch - only with MSCOMCTL = 1 and Microsoft Windows
        ' Common Controls 6.0; see "Conditional compilation" in the banner
        Case "ListView"
            Set mListView = mCtrl
#End If
        Case "MultiPage"
            Set mMultiPage = mCtrl
        Case "OptionButton"
            Set mOptionButton = mCtrl
        Case "ScrollBar"
            Set mScrollBar = mCtrl
        Case "TabStrip"
            Set mTabStrip = mCtrl
        Case "ToggleButton"
            Set mToggleButton = mCtrl
        Case "CommandButton"
            Set mCommandButton = mCtrl
#If WEBBROWSER Then
        ' WEBBROWSER branch - only with WEBBROWSER = 1 and the references
        ' Microsoft Internet Controls, Microsoft HTML Object Library and
        ' Microsoft XML, v6.0; see "Conditional compilation" in the banner
        Case "WebBrowser"
            Set mWebBrowser = mCtrl
#End If
    End Select
End Sub

'=======================================================
' Sub: AssignTextBoxControl
' Purpose: Hooks a TextBox and, for a required one, its typed hook by naming convention
'
' Description:
'   The 3rd name character picks the hook and validation type: d Date,
'   m Minutes, h Hours, n Numbers, c Decimals. The typed part runs only when a
'   required group is already set, which is not yet the case when Set Control
'   runs from CtrlEvents.Add; ConfigureTextBoxValidationType does it later.
'
' Usage:
'   AssignTextBoxControl                      ' from AssignControlByType
'=======================================================
Private Sub AssignTextBoxControl()
    Set mTextBox = mCtrl
    
    If Len(mReqGroupName) = 0 Then Exit Sub
    
    Select Case Mid$(mCtrl.Name, 3, 1)
        Case "d"
            Set mDateTextbox = mCtrl
            mValidationType = VALIDATION_TYPE_DATE
        Case "m"
            Set mMinutesTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_MINUTES
        Case "h"
            Set mHoursTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_HOURS
        Case "n"
            Set mNumbersTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_NUMBERS
        Case "c"
            Set mDecimalsTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_DECIMALS
    End Select
End Sub

'=======================================================
' Sub: AssignComboBoxControl
' Purpose: Hooks a ComboBox and fills an empty AM/PM combo with "AM" and "PM"
'
' Description:
'   A combo is AM/PM when the 3rd name character is t.
'
' Usage:
'   AssignComboBoxControl                     ' from AssignControlByType
'=======================================================
Private Sub AssignComboBoxControl()
    Set mComboBox = mCtrl
    
    ' Check if this is an AM/PM time combo
    If Mid$(mCtrl.Name, 3, 1) = "t" Then
        If mCtrl.ListCount = 0 Then
            Set mAMPMComboBox = mCtrl
            mAMPMComboBox.AddItem "AM"
            mAMPMComboBox.AddItem "PM"
        End If
    End If
End Sub

'=======================================================
' Sub: AssignSpinButtonControl
' Purpose: Hooks a SpinButton and configures it by the type indicator in its name
'
' Description:
'   3rd name character: t AM/PM, m Minutes (0-59), h Hours (1-12), n Numbers,
'   c Decimals. Min and Max are then widened by one to allow wrap-around.
'
' Usage:
'   AssignSpinButtonControl                   ' from AssignControlByType
'=======================================================
Private Sub AssignSpinButtonControl()
    Set mSpinButton = mCtrl
    
    Select Case Mid$(mCtrl.Name, 3, 1)
        Case "t"
            Set mAMPMSpinButton = mCtrl
        Case "m"
            Set mMinutesSpinButton = mCtrl
            ConfigureMinutesSpinButton
        Case "h"
            Set mHoursSpinButton = mCtrl
            ConfigureHoursSpinButton
        Case "n"
            Set mNumbersSpinButton = mCtrl
        Case "c"
            Set mDecimalsSpinButton = mCtrl
    End Select
    
    ' Extend min/max by 1 to allow wrap-around
    mCtrl.Min = mCtrl.Min - 1
    mCtrl.Max = mCtrl.Max + 1
End Sub

'=======================================================
' Sub: ConfigureMinutesSpinButton
' Purpose: Sets up a minutes spin button: range 0-59, start 45, steps of 15
'
' Usage:
'   ConfigureMinutesSpinButton                ' from AssignSpinButtonControl
'=======================================================
Private Sub ConfigureMinutesSpinButton()
    With mCtrl
        .Min = 0
        .Max = 59
        .Value = 45
        .SmallChange = 15
    End With
End Sub

'=======================================================
' Sub: ConfigureHoursSpinButton
' Purpose: Sets up an hours spin button: range 1-12 (12-hour format), start 11
'
' Usage:
'   ConfigureHoursSpinButton                  ' from AssignSpinButtonControl
'=======================================================
Private Sub ConfigureHoursSpinButton()
    With mCtrl
        .Min = 1
        .Max = 12
        .Value = 11
    End With
End Sub

'=======================================================
' Sub: StoreForeColor
' Purpose: Stores the control's foreground colour for later restoration
'
' Usage:
'   StoreForeColor                            ' from Property Set Control
'=======================================================
Private Sub StoreForeColor()
    On Error Resume Next
    mForeColor = mCtrl.ForeColor
End Sub

'=======================================================
' Function: CheckChildrenManuallyEdited
' Purpose: Checks whether any control directly inside this container was edited
'
' Returns:
'   Boolean - True if a child was edited; False otherwise, or for a non-container
'
' Usage:
'   ManuallyEdited = CheckChildrenManuallyEdited()
'=======================================================
Private Function CheckChildrenManuallyEdited() As Boolean
    On Error GoTo ExitFunction
    
    Dim XCtrl As MSForms.Control
    
    For Each XCtrl In mCtrl.Controls
        If mParent(XCtrl.Name).ManuallyEdited Then
            CheckChildrenManuallyEdited = True
            Exit Function
        End If
    Next XCtrl
    
ExitFunction:
    CheckChildrenManuallyEdited = False
End Function

'===============================================================================
' PUBLIC METHODS
'===============================================================================

'=======================================================
' Sub: MakeRequired
' Purpose: Marks this control as required with the given validation
'
' Parameters:
'   ValidationType - rule to apply (see IsValid). Default: "NotEmpty".
'   InvalidBackColor - fill when invalid. Default: the class's pale red
'     (REQUIRED_FILL_COLOR); the border is always REQUIRED_BORDER_COLOR.
'   ReqGroupName - group name for related controls. Default: "Me" (also used for "").
'
' Usage:
'   Ev.MakeRequired "Date", , "Start"         ' normally via CtrlEvents.MakeRequired
'=======================================================
Sub MakeRequired(Optional ByVal ValidationType As String = "NotEmpty", _
    Optional ByVal InvalidBackColor As Long = DEFAULT_FILL, _
    Optional ByVal ReqGroupName As String = "Me")
    On Error GoTo ErrorHandler
    
    mValidationType = ValidationType
    If Len(ReqGroupName) = 0 Then ReqGroupName = "Me"
    
    ' Handle specific control types
    Select Case mCtrlType
        Case "ComboBox"
            AddComboBoxPlaceholder
        Case "TextBox"
            ConfigureTextBoxValidationType
    End Select
    
    If InvalidBackColor = DEFAULT_FILL Then InvalidBackColor = REQUIRED_FILL_COLOR
    mInvalidBackColor = InvalidBackColor
    mReqGroupName = ReqGroupName
    mManuallyEdited = False
    
    
    Exit Sub
    
ErrorHandler:
    LogControlError "MakeRequired", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: AddComboBoxPlaceholder
' Purpose: Puts a "-- Choose <Name> --" first item in a required combo
'
' Description:
'   Skips AM/PM combos. <Name> is the control's base name split into words
'   (SplitWords); the item is selected, so the combo starts on it.
'
' Usage:
'   AddComboBoxPlaceholder                    ' from MakeRequired
'=======================================================
Private Sub AddComboBoxPlaceholder()
    ' Don't add placeholder to AM/PM combos
    If Mid$(mCtrl.Name, 3, 1) = "t" Then Exit Sub
    
    mCtrl.AddItem COMBOBOX_PLACEHOLDER & SplitWords(mBaseName) & " --", 0
    mCtrl.ListIndex = 0
End Sub

'=======================================================
' Sub: ConfigureTextBoxValidationType
' Purpose: Sets a required TextBox's typed hook and validation type from its name
'
' Description:
'   3rd name character: d Date, m Minutes, h Hours, n Numbers, c Decimals.
'
' Usage:
'   ConfigureTextBoxValidationType            ' from MakeRequired
'=======================================================
Private Sub ConfigureTextBoxValidationType()
    Select Case Mid$(mCtrl.Name, 3, 1)
        Case "d"
            Set mDateTextbox = mCtrl
            mValidationType = VALIDATION_TYPE_DATE
        Case "m"
            Set mMinutesTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_MINUTES
        Case "h"
            Set mHoursTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_HOURS
        Case "n"
            Set mNumbersTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_NUMBERS
        Case "c"
            Set mDecimalsTextBox = mCtrl
            mValidationType = VALIDATION_TYPE_DECIMALS
    End Select
End Sub

'=======================================================
' Sub: GrayOut
' Purpose: Enables or disables the control with a visual gray-out effect
'
' Description:
'   Graying sets vbInactiveTitleBar as the back colour of a TextBox or ComboBox,
'   the fore colour of a CheckBox or OptionButton, and both for a ListBox.
'   A red mark is taken off first; restored, the control is marked again by
'   the parent's next CheckOk.
'
' Parameters:
'   Activate - True restores the normal colours, False grays out. Default: False.
'   Enabled - True keeps the control enabled; it is enabled when Activate Or Enabled. Default: False.
'
' Usage:
'   Ev.GrayOut                                ' gray out and disable
'   Ev.GrayOut True                           ' restore
'=======================================================
Sub GrayOut(Optional ByVal Activate As Boolean, Optional ByVal Enabled As Boolean)
    On Error GoTo ErrorHandler
    
    Dim mFore As Long
    Dim mBack As Long
    Dim mActive As Boolean
    
    ShowMark False
    mGrayed = Not Activate
    mActive = Activate Or Enabled
    mBack = mValidBackColor
    mFore = mValidForeColor
    
    ' Apply type-specific gray-out colors
    Select Case mCtrlType
        Case "TextBox", "ComboBox"
            mBack = IIf(Activate, mValidBackColor, vbInactiveTitleBar)
        Case "CheckBox", "OptionButton"
            mFore = IIf(Activate, mValidForeColor, vbInactiveTitleBar)
        Case "ListBox"
            mBack = IIf(Activate, mValidBackColor, vbInactiveTitleBar)
            mFore = IIf(Activate, mValidForeColor, vbInactiveTitleBar)
    End Select
    
    ' Apply changes only if different from current
    If mCtrl.BackColor <> mBack Then BackColor = mBack
    If mCtrl.ForeColor <> mFore Then mCtrl.ForeColor = mFore
    If mCtrl.Enabled <> mActive Then mCtrl.Enabled = mActive
    
    Exit Sub
    
ErrorHandler:
    LogControlError "GrayOut", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: MarkAsValid
' Purpose: Shows, or takes off, the red mark
'
' Description:
'   A required control is marked at any time; another one only once the user
'   has edited it (ManuallyEdited). A disabled or grayed-out control is never
'   marked: the user cannot fill it in.
'
' Parameters:
'   IsValid - True takes the mark off, False shows it. Required.
'
' Usage:
'   Ev.MarkAsValid False
'=======================================================
Sub MarkAsValid(ByVal IsValid As Boolean)
    On Error GoTo ErrorHandler

    If Len(mReqGroupName) = 0 Then
        If Not ManuallyEdited Then Exit Sub
    End If

    ShowMark Not IsValid And mCtrl.Enabled And Not mGrayed

    Exit Sub

ErrorHandler:
    LogControlError "MarkAsValid", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: ShowMark
' Purpose: Puts the red mark on the control, or gives it its old look back
'
' Description:
'   TextBox, ComboBox and ListBox get the fill and the border, a Frame the
'   border only; other types are left alone (CtrlEvents draws a box around
'   them). The look replaced is read when the mark goes on. Taking the mark
'   off leaves a fill the form has set meanwhile.
'
' Parameters:
'   MarkOn - True to show the mark, False to take it off. Required.
'
' Usage:
'   ShowMark True                             ' from MarkAsValid
'=======================================================
Private Sub ShowMark(ByVal MarkOn As Boolean)
    Dim Fill As Long

    Select Case mCtrlType
        Case "TextBox", "ComboBox", "ListBox", "Frame"
        Case Else
            Exit Sub
    End Select
    If MarkOn = mMarkOn Then Exit Sub

    If MarkOn Then
        mOldBackColor = mCtrl.BackColor
        ' UserFormStyler makes fields transparent, which would hide the fill
        If mCtrlType = "TextBox" Or mCtrlType = "ComboBox" Then
            mOldBackStyle = mCtrl.BackStyle
            mCtrl.BackStyle = fmBackStyleOpaque
        End If
        mOldBorderStyle = mCtrl.BorderStyle
        mOldBorderColor = mCtrl.BorderColor
        mOldSpecialEffect = mCtrl.SpecialEffect
        Fill = IIf(mCtrlType = "Frame", mOldBackColor, mInvalidBackColor)
        SetLook Fill, fmBorderStyleSingle, REQUIRED_BORDER_COLOR, fmSpecialEffectFlat
    Else
        Fill = mCtrl.BackColor
        If Fill = mInvalidBackColor Then Fill = mOldBackColor
        SetLook Fill, mOldBorderStyle, mOldBorderColor, mOldSpecialEffect
        If mCtrlType = "TextBox" Or mCtrlType = "ComboBox" Then mCtrl.BackStyle = mOldBackStyle
    End If
    mMarkOn = MarkOn
End Sub

'=======================================================
' Sub: SetLook
' Purpose: Sets the control's fill and border in one go
'
' Description:
'   A single border and a special effect exclude each other in MSForms:
'   setting one clears the other, so the effect is set first.
'
' Parameters:
'   Fill - back colour. Required.
'   Style - BorderStyle (fmBorderStyle). Required.
'   LineColor - BorderColor. Required.
'   Effect - SpecialEffect (fmSpecialEffect). Required.
'
' Usage:
'   SetLook mInvalidBackColor, fmBorderStyleSingle, REQUIRED_BORDER_COLOR, fmSpecialEffectFlat
'=======================================================
Private Sub SetLook(ByVal Fill As Long, ByVal Style As Long, _
    ByVal LineColor As Long, ByVal Effect As Long)
    Dim Picked As Collection
    Dim ListState As Variant
    Dim FrameCtrl As MSForms.Frame

    If mCtrlType = "ListBox" Then Set Picked = SaveListState(ListState)

    If mCtrl.BackColor <> Fill Then mCtrl.BackColor = Fill
    mCtrl.SpecialEffect = Effect
    If mCtrl.BorderStyle <> Style Then mCtrl.BorderStyle = Style
    mCtrl.BorderColor = LineColor
    If mCtrlType = "Frame" Then
        ' On screen a Frame otherwise keeps its earlier border colour
        Set FrameCtrl = mCtrl
        FrameCtrl.Repaint
    End If

    If mCtrlType = "ListBox" Then RestoreListState Picked, ListState
End Sub

'===============================================================================
' VALIDATION METHODS
'===============================================================================

'=======================================================
' Function: IsValid
' Purpose: Validates the control according to its type and validation type
'
' Parameters:
'   ValidationType - used only when no type is set yet; MakeRequired sets one. Default: "NotEmpty".
'   InvalidBackColor - not used by the check. Default: vbRed.
'
' Returns:
'   Long - 1 valid, 0 invalid, -1 not applicable (hidden control, or a type with no rule)
'
' Usage:
'   If Ev.IsValid = 0 Then Ev.MarkAsValid False
'=======================================================
Function IsValid(Optional ByVal ValidationType As String = "NotEmpty", _
    Optional ByVal InvalidBackColor As Long = vbRed) As Long
    On Error GoTo ErrorHandler
    
    ' Initialize parameters
    If InvalidBackColor <> -1 Then InvalidBackColor = mInvalidBackColor
    If Len(mValidationType) = 0 Then
        mValidationType = ValidationType
    Else
        ValidationType = mValidationType
    End If
    
    IsValid = -1
    
    ' Skip hidden controls
    If mCtrl.Visible = False Then Exit Function
    
    ' Route to type-specific validator
    Select Case mCtrlType
        Case "ListBox"
            IsValid = ValidateListBox()
        Case "ListView"
            IsValid = ValidateListView()
        Case "CheckBox", "ToggleButton"
            IsValid = ValidateCheckBox()
        Case "OptionButton"
            IsValid = ValidateOptionButton()
        Case "TextBox", "ComboBox"
            IsValid = ValidateTextOrCombo(ValidationType)
        Case "ScrollBar"
            ' ScrollBar validation not implemented
            IsValid = -1
        Case Else
            IsValid = -1
    End Select
    
    Exit Function
    
ErrorHandler:
    IsValid = -1
    LogControlError "IsValid", Err.Number, Err.Description
End Function

'=======================================================
' Function: ValidateListBox
' Purpose: Validates that at least one item is selected in a ListBox
'
' Returns:
'   Long - 1 if an item is selected, 0 otherwise
'
' Usage:
'   IsValid = ValidateListBox()
'=======================================================
Private Function ValidateListBox() As Long
    Dim i As Long
    
    For i = 0 To mCtrl.ListCount - 1
        If mCtrl.Selected(i) Then
            ValidateListBox = 1
            Exit Function
        End If
    Next i
    
    ValidateListBox = 0
End Function

'=======================================================
' Function: ValidateListView
' Purpose: Validates that at least one item is checked in a ListView
'
' Returns:
'   Long - 1 if an item is checked or the ListView has no checkboxes, 0 otherwise
'
' Usage:
'   IsValid = ValidateListView()
'=======================================================
Private Function ValidateListView() As Long
    Dim i As Long
    
    ValidateListView = 0
    
    If Not mCtrl.Checkboxes Then
        ValidateListView = 1
        Exit Function
    End If
    
    For i = 1 To mCtrl.ListItems.Count
        If mCtrl.ListItems(i).Checked Then
            ValidateListView = 1
            Exit Function
        End If
    Next i
End Function

'=======================================================
' Function: ValidateCheckBox
' Purpose: Validates that a CheckBox or ToggleButton is checked
'
' Returns:
'   Long - 1 if checked, 0 if unchecked
'
' Usage:
'   IsValid = ValidateCheckBox()
'=======================================================
Private Function ValidateCheckBox() As Long
    ValidateCheckBox = IIf(mCtrl.Value, 1, 0)
End Function

'=======================================================
' Function: ValidateOptionButton
' Purpose: Validates that one option in the group is selected
'
' Returns:
'   Long - 1 if an option in the related group (or this one) is selected, 0 if none
'
' Usage:
'   IsValid = ValidateOptionButton()
'=======================================================
Private Function ValidateOptionButton() As Long
    Dim i As Long
    
    If mRelatedCtrls Is Nothing Then
        ValidateOptionButton = IIf(mCtrl.Value, 1, 0)
        Exit Function
    End If
    
    For i = 1 To mRelatedCtrls.Count
        If TypeName(mRelatedCtrls(i)) = "OptionButton" Then
            If mRelatedCtrls(i).Value Then
                ValidateOptionButton = 1
                Exit Function
            End If
        End If
    Next i
    
    ValidateOptionButton = 0
End Function

'=======================================================
' Function: ValidateTextOrCombo
' Purpose: Validates a TextBox or ComboBox value by validation type
'
' Description:
'   Dispatches on the first 8 characters of ValidationType; any other value is
'   used as a Like pattern (case-sensitive: this class uses Option Compare Binary).
'
' Parameters:
'   ValidationType - the type of validation to perform. Required.
'
' Returns:
'   Long - 1 if valid, 0 if invalid
'
' Usage:
'   IsValid = ValidateTextOrCombo("Email")
'=======================================================
Private Function ValidateTextOrCombo(ByVal ValidationType As String) As Long
    Dim CtrlValue As Variant
    CtrlValue = mCtrl.Value
    
    Select Case Left$(ValidationType, 8)
        Case "Date"
            ValidateTextOrCombo = ValidateDate(CtrlValue)
        Case "Minutes"
            ValidateTextOrCombo = ValidateMinutes(CtrlValue)
        Case "Hours"
            ValidateTextOrCombo = ValidateHours(CtrlValue)
        Case "Numbers"
            ValidateTextOrCombo = ValidateWholeNumber(CtrlValue)
        Case "Decimals"
            ValidateTextOrCombo = ValidateDecimal(CtrlValue)
        Case "NotEmpty"
            ValidateTextOrCombo = ValidateNotEmpty(CtrlValue)
        Case "Email"
            ValidateTextOrCombo = ValidateEmail(CtrlValue)
        Case Else
            ' Use validation type as pattern
            ValidateTextOrCombo = IIf(CtrlValue Like ValidationType, 1, 0)
    End Select
End Function

'=======================================================
' Function: ValidateDate
' Purpose: Validates that a value is a non-empty date
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateDate("09/24/2026")            ' 1
'=======================================================
Private Function ValidateDate(ByVal Value As Variant) As Long
    ValidateDate = IIf(Len(Value) > 0 And IsDate(Value), 1, 0)
End Function

'=======================================================
' Function: ValidateMinutes
' Purpose: Validates that a value is a valid minute (0-59)
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateMinutes("45")                 ' 1
'=======================================================
Private Function ValidateMinutes(ByVal Value As Variant) As Long
    ValidateMinutes = IIf(Value > -1 And Value < 60, 1, 0)
End Function

'=======================================================
' Function: ValidateHours
' Purpose: Validates that a value is a valid hour (1-12, 12-hour format)
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateHours("13")                   ' 0
'=======================================================
Private Function ValidateHours(ByVal Value As Variant) As Long
    ValidateHours = IIf(Value > 0 And Value < 13, 1, 0)
End Function

'=======================================================
' Function: ValidateWholeNumber
' Purpose: Validates that a value is a whole number (no decimals)
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateWholeNumber("12.5")           ' 0
'=======================================================
Private Function ValidateWholeNumber(ByVal Value As Variant) As Long
    If IsNumeric(Value) Then
        ValidateWholeNumber = IIf(Fix(Value) = Val(Value), 1, 0)
    Else
        ValidateWholeNumber = 0
    End If
End Function

'=======================================================
' Function: ValidateDecimal
' Purpose: Validates that a value is numeric
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateDecimal("12.5")               ' 1
'=======================================================
Private Function ValidateDecimal(ByVal Value As Variant) As Long
    ValidateDecimal = IIf(IsNumeric(Value), 1, 0)
End Function

'=======================================================
' Function: ValidateNotEmpty
' Purpose: Validates that a value is not empty and not the "-- Choose " placeholder
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateNotEmpty(mCtrl.Value)
'=======================================================
Private Function ValidateNotEmpty(ByVal Value As Variant) As Long
    If Len(Value) = 0 Then
        ValidateNotEmpty = 0
    ElseIf Value Like COMBOBOX_PLACEHOLDER & "*" Then
        ValidateNotEmpty = 0
    Else
        ValidateNotEmpty = 1
    End If
End Function

'=======================================================
' Function: ValidateEmail
' Purpose: Validates that a value matches the basic email pattern *@*.*
'
' Parameters:
'   Value - the value to test. Required.
'
' Returns:
'   Long - 1 if valid, 0 otherwise
'
' Usage:
'   r = ValidateEmail("a@b.com")              ' 1
'=======================================================
Private Function ValidateEmail(ByVal Value As Variant) As Long
    ValidateEmail = IIf(Value Like "*@*.*", 1, 0)
End Function

'===============================================================================
' BACKCOLOR PROPERTY (PRIVATE)
'===============================================================================

'=======================================================
' Property Let: BackColor
' Purpose: Sets the background colour, with special handling per control type
'
' Description:
'   Label, SpinButton, Frame, Page, MultiPage and ListView are left alone; a
'   ListBox keeps its selection (SaveListState).
'
' Parameters:
'   Clr - the colour to apply. Required.
'
' Usage:
'   BackColor = mInvalidBackColor
'=======================================================
Private Property Let BackColor(ByVal Clr As Long)
    Dim Picked As Collection
    Dim ListState As Variant
    On Error GoTo ErrorHandler
    
    Select Case mCtrlType
        Case "Label", "SpinButton"
            ' These controls don't support background color changes
            Exit Property
        Case "ListBox"
            If mCtrl.BackColor = Clr Then Exit Property
            Set Picked = SaveListState(ListState)
            mCtrl.BackColor = Clr
            RestoreListState Picked, ListState
        Case "Frame", "Page", "MultiPage", "ListView"
            ' These controls don't support background color changes
            Exit Property
        Case Else
            mCtrl.BackColor = Clr
    End Select
    
    Exit Property
    
ErrorHandler:
    LogControlError "BackColor_Let", Err.Number, Err.Description
End Property

'=======================================================
' Function: SaveListState
' Purpose: Remembers what changing a ListBox's look would reset
'
' Description:
'   Changing the back colour or the border resets the selection and the
'   height in MSForms.
'
' Parameters:
'   ListState - receives the height, ListIndex and TopIndex. Required (ByRef).
'
' Returns:
'   Collection - the indexes of the selected rows
'
' Usage:
'   Set Picked = SaveListState(ListState)
'=======================================================
Private Function SaveListState(ByRef ListState As Variant) As Collection
    Dim i As Long

    Set SaveListState = New Collection
    ListState = Array(mCtrl.Height, mCtrl.ListIndex, mCtrl.TopIndex)
    For i = 0 To mCtrl.ListCount - 1
        If mCtrl.Selected(i) Then SaveListState.Add i
    Next i
End Function

'=======================================================
' Sub: RestoreListState
' Purpose: Gives a ListBox back what SaveListState remembered
'
' Description:
'   The class's own events are suppressed meanwhile (mDisableEvents).
'
' Parameters:
'   Picked - the indexes of the rows to select. Required.
'   ListState - height, ListIndex and TopIndex. Required.
'
' Usage:
'   RestoreListState Picked, ListState
'=======================================================
Private Sub RestoreListState(ByVal Picked As Collection, ByVal ListState As Variant)
    Dim i As Long

    mDisableEvents = True
    For i = 1 To Picked.Count
        If Not mCtrl.Selected(Picked(i)) Then mCtrl.Selected(Picked(i)) = True
    Next i
    If mCtrl.ListIndex <> ListState(1) Then mCtrl.ListIndex = ListState(1)
    If ListState(2) >= 0 Then mCtrl.TopIndex = ListState(2)
    mCtrl.Height = ListState(0)
    mDisableEvents = False
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Deletes the temporary file at mTempPath, if one was made
'
' Description:
'   LoadSVG sets mTempPath (WEBBROWSER); otherwise it is empty and nothing
'   is deleted.
'
' Usage:
'   Set Ev = Nothing                          ' runs automatically
'=======================================================
Private Sub Class_Terminate()
    On Error Resume Next
    If Len(mTempPath) Then Kill mTempPath
End Sub

'=======================================================
' Sub: mCommandButton_Click
' Purpose: Raises the parent's Browse event
'
' Description:
'   Fires for every CommandButton, OK and Cancel included.
'
' Usage:
'   ' Raised by MSForms. The owner handles Evs_Browse(ByVal CtrlName As String)
'=======================================================
Private Sub mCommandButton_Click()
    If Not mParent Is Nothing Then mParent.RaiseBrowse Name
End Sub

'===============================================================================
' DATE PICKER EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: mDateTextbox_DblClick
' Purpose: Opens the date picker when a date textbox is double-clicked
'
' Description:
'   Writes PickDate's result into the textbox and shows the form again.
'
' Parameters:
'   Cancel - set True to suppress the default double-click action.
'
' Usage:
'   ' Raised by MSForms for a required tbd<Name> textbox.
'=======================================================
Private Sub mDateTextbox_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    mDateTextbox.Value = PickDate(mDateTextbox.Value)
    mParent.UserForm.Show
    Cancel = True
End Sub

'=======================================================
' Sub: mDateTextbox_Enter
' Purpose: Opens the date picker when a date textbox gets the focus
'
' Usage:
'   ' Raised by MSForms for a required tbd<Name> textbox.
'=======================================================
Private Sub mDateTextbox_Enter()
    mDateTextbox.Value = PickDate(mDateTextbox.Value)
    mParent.UserForm.Show
End Sub

'=======================================================
' Sub: mDateTextbox_KeyUp
' Purpose: Opens the date picker when Tab is released in a date textbox
'
' Parameters:
'   KeyCode - the key released; only vbKeyTab acts.
'   Shift - state of Shift, Ctrl and Alt (unused).
'
' Usage:
'   ' Raised by MSForms for a required tbd<Name> textbox.
'=======================================================
Private Sub mDateTextbox_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyTab Then
        mDateTextbox.Value = PickDate(mDateTextbox.Value)
        mParent.UserForm.Show
    End If
End Sub

'=======================================================
' Sub: mDateTextbox_MouseUp
' Purpose: Opens the date picker when a date textbox is clicked
'
' Parameters:
'   Button - mouse button released (unused).
'   Shift - state of Shift, Ctrl and Alt (unused).
'   x - pointer position, horizontal (unused).
'   y - pointer position, vertical (unused).
'
' Usage:
'   ' Raised by MSForms for a required tbd<Name> textbox.
'=======================================================
Private Sub mDateTextbox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, _
    ByVal x As Single, ByVal y As Single)
    mDateTextbox.Value = PickDate(mDateTextbox.Value)
    mParent.UserForm.Show
End Sub

'=======================================================
' Function: PickDate
' Purpose: Displays the date picker form and returns the selected date
'
' Description:
'   With DATEPICKER = 1: hides the form and shows frmETRcalendar on
'   OldDate, read in the collection's DateFormat ("" for the PC's own
'   short date), with its clock unless the collection's CalendarShowTime
'   is False; returns the date picked in that format, or OldDate when
'   the calendar is closed. Without DATEPICKER, returns OldDate unchanged,
'   so a click on the field changes nothing.
'
' Parameters:
'   OldDate - the initial date to show in the picker. Default: "".
'
' Returns:
'   String - the date picked, or OldDate (closed, or no DATEPICKER)
'
' Usage:
'   mDateTextbox.Value = PickDate(mDateTextbox.Value)
'=======================================================
Private Function PickDate(Optional ByVal OldDate As String) As String
#If DATEPICKER Then
    ' DATEPICKER branch - compiled only when the project defines DATEPICKER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' frmETRcalendar 3.1 or later (Display with ShowTime). See "Conditional
    ' compilation" in the banner.
    On Error GoTo ErrorHandler

    mParent.UserForm.Hide

    ' Display unloads the calendar itself, and returns OldDate when closed
    PickDate = frmETRcalendar.Display(OldDate, mParent.DateFormat, mParent.CalendarShowTime)

    Exit Function

ErrorHandler:
    PickDate = OldDate
    LogControlError "PickDate", Err.Number, Err.Description
    On Error Resume Next
    mParent.UserForm.Show
#Else
    ' No calendar in this project (DATEPICKER is not set): the date stays
    PickDate = OldDate
#End If
End Function

'===============================================================================
' TIME CONTROL EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: mHoursTextBox_Change
' Purpose: Fills "00" into the group's empty minutes control when hours are typed
'
' Description:
'   The minutes control is tbm<Base> or cbm<Base>.
'
' Usage:
'   ' Raised by MSForms for a required tbh<Name> textbox.
'=======================================================
Private Sub mHoursTextBox_Change()
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    
    ' Find related minutes control
    Set XCtrl = mRelatedCtrls("tbm" & mBaseName)
    If XCtrl Is Nothing Then Set XCtrl = mRelatedCtrls("cbm" & mBaseName)
    
    ' Initialize minutes if empty
    If Len(XCtrl.Value) = 0 Then XCtrl.Value = "00"
End Sub

'=======================================================
' Sub: mSpinButton_SpinDown
' Purpose: Wraps a spin button from its minimum to its maximum
'
' Description:
'   At .Min, one more step down goes to the last multiple of SmallChange
'   below .Max (RoundDownx); then the matching text box is updated.
'
' Usage:
'   ' Raised by MSForms for every SpinButton.
'=======================================================
Private Sub mSpinButton_SpinDown()
    With mSpinButton
        If .Value = .Min Then .Value = RoundDownx(.Max - 1, .SmallChange)
    End With
    UpdateNumberTextBox
End Sub

'=======================================================
' Sub: mSpinButton_SpinUp
' Purpose: Wraps a spin button from its maximum to its minimum
'
' Description:
'   At .Max, one more step up goes to the first multiple of SmallChange
'   above .Min (RoundDownx); then the matching text box is updated.
'
' Usage:
'   ' Raised by MSForms for every SpinButton.
'=======================================================
Private Sub mSpinButton_SpinUp()
    With mSpinButton
        If .Value = .Max Then .Value = RoundDownx(.Min + 1, .SmallChange)
    End With
    UpdateNumberTextBox
End Sub

'=======================================================
' Sub: UpdateNumberTextBox
' Purpose: Copies the spin button's value into the matching tb<type><Base> textbox
'
' Description:
'   Called by mSpinButton_SpinUp and mSpinButton_SpinDown.
'
' Usage:
'   UpdateNumberTextBox
'=======================================================
Private Sub UpdateNumberTextBox()
    On Error Resume Next
    
    Dim s As String
    Dim XCtrl As MSForms.Control
    
    s = Mid$(mCtrl.Name, 3, 1)
    
    ' Only update if this is a lowercase type indicator
    If s <> LCase(s) Then Exit Sub
    
    Set XCtrl = mRelatedCtrls("tb" & s & mBaseName)
    If Not XCtrl Is Nothing Then
        XCtrl.Value = Format(mCtrl.Value, "0")
    End If
End Sub

'=======================================================
' Sub: mMinutesSpinButton_Change
' Purpose: Writes the minutes spin value, as "00", into tbm<Base> or cbm<Base>
'
' Usage:
'   ' Raised by MSForms for an spm<Name> spin button.
'=======================================================
Private Sub mMinutesSpinButton_Change()
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    
    Set XCtrl = mRelatedCtrls("tbm" & mBaseName)
    If XCtrl Is Nothing Then Set XCtrl = mRelatedCtrls("cbm" & mBaseName)
    
    If Not XCtrl Is Nothing Then
        XCtrl.Value = Format(mMinutesSpinButton.Value, "00")
    End If
End Sub

'=======================================================
' Sub: mHoursSpinButton_Change
' Purpose: Writes the hours spin value into tbh<Base> or cbh<Base>
'
' Usage:
'   ' Raised by MSForms for an sph<Name> spin button.
'=======================================================
Private Sub mHoursSpinButton_Change()
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    
    Set XCtrl = mRelatedCtrls("tbh" & mBaseName)
    If XCtrl Is Nothing Then Set XCtrl = mRelatedCtrls("cbh" & mBaseName)
    
    If Not XCtrl Is Nothing Then
        XCtrl.Value = Format(mHoursSpinButton.Value, "0")
    End If
End Sub

'=======================================================
' Sub: mAMPMSpinButton_Change
' Purpose: Toggles tbtt<Base> or cbtt<Base> between "AM" and "PM"
'
' Usage:
'   ' Raised by MSForms for an sptt<Name> spin button.
'=======================================================
Private Sub mAMPMSpinButton_Change()
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    
    Set XCtrl = mRelatedCtrls("tbtt" & mBaseName)
    If XCtrl Is Nothing Then Set XCtrl = mRelatedCtrls("cbtt" & mBaseName)
    
    If Not XCtrl Is Nothing Then
        XCtrl.Value = IIf(XCtrl.Value = "PM", "AM", "PM")
    End If
End Sub

'===============================================================================
' REQUIRED FIELD EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: RequiredUpdated
' Purpose: Marks the control edited and re-validates the form after a change
'
' Description:
'   Skipped while mDisableEvents is set. CheckOk runs only for a required control.
'
' Usage:
'   RequiredUpdated                           ' from each control's change handler
'=======================================================
Private Sub RequiredUpdated()
    If mDisableEvents Then Exit Sub
    
    mManuallyEdited = True
    
    If Len(mReqGroupName) > 0 Then
        mParent.CheckOk
    End If
End Sub

' Control-specific change handlers that trigger RequiredUpdated

'=======================================================
' Sub: mCheckBox_Change
' Purpose: Re-validates after a CheckBox changes
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mCheckBox_Change()
    RequiredUpdated
End Sub

'=======================================================
' Sub: mTextBox_Change
' Purpose: Shows a TextBox's value as its tooltip and re-validates after a change
'
' Description:
'   A masked box (a password) gets no tooltip: it would show the text the
'   mask hides to anyone pointing at it.
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mTextBox_Change()
    If Len(mTextBox.PasswordChar) = 0 Then
        mTextBox.ControlTipText = mTextBox.Value
    Else
        mTextBox.ControlTipText = vbNullString
    End If
    RequiredUpdated
End Sub

'=======================================================
' Sub: mComboBox_Change
' Purpose: Raises the parent's CBUpdated event and re-validates
'
' Description:
'   Errors in the re-validation are ignored.
'
' Usage:
'   ' Raised by MSForms. The owner handles Evs_CBUpdated(ByVal CtrlName As String)
'=======================================================
Private Sub mComboBox_Change()
    If Not mParent Is Nothing Then mParent.RaiseCBUpdated Name
    On Error Resume Next
    RequiredUpdated
End Sub

'=======================================================
' Sub: mTextBox_KeyDown
' Purpose: Raises the parent's CtrlKeyDown event
'
' Description:
'   Fires for every TextBox. A handler may set KeyCode = 0 to swallow the
'   key.
'
' Parameters:
'   KeyCode - the key; a handler may change it. Passed on as is.
'   Shift - Shift / Ctrl / Alt state. Passed on as is.
'
' Usage:
'   ' Raised by MSForms. The owner handles:
'   ' Private Sub Evs_CtrlKeyDown(ByVal CtrlName As String, _
'   '     ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
'=======================================================
Private Sub mTextBox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Not mParent Is Nothing Then mParent.RaiseCtrlKeyDown Name, KeyCode, Shift
End Sub

'=======================================================
' Sub: mImage_MouseDown
' Purpose: Raises the parent's CtrlMouseDown event
'
' Description:
'   Fires for every Image.
'
' Parameters:
'   Button - the mouse button. Passed on as is.
'   Shift - Shift / Ctrl / Alt state. Passed on as is.
'   X - pointer position. Passed on as is.
'   Y - pointer position. Passed on as is.
'
' Usage:
'   ' Raised by MSForms. The owner handles:
'   ' Private Sub Evs_CtrlMouseDown(ByVal CtrlName As String, ByVal Button As Integer, _
'   '     ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'=======================================================
Private Sub mImage_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mParent Is Nothing Then mParent.RaiseCtrlMouseDown Name, Button, Shift, X, Y
End Sub

'=======================================================
' Sub: mImage_MouseUp
' Purpose: Raises the parent's CtrlMouseUp event
'
' Description:
'   Fires for every Image.
'
' Parameters:
'   Button - the mouse button. Passed on as is.
'   Shift - Shift / Ctrl / Alt state. Passed on as is.
'   X - pointer position. Passed on as is.
'   Y - pointer position. Passed on as is.
'
' Usage:
'   ' Raised by MSForms. The owner handles:
'   ' Private Sub Evs_CtrlMouseUp(ByVal CtrlName As String, ByVal Button As Integer, _
'   '     ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'=======================================================
Private Sub mImage_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Not mParent Is Nothing Then mParent.RaiseCtrlMouseUp Name, Button, Shift, X, Y
End Sub

'=======================================================
' Sub: mSpinButton_Change
' Purpose: Re-validates after a SpinButton changes
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mSpinButton_Change()
    RequiredUpdated
End Sub

'=======================================================
' Sub: mListView_ItemCheck
' Purpose: Re-validates after a ListView item is ticked or unticked
'
' Description:
'   Compiled only when the project sets MSCOMCTL = 1 and has the
'   MSComctlLib reference (Microsoft Windows Common Controls 6.0); see the
'   banner. Without it a ListView is still validated on CheckOk, but a
'   tick does not re-run the check by itself.
'
' Parameters:
'   Item - the ListItem whose check box changed. Supplied by the control.
'
' Usage:
'   ' Raised by MSComctlLib.
'=======================================================
#If MSCOMCTL Then
Private Sub mListView_ItemCheck(ByVal Item As MSComctlLib.ListItem)
    ' MSCOMCTL branch - compiled only when the project defines MSCOMCTL = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' the reference Microsoft Windows Common Controls 6.0.
    ' See "Conditional compilation" in the banner.
    RequiredUpdated
End Sub
#End If

'=======================================================
' Sub: mListBox_MouseUp
' Purpose: Re-validates after a click in a ListBox
'
' Parameters:
'   Button - mouse button released (unused).
'   Shift - state of Shift, Ctrl and Alt (unused).
'   x - pointer position, horizontal (unused).
'   y - pointer position, vertical (unused).
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mListBox_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, _
    ByVal x As Single, ByVal y As Single)
    RequiredUpdated
End Sub

'=======================================================
' Sub: mOptionButton_Change
' Purpose: Re-validates after an OptionButton changes
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mOptionButton_Change()
    RequiredUpdated
End Sub

'=======================================================
' Sub: mScrollBar_Change
' Purpose: Re-validates after a ScrollBar changes
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mScrollBar_Change()
    RequiredUpdated
End Sub

'=======================================================
' Sub: mToggleButton_Change
' Purpose: Re-validates after a ToggleButton changes
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mToggleButton_Change()
    RequiredUpdated
End Sub

'===============================================================================
' MULTIPAGE EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: mMultiPage_Change
' Purpose: On a page change, marks the page left behind as edited and re-validates
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mMultiPage_Change()
    If mMPLastPage <> mMultiPage.SelectedItem.Index Then
        AllPageChildrenModified
        RequiredUpdated
        mMPLastPage = mMultiPage.SelectedItem.Index
    End If
End Sub

'=======================================================
' Sub: mMultiPage_KeyDown
' Purpose: Records the current page before a keyboard page change
'
' Parameters:
'   KeyCode - the key pressed (unused).
'   Shift - state of Shift, Ctrl and Alt (unused).
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mMultiPage_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    mMPLastPage = mMultiPage.SelectedItem.Index
End Sub

'=======================================================
' Sub: mMultiPage_MouseDown
' Purpose: Records the current page before a mouse page change
'
' Parameters:
'   Index - the page clicked (unused).
'   Button - mouse button pressed (unused).
'   Shift - state of Shift, Ctrl and Alt (unused).
'   x - pointer position, horizontal (unused).
'   y - pointer position, vertical (unused).
'
' Usage:
'   ' Raised by MSForms.
'=======================================================
Private Sub mMultiPage_MouseDown(ByVal Index As Long, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    mMPLastPage = mMultiPage.SelectedItem.Index
End Sub

'=======================================================
' Sub: AllPageChildrenModified
' Purpose: Marks all controls on the last-shown page as manually edited
'
' Usage:
'   AllPageChildrenModified                   ' from mMultiPage_Change
'=======================================================
Private Sub AllPageChildrenModified()
    On Error Resume Next
    
    Dim XCtrl As MSForms.Control
    
    For Each XCtrl In mCtrl.Item(mMPLastPage).Controls
        mParent(XCtrl.Name).ManuallyEdited = True
    Next XCtrl
End Sub

'===============================================================================
' WebBrowser EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: LoadSVG
' Purpose: Shows an SVG file in the hooked WebBrowser control
'
' Description:
'   With WEBBROWSER = 1: writes a copy of the SVG to %TEMP% (once per file
'   and background) - with AutoFit its width/height dropped and its viewBox
'   shifted, with AddBackground a full-size rectangle behind it ("True"
'   takes the form's BackColor) - navigates the control to it, trims the
'   control to the image (TrimToo) and hooks the document's click
'   (SetDoc). Without WEBBROWSER it does nothing.
'
' Parameters:
'   FName - path of the SVG file. Required.
'   AddBackground - background colour (number or hex string) to add. Default: none.
'   AutoFit - True rewrites the SVG's size to fit the control. Default: True.
'   TrimToo - True trims the control to the image ratio. Default: True.
'   ShiftLeft - viewBox left offset. Default: 0.
'   ShiftTop - viewBox top offset. Default: 0.
'
' Usage:
'   Ev.LoadSVG "C:\Icons\logo.svg"
'=======================================================
Public Sub LoadSVG(FName As String, _
    Optional AddBackground As Variant, _
    Optional AutoFit As Boolean = True, _
    Optional TrimToo As Boolean = True, _
    Optional ShiftLeft As Long, _
    Optional ShiftTop As Long)
#If WEBBROWSER Then
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' the references Microsoft Internet Controls, Microsoft HTML Object Library
    ' and Microsoft XML, v6.0. See "Conditional compilation" in the banner.
    If AddBackground = "True" Then AddBackground = mUserForm.BackColor
    mTempPath = Environ("temp") & "\" & GetFileName(FName, False) & CStr(AddBackground) & GetFileExtension(FName)
    If Not FileExists(mTempPath) Then
        Dim XmlDoc As MSXML2.DOMDocument60
        Set XmlDoc = New MSXML2.DOMDocument60
        XmlDoc.SetProperty "SelectionNamespaces", "xmlns:svg='http://www.w3.org/2000/svg'"
        XmlDoc.Async = False
        XmlDoc.Load FName
        Dim Node As MSXML2.IXMLDOMElement
        Set Node = XmlDoc.SelectSingleNode("/svg:svg")
        If Node Is Nothing Then Exit Sub
        If AutoFit Then
            Dim Ss() As String
            With Node
                .removeAttribute "width"
                .removeAttribute "height"
                Ss = Split(.getAttribute("viewBox"))
                .removeAttribute "viewBox"
                Ss(2) = Ss(2) - (ShiftLeft)
                Ss(3) = Ss(3) - (ShiftTop)
                .setAttribute "viewBox", ShiftLeft & " " & ShiftTop & " " & Ss(2) & " " & Ss(3)
            End With
        End If
        If Not IsMissing(AddBackground) Then
            Dim NewNode As MSXML2.IXMLDOMElement
            Set NewNode = XmlDoc.createNode(1, "rect", "http://www.w3.org/2000/svg")
            With NewNode
                .setAttribute "width", "100%"
                .setAttribute "height", "100%"
                .setAttribute "x", "0"
                .setAttribute "y", "0"
            End With
            If IsNumeric(AddBackground) Then
                NewNode.setAttribute "fill", "#" & FullColor(AddBackground).FlippedHex
            Else
                NewNode.setAttribute "fill", "#" & CStr(AddBackground)
            End If
            If Node.HasChildNodes Then
                Node.InsertBefore NewNode, Node.FirstChild
            Else
                Node.appendChild NewNode
            End If
        End If

        XmlDoc.Save mTempPath
    End If
    With mWebBrowser
        .AddressBar = False
        .FullScreen = True
        .MenuBar = False
        .Offline = True
        .RegisterAsBrowser = False
        .Silent = True
        .StatusBar = False
        .Visible = True
        .TheaterMode = True
        .Navigate mTempPath
        WaitForPage
        If TrimToo Then TrimControl
'            TrimControl ss(3) / ss(2)
'            Select Case .height / .width
'                Case Ratio
'                Case Is > Ratio: .height = Ratio * .width
'                Case Is < Ratio: .width = .height / Ratio
'            End Select
'        End If
        SetDoc
    End With
#End If
End Sub

'=======================================================
' Sub: TrimControl
' Purpose: Resizes the hooked WebBrowser control to an image's aspect ratio
'
' Description:
'   With WEBBROWSER = 1: waits for the page, reads the ratio from the SVG's
'   viewBox when Ratio is 0, and shrinks the height or the width to it.
'   A page not ready within PAGE_WAIT_SEC is logged and left untrimmed.
'   Without WEBBROWSER it does nothing.
'
' Parameters:
'   Ratio - height / width to trim to; 0 reads it from the SVG. Default: 0.
'
' Usage:
'   Ev.TrimControl 0.5
'=======================================================
Public Sub TrimControl(Optional Ratio As Single)
#If WEBBROWSER Then
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' the references Microsoft Internet Controls, Microsoft HTML Object Library
    ' and Microsoft XML, v6.0. See "Conditional compilation" in the banner.
    With mWebBrowser
        If Not WaitForPage() Then
            LogIt LOG_WARNING, "TrimControl", "The picture did not load in " & _
                PAGE_WAIT_SEC & " s; left untrimmed"
            Exit Sub
        End If
        If Ratio = 0 Then
            With .Document.DocumentElement.ViewBox.animVal
                Ratio = .Height / .Width
            End With
        End If
        Select Case .Height / .Width
            Case Ratio
            Case Is > Ratio: .Height = Ratio * .Width
            Case Is < Ratio: .Width = .Height / Ratio
        End Select
    End With
#End If
End Sub

#If WEBBROWSER Then
'=======================================================
' Function: WaitForPage
' Purpose: Waits until the hooked WebBrowser has loaded its page
'
' Description:
'   Runs DoEvents and sleeps 1 ms on each pass, so the wait leaves the CPU
'   alone, and gives up after PAGE_WAIT_SEC. Only with WEBBROWSER = 1, as
'   its callers.
'
' Returns:
'   Boolean - True when the page is ready, False when the time ran out
'
' Usage:
'   If Not WaitForPage() Then Exit Sub
'=======================================================
Private Function WaitForPage() As Boolean
    Dim StartTime As Double
    Dim Elapsed As Double

    StartTime = Timer
    Do Until mWebBrowser.ReadyState = 4
        DoEvents
        Sleep WAIT_PAUSE_MS
        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + 86400   ' past midnight
        If Elapsed > PAGE_WAIT_SEC Then Exit Do
    Loop
    WaitForPage = (mWebBrowser.ReadyState = 4)
End Function
#End If

'===============================================================================
' UTILITY FUNCTIONS
'===============================================================================

'=======================================================
' Function: SplitWords
' Purpose: Converts a PascalCase control name to space-separated words
'
' Description:
'   Text before the first capital is dropped. Used by AddComboBoxPlaceholder.
'
' Parameters:
'   CtrlName - the name to split. Required.
'
' Returns:
'   String - the words, e.g. "StartDate" -> "Start Date"
'
' Usage:
'   s = SplitWords("StartDate")               ' "Start Date"
'=======================================================
Private Function SplitWords(ByVal CtrlName As String) As String
    Dim i As Long
    Dim FirstCapFound As Boolean
    Dim CharCode As Long
    
    For i = 1 To Len(CtrlName)
        CharCode = Asc(Mid$(CtrlName, i, 1))
        
        ' Check for uppercase letter (A-Z = 65-90)
        If CharCode >= 65 And CharCode <= 90 Then
            If FirstCapFound Then SplitWords = SplitWords & " "
            FirstCapFound = True
        End If
        
        If FirstCapFound Then
            SplitWords = SplitWords & Mid$(CtrlName, i, 1)
        End If
    Next i
End Function

'=======================================================
' Sub: LogControlError
' Purpose: Reports an error raised in a control operation
'
' Description:
'   Logs it at Error level through LogIt, with the wrapped control's name
'   and type when there is one.
'
' Parameters:
'   ProcName - procedure where the error occurred. Required.
'   ErrNumber - the error number. Required.
'   ErrDesc - the error description. Required.
'
' Usage:
'   LogControlError "GrayOut", Err.Number, Err.Description
'=======================================================
Private Sub LogControlError(ByVal ProcName As String, ByVal ErrNumber As Long, _
    ByVal ErrDesc As String)
    Dim Msg As String

    Msg = "Error " & ErrNumber & ": " & ErrDesc
    If Not mCtrl Is Nothing Then
        Msg = Msg & " - Control: " & mCtrlName & " (" & mCtrlType & ")"
    End If
    LogIt LOG_ERROR, ProcName, Msg
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it, as one reached
'   through Application.Run could (tested 26-10-13). A project without
'   Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional compilation in
'   the banner) and the entries go to the Immediate window (Debug.Print).
'   There is no error trap: WriteLog handles its own errors. Read Err
'   before calling, as LogControlError's arguments do.
'
'   Its entries are marked as a library's (SourceIsLibrary:=True): with
'   Tools_Log's source filter at lsProjectOnly, their INFO lines are
'   left out.
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, ProcName, "Error " & ErrNumber & ": " & ErrDesc
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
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
' Sub: SetDoc
' Purpose: Hooks the WebBrowser's HTML document, so a click reaches HTMLDOC_onclick
'
' Description:
'   With WEBBROWSER = 1; without it, does nothing.
'
' Usage:
'   Ev.SetDoc
'=======================================================
Public Sub SetDoc()
#If WEBBROWSER Then
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' the references Microsoft Internet Controls, Microsoft HTML Object Library
    ' and Microsoft XML, v6.0. See "Conditional compilation" in the banner.
    If mWebBrowser Is Nothing Then Exit Sub
    If mWebBrowser.Document Is Nothing Then Exit Sub
    Set HTMLDOC = mWebBrowser.Document
#End If
End Sub
    
'=======================================================
' Sub: mWebBrowser_DocumentComplete
' Purpose: Calls SetDoc when the WebBrowser finishes loading
'
' Description:
'   Raised through the mWebBrowser hook (WEBBROWSER = 1). Without
'   WEBBROWSER the hook is not declared and nothing raises it.
'
' Parameters:
'   pDisp - the browser object that finished (unused).
'   URL - the loaded address (unused).
'
' Usage:
'   ' Raised by a WebBrowser control (WEBBROWSER).
'=======================================================
Private Sub mWebBrowser_DocumentComplete(ByVal pDisp As Object, URL As Variant)
    SetDoc
End Sub
'Private Sub mUserForm_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
'    If mWebBrowser Is Nothing Then Exit Sub
'    With mWebBrowser
'        If X >= .Left And X <= .Left + .width And Y >= .Top And Y <= .Top + .height Then
'            GoToLink .GetProperty("HelpLink")
'        End If
'    End With
'End Sub

'=======================================================
' Function: HTMLDOC_onclick
' Purpose: Opens the WebBrowser control's "HelpLink" when its document is clicked
'
' Description:
'   Raised through the HTMLDOC hook (WEBBROWSER = 1). The link is the
'   control's "HelpLink" property (set by the form with PutProperty). It
'   raises the parent's OpenLink event, whose handler opens the link
'   (UserFormStyler's does); with no handler nothing opens. Handled is
'   still passed, so handlers keep their signature, but nothing follows
'   it since 5.0. Returns False, cancelling the document's own click.
'
' Returns:
'   Boolean - always False
'
' Usage:
'   ' Raised by the WebBrowser's HTMLDocument (WEBBROWSER).
'=======================================================
Private Function HTMLDOC_onclick() As Boolean
'    Dim aELM As IHTMLElement
'    Dim link As HTMLAnchorElement
'
'    ' Get the element that was clicked
'    Set aELM = HTMLDOC.activeElement
'
'    ' Check if the element is a hyperlink and get its properties
'    If Not aELM Is Nothing And aELM.tagName = "A" Then
'        Set link = aELM
'        Debug.Print "Link Clicked: " & link.href
'        MsgBox "You clicked on: " & link.innerText
'        ' Prevent the default navigation if needed
'        ' HTMLDOC_onclick = False
'    ElseIf Not aELM Is Nothing And aELM.tagName = "BUTTON" Then
'        Debug.Print "Button Clicked: " & aELM.innerText
'        MsgBox "You clicked a button."
'    End If
'
'    ' Return True to allow the default action (e.g., navigating to the link's URL)
'    HTMLDOC_onclick = True
#If WEBBROWSER Then
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and has
    ' the references Microsoft Internet Controls, Microsoft HTML Object Library
    ' and Microsoft XML, v6.0. See "Conditional compilation" in the banner.
    Dim Link As String
    Dim Handled As Boolean

    On Error Resume Next
    Link = mWebBrowser.GetProperty("HelpLink")
    On Error GoTo 0

    If Len(Link) Then
        ' The owner's OpenLink handler traps its own errors
        If Not mParent Is Nothing Then mParent.RaiseOpenLink Me, Link, Handled
    End If
#End If
    HTMLDOC_onclick = False
End Function
