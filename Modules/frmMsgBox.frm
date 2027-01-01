VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmMsgBox 
   ClientHeight    =   3120
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6180
   OleObjectBlob   =   "frmMsgBox.frx":0000
End
Attribute VB_Name = "frmMsgBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Option Compare Text
'Private Type RECT
'    Left As Long
'    Top As Long
'    Right As Long
'    Bottom As Long
'End Type
'
'#If VBA7 Then
'    Private Declare PtrSafe Function GetClientRect Lib "user32.dll" (ByVal hwnd As Long, lpRect As RECT) As Long
'    Private Declare PtrSafe Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByRef hwnd As Long) As Long
'#Else
'    Private Declare Function GetClientRect Lib "user32.dll" (ByVal hwnd As Long, lpRect As Any) As Long
'    Private Declare Function IUnknown_GetWindow Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByRef hwnd As Long) As Long
'#End If

'=======================================================
' Module: frmMsgBox
' Library: VBA-Utilities
' Purpose: Customizable message box dialog with advanced features
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.4
' Platforms: Windows (Sleep from kernel32, BringBoxForward from user32 and
'            shlwapi; UserFormStyler is Win32)
'
' Description:
'   Provides a flexible message box replacement with support for:
'   - Multiple message lines with individual formatting
'   - Custom button configurations (single or array), wrapping onto
'     more rows when they do not fit on one
'   - Clickable hyperlinks, per line (Links) or inline in the text
'   - Auto-close timer functionality
'   - Custom colors for text and backgrounds
'   - Modal and modeless display modes
'   - A "don't show again" checkbox
'   - Keyboard: the default button has the focus (its focus rectangle
'     shows), so Enter and Space press it; Escape and the close button
'     (X) press the cancel button, or close the box with no choice ("")
'   - Shortcut keys: "&" before a letter in a caption makes that letter
'     press the button, alone or with Alt ("&&" is a plain "&"); the
'     other captions get one automatically (AssignShortcuts)
'
'   A modal Display on the default instance runs on a fresh New
'   frmMsgBox, so nested and repeated calls do not share state, and puts
'   Application.ScreenUpdating / DisplayAlerts / Visible back afterwards.
'
'   With OnClose, Display does not wait: it shows the box modeless on a
'   fresh New frmMsgBox and returns "" at once. When the box closes (a
'   button, Escape, X or the countdown) it runs the Public Sub OnClose
'   names with the result and the clicked index, then unloads itself.
'   Its countdown runs on a SafeTimer, so nothing waits for it. While
'   a modal form is open, VBA allows no modeless box (error 401): the
'   box then shows modal and its caller waits, as for a modal box.
'   A countdown that ends while another modal form is on top cannot
'   hide the box (error 402); the box then closes on the first tick
'   after that form has closed.
'
'   The countdown stops as soon as the "don't show again" checkbox is
'   ticked or unticked; the box then stays until it is closed. A box
'   that times out returns the checkbox's untouched value (so
'   "|NeverShowAgain" when it was ticked from the start).
'
' Features:
'   - Dynamic label creation for multiple messages (lb2.., lbInlineLink2..)
'   - Dynamic button creation with event handling through ButtonsEvents
'   - Button captions wrap inside MAX_BUTTON_WIDTH and each button is
'     as tall as its caption needs; the form widens up to
'     MAX_FORM_WIDTH inside for the button row, then wraps the buttons onto
'     more rows, and sizes its height to what it shows
'   - Default button: DefaultButton, else the one captioned "OK", else
'     the first. Cancel button: CancelButton, else the first captioned
'     Cancel, Close or No; with none, Escape and X return ""
'   - A box that would be taller than two thirds of the screen widens to
'     what its longest line needs, up to a third of the screen's width
'   - A box still taller than the screen shows its lines in a frame with a
'     scroll bar (fraMessages) between the header and the buttons; Page
'     Up and Page Down scroll it from the default button. The mouse
'     wheel does not (MSForms frames get no wheel messages)
'   - Automatic layout calculation; the form is centered on the
'     application window by UserFormStyler
'   - Leading space indentation support (4 points per leading space)
'   - Markup inside a message line:
'       <a href="URL">text</a>  - inline link after the line's text
'       <hidden tip>text</hidden> - text shown greyed, tip as tooltip
'       <img>name</img>           - image name for the line
'   - A button caption containing "Show again" becomes a checkbox; when
'     it is ticked the result carries "|NeverShowAgain"
'   - Icons: MsgType shows one icon at the top left; Images, or an
'     <img> tag, shows one icon beside each line. Success, Critical,
'     Exclamation, Question and Information are the form's own
'     pictures; any other name is <IconFolder>\<name>.svg, shown only
'     with WEBBROWSER = 1 (see Conditional compilation). IconFolder is
'     UserFormStyler's, which the project's ConfigureFormStyler sets.
'     A box with no icon at all moves its lines to the left margin.
'
' Usage:
'   ' Simple message with OK button
'   frmMsgBox.Display "Operation completed", "OK", SuccessIcon, "Success"
'
'   ' Multiple messages with custom buttons
'   Dim result As String
'   result = frmMsgBox.Display( _
'       Array("Header", "Details", "More info"), _
'       Array("Yes", "No", "Cancel"), _
'       QuestionIcon, "Confirm Action")
'
'   ' Message with auto-close timer
'   frmMsgBox.Display "Saving...", "OK", InformationIcon, "Please Wait", _
'       AutoCloseTimer:=5
'
'   ' Message with clickable link
'   frmMsgBox.Display "Click here for help", "Close", InformationIcon, "Help", _
'       Links:="https://help.example.com"
'
'   ' Shortcut keys: Y, N; Cancel has none (Escape presses it)
'   result = frmMsgBox.Display("Save the changes?", Array("&Yes", "&No", "Cancel"))
'   ' result is "Yes", "No" or "Cancel" - the caption without its "&"
'
'   ' Checkbox; result is "OK|NeverShowAgain" when ticked
'   result = frmMsgBox.Display("Tip", Array("OK", "Don't Show again"))
'
'   ' Does not wait: returns "" now, runs TipClosed when the box closes
'   frmMsgBox.Display "Tip", Array("OK", "Don't Show again"), _
'       AutoCloseTimer:=10, OnClose:="TipClosed"
'   Public Sub TipClosed(ByVal Result As String, ByVal ClickedIndex As Long)
'       If InStr(Result, "NeverShowAgain") Then SaveTheChoice
'   End Sub
'
'   ' Choose the default and cancel buttons, and get the index clicked
'   Dim Clicked As Long
'   result = frmMsgBox.Display("Replace the file?", _
'       Array("Replace", "Keep both", "Skip"), QuestionIcon, _
'       DefaultButton:=2, CancelButton:=3, ClickedIndex:=Clicked)
'   ' Clicked: 1, 2 or 3; 0 when closed with no choice or timed out
'
' Module Variables:
'   mClickedButtonCaption - caption of the clicked button ("-1" = none yet)
'   mClickedIndex         - 1-based index of the clicked button (0 = none)
'   mAnswered             - True once a button, Escape or X has closed it
'   mDefaultIndex         - index of the default button (0 = no buttons)
'   mCancelIndex          - index of the cancel button (0 = none)
'   mEscapeButton         - the hidden btnEscape that takes Escape when
'                           no button is the cancel button
'   mButtonWidth          - common button width (widest caption wins,
'                           up to MAX_BUTTON_WIDTH)
'   mButtonsTopPosition   - Y position of the first button row
'   mButtonsBottom        - bottom edge of the last button row
'   mButtonCount          - number of buttons created
'   mShortcuts            - each button's shortcut letter, upper case
'                           ("" = none), 1-based
'   mCheckboxShortcut     - the ckNeverAgain checkbox's letter ("" = none)
'   mCheckbox             - ckNeverAgain, hooked so the keys typed on it
'                           reach ShortcutKey
'   mLabelCount           - highest message label index (0-based)
'   mAutoCloseSeconds     - auto-close timer in seconds (-1 = disabled)
'   mOnClose              - Public Sub run when the box closes ("" =
'                           Display waits for the box)
'   mCountdownStopped     - True once the checkbox has been changed: the
'                           box no longer closes by itself
'   mSecondsLeft          - seconds left on a box shown with OnClose
'   mTimer                - SafeTimer ticking that countdown once a second
'   mWaitingForModal      - the countdown ended under another modal form;
'                           each tick tries to close the box again
'   mClosingByX           - X is closing a box shown with OnClose, so
'                           QueryClose, not FinishWithCallback, unloads it
'   ButtonsEventArray     - ButtonsEvents sinks for the buttons
'   LabelsEventArray      - ButtonsEvents sinks for the labels
'   FormStyler            - UserFormStyler giving the form its look
'                           (header band, colors, font) and centering it
'   mMessagesArray        - message text per label
'   mLinksArray           - per-line link URLs (Links argument)
'   mInlineLinksArray     - inline <a href> URLs per line
'   mInlineLinksTextArray - inline <a href> link text per line
'   mHiddensArray         - <hidden> tooltip text per line
'   mForeColorsArray      - foreground color per label
'   mBackColorsArray      - background color per label
'   mImagesArray          - image identifier per label
'   mIconEvents           - CtrlEvent per SVG icon shown (WEBBROWSER), by
'                           the icon control's name
'   mLinesFrame           - fraMessages, in a box too tall for the screen
'   mScrollButton         - the default button of such a box, for its keys
'
' Controls Required on Form:
'   - Lb1: Label - template label for messages
'   - lbInlineLink1: Label - inline link label for the first line
'   - imgSuccess, imgCritical, imgExclamation, imgQuestion,
'     imgInformation: Image - the built-in icons; imgCritical also
'     gives every icon's size and left edge
'   Added at run time: lb2.., lbInlineLink2.., btn1.., ckNeverAgain,
'   lbAutoClose, btnEscape (off the form, takes Escape when there is
'   no cancel button), lbMeasure (measures captions, then removed),
'   imgTop (an SVG MsgType icon), imgLine1.. (each line's icon) and, in
'   a box too tall for the screen, fraMessages with copies of the lines
'   (fraLb1.., fraLink1.., imgLine1..).
'
' Dependencies:
'   - ButtonsEvents: btn, lb, parent, ForwardKeys (sinks that call back
'     ShortcutKey and ClickedButton
'     and ClickedLabel on this form)
'   - UserForm_MsgBox: NewMsgBoxStyle (type of Display's MsgType; SuccessIcon
'     is its default)
'   - UserFormStyler: FormatUserForm, CenterUserForm, MaxFormHeight,
'     MaxFormWidth (version 1.19 or later), IconFolder (the SVG icons' folder)
'   - CtrlEvent: Control, LoadSVG (SVG icons; only with WEBBROWSER = 1)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Tools_Arrays: IsArrayAllocated
'   - Tools_GoToLink: GoToLocation (opens a clicked link)
'   - SafeTimer: StartTimer, TimerCall (the countdown of a box shown
'     with OnClose)
'   - Indirectly: TimerForm (through SafeTimer)
'   - Indirectly: Tools_SafeTimerProc (through SafeTimer)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.Label,
'     MSForms.CommandButton, Control, fmMousePointer* constants)
'   - Host: Any (Application.Name for the default title)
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
'   WEBBROWSER = 1    SVG icons are shown (any icon name other than
'                     the five built-in ones), through CtrlEvent.LoadSVG
'                     in a WebBrowser control. Needs the references
'                     CtrlEvent and UserFormStyler need for it
'                     (Microsoft Internet Controls, HTML Object Library,
'                     XML 6.0). Left undefined, those icons are left
'                     out and the built-in ones still show. Set like
'                     NO_TOOLS_LOG; it is the same switch UserFormStyler
'                     and CtrlEvent read.
'
' Change Log:
'   v3.4 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v3.3 - 26-12-24
'       * Lines no longer print over each other in a tall box whose
'         message array ends in empty lines.
'       * A box that would be taller than two thirds of the screen widens
'         to its longest line, up to a third of the screen's width.
'       * A box still taller than the screen keeps its header and buttons in
'         view: its lines go into a frame with a scroll bar, which Page
'         Up and Page Down also move. The OK button used to fall below
'         the screen.
'   v3.2 - 26-12-18
'       * A box shown while another application is in front brings
'         itself in front (BringBoxForward, from UserForm_Activate);
'         it used to open behind that window, unseen, with the host's
'         window disabled under it.
'   v3.1 - 26-12-11
'       * Icons are back: MsgType's icon at the top left, and one per
'         line from Images or an <img> tag (SVGs from UserFormStyler's
'         IconFolder, with WEBBROWSER = 1). A box with no icon moves its
'         lines to the left margin.
'       * Two lines naming the same icon each show it (each line has its
'         own imgLine# control).
'       * SVG icons are trimmed to the image (CtrlEvent.LoadSVG TrimToo),
'         with no white line above them.
'   v3.0 - 26-12-04
'       * Display returns "Error" when the box could not be shown (an
'         error inside Display, logged at ERROR); it returned "", the
'         same as Escape or X, so a caller could not tell the two apart.
'   v2.12 - 26-12-04
'       * ClickedButton logs an error (WARNING, with the button's caption)
'         before closing the box; its handler was also the normal exit and
'         logged nothing.
'       * SetupLabels logs, once per box, how many message lines failed to
'         set up (caption, link, hidden text) and the first error.
'   v2.11 - 26-12-03
'       * A box with OnClose whose countdown ends under another modal
'         form closes, and runs OnClose, once that form closes; it
'         used to log error 402 and stay up until clicked.
'   v2.10 - 26-11-27
'       * New optional OnClose: Display returns at once and the box runs
'         that Public Sub with the result when it closes; its countdown
'         runs on a SafeTimer.
'       * Ticking or unticking the checkbox stops the countdown.
'       * A box that times out returns "|NeverShowAgain" when its
'         (untouched) checkbox is ticked, instead of "".
'       * The countdown survives midnight (Timer restarting at 0).
'       * With a modal form open, a box with OnClose shows modal (its
'         caller waits) instead of not at all.
'       * X on a box shown with OnClose runs it and unloads the box.
'   v2.9 - 26-10-27
'       * The project's header band is back (logo, application and project
'         name): UserForm_Initialize calls FormatUserForm again, and Display
'         calls it once more after FitFormWidth so the band takes a wider
'         form's width.
'   v2.8 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   Full wording and older entries: ChangeLogs/frmMsgBox.txt (VBA-Utilities repo)
'=======================================================

'-------------------------------------------------------
' WINDOWS API
'-------------------------------------------------------
' The auto-close loop's pause (HandleAutoCloseTimer)
' BringBoxForward's calls, aliased so they cannot clash with a project's
' own declarations of the same functions
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function MbxGetWindowOfObject Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByRef hWnd As LongPtr) As Long
    Private Declare PtrSafe Function MbxGetForegroundWindow Lib "user32" Alias "GetForegroundWindow" () As LongPtr
    Private Declare PtrSafe Function MbxGetWindowThreadProcessId Lib "user32" Alias "GetWindowThreadProcessId" (ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
    Private Declare PtrSafe Function MbxGetCurrentThreadId Lib "kernel32" Alias "GetCurrentThreadId" () As Long
    Private Declare PtrSafe Function MbxAttachThreadInput Lib "user32" Alias "AttachThreadInput" (ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
    Private Declare PtrSafe Function MbxBringWindowToTop Lib "user32" Alias "BringWindowToTop" (ByVal hWnd As LongPtr) As Long
    Private Declare PtrSafe Function MbxSetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As LongPtr) As Long
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function MbxGetWindowOfObject Lib "shlwapi" Alias "#172" (ByVal pIUnk As IUnknown, ByRef hWnd As Long) As Long
    Private Declare Function MbxGetForegroundWindow Lib "user32" Alias "GetForegroundWindow" () As Long
    Private Declare Function MbxGetWindowThreadProcessId Lib "user32" Alias "GetWindowThreadProcessId" (ByVal hWnd As Long, ByRef lpdwProcessId As Long) As Long
    Private Declare Function MbxGetCurrentThreadId Lib "kernel32" Alias "GetCurrentThreadId" () As Long
    Private Declare Function MbxAttachThreadInput Lib "user32" Alias "AttachThreadInput" (ByVal idAttach As Long, ByVal idAttachTo As Long, ByVal fAttach As Long) As Long
    Private Declare Function MbxBringWindowToTop Lib "user32" Alias "BringWindowToTop" (ByVal hWnd As Long) As Long
    Private Declare Function MbxSetForegroundWindow Lib "user32" Alias "SetForegroundWindow" (ByVal hWnd As Long) As Long
#End If

'-------------------------------------------------------
' MODULE CONSTANTS
'-------------------------------------------------------
Private Const MODULE_NAME As String = "frmMsgBox"

' Log levels, numbered as Tools_Log's LogLevel enum - with
' NO_TOOLS_LOG = 1 there is no Tools_Log, so its enum names cannot be used
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
Private Const DISPLAY_ERROR As String = "Error"  ' Display's result when the box could not be shown

'-------------------------------------------------------
' LAYOUT CONSTANTS
'-------------------------------------------------------
Private Const AUTOCLOSE_CAPTION As String = "" '"Auto-Close in "       ' Autoclose Text

' Button layout settings
Private Const MIN_BUTTON_SPACING As Single = 6       ' Minimum space between buttons
Private Const DEFAULT_BTN_WIDTH As Single = 80       ' Default button width in points
Private Const DEFAULT_BTN_HEIGHT As Single = 30       ' Default button height in points
Private Const DEFAULT_BTN_TOP As Single = 120        ' Initial button top position
Private Const BUTTON_FONT_SIZE As Single = 12        ' Button caption font size
Private Const MAX_BUTTON_WIDTH As Single = 150       ' A longer caption wraps inside this
Private Const BUTTON_PAD_X As Single = 12            ' Button width beyond its caption
Private Const BUTTON_PAD_Y As Single = 10            ' Button height beyond its caption
Private Const BUTTON_ROW_SPACING As Single = 6       ' Gap between button rows
Private Const ESCAPE_BUTTON_SIZE As Single = 10      ' btnEscape's size (it sits off the form)
Private Const ALT_MASK As Integer = 4                ' KeyDown's Shift for Alt alone (as ButtonsEvents)

' Dynamic control names
Private Const BUTTON_PREFIX As String = "btn"        ' btn1, btn2, ...
Private Const ESCAPE_BUTTON As String = "btnEscape"  ' takes Escape when no button is Cancel
Private Const MEASURE_LABEL As String = "lbMeasure"  ' measures captions in SizeButtons

' Label layout settings
Private Const LABEL_VERTICAL_SPACING As Single = 9   ' Vertical gap between labels
Private Const LABEL_BOTTOM_PADDING As Single = 6     ' Padding below last label
Private Const LABEL_LEFT_MARGIN As Single = 6        ' Left margin for labels without icons
Private Const LABEL_INDENT_STEP As Single = 4        ' Pixels per leading space indent
Private Const LABEL_RIGHT_MARGIN As Single = 5       ' Right margin for labels

' Form layout settings
Private Const FORM_BOTTOM_MARGIN As Single = 10      ' Below the lowest control
Private Const MIN_FORM_HEIGHT As Single = 65         ' Minimum form height
Private Const WIDEN_ABOVE As Single = 2 / 3          ' Share of the screen's height above which a box widens
Private Const WIDEN_TO As Single = 1 / 3             ' Share of the screen's width a tall box may widen to, inside
Private Const LINES_FRAME As String = "fraMessages"  ' holds the lines of a box too tall for the screen
Private Const MIN_LINES_HEIGHT As Single = 60        ' Least height of that frame
Private Const FRAME_TOP_PAD As Single = 5            ' Above the first line, for an icon taller than it
Private Const SCROLLBAR_WIDTH As Single = 15         ' Added to the form's width for the scroll bar
Private Const PAGE_OVERLAP As Single = 20            ' Kept in view when Page Up / Page Down scrolls
Private Const MAX_FORM_WIDTH As Single = 480         ' InsideWidth the buttons may widen the form to
Private Const CHECKBOX_GAP As Single = 5             ' Above the "don't show again" box
Private Const CHECKBOX_HEIGHT As Single = 20         ' Height of the "don't show again" box

' Auto-close timer settings
Private Const AUTO_CLOSE_LABEL_OFFSET As Single = 5  ' Vertical offset below buttons
Private Const AUTO_CLOSE_LABEL_HEIGHT As Single = 20 ' Height of timer label
Private Const AUTO_CLOSE_FONT_SIZE As Single = 10    ' Font size for timer label
Private Const AUTO_CLOSE_RIGHT_MARGIN As Single = 10 ' Right margin for timer label

' Timer loop settings
Private Const TIMER_SLEEP_MS As Long = 10            ' Milliseconds to sleep in timer loop

' Default color (system button face)
Private Const DEFAULT_BACK_COLOR As Long = &H8000000F

'-------------------------------------------------------
' MODULE-LEVEL VARIABLES
'-------------------------------------------------------
' Button state
Private mClickedButtonCaption As String              ' Caption of the clicked button
Private mClickedIndex As Long                        ' Index of the clicked button (0 = none)
Private mAnswered As Boolean                         ' A button, Escape or X has closed it
Private mDefaultIndex As Long                        ' Index of the default button
Private mCancelIndex As Long                         ' Index of the cancel button (0 = none)
Private WithEvents mEscapeButton As MSForms.CommandButton ' btnEscape, when there is no cancel button
Private WithEvents mCheckbox As MSForms.CheckBox     ' ckNeverAgain, for its keys
Private mButtonWidth As Single                       ' Common button width
Private mButtonsTopPosition As Single                ' Y-position for the first button row
Private mButtonsBottom As Single                     ' Bottom of the last button row
Private mButtonCount As Long                         ' Number of buttons created
Private mShortcuts() As String                       ' Shortcut letter per button ("" = none)
Private mCheckboxShortcut As String                  ' ckNeverAgain's letter ("" = none)

' Label state
Private mLabelCount As Long                          ' Number of message labels (0-based max index)

' Timer state
Private mAutoCloseSeconds As Single                  ' Auto-close timer value (-1 = disabled)
Private mOnClose As String                           ' Sub run when the box closes ("" = Display waits)
Private mCountdownStopped As Boolean                 ' Checkbox changed: no auto-close
Private mSecondsLeft As Long                         ' Seconds left on a box shown with OnClose
Private WithEvents mTimer As SafeTimer               ' Ticks that countdown
Private mWaitingForModal As Boolean                  ' Countdown ended under a modal form: retry each tick
Private mClosingByX As Boolean                       ' X closes a box shown with OnClose: QueryClose unloads it

' Dynamic control arrays
Private ButtonsEventArray() As New ButtonsEvents     ' Event handlers for buttons
Private LabelsEventArray() As New ButtonsEvents      ' Event handlers for labels
Private FormStyler As New UserFormStyler

' Data arrays (populated during Display)
Private mMessagesArray() As String                   ' Message text for each label
Private mLinksArray() As String                      ' Hyperlink URLs for each label
Private mInlineLinksArray() As String                      ' Hyperlink URLs for each label
Private mHiddensArray() As String                      ' Hyperlink URLs for each label
Private mInlineLinksTextArray() As String                      ' Hyperlink URLs for each label
Private mForeColorsArray() As Variant                ' Foreground colors for each label
Private mBackColorsArray() As Variant                ' Background colors for each label
Private mImagesArray() As String                     ' Image identifiers for each label
Private mIconEvents As Collection                    ' CtrlEvent per SVG icon shown
Private mLinesFrame As MSForms.Frame                 ' fraMessages (Nothing = the box fits the screen)
Private WithEvents mScrollButton As MSForms.CommandButton ' Default button of a box with fraMessages

'=======================================================
' INITIALIZATION
'=======================================================

'=======================================================
' Sub: UserForm_Initialize
' Purpose: Initialize form to default state when loaded
'
' Description:
'   Resets the form state, then UserFormStyler.FormatUserForm gives the
'   form the project's look and centers it on the application window:
'   with a ConfigureFormStyler hook (logo, application and project
'   name) the header band goes on top and the designer controls move
'   down under it; without one the form gets no band. Display lays the
'   messages out from Lb1's top, so they follow the band.
'
' Usage:
'   ' Runs automatically when the form loads (New frmMsgBox, Load)
'=======================================================
Private Sub UserForm_Initialize()
    ResetFormState
    FormStyler.FormatUserForm Me
'    FormStyler.ApplyRoundCorners Me
End Sub

'=======================================================
' PUBLIC EVENT HANDLERS (Called by ButtonsEvents class)
'=======================================================

'=======================================================
' Sub: UserForm_Activate
' Purpose: Bring the box in front and give the default button the focus
'
' Description:
'   BringBoxForward first: a box shown while another application is in
'   front would otherwise open behind it. A SetFocus before a modal Show
'   has no effect, so it is done here, once the form is up. The focused
'   default button shows its focus rectangle, and both Enter and Space
'   press it.
'
' Usage:
'   ' Runs automatically when the form is shown
'=======================================================
Private Sub UserForm_Activate()
    BringBoxForward
    If mDefaultIndex = 0 Then Exit Sub
    On Error Resume Next
    Controls(BUTTON_PREFIX & mDefaultIndex).SetFocus
End Sub

'=======================================================
' Sub: BringBoxForward
' Purpose: Bring the box in front when another application is in front
'
' Description:
'   A box raised while the host is not the foreground application
'   (code a background process called over COM, such as a link
'   launcher, or a timer) opens behind the window in front: Windows'
'   foreground lock keeps it back, and the host's window is disabled
'   under it, so nothing of the host answers a click. Attaching to the
'   input of the foreground window's thread lets SetForegroundWindow
'   through. Does nothing when the host is in front already, so a box
'   from the host's own UI behaves as before. A failure is logged and
'   the box stays where it is.
'
' Usage:
'   BringBoxForward   ' from UserForm_Activate
'=======================================================
Private Sub BringBoxForward()
#If VBA7 Then
    Dim BoxWnd As LongPtr
    Dim FgWnd As LongPtr
#Else
    Dim BoxWnd As Long
    Dim FgWnd As Long
#End If
    Dim BoxPid As Long
    Dim FgPid As Long
    Dim FgThread As Long
    Dim MyThread As Long
    Dim Attached As Boolean

    On Error GoTo ErrorHandler
    If MbxGetWindowOfObject(Me, BoxWnd) <> 0 Or BoxWnd = 0 Then Exit Sub
    FgWnd = MbxGetForegroundWindow()
    FgThread = MbxGetWindowThreadProcessId(FgWnd, FgPid)
    MbxGetWindowThreadProcessId BoxWnd, BoxPid
    If FgWnd <> 0 And FgPid = BoxPid Then Exit Sub   ' the host is in front

    MyThread = MbxGetCurrentThreadId()
    If FgThread <> 0 And FgThread <> MyThread Then
        Attached = (MbxAttachThreadInput(MyThread, FgThread, 1) <> 0)
    End If
    MbxBringWindowToTop BoxWnd
    MbxSetForegroundWindow BoxWnd
    If Attached Then MbxAttachThreadInput MyThread, FgThread, 0
    LogIt LOG_INFO, "BringBoxForward", "Another application was in front: the box was brought forward"
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "BringBoxForward", "Error " & Err.Number & ": " & Err.Description
    If Attached Then MbxAttachThreadInput MyThread, FgThread, 0
End Sub

'=======================================================
' Sub: UserForm_QueryClose
' Purpose: The close button (X) does what Escape does
'
' Description:
'   Presses the cancel button when there is one, else closes the box
'   with no choice (Display returns ""). The form is hidden rather
'   than unloaded, so Display reads the result from a form that is
'   still there and unloads it itself. A box shown with OnClose runs
'   it, then lets this close unload it (an Unload inside QueryClose
'   would be cancelled by Cancel = True).
'
' Parameters:
'   Cancel    - set True to keep the form from unloading. Required.
'   CloseMode - how the close started; only vbFormControlMenu is
'               handled. Required.
'
' Usage:
'   ' Event handler - the form raises it
'=======================================================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode <> vbFormControlMenu Then Exit Sub
    Cancel = True
    mClosingByX = Len(mOnClose) > 0
    If mCancelIndex > 0 Then
        ClickedButton Controls(BUTTON_PREFIX & mCancelIndex).Caption
    Else
        CloseWithoutChoice
    End If
    ' A box shown with OnClose has run it by now: this close unloads it
    If mClosingByX Then Cancel = False
End Sub

'=======================================================
' Sub: mCheckbox_KeyPress
' Purpose: A character typed on the checkbox goes to ShortcutKey
'
' Description:
'   So a button's letter, or the checkbox's own, works while the
'   checkbox has the focus, as it does on a button (ButtonsEvents).
'   Control characters are left to the form; Space ticks the box as
'   usual and matches no letter.
'
' Parameters:
'   KeyAscii - the character typed. Required.
'
' Usage:
'   ' Event handler - MSForms raises it
'=======================================================
Private Sub mCheckbox_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii < 32 Then Exit Sub
    ShortcutKey ChrW$(KeyAscii)
End Sub

'=======================================================
' Sub: mCheckbox_KeyDown
' Purpose: Alt + a letter or digit on the checkbox goes to ShortcutKey
'
' Description:
'   Alt gives no KeyPress, so it is taken here, as ButtonsEvents does
'   for the buttons.
'
' Parameters:
'   KeyCode - the key. Required.
'   Shift   - the Shift / Ctrl / Alt state. Required.
'
' Usage:
'   ' Event handler - MSForms raises it
'=======================================================
Private Sub mCheckbox_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Shift <> ALT_MASK Then Exit Sub
    If (KeyCode >= vbKeyA And KeyCode <= vbKeyZ) Or (KeyCode >= vbKey0 And KeyCode <= vbKey9) Then
        ShortcutKey Chr$(KeyCode)
    End If
End Sub

'=======================================================
' Sub: mCheckbox_Change
' Purpose: Ticking or unticking the checkbox stops the countdown
'
' Description:
'   By mouse, Space or the checkbox's shortcut letter alike. The box
'   then stays up until a button, Escape or X closes it.
'
' Usage:
'   ' Event handler - MSForms raises it
'=======================================================
Private Sub mCheckbox_Change()
    StopCountdown
End Sub

'=======================================================
' Sub: StopCountdown
' Purpose: Stop the auto-close countdown and hide its label
'
' Description:
'   Sets mCountdownStopped, which HandleAutoCloseTimer and
'   mTimer_TimerCall read, stops mTimer and hides lbAutoClose. Does
'   nothing on a box with no countdown, or a second time.
'
' Usage:
'   StopCountdown
'=======================================================
Private Sub StopCountdown()
    If mCountdownStopped Or mAutoCloseSeconds = -1 Then Exit Sub
    mCountdownStopped = True
    If Not mTimer Is Nothing Then mTimer.StartTimer 0
    On Error Resume Next
    Controls("lbAutoClose").Visible = False
    Err.Clear
    On Error GoTo 0
    LogIt LOG_INFO, "StopCountdown", "Checkbox changed; the box stays until it is closed"
End Sub

'=======================================================
' Function: CheckboxSuffix
' Purpose: "|NeverShowAgain" when the checkbox exists and is ticked
'
' Returns:
'   String - "|NeverShowAgain", or "" with no checkbox or unticked
'
' Usage:
'   mClickedButtonCaption = mClickedButtonCaption & CheckboxSuffix()
'=======================================================
Private Function CheckboxSuffix() As String
    Dim Ck As Object

    ' Look the checkbox up first: under Resume Next an If whose condition
    ' fails runs its Then branch, which gave every box without one the suffix
    On Error Resume Next
    Set Ck = Controls("ckNeverAgain")
    Err.Clear
    On Error GoTo 0
    If Ck Is Nothing Then Exit Function
    If Ck.Value Then CheckboxSuffix = "|NeverShowAgain"
End Function

'=======================================================
' Sub: mEscapeButton_Click
' Purpose: Escape with no cancel button closes the box with no choice
'
' Description:
'   btnEscape is the form's Cancel button only when no real button
'   is; it sits off the form, so Escape is all that reaches it.
'
' Usage:
'   ' Event handler - Escape raises it
'=======================================================
Private Sub mEscapeButton_Click()
    CloseWithoutChoice
End Sub

'=======================================================
' Sub: CloseWithoutChoice
' Purpose: Close the box with no button chosen
'
' Description:
'   Display then returns "" and ClickedIndex 0.
'
' Usage:
'   CloseWithoutChoice
'=======================================================
Private Sub CloseWithoutChoice()
    mClickedButtonCaption = vbNullString
    mClickedIndex = 0
    mAnswered = True
    Me.Hide
    If Len(mOnClose) > 0 Then FinishWithCallback
End Sub

'=======================================================
' Sub: ClickedButton
' Purpose: Handle button click events from dynamic buttons
'
' Description:
'   Called by ButtonsEvents.Btn_Click, and by UserForm_QueryClose for
'   the cancel button. Stores the caption and the index of the first
'   button carrying it, appends "|NeverShowAgain" when the ckNeverAgain
'   checkbox exists and is ticked, and hides the form so Display can
'   return; a box shown with OnClose runs it and unloads instead.
'
' Parameters:
'   ButtonCaption - caption of the clicked button. Required.
'
' Usage:
'   parent.ClickedButton btn.Caption   ' from ButtonsEvents
'=======================================================
Public Sub ClickedButton(ByVal ButtonCaption As String)
    Dim i As Long

    mClickedButtonCaption = ButtonCaption
    mClickedIndex = 0
    mAnswered = True
    On Error GoTo ErrorHandler
    For i = 1 To mButtonCount
        If StrComp(Controls(BUTTON_PREFIX & i).Caption, ButtonCaption, vbBinaryCompare) = 0 Then
            mClickedIndex = i
            Exit For
        End If
    Next i
    mClickedButtonCaption = mClickedButtonCaption & CheckboxSuffix()
    GoTo CloseBox

ErrorHandler:
    LogIt LOG_WARNING, "ClickedButton", "Error " & Err.Number & ": " & _
        Err.Description & " (button """ & ButtonCaption & """)"
    Resume CloseBox
CloseBox:
    ' Errors from here on go to the caller, as they did before
    On Error GoTo 0
    Me.Hide
    If Len(mOnClose) > 0 Then FinishWithCallback
End Sub

'=======================================================
' Sub: ClickedLabel
' Purpose: Handle label click events for hyperlinks
'
' Description:
'   Called by ButtonsEvents.Lb_Click. Opens the URL held in the
'   label's Tag with GoToLocation; does nothing for an empty Tag.
'
' Parameters:
'   LabelTag - URL stored in the label's Tag property. Required.
'
' Usage:
'   parent.ClickedLabel lb.Tag   ' from ButtonsEvents
'=======================================================
Public Sub ClickedLabel(ByVal LabelTag As String)
    If Len(LabelTag) = 0 Then Exit Sub
    GoToLocation LabelTag
End Sub

'=======================================================
' Sub: ShortcutKey
' Purpose: A key typed on a button: press the button it is the shortcut of
'
' Description:
'   Called by ButtonsEvents (ForwardKeys) for a character typed while a
'   button has the focus, and for Alt + a letter or digit. The match
'   ignores case. The checkbox's letter ticks or clears ckNeverAgain.
'   Any other key does nothing; so does a key after the box has closed.
'
' Parameters:
'   KeyChar - the character. Required.
'
' Usage:
'   parent.ShortcutKey ChrW$(KeyAscii)   ' from ButtonsEvents
'=======================================================
Public Sub ShortcutKey(ByVal KeyChar As String)
    Dim i As Long

    On Error GoTo ErrorHandler
    If mAnswered Or Len(KeyChar) = 0 Then Exit Sub

    For i = 1 To mButtonCount
        If StrComp(mShortcuts(i), KeyChar, vbTextCompare) = 0 Then
            ClickedButton Controls(BUTTON_PREFIX & i).Caption
            Exit Sub
        End If
    Next i
    If StrComp(mCheckboxShortcut, KeyChar, vbTextCompare) = 0 Then
        Controls("ckNeverAgain").Value = Not Controls("ckNeverAgain").Value
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "ShortcutKey", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' MAIN DISPLAY FUNCTION
'=======================================================

'=======================================================
' Function: Display
' Purpose: Show the custom message box and return the user's choice
'
' Description:
'   A modal call on the default instance (IsNewFrm False) creates a
'   New frmMsgBox, calls Display on it with IsNewFrm True and
'   restores Application.ScreenUpdating, DisplayAlerts and Visible
'   afterwards. Otherwise it parses the arguments, builds the labels
'   and buttons, lays the form out and shows it.
'   Arrays for Clrs, BackClrs, Links and Images should match the
'   number of messages. When AutoCloseTimer > 0 the form shows
'   modeless regardless of ShowModal.
'   With OnClose the box is shown modeless on a New frmMsgBox and
'   Display returns "" at once; the result goes to OnClose instead.
'
' Parameters:
'   Msgs           - message(s): a String, or an array with one line
'                    per element. Required.
'   Buttons        - button caption(s): a String or an array. A caption
'                    containing "Show again" becomes a checkbox. "&"
'                    before a letter makes it the button's shortcut
'                    ("&&" shows "&"); captions without one get a letter
'                    automatically, except OK and Cancel; the checkbox
'                    gets one after the buttons. Default: "OK".
'   MsgType        - icon shown at the top left (NewMsgBoxStyle);
'                    NoIcon for none. Default: SuccessIcon.
'   Title          - form caption. Default: "" - the application's
'                    name (Application.Name).
'   Clrs           - foreground color(s) for the message text.
'                    Default: none (template label color).
'   BackClrs       - background color(s) for the labels.
'                    Default: system button face.
'   Links          - hyperlink URL(s), one per line. Default: none.
'   ShowModal      - vbModal or vbModeless. Default: vbModal.
'   Images         - icon name(s), one per line, shown left of the
'                    line: a built-in name (success, critical,
'                    exclamation, question, information) or an SVG's
'                    name in IconFolder; an <img> tag in a line does
'                    the same. Default: none.
'   AutoCloseTimer - seconds until auto-close; -1 disables it.
'                    Default: -1.
'   IsNewFrm       - internal: True when called on the fresh instance
'                    the modal path creates. Default: False.
'   DefaultButton  - 1-based index of the default button: it has the
'                    focus, and Enter and Space press it.
'                    Default: 0 - the one captioned "OK", else the
'                    first. Out of range: logged, then the default.
'   CancelButton   - 1-based index of the button Escape and the close
'                    button (X) press. Default: 0 - the first captioned
'                    Cancel, Close or No; with none, they close the box
'                    and Display returns "". Out of range: logged, then
'                    the default.
'   ClickedIndex   - out: 1-based index of the button clicked; 0 when
'                    closed with no choice, timed out, shown modeless,
'                    or on error. Default: not returned.
'   OnClose        - name of a Public Sub (Result As String,
'                    ClickedIndex As Long) in a standard module, run
'                    through Application.Run when the box closes; it
'                    gets what Display would have returned. Display
'                    then does not wait. Not run when the arguments
'                    are invalid. Default: "" - Display waits.
'
' Returns:
'   String - caption of the clicked button, without its "&" (with
'            "|NeverShowAgain"
'            when the checkbox is ticked), or "" on Escape or X with no
'            cancel button, on time-out (then "|NeverShowAgain" when
'            the untouched checkbox is ticked), on a modeless show or
'            with OnClose, or on invalid input. "Error" when the box
'            could not be shown: an error inside Display, logged at
'            ERROR (before 3.0 that was "" too)
'
' Usage:
'   result = frmMsgBox.Display(Array("Save changes?"), _
'       Array("Yes", "No"), QuestionIcon, "Confirm")
'   result = frmMsgBox.Display("Delete it?", Array("Delete", "Keep"), _
'       DefaultButton:=2, ClickedIndex:=Clicked)
'=======================================================
Public Function Display(ByVal Msgs As Variant, _
    Optional ByVal Buttons As Variant = "OK", _
    Optional ByVal MsgType As NewMsgBoxStyle = SuccessIcon, _
    Optional ByVal Title As String = vbNullString, _
    Optional ByVal Clrs As Variant, _
    Optional ByVal BackClrs As Variant, _
    Optional ByVal Links As Variant, _
    Optional ByVal ShowModal As FormShowConstants = vbModal, _
    Optional ByVal Images As Variant, _
    Optional ByVal AutoCloseTimer As Single = -1, _
    Optional IsNewFrm As Boolean, _
    Optional ByVal DefaultButton As Long = 0, _
    Optional ByVal CancelButton As Long = 0, _
    Optional ByRef ClickedIndex As Long, _
    Optional ByVal OnClose As String = vbNullString) As String

    On Error GoTo ErrorHandler
    ClickedIndex = 0

    If (ShowModal = vbModal Or Len(OnClose) > 0) And Not IsNewFrm Then
        If Len(OnClose) > 0 Then
            LogIt LOG_INFO, "Display", "Displaying a new MessageBox; " & OnClose & " runs when it closes"
        Else
            LogIt LOG_INFO, "Display", "Displaying a new Modal MessageBox"
        End If
        Dim MsgBx As New frmMsgBox
        Dim ScreenUpdating As Boolean, DisplayAlerts As Boolean, Visible As Boolean
        With Application
            ScreenUpdating = .ScreenUpdating
            DisplayAlerts = .DisplayAlerts
            Visible = .Visible
        End With
        Display = MsgBx.Display(Msgs, Buttons, MsgType, Title, Clrs, BackClrs, Links, ShowModal, Images, _
            AutoCloseTimer, True, DefaultButton, CancelButton, ClickedIndex, OnClose)
        With Application
            .ScreenUpdating = ScreenUpdating
            .DisplayAlerts = DisplayAlerts
            .Visible = Visible
        End With
        Exit Function
    Else
        LogIt LOG_INFO, "Display", "Displaying MessageBox"
    End If
    ' Initialize form state
    'ResetFormState
    mAutoCloseSeconds = AutoCloseTimer
    mOnClose = OnClose

    ' Validate inputs
    If Not ValidateInputs(Msgs, Buttons) Then
        Display = ""
        Exit Function
    End If
    
    ' Parse All input parameters into module arrays
    ParseMessages Msgs
    ParseImages Images
    ParseLinks Links
    ParseButtons Buttons
    AssignShortcuts
    ChooseDefaultAndCancel DefaultButton, CancelButton
    SizeButtons
    FitFormWidth
    ' The header band's labels and line take the width the form has now
    FormStyler.FormatUserForm Me
    ParseColors Clrs, BackClrs
    
    ' Setup UI elements
    SetupFormTitle Title
    SetupIcon MsgType
    SetupLabels
    UpdateLabelsLayout mButtonCount, mImagesArray
    WidenTallBox
    ArrangeButtons mButtonCount
'    FormatUserForm Me
    
    ' Show form and get result
    Display = ShowFormAndGetResult(ShowModal, ClickedIndex)
    
    Exit Function
    
ErrorHandler:
    'Resume
    LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description
    Display = DISPLAY_ERROR
End Function

'=======================================================
' INPUT VALIDATION
'=======================================================

'=======================================================
' Function: ValidateInputs
' Purpose: Validate input parameters before processing
'
' Description:
'   Msgs and Buttons must each be a String, String() or Variant();
'   a rejected type is logged as a Warning.
'
' Parameters:
'   Msgs    - messages parameter to validate. Required.
'   Buttons - buttons parameter to validate. Required.
'
' Returns:
'   Boolean - True if inputs are valid, False otherwise
'
' Usage:
'   If Not ValidateInputs(Msgs, Buttons) Then Exit Function
'=======================================================
Private Function ValidateInputs(ByVal Msgs As Variant, _
    ByVal Buttons As Variant) As Boolean
    ValidateInputs = False
    
    ' Check messages - must be provided
    If IsMissing(Msgs) Then
        LogIt LOG_WARNING, "ValidateInputs", "No messages provided"
        Exit Function
    End If
    
    ' Validate message type
    Select Case TypeName(Msgs)
        Case "Variant()", "String()", "String"
            ' Valid types
        Case Else
            LogIt LOG_WARNING, "ValidateInputs", "Invalid message type: " & TypeName(Msgs)
            Exit Function
    End Select
    
    ' Validate buttons if provided
    If Not IsMissing(Buttons) Then
        Select Case TypeName(Buttons)
            Case "Variant()", "String()", "String"
                ' Valid types
            Case Else
                LogIt LOG_WARNING, "ValidateInputs", "Invalid button type: " & TypeName(Buttons)
                Exit Function
        End Select
    End If
    
    ValidateInputs = True
End Function

'=======================================================
' INPUT PARSING FUNCTIONS
'=======================================================

'=======================================================
' Sub: ParseMessages
' Purpose: Convert messages input to internal array and create labels
'
' Description:
'   Sets mLabelCount and fills mMessagesArray; for an array input it
'   creates the extra lb# and lbInlineLink# labels. Then strips the
'   <img>, <a href> and <hidden> markup out of each line into
'   mImagesArray, mInlineLinksArray / mInlineLinksTextArray and
'   mHiddensArray.
'
' Parameters:
'   Msgs - String or array of strings. Required.
'
' Usage:
'   ParseMessages Msgs
'=======================================================
Private Sub ParseMessages(ByVal Msgs As Variant)
    Dim i As Long, j As Long, k As Long, l As Long
    Const LinkOpenTag As String = "<a href="""
    Const LinkURLCloseTag As String = """>"
    Const LinkCloseTag As String = "</a>"
    Const ImgOpenTag As String = "<img>"
    Const ImgCloseTag As String = "</img>"
    Const HiddenOpenTag As String = "<hidden "
    Const HiddenTextCloseTag As String = ">"
    Const HiddenCloseTag As String = "</hidden>"
    
    Select Case TypeName(Msgs)
        Case "Variant()", "String()"
            ' Multiple messages - calculate count and create labels
            mLabelCount = UBound(Msgs) - LBound(Msgs)
            CreateDynamicLabels mLabelCount
            CreateDynamicLabels mLabelCount, True
        
            ' Populate messages array
            ReDim mMessagesArray(0 To mLabelCount) As String
            For i = LBound(Msgs) To UBound(Msgs)
                If IsMissing(Msgs(i)) Then
                    mMessagesArray(i - LBound(Msgs)) = ""
                Else
                    mMessagesArray(i - LBound(Msgs)) = CStr(Msgs(i))
                End If
            Next i
        
        Case "String"
            ' Single message
            mLabelCount = 0
            ReDim mMessagesArray(0 To 0) As String
            mMessagesArray(0) = Msgs
        
        Case Else
            ' Attempt to convert to string
            mLabelCount = 0
            ReDim mMessagesArray(0 To 0) As String
            On Error Resume Next
            mMessagesArray(0) = CStr(Msgs)
            On Error GoTo 0
    End Select
    For i = LBound(mMessagesArray) To UBound(mMessagesArray)
        'Images
        j = InStr(mMessagesArray(i), ImgCloseTag)
        If j Then
            ReDim Preserve mImagesArray(0 To UBound(mMessagesArray)) As String
            k = InStr(mMessagesArray(i), ImgOpenTag)
            mImagesArray(i) = Mid$(mMessagesArray(i), k + Len(ImgOpenTag), j - k - Len(ImgOpenTag))
            mMessagesArray(i) = Left$(mMessagesArray(i), k - 1) & Mid$(mMessagesArray(i), j + Len(ImgCloseTag))
        End If
        
        'Inline Links
        j = InStr(mMessagesArray(i), LinkOpenTag)
        If j Then
            ReDim Preserve mInlineLinksArray(0 To UBound(mMessagesArray)) As String
            ReDim Preserve mInlineLinksTextArray(0 To UBound(mMessagesArray)) As String
            k = InStr(mMessagesArray(i), LinkURLCloseTag)
            l = InStr(mMessagesArray(i), LinkCloseTag)
            If l = 0 Then l = Len(mMessagesArray(i))
            mInlineLinksArray(i) = Mid$(mMessagesArray(i), j + Len(LinkOpenTag), k - (j + Len(LinkOpenTag)))
            
            mInlineLinksTextArray(i) = Mid$(mMessagesArray(i), k + Len(LinkURLCloseTag), l - (k + Len(LinkURLCloseTag)))
            
            mMessagesArray(i) = Left$(mMessagesArray(i), j - 1) & Mid$(mMessagesArray(i), l + Len(LinkCloseTag))
        End If
        
        'Hiddens
        j = InStr(mMessagesArray(i), HiddenOpenTag)
        If j Then
            ReDim Preserve mHiddensArray(0 To UBound(mMessagesArray)) As String
            k = InStr(mMessagesArray(i), HiddenTextCloseTag)
            l = InStr(mMessagesArray(i), HiddenCloseTag)
            If l = 0 Then l = Len(mMessagesArray(i))
            mHiddensArray(i) = Mid$(mMessagesArray(i), j + Len(HiddenOpenTag), k - (j + Len(HiddenOpenTag)))
            
            mMessagesArray(i) = Mid$(mMessagesArray(i), k + Len(HiddenTextCloseTag), l - (k + Len(HiddenTextCloseTag)))
        End If
        
    Next
End Sub

'=======================================================
' Sub: ParseImages
' Purpose: Convert images input to internal array
'
' Description:
'   Populates mImagesArray; leaves an empty (-1 To -1) array when
'   nothing was given and ParseMessages found no <img> tag.
'
' Parameters:
'   Images - String or array of image identifiers; may be Missing.
'            Required (pass the Optional argument through).
'
' Usage:
'   ParseImages Images
'=======================================================
Private Sub ParseImages(ByVal Images As Variant)
    Dim i As Long
    
    ' Default to empty array
    If Not IsArrayAllocated(mImagesArray) Then
        ReDim mImagesArray(-1 To -1) As String
    End If
    If IsMissing(Images) Then Exit Sub
    
    Select Case TypeName(Images)
        Case "Variant()", "String()"
            ReDim mImagesArray(0 To mLabelCount) As String
            For i = LBound(Images) To UBound(Images)
                If IsMissing(Images(i)) Then
                    mImagesArray(i - LBound(Images)) = ""
                Else
                    mImagesArray(i - LBound(Images)) = CStr(Images(i))
                End If
            Next i
            
        Case "String"
            ReDim mImagesArray(0 To 0) As String
            mImagesArray(0) = Images
    End Select
End Sub

'=======================================================
' Sub: ParseLinks
' Purpose: Convert links input to internal array
'
' Description:
'   Populates mLinksArray, one URL per message line.
'
' Parameters:
'   Links - String or array of URLs; may be Missing. Required (pass
'           the Optional argument through).
'
' Usage:
'   ParseLinks Links
'=======================================================
Private Sub ParseLinks(ByVal Links As Variant)
    Dim i As Long
    
    ' Initialize array
    If Not IsArrayAllocated(mLinksArray) Then
        ReDim mLinksArray(0 To mLabelCount) As String
    End If
    
    If IsMissing(Links) Then Exit Sub
    
    Select Case TypeName(Links)
        Case "Variant()", "String()"
            For i = LBound(Links) To UBound(Links)
                If Not IsMissing(Links(i)) Then
                    mLinksArray(i - LBound(Links)) = CStr(Links(i))
                End If
            Next i
            
        Case "String"
            mLinksArray(0) = Links
    End Select
End Sub

'=======================================================
' Sub: AddCheckbox
' Purpose: Add the "don't show again" checkbox to the form
'
' Description:
'   Creates the ckNeverAgain CheckBox. PlaceCheckbox moves it under
'   the buttons once they are placed; ClickedButton reads it. An "&"
'   in the caption makes that letter tick it (ShortcutKey); without
'   one, AssignShortcuts gives it a letter after the buttons. Keys
'   typed while it has the focus
'   go to ShortcutKey as well (mCheckbox_KeyPress / _KeyDown).
'
' Parameters:
'   CheckboxCaption - caption for the checkbox. Required.
'
' Usage:
'   AddCheckbox "Don't show again"
'=======================================================
Private Sub AddCheckbox(CheckboxCaption As String)
    Dim Ctrl As Control
    Set Ctrl = Controls.Add("Forms.Checkbox.1", "ckNeverAgain", True)
    Set mCheckbox = Ctrl
                    
    With Ctrl
        .Left = 5
        .Height = 20
        .Width = Me.InsideWidth - .Left
        .Top = Me.InsideHeight - 5 - .Height
        .Font.Size = BUTTON_FONT_SIZE
        .WordWrap = True
                        
        ' Enable auto-size to measure caption width
        .AutoSize = True
        .Caption = StripShortcut(CheckboxCaption, mCheckboxShortcut)
        .Accelerator = mCheckboxShortcut
        .AutoSize = False
    End With
    mCheckboxShortcut = UCase$(mCheckboxShortcut)
'    Me.Show False
End Sub
'=======================================================
' Sub: ParseButtons
' Purpose: Convert buttons input and create button controls
'
' Description:
'   Creates one dynamic button per caption and sets mButtonCount; a
'   caption containing "Show again" becomes the checkbox instead.
'   Anything that is not a String or array gives a single OK button.
'
' Parameters:
'   Buttons - String or array of button captions. Required.
'
' Usage:
'   ParseButtons Buttons
'=======================================================
Private Sub ParseButtons(ByVal Buttons As Variant)
    Dim i As Long
    
    mButtonCount = 0
    
    Select Case TypeName(Buttons)
        Case "Variant()", "String()"
            For i = LBound(Buttons) To UBound(Buttons)
                If InStr(Replace(Buttons(i), "&", vbNullString), "Show again") Then
                    AddCheckbox CStr(Buttons(i))
                Else
                    mButtonCount = mButtonCount + 1
                    AddButton CStr(Buttons(i)), mButtonCount
                End If
            Next i
            
        Case "String"
            mButtonCount = 1
            AddButton CStr(Buttons), 1
            
        Case Else
            ' Default to OK button
            mButtonCount = 1
            AddButton "OK", 1
    End Select
End Sub

'=======================================================
' Sub: ParseColors
' Purpose: Convert color inputs to internal arrays
'
' Description:
'   Sizes mForeColorsArray and mBackColorsArray to the label count
'   and fills them, background first.
'
' Parameters:
'   Clrs     - foreground color(s); may be Missing. Required (pass
'              the Optional argument through).
'   BackClrs - background color(s); may be Missing. Required (pass
'              the Optional argument through).
'
' Usage:
'   ParseColors Clrs, BackClrs
'=======================================================
Private Sub ParseColors(ByVal Clrs As Variant, ByVal BackClrs As Variant)
    Dim i As Long
    
    ' Initialize arrays
    ReDim mForeColorsArray(0 To mLabelCount) As Variant
    ReDim mBackColorsArray(0 To mLabelCount) As Variant
    
    ' Parse background colors
    ParseBackgroundColors BackClrs
    
    ' Parse foreground colors (depends on background for defaults)
    ParseForegroundColors Clrs
End Sub

'=======================================================
' Sub: ParseBackgroundColors
' Purpose: Parse background color input and populate array
'
' Description:
'   A single value applies to every label; an array fills label by
'   label and pads with DEFAULT_BACK_COLOR (system button face).
'
' Parameters:
'   BackClrs - background color(s); may be Missing. Required (pass
'              the Optional argument through).
'
' Usage:
'   ParseBackgroundColors BackClrs
'=======================================================
Private Sub ParseBackgroundColors(ByVal BackClrs As Variant)
    Dim i As Long
    
    If IsMissing(BackClrs) Then
        ' Default All to system button face
        For i = 0 To mLabelCount
            mBackColorsArray(i) = DEFAULT_BACK_COLOR
        Next i
    Else
        Select Case TypeName(BackClrs)
            Case "Variant()", "String()", "Long()"
                ' Array of colors
                For i = LBound(BackClrs) To UBound(BackClrs)
                    If i - LBound(BackClrs) <= mLabelCount Then
                        mBackColorsArray(i - LBound(BackClrs)) = BackClrs(i)
                    End If
                Next i
                ' Fill remaining with default
                For i = UBound(BackClrs) - LBound(BackClrs) + 1 To mLabelCount
                    mBackColorsArray(i) = DEFAULT_BACK_COLOR
                Next i
                
            Case "String", "Long"
                ' Single color for All
                For i = 0 To mLabelCount
                    mBackColorsArray(i) = BackClrs
                Next i
        End Select
    End If
End Sub

'=======================================================
' Sub: ParseForegroundColors
' Purpose: Parse foreground color input and populate array
'
' Description:
'   A single value applies to every label; an array fills label by
'   label. The calculated defaults (CalculateDefaultForeColor) are
'   commented out, so labels with no color given keep Empty.
'
' Parameters:
'   Clrs - foreground color(s); may be Missing. Required (pass the
'          Optional argument through).
'
' Usage:
'   ParseForegroundColors Clrs
'=======================================================
Private Sub ParseForegroundColors(ByVal Clrs As Variant)
    Dim i As Long
    
    If IsMissing(Clrs) Then
'        ' Calculate default colors based on background
'        For i = 0 To mLabelCount
'            mForeColorsArray(i) = CalculateDefaultForeColor(i)
'        Next i
    Else
        Select Case TypeName(Clrs)
            Case "Variant()", "String()", "Long()"
                ' Array of colors
                For i = LBound(Clrs) To UBound(Clrs)
                    If i - LBound(Clrs) <= mLabelCount Then
                        mForeColorsArray(i - LBound(Clrs)) = Clrs(i)
                    End If
                Next i
'                ' Fill remaining with calculated defaults
'                For i = UBound(Clrs) - LBound(Clrs) + 1 To mLabelCount
'                    mForeColorsArray(i) = CalculateDefaultForeColor(i)
'                Next i
                
            Case "String", "Long"
                ' Single color for All
                For i = 0 To mLabelCount
                    mForeColorsArray(i) = Clrs
                Next i
        End Select
    End If
End Sub

''-------------------------------------------------------
'' CalculateDefaultForeColor
'' Purpose: Calculate default foreground color for a label index
''
'' Parameters:
''   labelIndex - Index of the label (0-based)
''
'' Returns:
''   Long - Color value for foreground
''
'' Notes:
''   - Returns white (16777215) for dark backgrounds
''   - Returns red for index 1 (emphasis)
''   - Returns dark red (8388608) for index 3
''   - Returns black (0) for other indices
''-------------------------------------------------------
'Private Function CalculateDefaultForeColor(ByVal labelIndex As Long) As Long
'    Dim isDark As Boolean
'
'    ' Check if background is dark
'    isDark = FullColor(mBackColorsArray(labelIndex)).TooDark
'
'    If isDark Then
'        ' Light text on dark background
'        CalculateDefaultForeColor = 16777215 ' White
'    Else
'        ' Dark text on light background with emphasis colors
'        Select Case labelIndex
'            Case 1
'                CalculateDefaultForeColor = vbRed
'            Case 3
'                CalculateDefaultForeColor = 8388608 ' Dark red
'            Case Else
'                CalculateDefaultForeColor = 0 ' Black
'        End Select
'    End If
'End Function

'=======================================================
' UI SETUP FUNCTIONS
'=======================================================

'=======================================================
' Sub: SetupFormTitle
' Purpose: Set the form's caption/title
'
' Parameters:
'   Title - title text to display; "" gives the application's name.
'           Required.
'
' Usage:
'   SetupFormTitle "Confirm Action"
'=======================================================
Private Sub SetupFormTitle(ByVal Title As String)
    If Len(Title) = 0 Then Title = Application.Name
    Me.Caption = Title
End Sub

'=======================================================
' Sub: SetupIcon
' Purpose: Show MsgType's icon at the top left of the box
'
' Description:
'   A built-in style shows its own picture control (imgSuccess, ...);
'   any other style is loaded as an SVG into imgTop (LoadSvgIcon). A
'   Critical box beeps. With no icon shown and no line icon asked for,
'   the lines move to the left margin (AdjustLabelsForNoIcon). An
'   error is logged and leaves the box without its icon.
'
' Parameters:
'   MsgType - NewMsgBoxStyle value. Required.
'
' Usage:
'   SetupIcon MsgType
'=======================================================
Private Sub SetupIcon(ByVal MsgType As NewMsgBoxStyle)
    Dim IconCtrl As Control
    Dim IconKey As String

    On Error GoTo ErrorHandler
    IconKey = IconName(MsgType)
    If Len(IconKey) > 0 Then
        Set IconCtrl = BuiltInIcon(IconKey)
        If IconCtrl Is Nothing Then
            Set IconCtrl = LoadSvgIcon(IconKey, "imgTop")
        End If
    End If
    If Not IconCtrl Is Nothing Then
        IconCtrl.Visible = True
        If MsgType = CriticalIcon Then Beep
    ElseIf Not HasLineIcons() Then
        AdjustLabelsForNoIcon
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "SetupIcon", "Error " & Err.Number & ": " & _
        Err.Description & " (icon """ & IconKey & """)"
End Sub

'=======================================================
' Function: HasLineIcons
' Purpose: Whether any line asks for an icon
'
' Returns:
'   Boolean - True when mImagesArray holds a non-empty name
'
' Usage:
'   If Not HasLineIcons() Then AdjustLabelsForNoIcon
'=======================================================
Private Function HasLineIcons() As Boolean
    Dim i As Long

    If Not IsArrayAllocated(mImagesArray) Then Exit Function
    For i = LBound(mImagesArray) To UBound(mImagesArray)
        If i >= 0 Then
            If Len(mImagesArray(i)) > 0 Then
                HasLineIcons = True
                Exit Function
            End If
        End If
    Next i
End Function

'=======================================================
' Sub: AdjustLabelsForNoIcon
' Purpose: Shift all labels to the left margin when no icon is shown
'
' Description:
'   Called by SetupIcon for a box with no icon at all.
'
' Usage:
'   AdjustLabelsForNoIcon
'=======================================================
Private Sub AdjustLabelsForNoIcon()
    Dim i As Long
    
    On Error Resume Next
    For i = 1 To mLabelCount + 1
        Controls("lb" & i).Left = LABEL_LEFT_MARGIN
    Next i
    On Error GoTo 0
End Sub

'=======================================================
' Sub: SetupLabels
' Purpose: Configure all message labels with text, colors, and links
'
' Description:
'   For each lb#: sets the caption, adds its icon (AddLineIcon),
'   applies leading-space indent to both, sizes the label, applies
'   link, colors, hidden tooltip and inline link,
'   and hooks lb# and lbInlineLink# to ButtonsEvents sinks. Runs
'   under On Error Resume Next.
'
' Usage:
'   SetupLabels
'=======================================================
Private Sub SetupLabels()
    Dim i As Long
    Dim LabelCtrl As MSForms.label
    Dim MsgText As String
    Dim FailCount As Long
    Dim FirstError As String
    
    On Error Resume Next
    
    ' Resize event array
    ReDim LabelsEventArray(1 To (mLabelCount + 1) * 2)
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, "SetupLabels", "Error " & Err.Number & ": " & _
            Err.Description & " sizing the label events"
        Err.Clear
    End If
    
    For i = 1 To mLabelCount + 1
        Set LabelCtrl = Controls("lb" & i)
        MsgText = mMessagesArray(i - 1)
        
        ' Set caption
        LabelCtrl.Caption = MsgText
        'Me.Show False
        ' The line's icon (imgLine#), indented with its line
        ApplyLeadingSpaceIndent LabelCtrl, AddLineIcon(i)
        
        ' Configure auto-size for proper height calculation
        LabelCtrl.AutoSize = False
        LabelCtrl.Width = Me.InsideWidth - LabelCtrl.Left - LABEL_RIGHT_MARGIN
        LabelCtrl.AutoSize = True
        
        ' Setup hyperlink if link provided
        If Len(mLinksArray(i - 1)) > 0 Then
            ConfigureLabelAsLink LabelCtrl, mLinksArray(i - 1)
        End If
        
        ' Apply colors
        LabelCtrl.BackColor = mBackColorsArray(i - 1)
        LabelCtrl.ForeColor = mForeColorsArray(i - 1)
        
        ' Setup hidden text if provided
        If IsArrayAllocated(mHiddensArray) Then
            If Len(mHiddensArray(i - 1)) > 0 Then
                ConfigureLabelAsHidden LabelCtrl, mHiddensArray(i - 1)
            End If
        End If
        ' Setup hyperlink if inline link provided
        If IsArrayAllocated(mInlineLinksArray) Then
            If Len(mInlineLinksArray(i - 1)) > 0 Then
                ConfigureLabelAsLink Controls("lbInlineLink" & i), mInlineLinksArray(i - 1), mInlineLinksTextArray(i - 1)
            End If
        End If
        ' Connect to event handler
        Set LabelsEventArray(i).Lb = LabelCtrl
        Set LabelsEventArray(i).Parent = Me
        
        Set LabelsEventArray(mLabelCount + i + 1).Lb = Controls("lbInlineLink" & i)
        Set LabelsEventArray(mLabelCount + i + 1).Parent = Me
        
        ' A line that failed shows blank, unlinked or without its tooltip
        If Err.Number <> 0 Then
            FailCount = FailCount + 1
            If Len(FirstError) = 0 Then FirstError = "line " & i & ": error " & _
                Err.Number & ": " & Err.Description
            Err.Clear
        End If
    Next i
    
    On Error GoTo 0
    If FailCount > 0 Then
        LogIt LOG_WARNING, "SetupLabels", FailCount & " of " & mLabelCount + 1 & _
            " message line(s) not fully set up; first " & FirstError
    End If
End Sub

'=======================================================
' Sub: ApplyLeadingSpaceIndent
' Purpose: Process leading spaces in a label's caption as indentation
'
' Description:
'   Each leading space is removed from the caption and moves the
'   label LABEL_INDENT_STEP points right.
'
' Parameters:
'   LabelCtrl - label control to indent. Required.
'   ImageCtrl - image control to move along with the label.
'               Default: Nothing (no image moved).
'
' Usage:
'   ApplyLeadingSpaceIndent LabelCtrl, Nothing
'=======================================================
Private Sub ApplyLeadingSpaceIndent(ByRef LabelCtrl As MSForms.label, _
    Optional ByRef ImageCtrl As Control)
    With LabelCtrl
        Do While Left$(.Caption, 1) = " "
            .Left = .Left + LABEL_INDENT_STEP
            .Caption = Mid$(.Caption, 2)
            If Not ImageCtrl Is Nothing Then ImageCtrl.Left = ImageCtrl.Left + LABEL_INDENT_STEP
        Loop
    End With
End Sub

'=======================================================
' Sub: ConfigureLabelAsLink
' Purpose: Configure a label to appear and act as a hyperlink
'
' Description:
'   Stores the URL in Tag (read by ClickedLabel), underlines the
'   text and colors it blue.
'
' Parameters:
'   LabelCtrl - label control to configure. Required.
'   LinkUrl   - URL to open when clicked. Required.
'   LinkText  - caption to show instead of the current one.
'               Default: "" (caption unchanged).
'
' Usage:
'   ConfigureLabelAsLink Controls("lb1"), "https://example.com", "Help"
'=======================================================
Private Sub ConfigureLabelAsLink(ByRef LabelCtrl As MSForms.label, _
    ByVal LinkUrl As String, _
    Optional ByVal LinkText As String)
    LabelCtrl.Tag = LinkUrl
    LabelCtrl.Font.Underline = True
    LabelCtrl.ForeColor = vbBlue
    LabelCtrl.MousePointer = fmMousePointerCustom
    If Len(LinkText) Then
        LabelCtrl.Caption = LinkText
    End If
End Sub
'=======================================================
' Sub: ConfigureLabelAsHidden
' Purpose: Show a label's hidden text as a tooltip
'
' Description:
'   Puts the text in ControlTipText, greys the caption and sets the
'   help mouse pointer.
'
' Parameters:
'   LabelCtrl  - label control to configure. Required.
'   HiddenText - tooltip text. Required.
'
' Usage:
'   ConfigureLabelAsHidden LabelCtrl, mHiddensArray(i - 1)
'=======================================================
Private Sub ConfigureLabelAsHidden(ByRef LabelCtrl As MSForms.label, _
    ByVal HiddenText As String)
    LabelCtrl.ControlTipText = HiddenText
    '    LabelCtrl.Font.Underline = True
    LabelCtrl.ForeColor = &H8000000C
    LabelCtrl.MousePointer = fmMousePointerHelp
End Sub

'=======================================================
' Sub: CreateDynamicLabels
' Purpose: Create additional label controls for multiple messages
'
' Description:
'   Creates lb2..lb(Count+1), or lbInlineLink2.. (hidden) when
'   AsInlineLink is True, copying position and font from Lb1.
'
' Parameters:
'   Count        - number of additional labels to create (beyond
'                  Lb1). Required.
'   AsInlineLink - True to create the inline link labels.
'                  Default: False.
'
' Usage:
'   CreateDynamicLabels mLabelCount
'   CreateDynamicLabels mLabelCount, True
'=======================================================
Private Sub CreateDynamicLabels(ByVal Count As Long, Optional ByVal AsInlineLink As Boolean = False)
    Dim i As Long
    Dim NewLabel As MSForms.label
    Dim TemplateLabel As MSForms.label
    
    If Count < 1 Then Exit Sub
    
    Set TemplateLabel = Lb1
    
    For i = 1 To Count
        If AsInlineLink Then
            Set NewLabel = Controls.Add("Forms.Label.1", "lbInlineLink" & i + 1, True)
        Else
            Set NewLabel = Controls.Add("Forms.Label.1", "lb" & i + 1, True)
        End If
        With NewLabel
            .BackStyle = fmBackStyleTransparent
            .Left = TemplateLabel.Left
            .Font.Name = TemplateLabel.Font.Name
            .Font.Size = TemplateLabel.Font.Size
            .WordWrap = True
            .Visible = Not AsInlineLink
            If i = 1 Then
                .Top = TemplateLabel.Top + 5
            Else
                .Top = Controls("lb" & i).Top + 5
            End If
        End With
    Next i
End Sub

'=======================================================
' BUTTON MANAGEMENT
'=======================================================

'=======================================================
' Sub: AddButton
' Purpose: Create a dynamic command button
'
' Description:
'   Creates btn<index> with its caption and hooks it to a
'   ButtonsEvents sink. ChooseDefaultAndCancel picks the default and
'   cancel buttons afterwards, and SizeButtons sizes them.
'
' Parameters:
'   ButtonCaption - text to display on the button. Required.
'   ButtonIndex   - 1-based index; the control is named btn<index>.
'                   Required.
'
' Usage:
'   AddButton "OK", 1
'=======================================================
Private Sub AddButton(ByVal ButtonCaption As String, ByVal ButtonIndex As Long)
    Dim BtnCtrl As MSForms.CommandButton

    ' Resize event array
    ReDim Preserve ButtonsEventArray(1 To ButtonIndex)

    ' Create button control
    Set BtnCtrl = Controls.Add("Forms.CommandButton.1", BUTTON_PREFIX & ButtonIndex, True)

    With BtnCtrl
        .Top = DEFAULT_BTN_TOP
        .Height = DEFAULT_BTN_HEIGHT
        .Width = DEFAULT_BTN_WIDTH
        .Font.Size = BUTTON_FONT_SIZE
        .WordWrap = True
        .Caption = ButtonCaption
    End With

    ' Connect to event handler
    Set ButtonsEventArray(ButtonIndex).Btn = BtnCtrl
    Set ButtonsEventArray(ButtonIndex).Parent = Me
    ButtonsEventArray(ButtonIndex).ForwardKeys = True
End Sub

'=======================================================
' Sub: AssignShortcuts
' Purpose: Give each button, and the checkbox, its shortcut letter
'
' Description:
'   1. Every caption loses its "&" (StripShortcut); the letter after
'      it is kept, unless an earlier button (or the checkbox) already
'      has it: that is logged as an Error and the button is given a
'      letter in step 3 instead.
'   2. The captions Windows' own message box gives letters get the
'      same ones: Yes Y, No N, Abort A, Retry R, Ignore I, Try Again T,
'      Continue C. OK and Cancel get none, as in Windows - Enter and
'      Escape press them.
'   3. Any other caption takes its first free letter (FreeShortcut).
'   4. The ckNeverAgain checkbox, when there is one and its caption
'      has no "&", takes its first free letter last, so the buttons
'      keep theirs.
'   Each letter goes in the control's Accelerator (underlined), and in
'   mShortcuts / mCheckboxShortcut for ShortcutKey.
'
' Usage:
'   AssignShortcuts                   ' after ParseButtons
'=======================================================
Private Sub AssignShortcuts()
    Dim Btn As MSForms.CommandButton
    Dim Done() As Boolean
    Dim Asked() As String
    Dim Taken As String
    Dim Letter As String
    Dim i As Long

    On Error GoTo ErrorHandler
    Taken = mCheckboxShortcut
    If mButtonCount = 0 Then GoTo CheckboxLetter

    ReDim mShortcuts(1 To mButtonCount)
    ReDim Done(1 To mButtonCount)
    ReDim Asked(1 To mButtonCount)

    ' 1. the letters the caller wrote
    For i = 1 To mButtonCount
        Set Btn = Controls(BUTTON_PREFIX & i)
        Btn.Caption = StripShortcut(Btn.Caption, Letter)
        If Len(Letter) Then
            If InStr(1, Taken, UCase$(Letter), vbBinaryCompare) = 0 Then
                mShortcuts(i) = UCase$(Letter)
                Taken = Taken & mShortcuts(i)
                Done(i) = True
            Else
                Asked(i) = Letter
            End If
        End If
    Next i

    ' 2. Windows' letters for the captions it knows
    For i = 1 To mButtonCount
        If Not Done(i) And Len(Asked(i)) = 0 Then
            Letter = KnownShortcut(Controls(BUTTON_PREFIX & i).Caption)
            If Letter = "-" Then
                Done(i) = True                       ' OK, Cancel: none
            ElseIf Len(Letter) Then
                If InStr(1, Taken, Letter, vbBinaryCompare) = 0 Then
                    mShortcuts(i) = Letter
                    Taken = Taken & Letter
                    Done(i) = True
                End If
            End If
        End If
    Next i

    ' 3. the first free letter of the rest
    For i = 1 To mButtonCount
        If Not Done(i) Then
            mShortcuts(i) = FreeShortcut(Controls(BUTTON_PREFIX & i).Caption, Taken)
            Taken = Taken & mShortcuts(i)
            If Len(Asked(i)) Then
                LogIt LOG_ERROR, "AssignShortcuts", "Button " & i & " """ & _
                    Controls(BUTTON_PREFIX & i).Caption & """ asks for &" & Asked(i) & _
                    ", which an earlier button already has; it gets " & _
                    IIf(Len(mShortcuts(i)) = 0, "none", "&" & mShortcuts(i)) & " instead"
            End If
        End If
    Next i

    For i = 1 To mButtonCount
        Controls(BUTTON_PREFIX & i).Accelerator = mShortcuts(i)
    Next i

CheckboxLetter:
    ' 4. the checkbox, after every button
    If Not mCheckbox Is Nothing And Len(mCheckboxShortcut) = 0 Then
        mCheckboxShortcut = FreeShortcut(mCheckbox.Caption, Taken)
        mCheckbox.Accelerator = mCheckboxShortcut
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "AssignShortcuts", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: StripShortcut
' Purpose: A caption without its "&" markers, and the letter marked
'
' Description:
'   "&x" marks x as the shortcut (the first one counts) and shows x;
'   "&&" shows one "&"; an "&" at the very end stays as it is.
'
' Parameters:
'   Caption - the caption as the caller wrote it. Required.
'   Letter  - out: the marked character, "" when none. Required.
'
' Returns:
'   String - the caption to show
'
' Usage:
'   Btn.Caption = StripShortcut("&Yes", Letter)   ' "Yes", Letter "Y"
'=======================================================
Private Function StripShortcut(ByVal Caption As String, ByRef Letter As String) As String
    Dim Out As String
    Dim Ch As String
    Dim i As Long

    Letter = vbNullString
    i = 1
    Do While i <= Len(Caption)
        Ch = Mid$(Caption, i, 1)
        If Ch = "&" And i < Len(Caption) Then
            i = i + 1
            Ch = Mid$(Caption, i, 1)
            If Ch <> "&" And Len(Letter) = 0 And Ch <> " " Then Letter = Ch
        End If
        Out = Out & Ch
        i = i + 1
    Loop
    StripShortcut = Out
End Function

'=======================================================
' Function: KnownShortcut
' Purpose: The letter Windows' message box gives a caption
'
' Parameters:
'   Caption - the caption, without "&". Required.
'
' Returns:
'   String - the upper-case letter; "-" for OK and Cancel (no letter,
'            as in Windows); "" for a caption Windows has no letter for
'
' Usage:
'   Letter = KnownShortcut("Retry")   ' "R"
'=======================================================
Private Function KnownShortcut(ByVal Caption As String) As String
    Select Case Trim$(Caption)          ' Option Compare Text: any case
    Case "Yes": KnownShortcut = "Y"
    Case "No": KnownShortcut = "N"
    Case "Abort": KnownShortcut = "A"
    Case "Retry": KnownShortcut = "R"
    Case "Ignore": KnownShortcut = "I"
    Case "Try Again": KnownShortcut = "T"
    Case "Continue": KnownShortcut = "C"
    Case "OK", "Cancel": KnownShortcut = "-"
    End Select
End Function

'=======================================================
' Function: FreeShortcut
' Purpose: A caption's first letter no other button has yet
'
' Description:
'   Tries, in order: the first letter of each word, then the other
'   consonants, then the vowels (A, E, I, O, U), left to right. Only
'   letters count (digits and signs are skipped). The match ignores
'   case.
'
' Parameters:
'   Caption - the caption, without "&". Required.
'   Taken   - the letters already in use, upper case. Required.
'
' Returns:
'   String - the upper-case letter, or "" when none is free
'
' Usage:
'   Letter = FreeShortcut("Keep both", "K")   ' "B"
'=======================================================
Private Function FreeShortcut(ByVal Caption As String, ByVal Taken As String) As String
    Dim Pass As Long
    Dim Ch As String
    Dim Prev As String
    Dim Wanted As Boolean
    Dim i As Long

    For Pass = 1 To 3
        Prev = " "
        For i = 1 To Len(Caption)
            Ch = UCase$(Mid$(Caption, i, 1))
            ' a letter: binary, as Option Compare Text makes "S" = "s"
            If StrComp(Ch, LCase$(Ch), vbBinaryCompare) <> 0 Then
                Select Case Pass
                Case 1: Wanted = (InStr(" -/(", Prev) > 0)   ' starts a word
                Case 2: Wanted = (InStr("AEIOU", Ch) = 0)    ' a consonant
                Case Else: Wanted = True                     ' a vowel
                End Select
                If Wanted And InStr(1, Taken, Ch, vbBinaryCompare) = 0 Then
                    FreeShortcut = Ch
                    Exit Function
                End If
            End If
            Prev = Mid$(Caption, i, 1)
        Next i
    Next Pass
End Function

'=======================================================
' Sub: ChooseDefaultAndCancel
' Purpose: Pick the default and cancel buttons and mark them
'
' Description:
'   Default: DefaultButton, else the first captioned "OK", else the
'   first button. It gets Default (Enter) and the first place in the
'   tab order, so it has the focus when the form
'   opens (UserForm_Activate). Cancel: CancelButton, else the first
'   captioned Cancel, then Close, then No; it gets Cancel (Escape).
'   With no cancel button, AddEscapeButton adds the hidden btnEscape.
'   An index outside 1..button count is logged as a Warning and the
'   automatic choice used instead.
'
' Parameters:
'   DefaultButton - 1-based index, or 0 for the automatic choice.
'                   Required.
'   CancelButton  - 1-based index, or 0 for the automatic choice.
'                   Required.
'
' Usage:
'   ChooseDefaultAndCancel DefaultButton, CancelButton
'=======================================================
Private Sub ChooseDefaultAndCancel(ByVal DefaultButton As Long, ByVal CancelButton As Long)
    Dim Btn As MSForms.CommandButton
    Dim i As Long

    On Error GoTo ErrorHandler

    mDefaultIndex = 0
    mCancelIndex = 0
    If DefaultButton < 0 Or DefaultButton > mButtonCount Then
        LogIt LOG_WARNING, "ChooseDefaultAndCancel", "DefaultButton " & DefaultButton & _
            " is not one of the " & mButtonCount & " buttons; using the automatic choice"
        DefaultButton = 0
    End If
    If CancelButton < 0 Or CancelButton > mButtonCount Then
        LogIt LOG_WARNING, "ChooseDefaultAndCancel", "CancelButton " & CancelButton & _
            " is not one of the " & mButtonCount & " buttons; using the automatic choice"
        CancelButton = 0
    End If

    If mButtonCount > 0 Then
        mDefaultIndex = DefaultButton
        If mDefaultIndex = 0 Then mDefaultIndex = ButtonIndexOf(Array("OK"))
        If mDefaultIndex = 0 Then mDefaultIndex = 1
        mCancelIndex = CancelButton
        If mCancelIndex = 0 Then mCancelIndex = ButtonIndexOf(Array("Cancel", "Close", "No"))

        For i = 1 To mButtonCount
            Set Btn = Controls(BUTTON_PREFIX & i)
            Btn.Default = (i = mDefaultIndex)
            Btn.Cancel = (i = mCancelIndex)
        Next i
        Controls(BUTTON_PREFIX & mDefaultIndex).TabIndex = 0
    End If

    If mCancelIndex = 0 Then AddEscapeButton
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "ChooseDefaultAndCancel", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: ButtonIndexOf
' Purpose: Find the first button carrying one of some captions
'
' Description:
'   Tries the captions in the order given, so the first caption found
'   on any button wins. The match ignores case.
'
' Parameters:
'   Captions - array of captions to look for, most wanted first.
'              Required.
'
' Returns:
'   Long - 1-based index of the button, or 0 when none carries one
'
' Usage:
'   mCancelIndex = ButtonIndexOf(Array("Cancel", "Close", "No"))
'=======================================================
Private Function ButtonIndexOf(ByVal Captions As Variant) As Long
    Dim c As Long
    Dim i As Long

    For c = LBound(Captions) To UBound(Captions)
        For i = 1 To mButtonCount
            If StrComp(Controls(BUTTON_PREFIX & i).Caption, Captions(c), vbTextCompare) = 0 Then
                ButtonIndexOf = i
                Exit Function
            End If
        Next i
    Next c
End Function

'=======================================================
' Sub: AddEscapeButton
' Purpose: Add btnEscape, so Escape closes a box with no cancel button
'
' Description:
'   A form's Escape goes to its Cancel button, and Escape reaches the
'   form's own KeyDown only when no control has the focus - which a
'   button always does here. So when no real button is the cancel
'   button, btnEscape is: off the left edge, out of the tab order,
'   and handled by mEscapeButton_Click.
'
' Usage:
'   If mCancelIndex = 0 Then AddEscapeButton
'=======================================================
Private Sub AddEscapeButton()
    Set mEscapeButton = Controls.Add("Forms.CommandButton.1", ESCAPE_BUTTON, True)
    With mEscapeButton
        .Caption = vbNullString
        .Cancel = True
        .TabStop = False
        .Width = ESCAPE_BUTTON_SIZE
        .Height = ESCAPE_BUTTON_SIZE
        .Left = -2 * ESCAPE_BUTTON_SIZE
        .Top = 0
    End With
End Sub

'=======================================================
' Sub: SizeButtons
' Purpose: Size every button so its whole caption shows
'
' Description:
'   A button's AutoSize does not wrap, so the captions are measured on
'   a label (lbMeasure) in the button's font. The
'   common width is the widest one-line caption plus BUTTON_PAD_X,
'   at least DEFAULT_BTN_WIDTH and at most MAX_BUTTON_WIDTH. Each
'   button is then as tall as its caption wrapped at that width, plus
'   BUTTON_PAD_Y, and at least DEFAULT_BTN_HEIGHT. ArrangeButtons
'   gives the buttons in a row the height of the tallest.
'
' Usage:
'   SizeButtons                       ' after ChooseDefaultAndCancel
'=======================================================
Private Sub SizeButtons()
    Dim Probe As MSForms.label
    Dim Btn As MSForms.CommandButton
    Dim Needed As Single
    Dim i As Long

    mButtonWidth = DEFAULT_BTN_WIDTH
    If mButtonCount = 0 Then Exit Sub
    On Error GoTo ErrorHandler

    ' Measured off the form, where it cannot be seen
    Set Probe = Controls.Add("Forms.Label.1", MEASURE_LABEL, True)
    Probe.Left = -10 * MAX_BUTTON_WIDTH
    Probe.Top = 0

    For i = 1 To mButtonCount
        Needed = CaptionWidth(Probe, Controls(BUTTON_PREFIX & i)) + BUTTON_PAD_X
        If Needed > mButtonWidth Then mButtonWidth = Needed
    Next i
    If mButtonWidth > MAX_BUTTON_WIDTH Then mButtonWidth = MAX_BUTTON_WIDTH

    For i = 1 To mButtonCount
        Set Btn = Controls(BUTTON_PREFIX & i)
        Btn.Width = mButtonWidth
        Needed = CaptionHeight(Probe, Btn, mButtonWidth - BUTTON_PAD_X) + BUTTON_PAD_Y
        If Needed < DEFAULT_BTN_HEIGHT Then Needed = DEFAULT_BTN_HEIGHT
        Btn.Height = Needed
    Next i

    Controls.Remove MEASURE_LABEL
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "SizeButtons", "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    Controls.Remove MEASURE_LABEL
End Sub

'=======================================================
' Sub: CopyButtonText
' Purpose: Give the measuring label a button's caption and font
'
' Parameters:
'   Probe - the measuring label. Required.
'   Btn   - the button to copy from. Required.
'
' Usage:
'   CopyButtonText Probe, Btn
'=======================================================
Private Sub CopyButtonText(ByVal Probe As MSForms.label, ByVal Btn As MSForms.CommandButton)
    With Probe.Font
        .Name = Btn.Font.Name
        .Size = Btn.Font.Size
        .Bold = Btn.Font.Bold
        .Italic = Btn.Font.Italic
    End With
    Probe.Caption = Btn.Caption
End Sub

'=======================================================
' Function: CaptionWidth
' Purpose: Width of a button's caption on one line
'
' Parameters:
'   Probe - the measuring label. Required.
'   Btn   - the button. Required.
'
' Returns:
'   Single - the caption's width in points, unwrapped
'
' Usage:
'   w = CaptionWidth(Probe, Btn)
'=======================================================
Private Function CaptionWidth(ByVal Probe As MSForms.label, ByVal Btn As MSForms.CommandButton) As Single
    CopyButtonText Probe, Btn
    Probe.AutoSize = False
    Probe.WordWrap = False
    Probe.AutoSize = True
    CaptionWidth = Probe.Width
End Function

'=======================================================
' Function: CaptionHeight
' Purpose: Height of a button's caption wrapped at a width
'
' Parameters:
'   Probe     - the measuring label. Required.
'   Btn       - the button. Required.
'   WrapWidth - the width the caption wraps at, in points. Required.
'
' Returns:
'   Single - the wrapped caption's height in points
'
' Usage:
'   h = CaptionHeight(Probe, Btn, mButtonWidth - BUTTON_PAD_X)
'=======================================================
Private Function CaptionHeight(ByVal Probe As MSForms.label, ByVal Btn As MSForms.CommandButton, _
    ByVal WrapWidth As Single) As Single
    CopyButtonText Probe, Btn
    Probe.AutoSize = False
    Probe.WordWrap = True
    Probe.Width = WrapWidth
    Probe.AutoSize = True
    CaptionHeight = Probe.Height
End Function

'=======================================================
' Sub: FitFormWidth
' Purpose: Widen the form so the buttons fit on one row, up to a cap
'
' Description:
'   Runs before the labels are sized, so they take the final width.
'   The form never gets narrower than designed, and its InsideWidth
'   (the width the buttons have) no wider than MAX_FORM_WIDTH; buttons
'   that still do not fit wrap onto more rows (ArrangeButtons).
'
' Usage:
'   FitFormWidth                      ' after SizeButtons
'=======================================================
Private Sub FitFormWidth()
    Dim Chrome As Single
    Dim Needed As Single

    If mButtonCount = 0 Then Exit Sub
    Chrome = Me.Width - Me.InsideWidth
    If Chrome < 0 Then Exit Sub           ' not measurable; leave it alone

    Needed = mButtonCount * mButtonWidth + (mButtonCount + 1) * MIN_BUTTON_SPACING
    If Needed > MAX_FORM_WIDTH Then Needed = MAX_FORM_WIDTH
    If Needed > Me.InsideWidth Then Me.Width = Needed + Chrome
End Sub

'=======================================================
' Sub: ArrangeButtons
' Purpose: Place the buttons in rows, then fit the form around them
'
' Description:
'   As many buttons per row as fit in InsideWidth with
'   MIN_BUTTON_SPACING between them; each row is spaced evenly across
'   the form and is as tall as its tallest button. Then the auto-close
'   label (when the timer is on) and the ckNeverAgain checkbox (if
'   any) go below the last row, the form takes the height of what it
'   shows, at most the screen's (LimitFormHeight), and it is centred
'   again at its final size.
'
' Parameters:
'   ButtonCount - number of buttons to arrange. Required.
'
' Usage:
'   ArrangeButtons mButtonCount
'=======================================================
Private Sub ArrangeButtons(ByVal ButtonCount As Long)
    Dim Btn As MSForms.CommandButton
    Dim Inner As Single
    Dim PerRow As Long
    Dim RowFirst As Long
    Dim RowLast As Long
    Dim RowTop As Single
    Dim RowHeight As Single
    Dim Spacing As Single
    Dim i As Long

    Inner = Me.InsideWidth
    RowTop = mButtonsTopPosition
    mButtonsBottom = RowTop

    If ButtonCount > 0 Then
        PerRow = Int((Inner - MIN_BUTTON_SPACING) / (mButtonWidth + MIN_BUTTON_SPACING))
        If PerRow < 1 Then PerRow = 1
        If PerRow > ButtonCount Then PerRow = ButtonCount

        For RowFirst = 1 To ButtonCount Step PerRow
            RowLast = RowFirst + PerRow - 1
            If RowLast > ButtonCount Then RowLast = ButtonCount

            RowHeight = 0
            For i = RowFirst To RowLast
                If Controls(BUTTON_PREFIX & i).Height > RowHeight Then RowHeight = Controls(BUTTON_PREFIX & i).Height
            Next i

            ' Spread this row's buttons evenly across the form
            Spacing = (Inner - mButtonWidth * (RowLast - RowFirst + 1)) / (RowLast - RowFirst + 2)
            If Spacing < MIN_BUTTON_SPACING Then Spacing = MIN_BUTTON_SPACING
            For i = RowFirst To RowLast
                Set Btn = Controls(BUTTON_PREFIX & i)
                Btn.Width = mButtonWidth
                Btn.Height = RowHeight
                Btn.Left = Spacing + (Spacing + mButtonWidth) * (i - RowFirst)
                Btn.Top = RowTop
            Next i

            mButtonsBottom = RowTop + RowHeight
            RowTop = mButtonsBottom + BUTTON_ROW_SPACING
        Next RowFirst
    End If

    ' Create auto-close label if timer enabled
    If mAutoCloseSeconds <> -1 Then
        CreateAutoCloseLabel
    End If
    PlaceCheckbox

    FitFormToContents
    LimitFormHeight
    FormStyler.CenterUserForm Me
End Sub

'=======================================================
' Sub: PlaceCheckbox
' Purpose: Put the "don't show again" checkbox under everything else
'
' Description:
'   Below the last button row, or below the auto-close label when
'   there is one, against the left edge. Does nothing when there is
'   no ckNeverAgain.
'
' Usage:
'   PlaceCheckbox
'=======================================================
Private Sub PlaceCheckbox()
    Dim Ctrl As Control
    Dim Lowest As Single

    On Error Resume Next
    Set Ctrl = Controls("ckNeverAgain")
    Lowest = Controls("lbAutoClose").Top + Controls("lbAutoClose").Height
    On Error GoTo 0
    If Ctrl Is Nothing Then Exit Sub
    If Lowest < mButtonsBottom Then Lowest = mButtonsBottom

    With Ctrl
        .Left = 5
        .Height = CHECKBOX_HEIGHT
        .Width = Me.InsideWidth - .Left
        .Top = Lowest + CHECKBOX_GAP
        .WordWrap = False
        .AutoSize = True
        .Caption = .Caption
        .AutoSize = False
    End With
End Sub

'=======================================================
' Sub: CreateAutoCloseLabel
' Purpose: Create the auto-close countdown label
'
' Description:
'   Adds lbAutoClose under the last button row, against the right
'   edge, showing the seconds left.
'
' Usage:
'   CreateAutoCloseLabel
'=======================================================
Private Sub CreateAutoCloseLabel()
    Dim LblCtrl As MSForms.label

    Set LblCtrl = Controls.Add("Forms.Label.1", "lbAutoClose", True)

    With LblCtrl
        .WordWrap = False
        .Top = mButtonsBottom + AUTO_CLOSE_LABEL_OFFSET
        .Caption = AUTOCLOSE_CAPTION & CInt(mAutoCloseSeconds) & " seconds ..."
        .Height = AUTO_CLOSE_LABEL_HEIGHT
        .Font.Size = AUTO_CLOSE_FONT_SIZE
        .AutoSize = True
        .Left = Me.InsideWidth - .Width - AUTO_CLOSE_RIGHT_MARGIN
    End With
End Sub

'=======================================================
' Sub: FitFormToContents
' Purpose: Grow or shrink the form so everything visible fits inside it
'
' Description:
'   A UserForm's Height includes the title bar and borders, so the
'   height is the lowest visible control edge plus FORM_BOTTOM_MARGIN
'   plus the chrome the form reports now (Height - InsideHeight, which
'   moves with the Windows theme), and never below MIN_FORM_HEIGHT.
'   Hidden controls are ignored, and so are those inside fraMessages,
'   whose Top counts from the frame. As frmInputBox.FitFormToContents.
'
' Usage:
'   FitFormToContents
'=======================================================
Private Sub FitFormToContents()
    Dim c As Control
    Dim Lowest As Single
    Dim Chrome As Single

    On Error GoTo ErrorHandler

    For Each c In Me.Controls
        If c.Visible And c.Parent Is Me Then
            If c.Top + c.Height > Lowest Then Lowest = c.Top + c.Height
        End If
    Next c
    If Lowest <= 0 Then Exit Sub

    Chrome = Me.Height - Me.InsideHeight
    If Chrome <= 0 Then Exit Sub          ' not measurable yet; leave it alone

    Me.Height = Lowest + FORM_BOTTOM_MARGIN + Chrome
    If Me.Height < MIN_FORM_HEIGHT Then Me.Height = MIN_FORM_HEIGHT
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "FitFormToContents", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' A BOX TALLER THAN THE SCREEN
'=======================================================

'=======================================================
' Sub: WidenTallBox
' Purpose: Make a tall box wider, so fewer of its lines wrap
'
' Description:
'   When the box would be taller than WIDEN_ABOVE of the screen's
'   height (UserFormStyler's MaxFormHeight), the form widens to what its
'   longest line needs unwrapped, and no further than WIDEN_TO of the
'   screen's width inside; the lines are then sized and stacked again. A box with no
'   wrapped line keeps its width, and so does one whose screen height is
'   not known. An error is logged.
'
' Usage:
'   WidenTallBox                      ' after UpdateLabelsLayout
'=======================================================
Private Sub WidenTallBox()
    Dim MaxHeight As Single
    Dim MaxWidth As Single
    Dim Needed As Single
    Dim LineWidth As Single
    Dim LabelCtrl As MSForms.label
    Dim i As Long

    On Error GoTo ErrorHandler
    MaxHeight = FormStyler.MaxFormHeight(Me)
    If MaxHeight <= 0 Then Exit Sub
    If BoxHeightNeeded() <= MaxHeight * WIDEN_ABOVE Then Exit Sub

    ' The longest line, unwrapped, with its inline link
    For i = 1 To mLabelCount + 1
        Set LabelCtrl = Controls("lb" & i)
        If LabelCtrl.Visible Then
            LabelCtrl.AutoSize = False
            LabelCtrl.WordWrap = False
            LabelCtrl.AutoSize = True
            LineWidth = LabelCtrl.Left + LabelCtrl.Width + LABEL_RIGHT_MARGIN + 1
            If Controls("lbInlineLink" & i).Visible Then
                LineWidth = LineWidth + Controls("lbInlineLink" & i).Width
            End If
            If LineWidth > Needed Then Needed = LineWidth
        End If
    Next i
    MaxWidth = FormStyler.MaxFormWidth(Me) * WIDEN_TO
    If Needed > MaxWidth Then Needed = MaxWidth
    If Needed > Me.InsideWidth Then
        Me.Width = Me.Width + Needed - Me.InsideWidth
        ' The header band takes the wider form's width
        FormStyler.FormatUserForm Me
    End If

    For i = 1 To mLabelCount + 1
        Set LabelCtrl = Controls("lb" & i)
        If LabelCtrl.Visible Then
            LabelCtrl.AutoSize = False
            LabelCtrl.WordWrap = True
            LabelCtrl.Width = Me.InsideWidth - LabelCtrl.Left - LABEL_RIGHT_MARGIN
            LabelCtrl.AutoSize = True
        End If
    Next i
    mButtonsTopPosition = 0
    UpdateLabelsLayout mButtonCount, mImagesArray
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "WidenTallBox", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: BoxHeightNeeded
' Purpose: The height the form will take, before its buttons are placed
'
' Description:
'   The lines as they are stacked, one row of buttons, the form's bottom
'   margin and its title bar. More button rows, the countdown and the
'   checkbox are not counted.
'
' Returns:
'   Single - points, as the form's Height counts them
'
' Usage:
'   If BoxHeightNeeded() > Limit Then ...
'=======================================================
Private Function BoxHeightNeeded() As Single
    Dim i As Long
    Dim RowHeight As Single

    For i = 1 To mButtonCount
        If Controls(BUTTON_PREFIX & i).Height > RowHeight Then RowHeight = Controls(BUTTON_PREFIX & i).Height
    Next i
    BoxHeightNeeded = mButtonsTopPosition + RowHeight + FORM_BOTTOM_MARGIN + Me.Height - Me.InsideHeight
End Function

'=======================================================
' Sub: LimitFormHeight
' Purpose: Keep the box on the screen, its lines scrolling if they must
'
' Description:
'   When the form is taller than UserFormStyler's MaxFormHeight, the
'   message lines move into fraMessages (MoveLinesToFrame), which is as
'   much shorter than they are as the form is too tall, and everything
'   under them moves up by that much. The header band and the buttons
'   stay in view. The form gets wider by the scroll bar, so no line
'   wraps anew. Does nothing when the form fits, or when the screen's
'   height is not known. An error is logged.
'
' Usage:
'   LimitFormHeight                   ' after FitFormToContents
'=======================================================
Private Sub LimitFormHeight()
    Dim MaxHeight As Single
    Dim Excess As Single
    Dim LinesHeight As Single
    Dim i As Long
    Dim c As Control

    On Error GoTo ErrorHandler
    MaxHeight = FormStyler.MaxFormHeight(Me)
    If MaxHeight <= 0 Or Me.Height <= MaxHeight Then Exit Sub

    ' One point more: InsideHeight is whole pixels and Height is not, so the
    ' Height - InsideHeight that FitFormToContents takes again can come out
    ' up to 0.7 pt larger than before
    Excess = Me.Height - MaxHeight + 1
    LinesHeight = mButtonsTopPosition - Lb1.Top - Excess
    If LinesHeight < MIN_LINES_HEIGHT Then
        Excess = Excess - (MIN_LINES_HEIGHT - LinesHeight)
        LinesHeight = MIN_LINES_HEIGHT
    End If
    If Excess <= 0 Then Exit Sub

    MoveLinesToFrame LinesHeight

    ' The buttons, the countdown and the checkbox go up under the frame
    For Each c In Me.Controls
        If c.Name Like BUTTON_PREFIX & "#*" Or c.Name = "lbAutoClose" Or c.Name = "ckNeverAgain" Then
            c.Top = c.Top - Excess
            If c.Name <> "ckNeverAgain" Then c.Left = c.Left + SCROLLBAR_WIDTH / 2
        End If
    Next c
    mButtonsTopPosition = mButtonsTopPosition - Excess
    mButtonsBottom = mButtonsBottom - Excess

    ' The header band takes the wider form's width
    Me.Width = Me.Width + SCROLLBAR_WIDTH
    FormStyler.FormatUserForm Me
    FitFormToContents

    For i = 1 To mButtonCount
        If i = mDefaultIndex Then Set mScrollButton = Controls(BUTTON_PREFIX & i)
    Next i
    LogIt LOG_INFO, "LimitFormHeight", "The box is taller than the screen: its lines scroll"
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "LimitFormHeight", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: MoveLinesToFrame
' Purpose: Put the message lines, laid out already, into fraMessages
'
' Description:
'   MSForms cannot give a control another parent, so each visible line
'   is copied: its label (fraLb#), its inline link (fraLink#) and its
'   icon (loaded again, same name). The copies keep their places against
'   each other and take over the click events; the originals are hidden.
'   The frame starts at the leftmost line or line icon, so MsgType's
'   icon beside the lines stays where it is.
'
' Parameters:
'   LinesHeight - the height the lines may take. Required.
'
' Usage:
'   MoveLinesToFrame 400
'=======================================================
Private Sub MoveLinesToFrame(ByVal LinesHeight As Single)
    Dim i As Long
    Dim FrameLeft As Single
    Dim FrameTop As Single
    Dim IconCtrl As Control
    Dim NewCtrl As Control
    Dim IconLeft As Single
    Dim IconTop As Single

    FrameTop = Lb1.Top - FRAME_TOP_PAD
    FrameLeft = Me.InsideWidth
    For i = 1 To mLabelCount + 1
        If Controls("lb" & i).Visible Then
            If Controls("lb" & i).Left < FrameLeft Then FrameLeft = Controls("lb" & i).Left
            Set IconCtrl = LineIcon(i)
            If Not IconCtrl Is Nothing Then
                If IconCtrl.Left < FrameLeft Then FrameLeft = IconCtrl.Left
            End If
        End If
    Next i

    Set mLinesFrame = Me.Controls.Add("Forms.Frame.1", LINES_FRAME, True)
    With mLinesFrame
        .Caption = vbNullString
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .BackColor = Me.BackColor
        .TabStop = False
        .Left = FrameLeft
        .Top = FrameTop
        .Width = Me.InsideWidth + SCROLLBAR_WIDTH - FrameLeft
        .Height = LinesHeight + FRAME_TOP_PAD - LABEL_BOTTOM_PADDING
        .KeepScrollBarsVisible = fmScrollBarsNone
        .ScrollBars = fmScrollBarsVertical
        .ScrollHeight = mButtonsTopPosition - LABEL_BOTTOM_PADDING - FrameTop
    End With

    For i = 1 To mLabelCount + 1
        If Controls("lb" & i).Visible Then
            Set LabelsEventArray(i).Lb = CopyLabelToFrame(Controls("lb" & i), "fraLb" & i)
            If Controls("lbInlineLink" & i).Visible Then
                Set LabelsEventArray(mLabelCount + i + 1).Lb = _
                    CopyLabelToFrame(Controls("lbInlineLink" & i), "fraLink" & i)
            End If
            Set IconCtrl = LineIcon(i)
            If Not IconCtrl Is Nothing Then
                IconLeft = IconCtrl.Left - FrameLeft
                IconTop = IconCtrl.Top - FrameTop
                Set NewCtrl = AddLineIcon(i, mLinesFrame)
                If Not NewCtrl Is Nothing Then
                    NewCtrl.Left = IconLeft
                    NewCtrl.Top = IconTop
                    NewCtrl.Visible = True
                End If
            End If
        End If
    Next i
End Sub

'=======================================================
' Function: LineIcon
' Purpose: The icon of a message line, if it has one
'
' Parameters:
'   LineNo - 1-based line number. Required.
'
' Returns:
'   Control - imgLine<LineNo>, or Nothing
'
' Usage:
'   Set IconCtrl = LineIcon(3)
'=======================================================
Private Function LineIcon(ByVal LineNo As Long) As Control
    On Error Resume Next
    Set LineIcon = Controls("imgLine" & LineNo)
    Err.Clear
End Function

'=======================================================
' Function: CopyLabelToFrame
' Purpose: Copy a laid-out label into fraMessages and hide the original
'
' Parameters:
'   Source   - the label, with its final place and size. Required.
'   CtrlName - name for the copy. Required.
'
' Returns:
'   MSForms.Label - the copy
'
' Usage:
'   Set NewLabel = CopyLabelToFrame(Controls("lb3"), "fraLb3")
'=======================================================
Private Function CopyLabelToFrame(ByVal Source As MSForms.label, ByVal CtrlName As String) As MSForms.label
    Dim NewLabel As MSForms.label

    Set NewLabel = mLinesFrame.Controls.Add("Forms.Label.1", CtrlName, True)
    With NewLabel
        .BackStyle = Source.BackStyle
        .BackColor = Source.BackColor
        .ForeColor = Source.ForeColor
        .Font.Name = Source.Font.Name
        .Font.Size = Source.Font.Size
        If Source.Font.Bold Then .Font.Bold = True
        If Source.Font.Underline Then .Font.Underline = True
        .TextAlign = Source.TextAlign
        .WordWrap = Source.WordWrap
        .Caption = Source.Caption
        .Tag = Source.Tag
        .ControlTipText = Source.ControlTipText
        If Source.MousePointer = fmMousePointerCustom Then
            If Not Source.MouseIcon Is Nothing Then Set .MouseIcon = Source.MouseIcon
        End If
        .MousePointer = Source.MousePointer
        .Left = Source.Left - mLinesFrame.Left
        .Top = Source.Top - mLinesFrame.Top
        .Width = Source.Width
        .Height = Source.Height
    End With
    Source.Visible = False
    Set CopyLabelToFrame = NewLabel
End Function

'=======================================================
' Sub: mScrollButton_KeyDown
' Purpose: Page Up and Page Down on the default button scroll the lines
'
' Parameters:
'   KeyCode - the key. Required.
'   Shift   - the Shift / Ctrl / Alt state. Required.
'
' Usage:
'   ' Event handler - raised while the default button has the focus
'=======================================================
Private Sub mScrollButton_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error GoTo ErrorHandler
    If mLinesFrame Is Nothing Or Shift <> 0 Then Exit Sub
    Select Case KeyCode
        Case vbKeyPageDown: ScrollLines mLinesFrame.InsideHeight - PAGE_OVERLAP
        Case vbKeyPageUp: ScrollLines PAGE_OVERLAP - mLinesFrame.InsideHeight
    End Select
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "mScrollButton_KeyDown", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: ScrollLines
' Purpose: Scroll fraMessages by some points, stopping at either end
'
' Parameters:
'   Distance - points; below 0 scrolls up. Required.
'
' Usage:
'   ScrollLines 100
'=======================================================
Private Sub ScrollLines(ByVal Distance As Single)
    Dim NewTop As Single
    Dim Lowest As Single

    With mLinesFrame
        Lowest = .ScrollHeight - .InsideHeight
        NewTop = .ScrollTop + Distance
        If NewTop > Lowest Then NewTop = Lowest
        If NewTop < 0 Then NewTop = 0
        .ScrollTop = NewTop
    End With
End Sub

'=======================================================
' LABEL LAYOUT FUNCTIONS
'=======================================================

'=======================================================
' Sub: UpdateLabelsLayout
' Purpose: Update label layout and position custom images
'
' Description:
'   Calls PositionVisibleLabels, then centres each line's icon
'   (imgLine#) on its label; a hidden (empty) line hides its icon.
'   ButtonCount and Images are not used.
'
' Parameters:
'   ButtonCount - number of buttons (for spacing). Required.
'   Images      - array of image identifiers. Required.
'
' Usage:
'   UpdateLabelsLayout mButtonCount, mImagesArray
'=======================================================
Private Sub UpdateLabelsLayout(ByVal ButtonCount As Long, ByRef Images() As String)
    Dim i As Long
    Dim IconCtrl As Control
    Dim LabelCtrl As MSForms.label

    ' Hide empty labels and calculate button position
    PositionVisibleLabels

    For i = 1 To mLabelCount + 1
        Set IconCtrl = Nothing
        On Error Resume Next
        Set IconCtrl = Controls("imgLine" & i)
        Err.Clear
        On Error GoTo ErrorHandler
        If Not IconCtrl Is Nothing Then
            Set LabelCtrl = Controls("lb" & i)
            If LabelCtrl.Visible Then
                IconCtrl.Top = LabelCtrl.Top + (LabelCtrl.Height - IconCtrl.Height) / 2
                IconCtrl.Visible = True
            Else
                IconCtrl.Visible = False
            End If
        End If
    Next i
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "UpdateLabelsLayout", "Error " & Err.Number & ": " & _
        Err.Description & " placing line " & i & "'s icon"
End Sub
'Private Sub FillFormWithImage(ByVal Form As Object, ByVal imageFilePathName As String)
'
'    Dim oWIA As Object, oImg As Object
'    Dim iWidth As Integer, iHeight As Integer
'    Dim hwnd As Long, uRect As RECT
'
'    'IUnknown_GetWindow(Form, hwnd)
'
'    'GetClientRect(hwnd, uRect)
'
'    With uRect
'        iWidth = Form.Width '.Right - .Left
'        iHeight = Form.height '.Bottom - .Top
'    End With
'
'    Set oWIA = CreateObject("WIA.ImageProcess")
'    Set oImg = CreateObject("WIA.ImageFile")
'    oImg.LoadFile imageFilePathName
'
'    With oWIA
'        .Filters.Add .FilterInfos.Item("Scale").FilterID
'        .Filters(1).properties("MaximumWidth") = iWidth
'        .Filters(1).properties("MaximumHeight") = iHeight
'        .Filters(1).properties("PreserveAspectRatio") = True 'False
'        Set Form.Picture = .Apply(oImg).FileData.Picture
'    End With
'
'End Sub

'=======================================================
' Sub: PositionVisibleLabels
' Purpose: Hide empty labels and position visible ones vertically
'
' Description:
'   Hides empty labels, stacks the rest from Lb1's top down with
'   LABEL_VERTICAL_SPACING, places each inline link label after its
'   line, and sets mButtonsTopPosition below the last label. An empty
'   label is only hidden: the next one is placed under the last visible
'   one, and FitFormToContents sets the form's height.
'
' Usage:
'   PositionVisibleLabels
'=======================================================
Private Sub PositionVisibleLabels()
    Dim Ctrl As MSForms.label
    Dim InlineCtrl As MSForms.label
    Dim CurrentTop As Single
    Dim LastVisibleIndex As Long
    Dim i As Long
    
    LastVisibleIndex = 0
    
    ' First pass: find first non-empty label
    For i = 1 To mLabelCount + 1
        Set Ctrl = Controls("lb" & i)
        
        If Len(Ctrl.Caption) = 0 Then
            Ctrl.Visible = False
        Else
            Ctrl.Top = Lb1.Top
            ' Trigger auto-size to get actual height
            Ctrl.AutoSize = False
            Ctrl.AutoSize = True
            
            ' Update buttons position
            CurrentTop = Ctrl.Top + Ctrl.Height + LABEL_BOTTOM_PADDING
            If mButtonsTopPosition < CurrentTop Then
                mButtonsTopPosition = CurrentTop
            End If
            Set InlineCtrl = Controls("lbInlineLink" & i)
            With InlineCtrl
                If Len(.Caption) Then
                    .Visible = True
                    .Left = Ctrl.Left + Ctrl.Width
                    .AutoSize = False
                    .Width = Me.InsideWidth - .Left - LABEL_RIGHT_MARGIN
                    .AutoSize = True
                    '                    .AutoSize = False
                    '                    .AutoSize = True
                    .Top = Ctrl.Top + Ctrl.Height - .Height
                    ' Configure auto-size for proper height calculation
                    ApplyLeadingSpaceIndent InlineCtrl, Nothing
                End If
            End With
            LastVisibleIndex = i
            Exit For
        End If
    Next i
    
    ' Second pass: position remaining labels
    If LastVisibleIndex > 0 Then
        For i = LastVisibleIndex + 1 To mLabelCount + 1
            Set Ctrl = Controls("lb" & i)
            
            ' Position below previous label
            Ctrl.Top = Controls("lb" & LastVisibleIndex).Top + _
                Controls("lb" & LastVisibleIndex).Height + LABEL_VERTICAL_SPACING
            
            If Len(Ctrl.Caption) = 0 Then
                Ctrl.Visible = False
            Else
                LastVisibleIndex = i
                
                ' Trigger auto-size
                Ctrl.AutoSize = False
                Ctrl.AutoSize = True
                
                ' Update buttons position
                CurrentTop = Ctrl.Top + Ctrl.Height + LABEL_BOTTOM_PADDING
                If mButtonsTopPosition < CurrentTop Then
                    mButtonsTopPosition = CurrentTop
                End If
                With Controls("lbInlineLink" & i)
                    If Len(.Caption) Then
                        .Visible = True
                        .Left = Ctrl.Left + Ctrl.Width
                        .AutoSize = False
                        .Width = Me.InsideWidth - .Left - LABEL_RIGHT_MARGIN
                        .AutoSize = True
                        '                    .AutoSize = False
                        '                    .AutoSize = True
                        .Top = Ctrl.Top + Ctrl.Height - .Height
                        ' Configure auto-size for proper height calculation
                        '                Else
                    End If
                End With
            End If
        Next i
    End If
    mButtonsTopPosition = mButtonsTopPosition + LABEL_BOTTOM_PADDING
End Sub
'Private Sub PositionVisibleLabels()
'    Dim ctrl As MSForms.Label
'    Dim CurrentTop As Single
'    Dim LastVisibleIndex As Long
'    Dim i As Long
'
'    LastVisibleIndex = 0
'
''    For i = 1 To mLabelCount + 1
''        Set ctrl = Controls("lb" & i)
'
'    ' First pass: find first non-empty label
'    Me.Show
'    For i = 1 To mLabelCount + 1
'        If LastVisibleIndex = 0 Then
'            Set ctrl = Controls("lb" & i)
'        Else
'            Set ctrl = Controls("lb" & LastVisibleIndex + 1)
'        End If
'        If LastVisibleIndex Then
'            ' Position below previous label
'            ctrl.Top = Controls("lb" & LastVisibleIndex).Top + _
'                       Controls("lb" & LastVisibleIndex).height + LABEL_VERTICAL_SPACING + 0.1
'        End If
'        If Len(ctrl.Caption) = 0 Then
''            Controls("lbInlineLink" & i).Visible = False
'            HideControlAndAdjust Array(ctrl)
'        Else
'            If LastVisibleIndex Then
'                ' Position below previous label
'                ctrl.Top = Controls("lb" & LastVisibleIndex).Top + _
'                           Controls("lb" & LastVisibleIndex).height + LABEL_VERTICAL_SPACING
'            End If
'            ' Trigger auto-size to get actual height
'            ctrl.AutoSize = False
'            ctrl.AutoSize = True
'
'            ' Update buttons position
'            CurrentTop = ctrl.Top + ctrl.height + LABEL_BOTTOM_PADDING
'
'            With Controls("lbInlineLink" & i)
'                If Len(.Caption) Then
'                    .Visible = True
'                    .AutoSize = False
'                    .AutoSize = True
'                    .Top = ctrl.Top + ctrl.height - .height
'                    .Left = ctrl.Left + ctrl.Width
''                Else
'                End If
'            End With
'            If mButtonsTopPosition < CurrentTop Then
'                mButtonsTopPosition = CurrentTop
'            End If
'
'            LastVisibleIndex = i
'        End If
'    Next i
'    Me.Show
'End Sub

'=======================================================
' FORM DISPLAY AND Result
'=======================================================

'=======================================================
' Function: ShowFormAndGetResult
' Purpose: Display form and return the user's button choice
'
' Description:
'   An auto-close timer forces modeless and hands over to
'   HandleAutoCloseTimer; a modal show returns the clicked caption;
'   with OnClose, ShowWithOnClose shows it and this returns ""
'   and unloads the form.
'
' Parameters:
'   ShowModal    - vbModal or vbModeless display mode. Required.
'   ClickedIndex - out: index of the clicked button, 0 for none.
'                  Required.
'
' Returns:
'   String - caption of clicked button, or "" if closed with no
'            choice, timed out or shown modeless without a timer
'
' Usage:
'   Display = ShowFormAndGetResult(ShowModal, ClickedIndex)
'=======================================================
Private Function ShowFormAndGetResult(ByVal ShowModal As FormShowConstants, _
    ByRef ClickedIndex As Long) As String
    
    ' Auto-close timer and OnClose force modeless mode
    If mAutoCloseSeconds <> -1 Or Len(mOnClose) > 0 Then
        ShowModal = vbModeless
    End If

    If Len(mOnClose) > 0 Then
        ShowFormAndGetResult = ShowWithOnClose()
        Exit Function
    End If

    ' Show the form
'    FormStyler.FormatUserForm Me
'Unload Me
    Me.Show ShowModal
    Me.Repaint
    ' Handle based on mode
    If mAutoCloseSeconds <> -1 Then
        ' Timer mode - handle countdown
        ShowFormAndGetResult = HandleAutoCloseTimer(ClickedIndex)
    ElseIf ShowModal = vbModal Then
        ' Modal mode - result already set when button clicked
        ShowFormAndGetResult = mClickedButtonCaption
        ClickedIndex = mClickedIndex
        LogIt LOG_INFO, "ShowFormAndGetResult", "User Clicked " & mClickedButtonCaption
        Unload Me
    End If
End Function

'=======================================================
' Function: ShowWithOnClose
' Purpose: Show a box that runs OnClose; modal only when VBA insists
'
' Description:
'   Starts mTimer for a countdown, then shows the box modeless and
'   returns at once. While a modal form is open, VBA refuses a modeless
'   Show (error 401, "Can't show non-modal form when modal form is
'   displayed"); the box is then shown modal instead, so its caller
'   waits as for any modal box, and the countdown and OnClose still
'   run. Nothing of the form is touched after that modal Show: the box
'   has unloaded itself by then (FinishWithCallback).
'
' Returns:
'   String - always ""; the result goes to OnClose
'
' Usage:
'   If Len(mOnClose) > 0 Then ShowFormAndGetResult = ShowWithOnClose()
'=======================================================
Private Function ShowWithOnClose() As String
    Dim ShowErr As Long

    If mAutoCloseSeconds > 0 Then
        mSecondsLeft = CInt(mAutoCloseSeconds)
        Set mTimer = New SafeTimer
        mTimer.StartTimer 1000
    End If

    On Error Resume Next
    Me.Show vbModeless
    ShowErr = Err.Number
    On Error GoTo 0

    Select Case ShowErr
        Case 0
            Me.Repaint
        Case 401
            LogIt LOG_WARNING, "ShowWithOnClose", "A modal form is open: shown modal, the caller waits"
            Me.Show vbModal
        Case Else
            LogIt LOG_ERROR, "ShowWithOnClose", "Show failed with error " & ShowErr
            If Not mTimer Is Nothing Then mTimer.StartTimer 0
    End Select
    ShowWithOnClose = vbNullString
End Function

'=======================================================
' Function: HandleAutoCloseTimer
' Purpose: Manage the auto-close countdown timer loop
'
' Description:
'   Loops with Sleep/DoEvents until a button, Escape or X closes the
'   box or the countdown reaches zero, updating the label each second,
'   then unloads the form. Once the checkbox has been changed the
'   countdown stops and only a close ends the loop.
'
' Parameters:
'   ClickedIndex - out: index of the clicked button, 0 for none.
'                  Required.
'
' Returns:
'   String - caption of clicked button, "" if closed with no choice,
'            and on time-out "" or "|NeverShowAgain" (the checkbox's
'            untouched value)
'
' Usage:
'   ShowFormAndGetResult = HandleAutoCloseTimer(ClickedIndex)
'=======================================================
Private Function HandleAutoCloseTimer(ByRef ClickedIndex As Long) As String
    Dim StartTime As Single
    Dim RemainingSeconds As Long
    
    StartTime = Timer
    RemainingSeconds = CInt(mAutoCloseSeconds)
    
    Do
        ' Check for button click
        If HasUserClickedButton() Then
            HandleAutoCloseTimer = mClickedButtonCaption
            ClickedIndex = mClickedIndex
            LogIt LOG_INFO, "HandleAutoCloseTimer", "User Clicked " & mClickedButtonCaption
            Unload Me
            Exit Function
        End If

        ' Update countdown each second, until the checkbox stops it
        If Not mCountdownStopped Then
            If RemainingSeconds <= 0 Then Exit Do
            If Timer < StartTime Then StartTime = StartTime - 86400   ' past midnight
            If Timer - StartTime >= 1 Then
                StartTime = Timer
                RemainingSeconds = RemainingSeconds - 1
                UpdateAutoCloseCountdown RemainingSeconds
            End If
        End If

        ' Brief sleep to prevent CPU spinning
        Sleep TIMER_SLEEP_MS
        DoEvents
    Loop

    ' Timer expired: the untouched checkbox's value still counts
    HandleAutoCloseTimer = CheckboxSuffix()
    LogIt LOG_INFO, "HandleAutoCloseTimer", "Timed Out after " & mAutoCloseSeconds & " seconds" & _
        IIf(Len(HandleAutoCloseTimer) > 0, " (" & HandleAutoCloseTimer & ")", vbNullString)
    Unload Me
End Function

'=======================================================
' Function: HasUserClickedButton
' Purpose: Check if the user has closed the box
'
' Returns:
'   Boolean - True once a button, Escape or X has closed it
'
' Usage:
'   If HasUserClickedButton() Then Exit Do
'=======================================================
Private Function HasUserClickedButton() As Boolean
    HasUserClickedButton = mAnswered
End Function

'=======================================================
' Sub: UpdateAutoCloseCountdown
' Purpose: Update the countdown label text
'
' Parameters:
'   SecondsRemaining - number of seconds left. Required.
'
' Usage:
'   UpdateAutoCloseCountdown RemainingSeconds
'=======================================================
Private Sub UpdateAutoCloseCountdown(ByVal SecondsRemaining As Long)
    On Error Resume Next
    Controls("lbAutoClose").Caption = AUTOCLOSE_CAPTION & SecondsRemaining & " seconds ..."
    Me.Repaint
    On Error GoTo 0
End Sub

'=======================================================
' Sub: mTimer_TimerCall
' Purpose: One second of the countdown of a box shown with OnClose
'
' Description:
'   Counts down and updates lbAutoClose; at zero it hides the box,
'   stops the timer, closes the box with no choice (the result is the
'   untouched checkbox's suffix, or "") and runs FinishWithCallback.
'   While another modal form is on top, the Hide raises error 402: the
'   timer then keeps ticking and each tick tries again, so the box
'   closes within a second of that form closing. Stops the timer and
'   does nothing else once the box is closed or the checkbox has
'   stopped the countdown.
'
' Parameters:
'   wTime   - tick time in ms (unused). Required.
'   varData - SafeTimer's data (unused). Required.
'
' Usage:
'   ' Event handler - SafeTimer raises it every second
'=======================================================
Private Sub mTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    Dim HideErr As Long
    Dim HideErrText As String

    On Error GoTo ErrorHandler
    If mAnswered Or mCountdownStopped Then
        mTimer.StartTimer 0
        Exit Sub
    End If

    mSecondsLeft = mSecondsLeft - 1
    If mSecondsLeft > 0 Then
        UpdateAutoCloseCountdown mSecondsLeft
        Exit Sub
    End If

    ' Another modal form on top refuses the Hide (error 402): keep the
    ' timer ticking and try again next second
    On Error Resume Next
    Me.Hide
    HideErr = Err.Number
    HideErrText = Err.Description
    On Error GoTo ErrorHandler
    If HideErr = 402 Then
        If Not mWaitingForModal Then
            mWaitingForModal = True
            UpdateAutoCloseCountdown 0
            LogIt LOG_WARNING, "mTimer_TimerCall", "Timed out under a modal form; " & _
                "closing once that form closes"
        End If
        Exit Sub
    ElseIf HideErr <> 0 Then
        LogIt LOG_ERROR, "mTimer_TimerCall", "Hide failed with error " & HideErr & ": " & HideErrText
    End If

    mTimer.StartTimer 0
    mClickedButtonCaption = CheckboxSuffix()
    mClickedIndex = 0
    mAnswered = True
    LogIt LOG_INFO, "mTimer_TimerCall", "Timed Out after " & mAutoCloseSeconds & " seconds" & _
        IIf(mWaitingForModal, ", closed once a modal form closed", vbNullString) & _
        IIf(Len(mClickedButtonCaption) > 0, " (" & mClickedButtonCaption & ")", vbNullString)
    FinishWithCallback
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "mTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: FinishWithCallback
' Purpose: Run OnClose with the result, then unload the box
'
' Description:
'   For a box shown with OnClose, once it is closed and hidden. Runs
'   OnClose once (mOnClose is cleared first), logs an error OnClose
'   raises, and unloads the form last: nothing of the form may be
'   touched after Unload, which would load it again. When X closed
'   it, QueryClose unloads it instead (mClosingByX).
'
' Usage:
'   If Len(mOnClose) > 0 Then FinishWithCallback
'=======================================================
Private Sub FinishWithCallback()
    Dim Macro As String

    Macro = mOnClose
    mOnClose = vbNullString
    If Len(Macro) = 0 Then Exit Sub
    If Not mTimer Is Nothing Then mTimer.StartTimer 0

    On Error GoTo ErrorHandler
    LogIt LOG_INFO, "FinishWithCallback", "Closed with '" & mClickedButtonCaption & "'; running " & Macro
    Application.Run Macro, mClickedButtonCaption, mClickedIndex
    If Not mClosingByX Then Unload Me
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "FinishWithCallback", "Error " & Err.Number & " running " & Macro & ": " & Err.Description
    If Not mClosingByX Then Unload Me
End Sub

'=======================================================
' ICON MANAGEMENT
'=======================================================

'=======================================================
' Function: IconName
' Purpose: The icon name for a NewMsgBoxStyle value or an image name
'
' Description:
'   A NewMsgBoxStyle value gives its name ("Success", "Save", ...;
'   NoIcon and unknown values give ""). A text gives the same names
'   for the known ones, in any case ("upsuccess" -> "UpSuccess"), and
'   any other text trimmed, as the SVG's file name.
'
' Parameters:
'   Value - NewMsgBoxStyle value or image name. Required.
'
' Returns:
'   String - the icon's name, or "" for none
'
' Usage:
'   IconKey = IconName(MsgType)
'   IconKey = IconName("save")       ' "Save"
'=======================================================
Private Function IconName(ByVal Value As Variant) As String
    Dim Text As String

    If VarType(Value) <> vbString Then
        Select Case CLng(Value)
            Case SuccessIcon: IconName = "Success"
            Case CriticalIcon: IconName = "Critical"
            Case ExclamationIcon: IconName = "Exclamation"
            Case QuestionIcon: IconName = "Question"
            Case InformationIcon: IconName = "Information"
            Case ZoomIcon: IconName = "Zoom"
            Case DocumentIcon: IconName = "Document"
            Case PeopleIcon: IconName = "People"
            Case PersonIcon: IconName = "Person"
            Case CheckedIcon: IconName = "Checked"
            Case UpFailIcon: IconName = "UpFail"
            Case UpSuccessIcon: IconName = "UpSuccess"
            Case SaveIcon: IconName = "Save"
        End Select
        Exit Function
    End If

    Text = Trim$(Value)
    Select Case LCase$(Text)
        Case "success": IconName = "Success"
        Case "critical": IconName = "Critical"
        Case "exclamation": IconName = "Exclamation"
        Case "question": IconName = "Question"
        Case "information": IconName = "Information"
        Case "zoom", "zoomicon": IconName = "Zoom"
        Case "document": IconName = "Document"
        Case "people": IconName = "People"
        Case "person": IconName = "Person"
        Case "checked": IconName = "Checked"
        Case "upfail": IconName = "UpFail"
        Case "upsuccess": IconName = "UpSuccess"
        Case "save": IconName = "Save"
        Case Else: IconName = Text
    End Select
End Function

'=======================================================
' Function: BuiltInIcon
' Purpose: The form's own picture control for a built-in icon name
'
' Parameters:
'   IconKey - icon name from IconName. Required.
'
' Returns:
'   Control - imgSuccess, imgCritical, imgExclamation, imgQuestion or
'             imgInformation; Nothing for any other name
'
' Usage:
'   Set IconCtrl = BuiltInIcon("Critical")
'=======================================================
Private Function BuiltInIcon(ByVal IconKey As String) As Control
    Select Case IconKey
        Case "Success": Set BuiltInIcon = imgSuccess
        Case "Critical": Set BuiltInIcon = imgCritical
        Case "Exclamation": Set BuiltInIcon = imgExclamation
        Case "Question": Set BuiltInIcon = imgQuestion
        Case "Information": Set BuiltInIcon = imgInformation
    End Select
End Function

'=======================================================
' Function: AddLineIcon
' Purpose: Add the icon a message line asks for, as imgLine<LineNo>
'
' Description:
'   Reads the line's name from mImagesArray. A built-in name gets a
'   new Image control with that icon's picture, so two lines can show
'   the same icon; any other name is loaded as an SVG (LoadSvgIcon).
'   The control sits at imgCritical's left edge and size; its top is
'   set later by UpdateLabelsLayout. An error is logged and leaves the
'   line without its icon.
'
' Parameters:
'   LineNo - 1-based line number (the lb# it goes with). Required.
'   Holder - the frame to add it to. Default: Nothing (the form).
'
' Returns:
'   Control - the icon, or Nothing when the line asks for none or it
'             could not be shown
'
' Usage:
'   ApplyLeadingSpaceIndent LabelCtrl, AddLineIcon(i)
'=======================================================
Private Function AddLineIcon(ByVal LineNo As Long, _
    Optional ByVal Holder As Object) As Control
    Dim IconKey As String
    Dim CtrlName As String
    Dim Source As Control
    Dim NewCtrl As Control

    On Error GoTo ErrorHandler
    If Not IsArrayAllocated(mImagesArray) Then Exit Function
    If LineNo - 1 < 0 Or LineNo - 1 < LBound(mImagesArray) Or _
        LineNo - 1 > UBound(mImagesArray) Then Exit Function
    IconKey = IconName(mImagesArray(LineNo - 1))
    If Len(IconKey) = 0 Then Exit Function

    If Holder Is Nothing Then Set Holder = Me
    CtrlName = "imgLine" & LineNo
    Set Source = BuiltInIcon(IconKey)
    If Source Is Nothing Then
        Set AddLineIcon = LoadSvgIcon(IconKey, CtrlName, Holder)
        Exit Function
    End If

    RemoveIconControl CtrlName
    Set NewCtrl = Holder.Controls.Add("Forms.Image.1", CtrlName, False)
    With NewCtrl
        Set .Picture = Source.Picture
        .PictureSizeMode = Source.PictureSizeMode
        .BorderStyle = Source.BorderStyle
        .BackStyle = Source.BackStyle
        .BackColor = Source.BackColor
        .Left = Source.Left
        .Width = Source.Width
        .Height = Source.Height
    End With
    Set AddLineIcon = NewCtrl
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, "AddLineIcon", "Error " & Err.Number & ": " & _
        Err.Description & " (line " & LineNo & ", icon """ & IconKey & """)"
    Set AddLineIcon = Nothing
End Function

'=======================================================
' Function: LoadSvgIcon
' Purpose: Show <IconFolder>\<IconKey>.svg in a new WebBrowser control
'
' Description:
'   With WEBBROWSER = 1: takes the folder from UserFormStyler's
'   IconFolder, adds a WebBrowser control (Shell.Explorer.2) named
'   CtrlName at imgCritical's place and size, hooks it to a CtrlEvent
'   (kept in mIconEvents) and shows the SVG through CtrlEvent.LoadSVG
'   on the form's background colour, trimmed to the image (TrimToo, as
'   UserFormStyler loads its header icons): without the trim a one-pixel
'   white row showed above most icons. No folder: nothing is added. No
'   such file: logged at WARNING, nothing added. Without WEBBROWSER
'   it adds nothing and returns Nothing.
'
' Parameters:
'   IconKey  - the SVG's file name, without ".svg". Required.
'   CtrlName - name for the new control (imgTop, imgLine#). Required.
'   Holder   - the frame to add it to. Default: Nothing (the form).
'
' Returns:
'   Control - the WebBrowser control, or Nothing
'
' Usage:
'   Set IconCtrl = LoadSvgIcon("Save", "imgLine3")
'=======================================================
Private Function LoadSvgIcon(ByVal IconKey As String, ByVal CtrlName As String, _
    Optional ByVal Holder As Object) As Control
#If WEBBROWSER Then
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments). See
    ' "Conditional compilation" in the banner.
    Dim Folder As String
    Dim FName As String
    Dim NewCtrl As Control
    Dim Ev As CtrlEvent

    On Error GoTo ErrorHandler
    Folder = FormStyler.IconFolder
    If Len(Folder) = 0 Then Exit Function
    If Right$(Folder, 1) <> "\" Then Folder = Folder & "\"
    FName = Folder & IconKey & ".svg"
    If Not CreateObject("Scripting.FileSystemObject").FileExists(FName) Then
        LogIt LOG_WARNING, "LoadSvgIcon", "No icon file " & FName
        Exit Function
    End If

    RemoveIconControl CtrlName
    If Holder Is Nothing Then Set Holder = Me
    Set NewCtrl = Holder.Controls.Add("Shell.Explorer.2", CtrlName, True)
    With NewCtrl
        .Left = imgCritical.Left
        .Top = imgCritical.Top
        .Width = imgCritical.Width
        .Height = imgCritical.Height
    End With
    Set Ev = New CtrlEvent
    Set Ev.Control = NewCtrl
    If mIconEvents Is Nothing Then Set mIconEvents = New Collection
    mIconEvents.Add Ev, CtrlName
    ' TrimToo True, as UserFormStyler.LoadIcon: without it a one-pixel white row showed
    ' above most icons (Word 16)
    Ev.LoadSVG FName, True, True, True
    Set LoadSvgIcon = NewCtrl
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, "LoadSvgIcon", "Error " & Err.Number & ": " & _
        Err.Description & " (" & IconKey & ")"
    Set LoadSvgIcon = Nothing
#End If
End Function

'=======================================================
' Sub: RemoveIconControl
' Purpose: Remove an icon control left by an earlier Display
'
' Description:
'   So a box shown again on the same instance can add imgTop or
'   imgLine# afresh, and a line's icon can move into fraMessages. Its
'   CtrlEvent goes with it. A name that is not there is ignored.
'
' Parameters:
'   CtrlName - the control's name. Required.
'
' Usage:
'   RemoveIconControl "imgLine1"
'=======================================================
Private Sub RemoveIconControl(ByVal CtrlName As String)
    On Error Resume Next
    mIconEvents.Remove CtrlName
    Me.Controls.Remove CtrlName
    Err.Clear
End Sub


'=======================================================
' FORM STATE MANAGEMENT
'=======================================================

'=======================================================
' Sub: ResetFormState
' Purpose: Reset form to initial state for reuse
'
' Description:
'   Removes the dynamically created controls and resets the
'   module-level variables and event arrays.
'
' Usage:
'   ResetFormState
'=======================================================
Private Sub ResetFormState()
    Dim Ctrl As Control
    
    ' Remove dynamically created controls
    RemoveDynamicControls
    
    ' Reset state variables
    mClickedButtonCaption = "-1"
    mClickedIndex = 0
    mAnswered = False
    mDefaultIndex = 0
    mCancelIndex = 0
    Erase mShortcuts
    mCheckboxShortcut = vbNullString
    Set mCheckbox = Nothing
    Set mEscapeButton = Nothing
    mButtonWidth = 0
    mButtonsTopPosition = 0
    mButtonsBottom = 0
    mButtonCount = 0
    mAutoCloseSeconds = 0
    mOnClose = vbNullString
    mCountdownStopped = False
    mSecondsLeft = 0
    mClosingByX = False
    mLabelCount = 0
    Set mIconEvents = Nothing
    Set mLinesFrame = Nothing
    Set mScrollButton = Nothing
    
    ' Reset event arrays
    ReDim ButtonsEventArray(1 To 1)
    ReDim LabelsEventArray(1 To 1)
End Sub

'=======================================================
' Sub: RemoveDynamicControls
' Purpose: Remove all dynamically created label and button controls
'
' Description:
'   Removes lb2.., lbInlineLink2.., btn#, btn##, lbAutoClose,
'   btnEscape, lbMeasure, imgTop and imgLine#.
'
' Usage:
'   RemoveDynamicControls
'=======================================================
Private Sub RemoveDynamicControls()
    Dim Ctrl As Control
    
    For Each Ctrl In Me.Controls
        Select Case True
            Case Ctrl.Name Like "lb#" And Ctrl.Name <> "lb1"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "lbInlineLink#" And Ctrl.Name <> "lbInlineLink1"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "lbInlineLink##"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "lb##"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "btn#"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "btn##"
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name = "lbAutoClose", Ctrl.Name = ESCAPE_BUTTON, Ctrl.Name = MEASURE_LABEL
                Me.Controls.Remove Ctrl.Name
            Case Ctrl.Name Like "imgLine#", Ctrl.Name Like "imgLine##", Ctrl.Name = "imgTop"
                Me.Controls.Remove Ctrl.Name
        End Select
    Next Ctrl
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word
'   template in STARTUP, an Excel .xlam) can never answer it, as one
'   reached through Application.Run could (tested 26-10-13). A project
'   without Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional
'   compilation in the banner) and the entries go to the Immediate
'   window (Debug.Print). No fallback when WriteLog fails: it handles
'   its own errors and never raises.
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
'   LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
'=======================================================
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
' END OF MODULE
'=======================================================
