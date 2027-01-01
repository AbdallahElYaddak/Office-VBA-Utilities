VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmInputBox 
   ClientHeight    =   2520
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5250
   OleObjectBlob   =   "frmInputBox.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmInputBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Compare Text
'===============================================================================
' Form: frmInputBox
' Library: VBA-Utilities
' Purpose: Custom InputBox replacement with password mode, cancel detection
'          and several fields in one prompt
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 5.1
' Platforms: Windows (UserFormStyler's Win32 window styling)
'
' Description:
'   Provides a customizable input dialog that extends the standard InputBox
'   functionality with:
'     - Password masking mode (auto-detected or manual), with an eye icon
'       that shows the text while it is held down
'     - Cancel detection: Cancel, Escape and the close button return Empty
'     - Keyboard shortcuts (Enter to confirm, Escape to cancel)
'     - A second prompt line (Prompt2) above the main one
'     - Sizing itself to what it shows
'     - DisplayMany: several fields in one prompt, each with its label
'       above it, its own default and its own password masking (with an
'       eye each). Enter moves to the next field and confirms on the last.
'       The extra fields are added at run time (tbField2.., lbField1..,
'       imgPWD2..) and reach the form through mFieldEvents' CtrlKeyDown /
'       CtrlMouseDown / CtrlMouseUp events.
'     - Required fields (Display's Required, DisplayMany's RequiredFields):
'       Ok, and Enter, stay greyed out while one is empty (CtrlEvents)
'   For a password prompt that passes a URL, two more buttons appear and
'   call hooks the project supplies: Reset PWD (InputBoxResetPassword) and
'   "Stop asking for every project" (InputBoxCancelAll). A project without
'   them simply never passes URL. DisplayMany given a URL and a masked
'   field shows Reset PWD, greyed out while field 1 (the user name) is
'   empty, and Cancel-all only with ShowCancelAll:=True. The hooks read
'   what is typed through FieldValue / FieldCount.
'
' Usage:
'   Dim Result As Variant
'   Result = frmInputBox.Display("Enter value:", "Title", "Default")
'   If IsEmpty(Result) Then
'       ' User cancelled
'   End If
'   Pwd = frmInputBox.Display(ProjectName, PasswordMode:=True, URL:=SiteURL)
'
'   Dim Login As Variant
'   Login = frmInputBox.DisplayMany("Sign in to the dashboard", _
'       Array("User name", "Password"), PasswordFields:=Array(False, True))
'   If Not IsEmpty(Login) Then Debug.Print Login(1), Login(2)
'   Login = frmInputBox.DisplayMany("Sign in", Array("User name", "Password"), _
'       PasswordFields:=Array(False, True), URL:=SiteURL)   ' with Reset PWD
'
'   ' In InputBoxResetPassword: the user name typed on a DisplayMany prompt
'   If Box.FieldCount > 1 Then UserName = Box.FieldValue(1)
'
' Module Variables:
'   mResult      - what Display / DisplayMany return: the input (an array
'                  for DisplayMany), or Empty on cancel
'   mURL         - the URL passed to Display / DisplayMany, handed to
'                  InputBoxResetPassword
'   mMany        - True while DisplayMany is showing the form
'   mFieldCount  - DisplayMany's number of fields
'   mFieldEvents - CtrlEvents wrapping the controls DisplayMany adds and
'                  the required fields, and greying Ok out (WithEvents:
'                  its key and mouse events drive the added fields)
'   mOkManaged   - True once btnOk is registered with mFieldEvents
'   FormStyler   - UserFormStyler giving the form its look
'
' Dependencies:
'   - UserFormStyler: FormatUserForm
'   - CtrlEvents: Add, Remove, Item, UserForm (wraps the fields DisplayMany
'     adds); AddOkButton, MakeRequired (required fields); events
'     CtrlKeyDown, CtrlMouseDown, CtrlMouseUp (version 4.0 or later)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: CtrlEvent (through CtrlEvents)
'   - Indirectly: Tools_Colors (through UserFormStyler)
'   - Host: Any
'   - Project supplies: only when it calls Display with PasswordMode and a
'     URL, or DisplayMany with a masked field and a URL -
'       Public Function InputBoxResetPassword(ByVal Box As frmInputBox, _
'           ByVal URL As String) As Boolean
'     (asks the server to reset the password and tells the user; True
'     closes the prompt, returning Empty) and
'       Public Sub InputBoxCancelAll(ByVal Box As frmInputBox)
'     (the user wants no more password prompts in this pass). Both are
'     called through Application.Run, passing this form. Type Box as the
'     project's own frmInputBox, never As Object: from an add-in (a Word
'     template in STARTUP, an Excel .xlam) the hooks are also found by
'     other files' prompts, and the type turns them away. Both must handle
'     their own errors - one raised inside shows VBA's error box.
'
' Controls Required:
'   - tbResponse (TextBox) - User input field
'   - lbMsg (Label) - Prompt message display
'   - lbMsg0 (Label) - Prompt2, above lbMsg
'   - lbPName (Label) - the Prompt in password mode
'   - btnOk (CommandButton) - Confirm button
'   - btnCancel (CommandButton) - Cancel button
'   - btnReset, btnCancelAll (CommandButton) - the password-reset hooks
'   - imgPWD (Image) - shows the password while held down
'   DisplayMany adds tbField2.., lbResponse (field 1's label), lbField2..
'   and imgPWD2.. at run time, copying tbResponse, lbMsg and imgPWD;
'   CtrlEvents adds reqBox<n> and reqTag<n>, the frame around required fields.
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
'   v5.1 - 26-12-28
'       * An empty required field is pale red with a red border instead of
'         having a red "*" (CtrlEvents 4.0); two or more in a row share a
'         frame titled "REQUIRED", and DisplayMany leaves room for its title.
'   v5.0 - 26-12-18
'       * The added fields' keys and eye clicks come through mFieldEvents'
'         events (Private WithEvents; mFieldEvents_CtrlKeyDown,
'         _CtrlMouseDown, _CtrlMouseUp). The Public hooks CtrlKeyDown,
'         CtrlMouseDown and CtrlMouseUp are gone. Needs CtrlEvents 3.0.
'   v4.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v4.4 - 26-10-24
'       * DisplayMany(..., URL, ShowCancelAll): with a URL and a masked
'         field, Reset PWD shows (greyed out while field 1 is empty);
'         Cancel-all only with ShowCancelAll:=True.
'       * New Public FieldValue(Index) and FieldCount: what is typed, for
'         the hooks.
'   v4.3 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v4.2 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v4.1 - 26-10-19
'       * Display(..., Required) and DisplayMany(..., RequiredFields): Ok
'         and Enter stay greyed out while a required field is empty.
'       * DisplayMany names field 1's label lbResponse (was lbField1).
'   v4.0 - 26-10-19
'       * Display returns a Variant: Empty on Cancel, Escape, the close
'         button, or a password reset that closes the prompt. Its
'         CanceledStr parameter is gone (Prompt2 and URL move up one).
'       * New DisplayMany(Prompt, FieldLabels, Title, FieldDefaults,
'         PasswordFields, Prompt2): several fields, a 1-based array back,
'         Empty on cancel. Error 5 when FieldDefaults or PasswordFields is
'         longer than FieldLabels.
'       * Public CtrlKeyDown / CtrlMouseDown / CtrlMouseUp: CtrlEvent's
'         hooks, used for the fields DisplayMany adds.
'       * Display fits the prompt to its text: the text box sits under the
'         prompt (or the buttons), not at a fixed 60pt below the top.
'   v3.1 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'       * The hooks are given the form: InputBoxResetPassword(ByVal Box As
'         frmInputBox, ByVal URL As String) and InputBoxCancelAll(ByVal Box
'         As frmInputBox). Typed as the project's own form, an add-in's hooks
'         turn away other files' prompts (type mismatch).
'   v3.0 - 26-10-11
'       * Into VBA-Utilities. Password reset and "stop asking" moved to
'         project hooks InputBoxResetPassword / InputBoxCancelAll
'         (Application.Run); their buttons show only when URL is passed.
'       * Logs through a private LogIt (Tools_Log optional). INPUT_*
'         constants private; default Title is the application's
'         name (was "Microsoft Word").
'       * btnCancelAll is in the .frx and used directly.
'       * Password prompt text typo fixed ("insert the your password").
'       * House banner.
'   Full wording and older entries: ChangeLogs/frmInputBox.txt (VBA-Utilities repo)
'===============================================================================

'===============================================================================
' CONSTANTS
'===============================================================================

Private Const MODULE_NAME As String = "frmInputBox"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Masking characters for password mode and normal mode
Private Const INPUT_PASSWORD_CHAR As String = "*"
Private Const INPUT_NO_PASSWORD_CHAR As String = ""
' A Prompt or Title containing this turns password mode on by itself
Private Const INPUT_PASSWORD_KEYWORD As String = "password"

' The project's hooks, called through Application.Run
Private Const HOOK_RESET_PASSWORD As String = "InputBoxResetPassword"
Private Const HOOK_CANCEL_ALL As String = "InputBoxCancelAll"

' DisplayMany: names of the controls it adds, followed by the field number.
' Field 1's label is lbResponse instead: CtrlEvents finds a required box's
' label by its name (tbResponse -> lbResponse) to take it into the frame.
Private Const FIELD_BOX As String = "tbField"
Private Const FIELD_LABEL As String = "lbField"
Private Const FIELD_EYE As String = "imgPWD"
Private Const FIRST_LABEL As String = "lbResponse"
' Space below a prompt or field, and between a label and its box
Private Const FIELD_GAP As Single = 6
Private Const LABEL_GAP As Single = 2
' Extra space above the fields for the title of their REQUIRED frame
Private Const TITLE_GAP As Single = 6

'===============================================================================
' MODULE-LEVEL VARIABLES
'===============================================================================

' What Display / DisplayMany return: the input, or Empty on cancel
Private mResult As Variant

' The URL passed to Display, for InputBoxResetPassword
Private mURL As String

' DisplayMany: on, its number of fields, and the wrappers of what it adds
Private mMany As Boolean
Private mFieldCount As Long
Private WithEvents mFieldEvents As CtrlEvents
' True once btnOk is registered with mFieldEvents (a required field)
Private mOkManaged As Boolean

Private FormStyler As New UserFormStyler

'===============================================================================
' BUTTON EVENT HANDLERS
'===============================================================================
'-------------------------------------------------------------------------------
' Sub: FitFormToContents
' Purpose: Grow or shrink the form so everything visible fits inside it
'
' Description:
'   A UserForm's Height includes the title bar and borders, so a control is
'   off the bottom well before its Top reaches that number - on this form the
'   usable area is 103.5pt of a 132.75pt Height. Two things need more than the
'   designer leaves: btnCancelAll under the text box, and lbMsg once a long
'   Prompt2 has pushed it down.
'
'   Rather than pick a taller fixed size, take the lowest visible edge and add
'   the chrome this form reports right now - Height minus InsideHeight, which
'   varies with the Windows theme and is not worth hard-coding. Hidden
'   controls are ignored, so the form is no taller than what is on it: with
'   btnCancelAll hidden it comes out slightly shorter than the designer size.
'
'   Called before Show, so StartUpPosition centres the final size.
' Usage:
'   FitFormToContents
'-------------------------------------------------------------------------------
Private Sub FitFormToContents()
    Const BOTTOM_MARGIN As Single = 6

    Dim c As Control
    Dim Lowest As Single
    Dim Chrome As Single

    On Error GoTo ErrorHandler

    For Each c In Me.Controls
        If c.Visible Then
            If c.Top + c.Height > Lowest Then Lowest = c.Top + c.Height
        End If
    Next c
    If Lowest <= 0 Then Exit Sub

    Chrome = Me.Height - Me.InsideHeight
    If Chrome <= 0 Then Exit Sub          ' not measurable yet; leave it alone

    Me.Height = Lowest + BOTTOM_MARGIN + Chrome
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "FitFormToContents", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: btnCancelAll_Click
' Purpose: Cancels this prompt and tells the project to ask no more
'
' Description:
'   Calls the project's InputBoxCancelAll, passing this form, then closes
'   like Cancel. A missing hook, or another project's (typed for its own
'   form), is logged as a warning. The button shows only for a password
'   prompt given a URL.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub btnCancelAll_Click()
    Dim ErrText As String

    On Error Resume Next
    Application.Run HOOK_CANCEL_ALL, Me
    If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
    If Len(ErrText) > 0 Then
        LogIt LOG_WARNING, "btnCancelAll_Click", HOOK_CANCEL_ALL & " failed or is missing - " & ErrText & _
            " (expected: Public Sub " & HOOK_CANCEL_ALL & "(ByVal Box As frmInputBox))"
    End If

    mResult = Empty
    Me.Hide
End Sub

'-------------------------------------------------------------------------------
' Sub: btnReset_Click
' Purpose: Hands a password reset to the project's InputBoxResetPassword
'
' Description:
'   The hook, given this form and the URL, does the reset and tells the
'   user how it went. When it returns True the prompt closes as a cancel;
'   otherwise it stays open. A missing hook, or another project's (typed
'   for its own form), is logged as a warning.
'   The button shows only for a password prompt given a URL.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub btnReset_Click()
    Dim Done As Boolean
    Dim ErrText As String

    On Error Resume Next
    Done = Application.Run(HOOK_RESET_PASSWORD, Me, mURL)
    If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
    If Len(ErrText) > 0 Then
        LogIt LOG_WARNING, "btnReset_Click", HOOK_RESET_PASSWORD & " failed or is missing - " & ErrText & _
            " (expected: Public Function " & HOOK_RESET_PASSWORD & "(ByVal Box As frmInputBox, " & _
            "ByVal URL As String) As Boolean)"
        Exit Sub
    End If

    If Done Then
        mResult = Empty
        Me.Hide
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: btnCancel_Click
' Purpose: Handles Cancel button click - returns Empty and closes the form
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub btnCancel_Click()
    On Error GoTo ErrorHandler

    mResult = Empty
    Me.Hide

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "btnCancel_Click", "Error " & Err.Number & ": " & Err.Description
    mResult = Empty
    Me.Hide
End Sub

'-------------------------------------------------------------------------------
' Sub: btnOk_Click
' Purpose: Handles OK button click - captures user input and closes form
'
' Description:
'   Display gets the text box's text; DisplayMany a 1-based array of every
'   field's text. Does nothing while Ok is greyed out (Enter calls it
'   directly).
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub btnOk_Click()
    Dim Values() As String
    Dim i As Long

    On Error GoTo ErrorHandler

    ' Enter calls this directly; a greyed-out Ok (a required field still
    ' empty) must not submit that way either.
    If Not btnOk.Enabled Then Exit Sub

    If mMany Then
        ReDim Values(1 To mFieldCount)
        For i = 1 To mFieldCount
            Values(i) = FieldBox(i).Text
        Next i
        mResult = Values
    Else
        mResult = CStr(tbResponse.Text)
    End If
    Me.Hide

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "btnOk_Click", "Error " & Err.Number & ": " & Err.Description
    Me.Hide
End Sub

'===============================================================================
' PUBLIC INTERFACE
'===============================================================================

'-------------------------------------------------------------------------------
' Function: Display
' Purpose: Main entry point - shows input dialog and returns user input
'
' Parameters:
'   Prompt       - Message to display to the user (required). In password
'                  mode it is shown under "Please insert your password for:"
'   Title        - Form caption (optional, defaults to the application's name)
'   Default      - Default value in textbox (optional, defaults to empty)
'   PasswordMode - True to mask input, False for normal, omit for auto-detect
'                  ("password" in Prompt or Title)
'   Prompt2      - A second message above Prompt (optional)
'   URL          - For a password prompt: shows Reset PWD and Cancel-all,
'                  and is passed to InputBoxResetPassword (optional)
'   Required     - True: Ok (and Enter) stays greyed out while the text box
'                  is empty, so OK never returns "" (optional, default
'                  False)
'
' Returns:
'   Variant - the text typed (a String) if OK is clicked; Empty on Cancel,
'             Escape, the close button, or a password reset that closes
'             the prompt
'
' Usage:
'   Dim Password As Variant
'   Password = frmInputBox.Display("Enter password:", "Login", Required:=True)
'   If Not IsEmpty(Password) Then
'       ' Process password
'   End If
'-------------------------------------------------------------------------------
Public Function Display(ByVal Prompt As String, _
    Optional ByVal Title As String = vbNullString, _
    Optional ByVal Default As String = vbNullString, _
    Optional ByVal PasswordMode As Variant, _
    Optional ByVal Prompt2 As String = vbNullString, _
    Optional ByVal URL As String = vbNullString, _
    Optional ByVal Required As Boolean = False) As Variant
    On Error GoTo ErrorHandler
    mURL = URL
    If Len(Title) = 0 Then Title = Application.Name

    ' Empty unless OK is clicked
    mResult = Empty

    ' Configure form controls
    ConfigurePasswordMode PasswordMode, Prompt, Title
    ConfigureFormDisplay Prompt, Prompt2, Title, Default, CBool(PasswordMode)
    FitPrompt
    If Required Then MakeFieldRequired tbResponse

    ' Last, so it measures what the calls above decided to show.
    FitFormToContents

    ' Show form modally and return result
    Me.Show
    Display = mResult

    ' Clean up
    CleanupForm

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description
    Display = Empty
    CleanupForm
End Function

'-------------------------------------------------------------------------------
' Function: DisplayMany
' Purpose: Asks for several values in one prompt
'
' Description:
'   One field per entry of FieldLabels, top to bottom, each with its label
'   above it. Field 1 is the form's own text box; the others are added at
'   run time. Enter moves to the next field and confirms on the last one;
'   Escape cancels from any field. A masked field gets an eye that shows
'   the text while it is held down. No password caption here: that
'   belongs to Display's password prompt.
'
'   Given a URL and at least one masked field, Reset PWD shows under
'   Cancel and calls InputBoxResetPassword like Display's; field 1 is
'   taken to be the user name, so the button is greyed out while field 1
'   is empty. The hook reads it with FieldValue(1). Cancel-all shows below
'   the fields only with ShowCancelAll:=True as well.
'
'   FieldDefaults and PasswordFields are read by position, whatever their
'   lower bound, so Array(...) works; a shorter one leaves the remaining
'   fields blank / unmasked. A plain value, not an array, counts as one
'   entry. One longer than FieldLabels raises error 5 before the form
'   opens, naming the argument. It reaches the caller's On Error handler
'   under the VBE's default Error Trapping, "Break on Unhandled Errors";
'   under "Break in Class Module" VBA stops on the Err.Raise line here.
'
' Parameters:
'   Prompt         - heading above the fields. Required; "" for none.
'   FieldLabels    - the fields' labels, one entry per field; a plain
'                    String asks for one field. "" for an unlabelled field.
'                    Required.
'   Title          - form caption. Default: the application's name.
'   FieldDefaults  - each field's starting text. Default: all blank.
'   PasswordFields - True for each field to mask. Default: none masked.
'   Prompt2        - a second message above Prompt. Default: none.
'   RequiredFields - True for each field that must be filled in: Ok (and
'                    Enter on the last field) stays greyed out while one
'                    of them is empty, and a labelled one gets a red "*".
'                    Default: none required.
'   URL            - with a masked field: shows Reset PWD and is passed to
'                    InputBoxResetPassword. Default: none (no button).
'   ShowCancelAll  - True: with URL and a masked field, also shows
'                    "Stop asking for every project" (InputBoxCancelAll).
'                    Default False.
'
' Returns:
'   Variant - a 1-based String array, one entry per field, if OK is
'             clicked; Empty on Cancel, Escape, the close button, or a
'             password reset that closes the prompt
'
' Usage:
'   Dim Login As Variant
'   Login = frmInputBox.DisplayMany("Sign in", Array("User name", "Password"), _
'       FieldDefaults:=Array(LastUser), PasswordFields:=Array(False, True), _
'       RequiredFields:=Array(True, True))
'   If IsEmpty(Login) Then Exit Sub
'   UserName = Login(1): Password = Login(2)
'-------------------------------------------------------------------------------
Public Function DisplayMany(ByVal Prompt As String, ByVal FieldLabels As Variant, _
    Optional ByVal Title As String = vbNullString, _
    Optional ByVal FieldDefaults As Variant, _
    Optional ByVal PasswordFields As Variant, _
    Optional ByVal Prompt2 As String = vbNullString, _
    Optional ByVal RequiredFields As Variant, _
    Optional ByVal URL As String = vbNullString, _
    Optional ByVal ShowCancelAll As Boolean = False) As Variant
    Dim Labels As Variant
    Dim Defaults As Variant
    Dim Masks As Variant
    Dim Needed As Variant
    Dim FieldCount As Long
    Dim ErrText As String
    Dim AnyMasked As Boolean
    Dim NeededCount As Long
    Dim i As Long

    ' Checked before anything is shown; a bad argument is the caller's
    ' error, raised to the caller.
    If IsMissing(FieldDefaults) Then FieldDefaults = Empty
    If IsMissing(PasswordFields) Then PasswordFields = Empty
    If IsMissing(RequiredFields) Then RequiredFields = Empty
    FieldCount = EntryCount(FieldLabels)
    If FieldCount = 0 Then
        ErrText = "FieldLabels is an empty array"
    Else
        Labels = FieldArray(FieldLabels, "FieldLabels", FieldCount, vbNullString, ErrText)
        Defaults = FieldArray(FieldDefaults, "FieldDefaults", FieldCount, vbNullString, ErrText)
        Masks = FieldArray(PasswordFields, "PasswordFields", FieldCount, False, ErrText)
        Needed = FieldArray(RequiredFields, "RequiredFields", FieldCount, False, ErrText)
    End If
    If Len(ErrText) > 0 Then
        ' No CleanupForm first: unloading the form here loses ErrText, and the caller
        ' gets VBA's generic "Invalid procedure call or argument". The form stays loaded
        ' but untouched; the next Display / DisplayMany uses it and unloads it.
        Err.Raise 5, MODULE_NAME & ".DisplayMany", ErrText
    End If

    On Error GoTo ErrorHandler
    If Len(Title) = 0 Then Title = Application.Name
    mResult = Empty
    mMany = True
    mFieldCount = FieldCount
    mURL = URL

    ' Reset PWD / Cancel-all: a password field and a URL, as in Display.
    ' Set before LayoutFields, which places the fields below Reset PWD.
    For i = 1 To FieldCount
        If CBool(Masks(i)) Then AnyMasked = True
    Next i
    btnReset.Visible = AnyMasked And Len(mURL) > 0
    btnCancelAll.Visible = btnReset.Visible And ShowCancelAll

    ConfigureFormDisplay Prompt, Prompt2, Title, CStr(Defaults(1)), False
    For i = 1 To FieldCount
        If CBool(Needed(i)) Then NeededCount = NeededCount + 1
    Next i
    LayoutFields Prompt, Labels, Defaults, Masks, IIf(NeededCount > 1, TITLE_GAP, 0)
    For i = 1 To FieldCount
        If CBool(Needed(i)) Then MakeFieldRequired FieldBox(i)
    Next i
    UpdateResetButton
    FitFormToContents

    Me.Show
    DisplayMany = mResult
    CleanupForm
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "DisplayMany", "Error " & Err.Number & ": " & Err.Description
    DisplayMany = Empty
    CleanupForm
End Function

'-------------------------------------------------------------------------------
' Property: FieldCount
' Purpose: How many fields the prompt shows
'
' Description:
'   For the hooks, which are handed this form while it is open: more than
'   one means a DisplayMany prompt, whose field 1 is the user name.
'
' Returns:
'   Long - DisplayMany's number of fields; 1 for Display
'
' Usage:
'   If Box.FieldCount > 1 Then UserName = Box.FieldValue(1)
'-------------------------------------------------------------------------------
Public Property Get FieldCount() As Long
    If mMany Then
        FieldCount = mFieldCount
    Else
        FieldCount = 1
    End If
End Property

'-------------------------------------------------------------------------------
' Property: FieldValue
' Purpose: The text typed in one field right now
'
' Description:
'   For the hooks, which are handed this form while it is open. Fields are
'   numbered from 1, as DisplayMany returns them; Display's text box is
'   field 1. A number outside 1..FieldCount raises error 9 to the caller;
'   under the VBE's "Break in Class Module" VBA stops on the Err.Raise
'   line here instead (as DisplayMany's error 5 does).
'
' Parameters:
'   Index - the field number, 1-based. Required.
'
' Returns:
'   String - the field's text (a masked field's real text, not the "*")
'
' Usage:
'   UserName = Box.FieldValue(1)
'-------------------------------------------------------------------------------
Public Property Get FieldValue(ByVal Index As Long) As String
    If Index < 1 Or Index > FieldCount Then
        Err.Raise 9, MODULE_NAME & ".FieldValue", _
            "Field " & Index & " does not exist (1 to " & FieldCount & ")"
    End If
    FieldValue = FieldBox(Index).Text
End Property

'===============================================================================
' PRIVATE HELPER PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: ConfigurePasswordMode
' Purpose: Sets password masking based on explicit setting or keyword detection
'
' Parameters:
'   PasswordMode - Explicit Boolean, or Missing for auto-detection
'   Prompt       - Prompt text to scan for password keyword
'   Title        - Title text to scan for password keyword
'
' Notes:
'   If PasswordMode is not provided (IsMissing), the procedure auto-detects
'   password mode by checking if "password" appears in the Prompt or Title.
'   The Reset PWD and Cancel-all buttons show only when Display was given
'   a URL as well.
' Usage:
'   ConfigurePasswordMode PasswordMode, Prompt, Title
'-------------------------------------------------------------------------------
Private Sub ConfigurePasswordMode(ByRef PasswordMode As Variant, _
    ByVal Prompt As String, _
    ByVal Title As String)
    On Error GoTo ErrorHandler

    If IsMissing(PasswordMode) Then
        ' Auto-detect password mode from prompt or title
        PasswordMode = DetectPasswordKeyword(Prompt, Title)
    Else
        PasswordMode = CBool(PasswordMode)
    End If

    ' Apply password masking character
    If PasswordMode Then
        tbResponse.PasswordChar = INPUT_PASSWORD_CHAR
        imgPWD.Visible = True
        btnReset.Visible = (Len(mURL) > 0)
        btnCancelAll.Visible = (Len(mURL) > 0)
    Else
        tbResponse.PasswordChar = INPUT_NO_PASSWORD_CHAR
    End If

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "ConfigurePasswordMode", "Error " & Err.Number & ": " & Err.Description
    ' Default to no password mode on error
    tbResponse.PasswordChar = INPUT_NO_PASSWORD_CHAR
End Sub

'-------------------------------------------------------------------------------
' Sub: imgPWD_MouseDown
' Purpose: Shows the password while the eye icon is held down
' Parameters:
'   Button - the mouse button (unused)
'   Shift - Shift / Ctrl / Alt state (unused)
'   x - pointer position (unused)
'   y - pointer position (unused)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub imgPWD_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    tbResponse.PasswordChar = INPUT_NO_PASSWORD_CHAR
End Sub

'-------------------------------------------------------------------------------
' Sub: imgPWD_MouseUp
' Purpose: Masks the password again when the eye icon is released
' Parameters:
'   Button - the mouse button (unused)
'   Shift - Shift / Ctrl / Alt state (unused)
'   x - pointer position (unused)
'   y - pointer position (unused)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub imgPWD_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    tbResponse.PasswordChar = INPUT_PASSWORD_CHAR
End Sub

'-------------------------------------------------------------------------------
' Function: DetectPasswordKeyword
' Purpose: Checks if "password" appears in prompt or title text
'
' Parameters:
'   Prompt - Prompt text to search
'   Title  - Title text to search
'
' Returns:
'   Boolean - True if password keyword found, False otherwise
'
' Notes:
'   Uses case-insensitive comparison (Option Compare Text is set)
' Usage:
'   x = DetectPasswordKeyword(Prompt, Title)
'-------------------------------------------------------------------------------
Private Function DetectPasswordKeyword(ByVal Prompt As String, _
    ByVal Title As String) As Boolean
    On Error GoTo ErrorHandler

    Dim FoundInPrompt As Boolean
    Dim FoundInTitle As Boolean

    FoundInPrompt = (InStr(1, Prompt, INPUT_PASSWORD_KEYWORD, vbTextCompare) > 0)
    FoundInTitle = (InStr(1, Title, INPUT_PASSWORD_KEYWORD, vbTextCompare) > 0)

    DetectPasswordKeyword = FoundInPrompt Or FoundInTitle

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "DetectPasswordKeyword", "Error " & Err.Number & ": " & Err.Description
    DetectPasswordKeyword = False
End Function

'-------------------------------------------------------------------------------
' Sub: ConfigureFormDisplay
' Purpose: Sets up form caption, prompt message, and default value
'
' Parameters:
'   Prompt       - Message to display in the label
'   Prompt2      - Second message, above Prompt (shown when not empty)
'   Title        - Text for the form's title bar
'   Default      - Initial value for the textbox
'   PasswordMode - True: Prompt goes under the password caption
' Usage:
'   ConfigureFormDisplay Prompt, Prompt2, Title, Default, PasswordMode
'-------------------------------------------------------------------------------
Private Sub ConfigureFormDisplay(ByVal Prompt As String, ByVal Prompt2 As String, _
    ByVal Title As String, _
    ByVal Default As String, ByVal PasswordMode As Boolean)
    On Error GoTo ErrorHandler

    If Len(Prompt2) Then
        lbMsg0.Visible = True
        lbMsg0.Caption = Prompt2
        lbMsg0.AutoSize = True
        lbMsg.Top = lbMsg0.Top + lbMsg0.Height + 2
    End If

    If PasswordMode Then
        lbMsg.Caption = "Please insert your password for:"
        If Len(Prompt) Then
            lbPName.Caption = Prompt
            lbPName.Visible = True
        End If
    Else
        lbMsg.Caption = Prompt
        lbPName.Visible = False
    End If
    Me.Caption = Title
    tbResponse.Value = Default

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "ConfigureFormDisplay", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: FitPrompt
' Purpose: Display: fits the prompt to its text and puts the text box under it
'
' Description:
'   lbMsg is drawn 60pt tall, to hold a long prompt; a short one left a
'   gap above the text box, and a longer one was cut off. lbMsg is sized
'   to its text instead, lbPName (the password prompt's project name)
'   goes right under it, and tbResponse goes under whichever reaches
'   lowest: those two or the visible buttons beside them. imgPWD and
'   btnCancelAll move with tbResponse. Measured from where the controls
'   are now, after UserFormStyler has moved them.
'
' Usage:
'   FitPrompt                                 ' after ConfigureFormDisplay
'-------------------------------------------------------------------------------
Private Sub FitPrompt()
    Dim Lowest As Single
    Dim Delta As Single

    On Error GoTo ErrorHandler

    lbMsg.WordWrap = True
    lbMsg.AutoSize = True
    Lowest = lbMsg.Top + lbMsg.Height
    If lbPName.Visible Then
        lbPName.Top = Lowest + LABEL_GAP
        Lowest = lbPName.Top + lbPName.Height
    End If
    If btnCancel.Top + btnCancel.Height > Lowest Then Lowest = btnCancel.Top + btnCancel.Height
    If btnReset.Visible Then
        If btnReset.Top + btnReset.Height > Lowest Then Lowest = btnReset.Top + btnReset.Height
    End If

    Delta = Lowest + FIELD_GAP - tbResponse.Top
    tbResponse.Top = tbResponse.Top + Delta
    imgPWD.Top = imgPWD.Top + Delta
    btnCancelAll.Top = btnCancelAll.Top + Delta
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "FitPrompt", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Function: EntryCount
' Purpose: Number of entries in a DisplayMany argument
'
' Parameters:
'   Value - an array, or a plain value (one entry). Required.
'
' Returns:
'   Long - the array's length (0 for an empty one), or 1 for a plain value
'
' Usage:
'   FieldCount = EntryCount(FieldLabels)
'-------------------------------------------------------------------------------
Private Function EntryCount(ByVal Value As Variant) As Long
    If Not IsArray(Value) Then
        EntryCount = 1
        Exit Function
    End If
    On Error Resume Next                  ' Array() has UBound -1; Dim x() none
    EntryCount = UBound(Value) - LBound(Value) + 1
    If Err.Number <> 0 Or EntryCount < 0 Then EntryCount = 0
End Function

'-------------------------------------------------------------------------------
' Function: FieldArray
' Purpose: Turns a DisplayMany argument into a 1-based array of Count entries
'
' Description:
'   Entries are taken by position, whatever the argument's lower bound; the
'   ones it does not reach get Fill. Empty (the argument left out) gives
'   Fill throughout, and a plain value is the first entry. An argument with
'   more entries than Count leaves the result unset and says so in ErrText,
'   unless ErrText already holds an earlier argument's complaint.
'
' Parameters:
'   Value   - the argument. Required.
'   ArgName - its name, for the message. Required.
'   Count   - number of fields. Required.
'   Fill    - the value for entries the argument does not give. Required.
'   ErrText - receives the complaint. Required (ByRef).
'
' Returns:
'   Variant - a Variant array (1 To Count)
'
' Usage:
'   Masks = FieldArray(PasswordFields, "PasswordFields", 3, False, ErrText)
'-------------------------------------------------------------------------------
Private Function FieldArray(ByVal Value As Variant, ByVal ArgName As String, _
    ByVal Count As Long, ByVal Fill As Variant, ByRef ErrText As String) As Variant
    Dim Result() As Variant
    Dim Given As Long
    Dim i As Long

    ReDim Result(1 To Count)
    For i = 1 To Count
        Result(i) = Fill
    Next i

    If IsArray(Value) Then
        Given = EntryCount(Value)
        If Given > Count Then
            If Len(ErrText) = 0 Then
                ErrText = ArgName & " has " & Given & " entries, more than the " & _
                    Count & " in FieldLabels"
            End If
            Exit Function
        End If
        For i = 1 To Given
            Result(i) = Value(LBound(Value) + i - 1)
        Next i
    ElseIf Not IsEmpty(Value) Then
        Result(1) = Value
    End If
    FieldArray = Result
End Function

'-------------------------------------------------------------------------------
' Sub: LayoutFields
' Purpose: Builds DisplayMany's fields under the heading
'
' Description:
'   The heading (lbMsg) is fitted to its text, or hidden when Prompt is
'   empty. The first label goes below it and below the Ok / Cancel (and
'   Reset PWD) buttons, whichever reaches lower; a visible Cancel-all
'   goes under the last field. Each field is an optional label
'   (lbField<n>, a copy of lbMsg's look) over a text box: tbResponse for
'   field 1, a copy of it (tbField<n>) for the rest. A masked field gets
'   an eye where imgPWD sits on tbResponse: imgPWD itself for field 1, a
'   copy (imgPWD<n>) for the rest. The copies are wrapped in mFieldEvents,
'   so their keys and clicks reach CtrlKeyDown / CtrlMouseDown / Up.
'   Positions are taken from the controls as they are now, after
'   UserFormStyler has moved them, never from the designer's numbers.
'
' Parameters:
'   Prompt   - the heading text. Required.
'   Labels   - 1-based labels. Required.
'   Defaults - 1-based starting texts. Required.
'   Masks    - 1-based True/False per field. Required.
'   TitleGap - extra space above the first field. Required.
'
' Usage:
'   LayoutFields Prompt, Labels, Defaults, Masks, 0
'-------------------------------------------------------------------------------
Private Sub LayoutFields(ByVal Prompt As String, ByVal Labels As Variant, _
    ByVal Defaults As Variant, ByVal Masks As Variant, ByVal TitleGap As Single)
    Dim Ctl As MSForms.Control
    Dim Lb As MSForms.Label
    Dim Tb As MSForms.TextBox
    Dim Img As MSForms.Image
    Dim EyeLeft As Single
    Dim EyeTop As Single
    Dim NextTop As Single
    Dim i As Long

    Set mFieldEvents = New CtrlEvents

    ' Where the eye sits on its box, before tbResponse moves
    EyeLeft = imgPWD.Left - tbResponse.Left
    EyeTop = imgPWD.Top - tbResponse.Top

    NextTop = btnCancel.Top + btnCancel.Height
    If btnReset.Visible Then
        If btnReset.Top + btnReset.Height > NextTop Then NextTop = btnReset.Top + btnReset.Height
    End If
    If Len(Prompt) > 0 Then
        lbMsg.WordWrap = True
        lbMsg.AutoSize = True
        If lbMsg.Top + lbMsg.Height > NextTop Then NextTop = lbMsg.Top + lbMsg.Height
    Else
        lbMsg.Visible = False
    End If
    NextTop = NextTop + FIELD_GAP + TitleGap

    For i = 1 To mFieldCount
        If Len(CStr(Labels(i))) > 0 Then
            Set Ctl = Me.Controls.Add("Forms.Label.1", FieldLabelName(i), True)
            Set Lb = Ctl
            With Lb
                .Left = tbResponse.Left
                .Width = tbResponse.Width
                .Top = NextTop
                .BackStyle = lbMsg.BackStyle
                .ForeColor = lbMsg.ForeColor
                .Font.Name = lbMsg.Font.Name
                .Font.Size = lbMsg.Font.Size
                .WordWrap = True
                .Caption = CStr(Labels(i))
                .AutoSize = True
                NextTop = .Top + .Height + LABEL_GAP
            End With
        End If

        If i = 1 Then
            Set Tb = tbResponse
        Else
            Set Ctl = Me.Controls.Add("Forms.TextBox.1", FIELD_BOX & i, True)
            Set Tb = Ctl
            With Tb
                .Left = tbResponse.Left
                .Width = tbResponse.Width
                .Height = tbResponse.Height
                .BackColor = tbResponse.BackColor
                .ForeColor = tbResponse.ForeColor
                .BorderStyle = tbResponse.BorderStyle
                .BorderColor = tbResponse.BorderColor
                .SpecialEffect = tbResponse.SpecialEffect
                .Font.Name = tbResponse.Font.Name
                .Font.Size = tbResponse.Font.Size
            End With
            mFieldEvents.Add Ctl
        End If
        Tb.Top = NextTop
        Tb.TabIndex = i - 1
        Tb.Value = CStr(Defaults(i))
        If CBool(Masks(i)) Then
            Tb.PasswordChar = INPUT_PASSWORD_CHAR
        Else
            Tb.PasswordChar = INPUT_NO_PASSWORD_CHAR
        End If

        If CBool(Masks(i)) Then
            If i = 1 Then
                Set Img = imgPWD
            Else
                Set Ctl = Me.Controls.Add("Forms.Image.1", FIELD_EYE & i, True)
                Set Img = Ctl
                With Img
                    .Width = imgPWD.Width
                    .Height = imgPWD.Height
                    .BackStyle = imgPWD.BackStyle
                    .BackColor = imgPWD.BackColor
                    .BorderStyle = imgPWD.BorderStyle
                    .PictureSizeMode = imgPWD.PictureSizeMode
                    .PictureAlignment = imgPWD.PictureAlignment
                    .MousePointer = imgPWD.MousePointer
                    .ControlTipText = imgPWD.ControlTipText
                    Set .Picture = imgPWD.Picture
                End With
                mFieldEvents.Add Ctl
            End If
            Img.Left = Tb.Left + EyeLeft
            Img.Top = Tb.Top + EyeTop
            Img.Visible = True
        End If

        NextTop = Tb.Top + Tb.Height + FIELD_GAP
    Next i

    ' Cancel-all spans the form's width, so it goes under the last field
    If btnCancelAll.Visible Then btnCancelAll.Top = NextTop
End Sub

'-------------------------------------------------------------------------------
' Function: FieldBox
' Purpose: DisplayMany's text box for one field
'
' Parameters:
'   Index - the field number, 1-based. Required.
'
' Returns:
'   MSForms.TextBox - tbResponse for field 1, tbField<Index> otherwise
'
' Usage:
'   FieldBox(2).SetFocus
'-------------------------------------------------------------------------------
Private Function FieldBox(ByVal Index As Long) As MSForms.TextBox
    If Index = 1 Then
        Set FieldBox = tbResponse
    Else
        Set FieldBox = Me.Controls(FIELD_BOX & Index)
    End If
End Function

'-------------------------------------------------------------------------------
' Function: FieldLabelName
' Purpose: DisplayMany's name for one field's label
'
' Parameters:
'   Index - the field number, 1-based. Required.
'
' Returns:
'   String - lbResponse for field 1 (tbResponse's label, as CtrlEvents
'            matches them), lbField<Index> otherwise
'
' Usage:
'   Set Ctl = Me.Controls.Add("Forms.Label.1", FieldLabelName(i), True)
'-------------------------------------------------------------------------------
Private Function FieldLabelName(ByVal Index As Long) As String
    If Index = 1 Then
        FieldLabelName = FIRST_LABEL
    Else
        FieldLabelName = FIELD_LABEL & Index
    End If
End Function

'-------------------------------------------------------------------------------
' Sub: MakeFieldRequired
' Purpose: Greys Ok out while this text box is empty
'
' Description:
'   Hands the box to mFieldEvents (CtrlEvents), created here when
'   DisplayMany has not already: the box is wrapped if it is not yet, Ok is
'   registered as the button to manage, and the box is made required
'   ("NotEmpty"). CtrlEvents then greys Ok out at once if the box starts
'   empty, and again on every change; an empty box is marked red, and boxes
'   that follow each other share a frame titled "REQUIRED", labels included
'   (lbResponse, lbField<n>). btnOk_Click ignores Enter while Ok is greyed
'   out.
'
' Parameters:
'   Box - tbResponse or a tbField<n>. Required.
'
' Usage:
'   MakeFieldRequired tbResponse
'-------------------------------------------------------------------------------
Private Sub MakeFieldRequired(ByVal Box As MSForms.TextBox)
    Dim Ctl As MSForms.Control

    On Error GoTo ErrorHandler

    If mFieldEvents Is Nothing Then Set mFieldEvents = New CtrlEvents
    ' Set directly, not through Set .Parent, which would wrap every control
    ' on the form; CtrlEvents looks the box's label up through it.
    If mFieldEvents.UserForm Is Nothing Then Set mFieldEvents.UserForm = Me
    If Not mOkManaged Then
        mFieldEvents.AddOkButton btnOk
        mOkManaged = True
    End If

    ' tbField<n> is wrapped already (LayoutFields); tbResponse never is. Not asked of
    ' mFieldEvents: Item raises error 5 for a name it does not hold, and under the VBE's
    ' "Break in Class Module" that stops in CtrlEvents whatever On Error is set here.
    If Box Is tbResponse Then
        Set Ctl = Box
        mFieldEvents.Add Ctl
    End If

    mFieldEvents.MakeRequired Box.Name
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "MakeFieldRequired", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: NextFieldOrOk
' Purpose: Enter in a DisplayMany field: on to the next one, or Ok on the last
'
' Parameters:
'   Index - the field Enter was pressed in, 1-based. Required.
'
' Usage:
'   NextFieldOrOk 1
'-------------------------------------------------------------------------------
Private Sub NextFieldOrOk(ByVal Index As Long)
    If Index < mFieldCount Then
        FieldBox(Index + 1).SetFocus
    Else
        btnOk_Click
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: UpdateResetButton
' Purpose: DisplayMany: greys Reset PWD out while field 1 (the user name)
'          is empty
'
' Description:
'   Only on DisplayMany: Display's single field is the password itself,
'   and its Reset PWD stays enabled as before.
'
' Usage:
'   UpdateResetButton                         ' after the fields are filled
'-------------------------------------------------------------------------------
Private Sub UpdateResetButton()
    On Error GoTo ErrorHandler

    If mMany And btnReset.Visible Then btnReset.Enabled = (Len(tbResponse.Text) > 0)
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "UpdateResetButton", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: CleanupForm
' Purpose: Unloads the form and releases resources
'
' Notes:
'   Uses On Error Resume Next to ensure form is unloaded even if
'   an error occurs during the unload process. Each wrapper in
'   mFieldEvents refers back to the collection, so they are removed one by
'   one to let both go.
' Usage:
'   CleanupForm
'-------------------------------------------------------------------------------
Private Sub CleanupForm()
    Dim i As Long

    On Error Resume Next
    If Not mFieldEvents Is Nothing Then
        For i = mFieldEvents.Count To 1 Step -1
            mFieldEvents.Remove mFieldEvents(i).Name
        Next i
        Set mFieldEvents = Nothing
    End If
    Unload Me
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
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
'   before calling, as the usual "Error " & Err.Number argument does.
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
'   LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description
'-------------------------------------------------------------------------------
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

'===============================================================================
' KEYBOARD EVENT HANDLERS
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: tbResponse_KeyDown
' Purpose: Handles keyboard shortcuts in the input textbox
'
' Parameters:
'   KeyCode - The key that was pressed (MSForms.ReturnInteger)
'   Shift   - State of Shift, Ctrl, Alt keys (bitmask)
'
' Keyboard Shortcuts:
'   Enter  - Triggers OK action (confirms input); in DisplayMany with more
'            than one field, moves to field 2
'   Escape - Triggers Cancel action (discards input)
'
' Notes:
'   Setting KeyCode to 0 prevents the default beep on Enter key.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub tbResponse_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
    On Error GoTo ErrorHandler

    Select Case KeyCode.Value
        Case vbKeyReturn
            ' Prevent beep and trigger OK (DisplayMany: the next field)
            KeyCode = 0
            If mMany Then
                NextFieldOrOk 1
            Else
                btnOk_Click
            End If

        Case vbKeyEscape
            ' Trigger Cancel
            btnCancel_Click
    End Select

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "tbResponse_KeyDown", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: tbResponse_Change
' Purpose: DisplayMany: Reset PWD follows field 1 (greyed out while empty)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub tbResponse_Change()
    UpdateResetButton
End Sub

'===============================================================================
' CTRLEVENTS EVENTS (DisplayMany's added controls)
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: mFieldEvents_CtrlKeyDown
' Purpose: Enter and Escape in the text boxes DisplayMany adds
'
' Description:
'   mFieldEvents raises it for every key pressed in any text box it wraps -
'   tbResponse included, which has its own tbResponse_KeyDown - so only
'   tbField<n> is handled here. Traps its own errors: one let out would
'   show VBA's error box.
'
' Parameters:
'   CtrlName - the text box. Required.
'   KeyCode  - the key; set to 0 for Enter, to stop the beep. Required.
'   Shift    - Shift / Ctrl / Alt state (unused). Required.
'
' Usage:
'   (event handler - mFieldEvents raises it)
'-------------------------------------------------------------------------------
Private Sub mFieldEvents_CtrlKeyDown(ByVal CtrlName As String, ByVal KeyCode As MSForms.ReturnInteger, _
    ByVal Shift As Integer)
    On Error GoTo ErrorHandler

    If Not CtrlName Like FIELD_BOX & "#*" Then Exit Sub
    Select Case KeyCode.Value
        Case vbKeyReturn
            KeyCode = 0
            NextFieldOrOk CLng(Mid$(CtrlName, Len(FIELD_BOX) + 1))
        Case vbKeyEscape
            btnCancel_Click
    End Select
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "mFieldEvents_CtrlKeyDown", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: mFieldEvents_CtrlMouseDown
' Purpose: Shows a DisplayMany field's password while its eye is held down
'
' Description:
'   mFieldEvents raises it for every Image it wraps; only imgPWD<n> is
'   handled here (imgPWD has its own imgPWD_MouseDown). Traps its own
'   errors.
'
' Parameters:
'   CtrlName - the image. Required.
'   Button - the mouse button (unused). Required.
'   Shift - Shift / Ctrl / Alt state (unused). Required.
'   X - pointer position (unused). Required.
'   Y - pointer position (unused). Required.
'
' Usage:
'   (event handler - mFieldEvents raises it)
'-------------------------------------------------------------------------------
Private Sub mFieldEvents_CtrlMouseDown(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error GoTo ErrorHandler

    If Not CtrlName Like FIELD_EYE & "#*" Then Exit Sub
    FieldBox(CLng(Mid$(CtrlName, Len(FIELD_EYE) + 1))).PasswordChar = INPUT_NO_PASSWORD_CHAR
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "mFieldEvents_CtrlMouseDown", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: mFieldEvents_CtrlMouseUp
' Purpose: Masks a DisplayMany field's password again when its eye is released
'
' Description:
'   The counterpart of mFieldEvents_CtrlMouseDown; only imgPWD<n> is
'   handled here. Traps its own errors.
'
' Parameters:
'   CtrlName - the image. Required.
'   Button - the mouse button (unused). Required.
'   Shift - Shift / Ctrl / Alt state (unused). Required.
'   X - pointer position (unused). Required.
'   Y - pointer position (unused). Required.
'
' Usage:
'   (event handler - mFieldEvents raises it)
'-------------------------------------------------------------------------------
Private Sub mFieldEvents_CtrlMouseUp(ByVal CtrlName As String, ByVal Button As Integer, _
    ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    On Error GoTo ErrorHandler

    If Not CtrlName Like FIELD_EYE & "#*" Then Exit Sub
    FieldBox(CLng(Mid$(CtrlName, Len(FIELD_EYE) + 1))).PasswordChar = INPUT_PASSWORD_CHAR
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "mFieldEvents_CtrlMouseUp", "Error " & Err.Number & ": " & Err.Description
End Sub

'===============================================================================
' FORM EVENT HANDLERS
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UserForm_QueryClose
' Purpose: The close button (X) cancels, like the Cancel button
'
' Description:
'   The form is hidden rather than unloaded, so Display / DisplayMany
'   return Empty from a form that is still there to clean up.
'
' Parameters:
'   Cancel    - set True to keep the form from unloading. Required.
'   CloseMode - how the close started; only vbFormControlMenu is handled.
'               Required.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        btnCancel_Click
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_Initialize
' Purpose: Initializes the form when it is first loaded
'
' Notes:
'   UserFormStyler gives the form its look.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler

    FormStyler.FormatUserForm Me

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "UserForm_Initialize", "Error " & Err.Number & ": " & Err.Description
End Sub

'===============================================================================
' END OF MODULE
'===============================================================================
