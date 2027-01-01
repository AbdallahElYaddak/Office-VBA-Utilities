VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ButtonsEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Module: ButtonsEvents
' Library: VBA-Utilities
' Purpose: Event sink for dynamically created CommandButton, Label and
'          TextBox controls on a UserForm
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.5
' Platforms: Windows, Mac (untested)
'
' Description:
'   This class wraps MSForms controls (CommandButton, Label, TextBox) to
'   enable event handling for dynamically created control arrays.
'
'   When buttons or labels are created dynamically at runtime, VBA cannot
'   automatically wire up their events. This class acts as an intermediary,
'   capturing events and delegating them to the Parent form, late-bound:
'     Btn_Click -> Parent.ClickedButton btn.Caption
'     Btn_KeyPress, Btn_KeyDown (Alt + letter or digit)
'               -> Parent.ShortcutKey <the character>, only when
'                  ForwardKeys is True
'     Lb_Click  -> Parent.ClickedLabel lb.Tag
'     Tb_Change -> Parent.FilterAction
'   Only the callbacks for the controls actually set need to exist on
'   the Parent. frmMsgBox sets btn and lb; a filter form sets Tb.
'
' Usage:
'   1. Declare a Collection (or array) in the Parent form to hold instances
'   2. For each dynamic button/label/textbox created:
'      a. Create a new ButtonsEvents instance
'      b. Set the Parent property to the form (Me)
'      c. Set btn, lb or Tb to the control
'      d. Keep the instance alive (add it to the collection)
'
'   Private mButtonEvents As New Collection
'
'   Private Sub CreateDynamicButton()
'       Dim btnNew As MSForms.CommandButton
'       Dim evt As ButtonsEvents
'       Set btnNew = Me.Controls.Add("Forms.CommandButton.1", "btnDynamic")
'       btnNew.Caption = "Click Me"
'       Set evt = New ButtonsEvents
'       Set evt.parent = Me
'       Set evt.btn = btnNew
'       mButtonEvents.Add evt
'   End Sub
'
'   Public Sub ClickedButton(ByVal Caption As String)   ' on the Parent form
'       MsgBox "Button clicked: " & Caption
'   End Sub
'
' Module Variables:
'   Btn    - CommandButton being watched (WithEvents)
'   Tb     - TextBox being watched (WithEvents)
'   Lb     - Label being watched (WithEvents)
'   Parent - Form that receives the callbacks (late-bound Object)
'   ForwardKeys - True: pass the button's keys to Parent.ShortcutKey
'                 (default False, so other forms need no ShortcutKey)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.CommandButton,
'     MSForms.TextBox, MSForms.Label)
'   - Host: Any
'   - Project supplies: ClickedButton, ClickedLabel, FilterAction,
'     ShortcutKey (Public Subs on the parent form, called late-bound.
'     frmMsgBox defines ClickedButton, ClickedLabel and ShortcutKey; a
'     form that sets Tb must define FilterAction; one that sets
'     ForwardKeys must define ShortcutKey(ByVal KeyChar As String).)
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
'   v2.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.4 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.3 - 26-10-20
'       * ForwardKeys: Btn_KeyPress and Btn_KeyDown (Alt + letter or
'         digit) pass the key to Parent.ShortcutKey (frmMsgBox 2.5's
'         shortcut letters). Off by default.
'       * An error in an event handler is logged through LogIt (Tools_Log's
'         WriteLog; NO_TOOLS_LOG = 1 without it), not printed only under
'         a debug switch - which is gone.
'   v2.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v2.1 - 26-09-24
'       * Docs only: house banner below Option Explicit, procedure blocks
'         with Usage, Tb's declaration comment corrected. No code changed.
'   v2.0 - November 2025
'       * Added comprehensive module documentation
'       * Added error handling to event procedures
'       * Expanded single-line procedures to multi-line format
'       * Added Class_Initialize and Class_Terminate methods
'       * Added LogEventError helper procedure
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/ButtonsEvents.txt (VBA-Utilities repo)
'=======================================================

'===============================================================================
' PUBLIC WITHEVENTS CONTROL DECLARATIONS
'===============================================================================

' CommandButton control for event handling
Public WithEvents Btn As MSForms.CommandButton
Attribute btn.VB_VarHelpID = -1

' TextBox control for event handling
Public WithEvents Tb As MSForms.TextBox
Attribute Tb.VB_VarHelpID = -1

' Label control for event handling
Public WithEvents Lb As MSForms.label
Attribute lb.VB_VarHelpID = -1

' Reference to the Parent form that handles callbacks
Public Parent As Object

Private Const MODULE_NAME As String = "ButtonsEvents"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' True: btn's keys go to parent.ShortcutKey
Public ForwardKeys As Boolean

' KeyDown's Shift value for Alt alone (Shift 1, Ctrl 2, Alt 4)
Private Const ALT_MASK As Integer = 4

'===============================================================================
' CLASS LIFECYCLE METHODS
'===============================================================================

'=======================================================
' Sub: Class_Initialize
' Purpose: Initializes the class instance
'
' Description:
'   No special initialization is required for this class.
'
' Usage:
'   Set evt = New ButtonsEvents   ' runs automatically
'=======================================================
Private Sub Class_Initialize()
    ' No initialization required
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Releases the object references when the instance is destroyed
'
' Description:
'   Clears btn, lb and parent. Tb is not cleared here.
'
' Usage:
'   Set evt = Nothing   ' runs automatically
'=======================================================
Private Sub Class_Terminate()
    Set Btn = Nothing
    Set Lb = Nothing
    Set Parent = Nothing
End Sub

'===============================================================================
' EVENT HANDLERS
'===============================================================================

'=======================================================
' Sub: Btn_Click
' Purpose: Handles a click on the watched CommandButton
'
' Description:
'   Calls parent.ClickedButton with the button's Caption, so the
'   Parent can tell which button was clicked. Exits silently if
'   parent or btn is not set; errors go to LogEventError.
'
' Usage:
'   ' Raised by MSForms when the user clicks the button set in btn
'=======================================================
Private Sub Btn_Click()
    On Error GoTo ErrorHandler
    
    ' Validate required references
    If Parent Is Nothing Then Exit Sub
    If Btn Is Nothing Then Exit Sub
    
    ' Delegate to Parent form's callback
    Parent.ClickedButton Btn.Caption
    Exit Sub
    
ErrorHandler:
    LogEventError "btn_Click", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: Btn_KeyPress
' Purpose: Passes a character typed on the watched button to the Parent
'
' Description:
'   Only when ForwardKeys is True: calls parent.ShortcutKey with the
'   character. Control characters (Enter, Escape, Tab, Backspace) are
'   left to the form. Errors go to LogEventError.
'
' Parameters:
'   KeyAscii - the character typed. Required.
'
' Usage:
'   ' Raised by MSForms for a character typed while btn has the focus
'=======================================================
Private Sub Btn_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    On Error GoTo ErrorHandler

    If Not ForwardKeys Then Exit Sub
    If Parent Is Nothing Then Exit Sub
    If KeyAscii < 32 Then Exit Sub

    Parent.ShortcutKey ChrW$(KeyAscii)
    Exit Sub

ErrorHandler:
    LogEventError "btn_KeyPress", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: Btn_KeyDown
' Purpose: Passes Alt + a letter or digit on the watched button to the Parent
'
' Description:
'   Only when ForwardKeys is True, and only for Alt alone with A-Z or
'   0-9 (Alt gives no KeyPress): calls parent.ShortcutKey with the
'   character. Errors go to LogEventError.
'
' Parameters:
'   KeyCode - the key. Required.
'   Shift   - the Shift / Ctrl / Alt state. Required.
'
' Usage:
'   ' Raised by MSForms for a key pressed while btn has the focus
'=======================================================
Private Sub Btn_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error GoTo ErrorHandler

    If Not ForwardKeys Then Exit Sub
    If Parent Is Nothing Then Exit Sub
    If Shift <> ALT_MASK Then Exit Sub
    If (KeyCode >= vbKeyA And KeyCode <= vbKeyZ) Or (KeyCode >= vbKey0 And KeyCode <= vbKey9) Then
        Parent.ShortcutKey Chr$(KeyCode)
    End If
    Exit Sub

ErrorHandler:
    LogEventError "btn_KeyDown", Err.Number, Err.Description
End Sub

'=======================================================
' Sub: Lb_Click
' Purpose: Handles a click on the watched Label
'
' Description:
'   Calls parent.ClickedLabel with the label's Tag (the Tag holds
'   an identifier such as a URL, separate from the display text).
'   Exits silently if parent or lb is not set; errors go to
'   LogEventError.
'
' Usage:
'   ' Raised by MSForms when the user clicks the label set in lb
'=======================================================
Private Sub Lb_Click()
    On Error GoTo ErrorHandler
    
    ' Validate required references
    If Parent Is Nothing Then Exit Sub
    If Lb Is Nothing Then Exit Sub
    Debug.Print Lb.Name
    ' Delegate to Parent form's callback
    Parent.ClickedLabel Lb.Tag
    Exit Sub
    
ErrorHandler:
    LogEventError "lb_Click", Err.Number, Err.Description
End Sub

'===============================================================================
' PRIVATE HELPER METHODS
'===============================================================================

'=======================================================
' Sub: LogEventError
' Purpose: Logs an error raised in one of the event handlers
'
' Description:
'   Logs it at Error level through LogIt, with the button's caption
'   and the label's tag when they are set.
'
' Parameters:
'   ProcName  - name of the procedure where the error occurred. Required.
'   ErrNumber - the error number from Err.Number. Required.
'   ErrDesc   - the error description from Err.Description. Required.
'
' Usage:
'   LogEventError "Btn_Click", Err.Number, Err.Description
'=======================================================
Private Sub LogEventError(ByVal ProcName As String, ByVal ErrNumber As Long, _
    ByVal ErrDesc As String)
    Dim Text As String

    Text = "Error " & ErrNumber & ": " & ErrDesc
    On Error Resume Next                  ' btn / lb may be gone already
    If Not Btn Is Nothing Then Text = Text & " (button '" & Btn.Caption & "')"
    If Not Lb Is Nothing Then Text = Text & " (label tag '" & Lb.Tag & "')"
    On Error GoTo 0
    LogIt LOG_ERROR, ProcName, Text
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word
'   template in STARTUP, an Excel .xlam) can never answer it. A project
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
'   LogIt LOG_ERROR, "Btn_Click", "Error " & Err.Number & ": " & Err.Description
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

'===============================================================================
' END OF CLASS
'===============================================================================

'=======================================================
' Sub: Tb_Change
' Purpose: Handles a change of text in the watched TextBox
'
' Description:
'   Calls parent.FilterAction with no arguments. No error handling
'   and no check that parent is set.
'
' Usage:
'   ' Raised by MSForms when the text of the TextBox set in Tb changes
'=======================================================
Private Sub Tb_Change()
    Parent.FilterAction
End Sub
