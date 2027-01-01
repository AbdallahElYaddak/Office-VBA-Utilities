VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmTimePicker 
   Caption         =   "Time Picker"
   ClientHeight    =   1530
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   2865
   OleObjectBlob   =   "frmTimePicker.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmTimePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Form: frmTimePicker
' Library: VBA-Utilities
' Purpose: A small dialog that lets the user pick a time of day
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.3
' Platforms: Windows, Mac (untested)
'
' Description:
'   Display shows the form modally with hour and minute spin buttons and
'   an AM/PM selector, set to the time it is given (or the current time),
'   and returns the time picked, formatted "h:mm AM/PM". Closing the form
'   with X returns the time it was given, unchanged, so a caller can write
'   the result back without testing for a cancel. What is done with the
'   time - a content control, a cell - is the caller's business.
'
' Controls:
'   - tbhTime: TextBox for hour display (1-12)
'   - sbhTime: SpinButton for hour adjustment
'   - tbmTime: TextBox for minute display (0-59)
'   - sbmTime: SpinButton for minute adjustment
'   - cbttTime: ComboBox for AM/PM selection
'   - btnSave: CommandButton to save and close
'
' Usage:
'   t = frmTimePicker.Display("2:30 PM")      ' "2:30 PM" again if closed with X
'   t = frmTimePicker.Display                 ' opens at the current time
'
' Module Variables:
'   Evs     - CtrlEvents wiring the spin buttons, validation and btnSave
'   mResult - the time Display returns: the picked one, or OldTime
'
' Dependencies:
'   - CtrlEvents: AddOkButton, MakeRequired, parent (version 4.0 or later)
'   - Indirectly: CtrlEvent (through CtrlEvents)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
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
'   v3.3 - 26-12-28
'       * A missing or wrong time shows CtrlEvents 4.0's pale red and red
'         border; ERROR_COLOR is gone.
'   v3.2 - 26-12-03
'       * Errors go to the log through LogIt (Tools_Log's WriteLog, or the
'         Immediate window with NO_TOOLS_LOG = 1), with the error number:
'         Display and btnSave_Click before their message box,
'         UserForm_Initialize and BuildFormattedTime instead of Debug.Print,
'         and the fallbacks of ParseTimeString and PopulateTimeControls.
'   v3.1 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v3.0 - 26-10-11
'       * Into VBA-Utilities, host-neutral: Display(OldTime) returns the
'         picked time (OldTime when closed with X) instead of writing a
'         content control; CCName and Load removed. The caller writes it.
'       * The TimeComponents type and the TimeFormat, ErrorColor and
'         TIME_* constants are private to the form.
'       * House banner and procedure blocks.
'   v2.1 - 26-10-10
'       * Header only: Tools_MappedControl is now Tools_Wd_MappedControl;
'         Platforms line added.
'   v2.0 - Nov 2025
'       * Added comprehensive module documentation
'       * Added proper error handling to All procedures
'       * Split complex logic into smaller functions
'       * Removed dead/commented code
'       * Moved magic strings to Global_Constants
'       * Improved time conversion logic with edge cases
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/frmTimePicker.txt (VBA-Utilities repo)
'=======================================================


'=======================================================
' TYPES AND CONSTANTS
'=======================================================

' Hour, minute and AM/PM of a time, as the controls show them
Private Type TimeComponents
    Hour As Long
    Minute As Long
    AMPM As String
End Type

' Format of the time Display returns
Private Const TIME_FORMAT As String = "h:mm AM/PM"
' Format and separator used to split a time into its parts
Private Const TIME_PARSE_FORMAT As String = "h:m:AM/PM"
Private Const TIME_SEPARATOR As String = ":"
Private Const TIME_PM As String = "PM"
' Name this form logs under
Private Const MODULE_NAME As String = "frmTimePicker"
' Tools_Log's LogLevel values, so LogIt compiles without Tools_Log
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
' Message box texts
Private Const TIME_PICKER_ERROR_TITLE As String = "Time Picker"
Private Const TIME_PICKER_SAVE_ERROR As String = "Error saving time: "
Private Const TIME_PICKER_LOAD_ERROR As String = "Error loading time picker: "

'=======================================================
' MODULE-LEVEL VARIABLES
'=======================================================

' Event handler collection for form controls
Private Evs As CtrlEvents

' The time Display returns
Private mResult As String

'=======================================================
' FORM LIFECYCLE
'=======================================================

'-------------------------------------------------------
' Sub: UserForm_Initialize
' Purpose: Wires the controls through CtrlEvents
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler

    Set Evs = New CtrlEvents
    Set Evs.Parent = Me

    ' Register OK button for validation-based enabling
    Evs.AddOkButton btnSave

    ' Mark time fields as required with error highlighting
    Evs.MakeRequired "Time"

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "UserForm_Initialize", _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: UserForm_QueryClose
' Purpose: Closing with X hides the form instead of unloading it, so
'          Display can still read mResult (which then holds OldTime)
' Parameters:
'   Cancel - set True to keep the form open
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

'=======================================================
' PUBLIC METHODS
'=======================================================

'-------------------------------------------------------
' Function: Display
' Purpose: Shows the picker modally and returns the time picked
'
' Description:
'   The controls start at OldTime, or at the current time when OldTime
'   is empty or not a time. btnSave returns the picked time; closing
'   with X returns OldTime exactly as given. The form is unloaded
'   before Display returns.
'
' Parameters:
'   OldTime - the time to start at, e.g. "2:30 PM" (optional; default
'             the current time). Also what a cancel returns.
'
' Returns:
'   String - the picked time as "h:mm AM/PM", or OldTime on cancel
'
' Usage:
'   t = frmTimePicker.Display(cc.Range.Text)
'-------------------------------------------------------
Public Function Display(Optional ByVal OldTime As String) As String
    On Error GoTo ErrorHandler

    Dim TimeParts As TimeComponents

    mResult = OldTime
    TimeParts = ParseTimeString(OldTime)
    PopulateTimeControls TimeParts

    Me.Show
    Display = mResult
    Unload Me
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "Display", "Error " & Err.Number & ": " & Err.Description & _
        " (OldTime """ & OldTime & """, returned unchanged)"
    Display = OldTime
    MsgBox TIME_PICKER_LOAD_ERROR & Err.Description, _
        vbExclamation, TIME_PICKER_ERROR_TITLE
End Function

'=======================================================
' EVENT HANDLERS
'=======================================================

'-------------------------------------------------------
' Sub: btnSave_Click
' Purpose: Keeps the picked time for Display and closes the form
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------
Private Sub btnSave_Click()
    On Error GoTo ErrorHandler

    Dim FormattedTime As String

    FormattedTime = BuildFormattedTime()

    If Len(FormattedTime) > 0 Then
        mResult = FormattedTime
    End If

    Me.Hide
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, "btnSave_Click", "Error " & Err.Number & ": " & Err.Description
    MsgBox TIME_PICKER_SAVE_ERROR & Err.Description, _
        vbExclamation, TIME_PICKER_ERROR_TITLE
End Sub

'=======================================================
' PRIVATE HELPER FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: ParseTimeString
' Purpose: Parses a time string into hour, minute, and
'          AM/PM components
' Parameters:
'   TimeString - Time string to parse (or empty for current time)
' Returns: TimeComponents - Structure with parsed values
' Usage:
'   x = ParseTimeString(TimeString)
'-------------------------------------------------------
Private Function ParseTimeString(ByVal TimeString As String) As TimeComponents
    On Error GoTo ErrorHandler

    Dim Result As TimeComponents
    Dim Parts() As String
    Dim TimeToFormat As Variant

    ' Default to current time if not provided
    If Len(TimeString) = 0 Then
        TimeToFormat = Now
    Else
        TimeToFormat = TimeString
    End If

    ' Split formatted time into components
    Parts = Split(Format(TimeToFormat, TIME_PARSE_FORMAT), TIME_SEPARATOR)

    ' Validate we have All three parts
    If UBound(Parts) >= 2 Then
        Result.Hour = CLng(Parts(0))
        Result.Minute = CLng(Parts(1))
        Result.AMPM = Parts(2)
    Else
        ' Fallback to current time on parse failure
        Result = GetCurrentTimeComponents()
    End If

    ParseTimeString = Result
    Exit Function

ErrorHandler:
    ' Return current time on any error
    LogIt LOG_WARNING, "ParseTimeString", "Error " & Err.Number & ": " & _
        Err.Description & " reading """ & TimeString & """; using the current time"
    ParseTimeString = GetCurrentTimeComponents()
End Function

'-------------------------------------------------------
' Function: GetCurrentTimeComponents
' Purpose: Returns the current time as TimeComponents
' Returns: TimeComponents - Current time values
' Usage:
'   x = GetCurrentTimeComponents()
'-------------------------------------------------------
Private Function GetCurrentTimeComponents() As TimeComponents
    Dim Result As TimeComponents
    Dim Parts() As String

    Parts = Split(Format(Now, TIME_PARSE_FORMAT), TIME_SEPARATOR)

    Result.Hour = CLng(Parts(0))
    Result.Minute = CLng(Parts(1))
    Result.AMPM = Parts(2)

    GetCurrentTimeComponents = Result
End Function

'-------------------------------------------------------
' Sub: PopulateTimeControls
' Purpose: Sets the form control values from parsed time
' Parameters:
'   TimeParts - TimeComponents structure with values
' Usage:
'   PopulateTimeControls TimeParts
'-------------------------------------------------------
Private Sub PopulateTimeControls(ByRef TimeParts As TimeComponents)
    On Error Resume Next

    ' Set textbox values
    tbhTime.Value = TimeParts.Hour
    tbmTime.Value = TimeParts.Minute
    cbttTime.Value = TimeParts.AMPM

    ' Sync spinbutton values with textboxes
    sbhTime.Value = TimeParts.Hour
    sbmTime.Value = TimeParts.Minute

    ' Only the last error is left in Err; one is enough to say so
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, "PopulateTimeControls", "Error " & Err.Number & _
            ": " & Err.Description & " setting " & TimeParts.Hour & ":" & _
            TimeParts.Minute & " " & TimeParts.AMPM
        Err.Clear
    End If
End Sub

'-------------------------------------------------------
' Function: BuildFormattedTime
' Purpose: Constructs a formatted time string from the
'          form control values
' Returns: String - Formatted time (e.g., "2:30 PM")
' Usage:
'   x = BuildFormattedTime()
'-------------------------------------------------------
Private Function BuildFormattedTime() As String
    On Error GoTo ErrorHandler

    Dim HourValue As Long
    Dim MinuteValue As Long
    Dim TimeValue As Date

    HourValue = CLng(tbhTime.Value)
    MinuteValue = CLng(tbmTime.Value)

    ' Convert 12-hour to 24-hour format for TimeSerial
    HourValue = ConvertTo24Hour(HourValue, cbttTime.Value)

    TimeValue = TimeSerial(HourValue, MinuteValue, 0)
    BuildFormattedTime = Format(TimeValue, TIME_FORMAT)
    Exit Function

ErrorHandler:
    BuildFormattedTime = vbNullString
    LogIt LOG_WARNING, "BuildFormattedTime", "Error " & Err.Number & ": " & _
        Err.Description & "; the time picked is not kept"
End Function

'-------------------------------------------------------
' Function: ConvertTo24Hour
' Purpose: Converts 12-hour format to 24-hour format
' Parameters:
'   Hour12 - Hour in 12-hour format (1-12)
'   AMPM - "AM" or "PM" indicator
' Returns: Long - Hour in 24-hour format (0-23)
' Usage:
'   x = ConvertTo24Hour(Hour12, AMPM)
'-------------------------------------------------------
Private Function ConvertTo24Hour(ByVal Hour12 As Long, _
    ByVal AMPM As String) As Long
    Dim Result As Long

    Result = Hour12

    If AMPM = TIME_PM Then
        ' PM: Add 12 unless it's 12 PM (noon)
        If Hour12 <> 12 Then
            Result = Hour12 + 12
        End If
    Else
        ' AM: 12 AM (midnight) becomes 0
        If Hour12 = 12 Then
            Result = 0
        End If
    End If

    ConvertTo24Hour = Result
End Function

'-------------------------------------------------------
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it. A project without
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
