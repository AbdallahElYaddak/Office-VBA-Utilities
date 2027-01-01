VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CalendarButtons"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Class: CalendarButtons
' Library: VBA-Utilities
' Purpose: The events of frmETRcalendar's labels (a control array)
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.3
' Platforms: Windows, Mac (untested)
'
' Description:
'   frmETRcalendar makes one of these per label and sets Control and
'   parent. It handles: a click on a day (puts the date in the form's
'   SelectedDate and hides it), on a month or a year (moves the form to
'   that month or year), and the mouse moving over a label (a coloured
'   border near its edge, the title bar's hover colour). Escape is not
'   handled here (labels have no key events): frmETRcalendar's Cancel
'   button, cmdEscape, hides the form.
'
' Usage:
'   Set ButtonsArray(i).Control = CBCtl     ' in frmETRcalendar
'   Set ButtonsArray(i).parent = Me
'
' Public Members:
'   Control - the MSForms.Label whose events this handles
'   Parent  - the frmETRcalendar it belongs to
'
' Control Naming Convention:
'   D1-D42  : Day labels (6 weeks x 7 days)
'   WD1-WD7 : Weekday header labels
'   M1-M12  : Month selection labels
'   Y1-Y12  : Year selection labels
'   lblXxx  : Title bar and navigation labels
'
' Dependencies:
'   - frmETRcalendar: CurMonth, CurYear, ThemeForeColor (Friend),
'     SelectedDate, ShowSpecificMonth, its labels
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.Label)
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
'                     the Office file: importing this module never
'                     sets it.
'
' Change Log:
'   v3.3 - 26-12-03
'       * NoBorder counts 7 weekday labels (WD1-WD7), not 42: hovering a
'         weekday header logged error -2147024809 at WD8.
'   v3.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v3.1 - 26-10-24
'       * Removed Control_KeyPress and KEY_ESCAPE: a label has no key
'         events, so it never ran. Escape is frmETRcalendar's (3.1)
'         Cancel button, cmdEscape.
'   v3.0 - 26-10-24
'       * Into VBA-Utilities. The hover edges (DAY_* / MO_* constants)
'         are this class's own; CurMonth, CurYear and the fore colour
'         come from the parent form (they were Public in
'         UserForm_Calendar). Month and year clicks act on parent, not
'         on frmETRcalendar's default instance.
'       * Escape hides the calendar instead of unloading it, so Display
'         can return the old date.
'       * Errors go to LogIt (NO_TOOLS_LOG pattern) instead of
'         Debug.Print.
'   v2.0 - November 2025
'       * Added comprehensive error handling
'       * Split large procedures into single-purpose functions
'       * Added module-level constants for stand-alone use
'       * Added helper functions for cleaner code
'       * Added complete documentation
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/CalendarButtons.txt (VBA-Utilities repo)
'=======================================================


'-------------------------------------------------------------------------------
' MODULE-LEVEL CONSTANTS (Stand-alone tool - constants kept within module)
'-------------------------------------------------------------------------------

Private Const MODULE_NAME As String = "CalendarButtons"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Hover edges of the day labels and of the month / year labels
Private Const DAY_XMAX As Integer = 20
Private Const DAY_XMIN As Integer = 2
Private Const DAY_YMAX As Double = 15.75
Private Const DAY_YMIN As Integer = 2
Private Const MO_XMAX As Integer = 38
Private Const MO_XMIN As Integer = 2
Private Const MO_YMAX As Double = 15.75
Private Const MO_YMIN As Integer = 2

' Hover highlight color (bright green) - RGB(73, 255, 60)
Private Const CAL_HOVER_COLOR As Long = &H3CFF49

' Control counts for calendar grid
Private Const CAL_DAY_CONTROL_COUNT As Byte = 42
Private Const CAL_WEEKDAY_CONTROL_COUNT As Byte = 7
Private Const CAL_MONTH_YEAR_CONTROL_COUNT As Byte = 12

' Title bar control hover boundaries
Private Const TITLE_XMAX As Long = 68
Private Const TITLE_XMIN As Long = 2
Private Const TITLE_YMAX As Long = 10
Private Const TITLE_YMIN As Long = 2

' Control prefix identifiers
Private Const PREFIX_DAY As String = "D"
Private Const PREFIX_WEEKDAY As String = "W"
Private Const PREFIX_MONTH As String = "M"
Private Const PREFIX_YEAR As String = "Y"

'-------------------------------------------------------------------------------
' PUBLIC MEMBERS
'-------------------------------------------------------------------------------

' Label control with events - implements control array pattern
Public WithEvents Control As MSForms.label
Attribute Control.VB_VarHelpID = -1

' Reference to parent calendar form
Public Parent As frmETRcalendar

'-------------------------------------------------------------------------------
' EVENT HANDLERS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Sub: Control_Click
' Purpose: Handles click events on calendar controls
' Notes:
'   - Deals with showing/displaying controls and updating labels
'   - Routes to appropriate handler based on control type:
'     * Date labels (D1-D42): Selects date and closes form
'     * Year labels (Y1-Y12): Sets year and shows month selection
'     * Month labels (M1-M12): Sets month and shows day selection
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub Control_Click()
    On Error GoTo ErrorHandler
    
    ' Try to select a date first (applies to day labels with Tag set)
    If TrySelectDate() Then Exit Sub
    
    ' Route to appropriate handler based on control prefix
    Select Case GetControlPrefix(Control.Name)
        Case PREFIX_YEAR
            HandleYearClick
        Case PREFIX_MONTH
            HandleMonthClick
    End Select
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "Control_Click", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: Control_MouseMove
' Purpose: Handles mouse movement for hover effects
' Parameters:
'   Button - Mouse button state
'   Shift  - Shift key state
'   X - Mouse coordinates relative to control
'   Y - Mouse coordinates relative to control
' Notes:
'   - Title bar controls: Changes foreground color on hover
'   - Calendar controls: Shows border highlight on hover
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub Control_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, _
    ByVal x As Single, ByVal y As Single)
    On Error GoTo ErrorHandler
    
    If IsTitleBarControl(Control.Name) Then
        HandleTitleBarHover x, y
    Else
        HandleCalendarControlHover x, y
    End If
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "Control_MouseMove", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' CLICK HANDLER HELPER FUNCTIONS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Function: TrySelectDate
' Purpose: Attempts to select a date from the clicked control
' Returns: True if a date was selected, False otherwise
' Notes:
'   - Checks if control has a date Tag value
'   - Sets parent's SelectedDate and hides form if date found
' Usage:
'   x = TrySelectDate()
'-------------------------------------------------------------------------------
Private Function TrySelectDate() As Boolean
    On Error GoTo ErrorHandler
    
    TrySelectDate = False
    Parent.SelectedDate = ""
    
    If Len(Control.Tag) > 0 Then
        Parent.SelectedDate = Control.Tag
        Parent.Hide
        TrySelectDate = True
    End If
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "TrySelectDate", "Error " & Err.Number & ": " & Err.Description
    TrySelectDate = False
End Function

'-------------------------------------------------------------------------------
' Sub: HandleYearClick
' Purpose: Processes click on year selection label (Y1-Y12)
' Notes:
'   - Sets CurYear global variable from control caption
'   - Switches form to month selection view (MultiPage value 1)
'   - Updates title label and hides navigation arrows
' Usage:
'   HandleYearClick
'-------------------------------------------------------------------------------
Private Sub HandleYearClick()
    On Error GoTo ErrorHandler
    
    ' Only process if caption contains a year value
    If Len(Trim$(Control.Caption)) = 0 Then Exit Sub
    
    Parent.CurYear = Val(Control.Caption)
    
    With Parent
        .MPmainDisplay.value = 1        ' Switch to month selection page
        .lblTitleCurMY.Caption = Parent.CurYear
        .Label5.Caption = 2             ' Set navigation state
        .lblUP.Visible = False          ' Hide navigation arrows
        .lblDOWN.Visible = False
    End With
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "HandleYearClick", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: HandleMonthClick
' Purpose: Processes click on month selection label (M1-M12)
' Notes:
'   - Converts month abbreviation (JAN, FEB, etc.) to month number
'   - Sets CurMonth global variable
'   - Calls parent form's ShowSpecificMonth to display selected month
' Usage:
'   HandleMonthClick
'-------------------------------------------------------------------------------
Private Sub HandleMonthClick()
    On Error GoTo ErrorHandler
    
    Dim MonthNum As Integer
    MonthNum = GetMonthNumberFromAbbreviation(Control.Caption)
    
    If MonthNum > 0 Then
        Parent.CurMonth = MonthNum
        Parent.ShowSpecificMonth
    End If
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "HandleMonthClick", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' MOUSE MOVE HELPER FUNCTIONS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Function: IsTitleBarControl
' Purpose: Determines if a control is a title bar control
' Parameters:
'   ControlName - Name of the control to check
' Returns: True if control is a title bar control, False otherwise
' Usage:
'   x = IsTitleBarControl(ControlName)
'-------------------------------------------------------------------------------
Private Function IsTitleBarControl(ByVal ControlName As String) As Boolean
    On Error GoTo ErrorHandler
    
    Select Case ControlName
        Case "lblTitleCurMY", "lblUP", "lblDOWN", "lblUnload", "lblThemes"
            IsTitleBarControl = True
        Case Else
            IsTitleBarControl = False
    End Select
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "IsTitleBarControl", "Error " & Err.Number & ": " & Err.Description
    IsTitleBarControl = False
End Function

'-------------------------------------------------------------------------------
' Sub: HandleTitleBarHover
' Purpose: Handles hover effect for title bar controls
' Parameters:
'   X - Mouse coordinates relative to control
'   Y - Mouse coordinates relative to control
' Notes:
'   - Changes foreground color to highlight (green) when mouse is inside
'   - Restores original foreground color when mouse is at edges
' Usage:
'   HandleTitleBarHover x, y
'-------------------------------------------------------------------------------
Private Sub HandleTitleBarHover(ByVal x As Single, ByVal y As Single)
    On Error GoTo ErrorHandler
    
    If IsMouseAtControlEdge(x, y, TITLE_XMAX, TITLE_XMIN, TITLE_YMAX, TITLE_YMIN) Then
        Control.ForeColor = Parent.ThemeForeColor
    Else
        Control.ForeColor = CAL_HOVER_COLOR
    End If
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "HandleTitleBarHover", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: HandleCalendarControlHover
' Purpose: Handles hover effect for calendar grid controls (days, months, years)
' Parameters:
'   X - Mouse coordinates relative to control
'   Y - Mouse coordinates relative to control
' Notes:
'   - Shows single border when mouse is inside control
'   - Removes border when mouse is at edges
'   - Removes borders from sibling controls via NoBorder
' Usage:
'   HandleCalendarControlHover x, y
'-------------------------------------------------------------------------------
Private Sub HandleCalendarControlHover(ByVal x As Single, ByVal y As Single)
    On Error GoTo ErrorHandler
    
    Dim Prefix As String
    Dim ControlIndex As Byte
    Dim XMax As Long, XMin As Long
    Dim YMax As Long, YMin As Long
    
    Prefix = GetControlPrefix(Control.Name)
    
    ' Determine boundaries and control index based on prefix
    Select Case Prefix
        Case PREFIX_WEEKDAY
            ControlIndex = 0
            GetDayBoundaries XMax, XMin, YMax, YMin
            Prefix = "WD"   ' Use full prefix for weekday controls
            
        Case PREFIX_DAY
            ControlIndex = GetControlIndex(Control.Name)
            GetDayBoundaries XMax, XMin, YMax, YMin
            
        Case PREFIX_MONTH, PREFIX_YEAR
            ControlIndex = GetControlIndex(Control.Name)
            GetMonthYearBoundaries XMax, XMin, YMax, YMin
    End Select
    
    ' Apply or remove border based on mouse position
    If IsMouseAtControlEdge(x, y, XMax, XMin, YMax, YMin) Then
        Control.BorderStyle = fmBorderStyleNone
    Else
        Control.BorderStyle = fmBorderStyleSingle
        NoBorder ControlIndex, Prefix
    End If
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "HandleCalendarControlHover", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: NoBorder
' Purpose: Removes border from All sibling controls except the specified one
' Parameters:
'   SkipLabel - Index of label to skip (keep its border)
'   Prefix    - Control prefix (D, WD, M, or Y)
' Notes:
'   - Called when hovering to ensure only one control has border
' Usage:
'   NoBorder SkipLabel, Prefix
'-------------------------------------------------------------------------------
Private Sub NoBorder(ByVal SkipLabel As Byte, ByVal Prefix As String)
    On Error GoTo ErrorHandler
    
    Dim ControlNum As Byte
    Dim ControlCount As Byte
    
    ' Determine control count based on prefix
    Select Case Prefix
        Case PREFIX_DAY
            ControlCount = CAL_DAY_CONTROL_COUNT
        Case "WD"
            ControlCount = CAL_WEEKDAY_CONTROL_COUNT
        Case PREFIX_MONTH, PREFIX_YEAR
            ControlCount = CAL_MONTH_YEAR_CONTROL_COUNT
        Case Else
            Exit Sub
    End Select
    
    ' Remove border from All controls except SkipLabel
    For ControlNum = 1 To ControlCount
        If ControlNum <> SkipLabel Then
            Parent.Controls(Prefix & ControlNum).BorderStyle = fmBorderStyleNone
        End If
    Next ControlNum
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "NoBorder", "Error " & Err.Number & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' UTILITY HELPER FUNCTIONS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Function: GetControlPrefix
' Purpose: Extracts the prefix character from a control name
' Parameters:
'   ControlName - Full name of the control (e.g., "D15", "M3", "Y7")
' Returns: Single character prefix (e.g., "D", "M", "Y", "W")
' Usage:
'   x = GetControlPrefix(ControlName)
'-------------------------------------------------------------------------------
Private Function GetControlPrefix(ByVal ControlName As String) As String
    On Error GoTo ErrorHandler
    
    If Len(ControlName) > 0 Then
        GetControlPrefix = Left$(ControlName, 1)
    Else
        GetControlPrefix = ""
    End If
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "GetControlPrefix", "Error " & Err.Number & ": " & Err.Description
    GetControlPrefix = ""
End Function

'-------------------------------------------------------------------------------
' Function: GetControlIndex
' Purpose: Extracts the numeric index from a control name
' Parameters:
'   ControlName - Full name of the control (e.g., "D15", "M3", "Y7")
' Returns: Numeric index portion of the name
' Usage:
'   x = GetControlIndex(ControlName)
'-------------------------------------------------------------------------------
Private Function GetControlIndex(ByVal ControlName As String) As Byte
    On Error GoTo ErrorHandler
    
    If Len(ControlName) > 1 Then
        GetControlIndex = CByte(Right$(ControlName, Len(ControlName) - 1))
    Else
        GetControlIndex = 0
    End If
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "GetControlIndex", "Error " & Err.Number & ": " & Err.Description
    GetControlIndex = 0
End Function

'-------------------------------------------------------------------------------
' Function: GetMonthNumberFromAbbreviation
' Purpose: Converts a 3-letter month abbreviation to month number
' Parameters:
'   Abbreviation - Month abbreviation (e.g., "JAN", "FEB", etc.)
' Returns: Month number 1-12, or 0 if not recognized
' Usage:
'   x = GetMonthNumberFromAbbreviation(Abbreviation)
'-------------------------------------------------------------------------------
Private Function GetMonthNumberFromAbbreviation(ByVal Abbreviation As String) As Integer
    On Error GoTo ErrorHandler
    
    Select Case UCase$(Trim$(Abbreviation))
        Case "JAN": GetMonthNumberFromAbbreviation = 1
        Case "FEB": GetMonthNumberFromAbbreviation = 2
        Case "MAR": GetMonthNumberFromAbbreviation = 3
        Case "APR": GetMonthNumberFromAbbreviation = 4
        Case "MAY": GetMonthNumberFromAbbreviation = 5
        Case "JUN": GetMonthNumberFromAbbreviation = 6
        Case "JUL": GetMonthNumberFromAbbreviation = 7
        Case "AUG": GetMonthNumberFromAbbreviation = 8
        Case "SEP": GetMonthNumberFromAbbreviation = 9
        Case "OCT": GetMonthNumberFromAbbreviation = 10
        Case "NOV": GetMonthNumberFromAbbreviation = 11
        Case "DEC": GetMonthNumberFromAbbreviation = 12
        Case Else:  GetMonthNumberFromAbbreviation = 0
    End Select
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "GetMonthNumberFromAbbreviation", "Error " & Err.Number & ": " & Err.Description
    GetMonthNumberFromAbbreviation = 0
End Function

'-------------------------------------------------------------------------------
' Function: IsMouseAtControlEdge
' Purpose: Determines if mouse coordinates are at the edge of a control
' Parameters:
'   X - Current mouse coordinates
'   Y - Current mouse coordinates
'   XMax - Horizontal boundaries
'   XMin - Horizontal boundaries
'   YMax - Vertical boundaries
'   YMin - Vertical boundaries
' Returns: True if mouse is at or beyond edge boundaries
' Usage:
'   x = IsMouseAtControlEdge(x, y, XMax, XMin, YMax, YMin)
'-------------------------------------------------------------------------------
Private Function IsMouseAtControlEdge(ByVal x As Single, ByVal y As Single, _
    ByVal XMax As Long, ByVal XMin As Long, _
    ByVal YMax As Long, ByVal YMin As Long) As Boolean
    On Error GoTo ErrorHandler
    
    IsMouseAtControlEdge = (x >= XMax Or x <= XMin Or y <= YMin Or y >= YMax)
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "IsMouseAtControlEdge", "Error " & Err.Number & ": " & Err.Description
    IsMouseAtControlEdge = True
End Function

'-------------------------------------------------------------------------------
' Sub: GetDayBoundaries
' Purpose: Returns the hover boundary values for day controls
' Parameters (ByRef - output):
'   XMax, XMin - Horizontal boundaries
'   YMax, YMin - Vertical boundaries
' Notes:
'   - Uses global constants from UserForm_Calendar module
' Parameters:
'   XMax - (out) right hover edge of a day label
'   XMin - (out) left hover edge of a day label
'   YMax - (out) bottom hover edge of a day label
'   YMin - (out) top hover edge of a day label
' Usage:
'   GetDayBoundaries XMax, XMin, YMax, YMin
'-------------------------------------------------------------------------------
Private Sub GetDayBoundaries(ByRef XMax As Long, ByRef XMin As Long, _
    ByRef YMax As Long, ByRef YMin As Long)
    XMax = DAY_XMAX
    XMin = DAY_XMIN
    YMax = DAY_YMAX
    YMin = DAY_YMIN
End Sub

'-------------------------------------------------------------------------------
' Sub: GetMonthYearBoundaries
' Purpose: Returns the hover boundary values for month/year controls
' Parameters (ByRef - output):
'   XMax, XMin - Horizontal boundaries
'   YMax, YMin - Vertical boundaries
' Notes:
'   - Uses global constants from UserForm_Calendar module
' Parameters:
'   XMax - (out) right hover edge of a month or year label
'   XMin - (out) left hover edge of a month or year label
'   YMax - (out) bottom hover edge of a month or year label
'   YMin - (out) top hover edge of a month or year label
' Usage:
'   GetMonthYearBoundaries XMax, XMin, YMax, YMin
'-------------------------------------------------------------------------------
Private Sub GetMonthYearBoundaries(ByRef XMax As Long, ByRef XMin As Long, _
    ByRef YMax As Long, ByRef YMin As Long)
    XMax = MO_XMAX
    XMin = MO_XMIN
    YMax = MO_YMAX
    YMin = MO_YMIN
End Sub

'===============================================================================
' END OF CLASS MODULE
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in cannot answer it.
'   A project without Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional
'   compilation in the banner) and the entries go to the Immediate window.
'   There is no error trap: WriteLog handles its own errors. Read Err
'   before calling, as the usual "Error " & Err.Number argument does.
'   Its entries are marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "StartTimer", "Error " & Err.Number & ": " & Err.Description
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
