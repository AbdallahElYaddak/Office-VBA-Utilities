VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmETRcalendar 
   Caption         =   "frmETRcalendar"
   ClientHeight    =   5895
   ClientLeft      =   30
   ClientTop       =   390
   ClientWidth     =   4560
   OleObjectBlob   =   "frmETRcalendar.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmETRcalendar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Form: frmETRcalendar
' Library: VBA-Utilities
' Purpose: A borderless calendar date picker with colour themes
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.4
' Platforms: Windows (UserFormStyler's Win32 window styling; the clock's
'            SafeTimer)
'
' Description:
'   A calendar to pick a date from: a month grid with today highlighted,
'   month and year pickers, a ticking clock, four colour themes (Venom,
'   MartianRed, ArcticBlue, Greyscale - the one chosen is remembered in
'   the registry under VBA-Utilities\Calendar), and a borderless window
'   that can be dragged. Clicking a day puts it, formatted with
'   ShortDateFormat, into SelectedDate and hides the form.
'   CtrlEvent uses it as the date picker for date text boxes when the
'   project defines DATEPICKER = 1.
'
' Usage:
'   d = frmETRcalendar.Display(tbDate.Value, "m/d/yyyy")  ' OldDate if closed
'   d = frmETRcalendar.Display                ' today, Windows' short date
'   ' older style, still works:
'   frmETRcalendar.SetDate = "3/15/2026": frmETRcalendar.Show
'   d = frmETRcalendar.SelectedDate: Unload frmETRcalendar
'
' Public Interface:
'   Display (Function)        - show, and return the date picked or OldDate
'   SetDate (Property Let)    - the date to open at ("" = today)
'   SelectedDate              - the day clicked, as ShortDateFormat
'   Caltheme (Property)       - the colour theme (CalendarThemes)
'   LongDateFormat (Property) - the title's date format
'   ShortDateFormat (Property)- the format of SelectedDate
'   PopulateCalendar, ShowSpecificMonth, HiglightCurMonthControl -
'                               called by CalendarButtons
'
' Module Variables:
'   mCurMonth, mCurYear  - the month on show (Friend CurMonth / CurYear)
'   mFromYear, mToYear   - the year picker's range
'   mBackColor ... mNotCurDateColor - the theme's colours
'   ButtonsArray         - a CalendarButtons per label, for its events
'   FormStyler           - UserFormStyler: no title bar, centred
'   mClock               - SafeTimer ticking the title bar's clock once a
'                          second, from Activate; released on unload,
'                          which stops it
'   mShowTime            - Display's ShowTime (True unless Display says)
'
' Dependencies:
'   - UserForm_Calendar: CalendarThemes, GetCalendarDateFormat
'   - CalendarButtons: one per label (Control, parent)
'   - SafeTimer: StartTimer, TimerCall (the clock)
'   - UserFormStyler: HideTitleBar, CenterUserForm
'   - Tools_DateTime: ParseDate
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: CtrlEvents (through UserFormStyler)
'   - Indirectly: Tools_Colors (through UserFormStyler)
'   - Indirectly: Tools_SafeTimerProc (through SafeTimer)
'   - Indirectly: TimerForm (through SafeTimer)
'   - Reference: Microsoft Forms 2.0 Object Library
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
'   v3.4 - 26-11-17
'       * Calls UserForm_Calendar.GetCalendarDateFormat (was GetDateFormat,
'         renamed in UserForm_Calendar 5.0).
'   v3.3 - 26-11-10
'       * Dependencies name Tools_SafeTimerProc (was LibTimers). No code change.
'   v3.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v3.1 - 26-10-24
'       * The clock runs on a SafeTimer the form owns (mClock) instead of
'         UserForm_Calendar's user32 timer: a project reset while the
'         calendar is open no longer leaves Windows calling code that is
'         gone.
'       * The clock is shown: lblTitleClock and lblTitleAMPM are visible
'         in the designer (they were hidden).
'       * Display has a new optional ShowTime (default True): False hides
'         the clock and starts no timer. The clock now starts on Activate.
'       * Escape closes the calendar (Display returns OldDate): a Cancel
'         button, cmdEscape, outside the visible area. CalendarButtons'
'         Escape handler never ran - labels have no key events.
'   v3.0 - 26-10-24
'       * Into VBA-Utilities. New Display(OldDate, DateFormat): returns
'         the date picked in DateFormat, or OldDate when the calendar is
'         closed (CtrlEvent 3.0 calls it).
'       * Closing - the close label, Escape, Alt+F4 - hides the form
'         instead of unloading it, so the caller can still read it.
'       * The clock ticks again: Initialize calls StartTimer (commented
'         out since add-in 3.24.9); any unload stops the timer.
'       * SetDate keeps a ShortDateFormat / LongDateFormat already set
'         (it reset both), and opens on today for text it cannot read
'         (it was left on 30/12/1899).
'       * The default ShortDateFormat is Windows' short date
'         (UserForm_Calendar.GetDateFormat), not one project's DateFormat constant
'         ("m/d/yyyy").
'       * The theme is remembered under VBA-Utilities\Calendar (was
'         another project's key): a theme chosen before shows
'         the default once.
'       * The month on show, the year range and the theme colours are
'         the form's own (they were Public in UserForm_Calendar);
'         CalendarButtons reaches them through the Friend properties
'         CurMonth, CurYear and ThemeForeColor. The form refers to itself
'         as Me, not through its default instance.
'       * Errors go to LogIt (NO_TOOLS_LOG pattern) instead of
'         Debug.Print.
'   v2.0 - Refactored for improved error handling and modularity
'       * Added comprehensive error handling to All procedures
'       * Split large procedures into single-purpose helpers
'       * Simplified weekday calculation logic
'       * Added module-level constants for magic numbers
'       * Added detailed documentation
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/frmETRcalendar.txt (VBA-Utilities repo)
'=======================================================

'===============================================================================
' MODULE-LEVEL CONSTANTS
'===============================================================================

Private Const MODULE_NAME As String = "frmETRcalendar"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Calendar grid dimensions
Private Const DAY_CONTROL_COUNT As Long = 42      ' 6 rows x 7 days
Private Const WEEKDAY_CONTROL_COUNT As Long = 7   ' Sunday through Saturday
Private Const MONTH_CONTROL_COUNT As Long = 12    ' January through December
Private Const YEAR_CONTROL_COUNT As Long = 12     ' Years displayed in year picker

' Date range limits
Private Const MIN_CALENDAR_YEAR As Long = 1919
Private Const MAX_CALENDAR_YEAR As Long = 2119

' Navigation mode constants (stored in Label5.Caption)
Private Const NAV_MODE_DAY As Long = 1
Private Const NAV_MODE_MONTH As Long = 2
Private Const NAV_MODE_YEAR As Long = 3

' The title's date format unless the caller sets LongDateFormat
Private Const DEFAULT_LONG_DATE_FORMAT As String = "dddd, mmm dd, yyyy"

' The clock's interval in milliseconds
Private Const CLOCK_INTERVAL_MS As Long = 1000

' Registry settings
Private Const REG_APP_NAME As String = "VBA-Utilities"
Private Const REG_SECTION As String = "Calendar"
Private Const REG_KEY_THEME As String = "Theme"

' Theme color constants - Venom
Private Const VENOM_BACK_COLOR As Long = &H454545       ' RGB(69, 69, 69)
Private Const VENOM_FORE_COLOR As Long = &HF8F8FC       ' RGB(252, 248, 248)
Private Const VENOM_CUR_DATE_COLOR As Long = &H87FF6    ' RGB(246, 127, 8)
Private Const VENOM_CUR_DATE_FORE As Long = &H0         ' RGB(0, 0, 0)
Private Const VENOM_NOT_CUR_COLOR As Long = &H5A5A5A    ' RGB(90, 90, 90)

' Theme color constants - MartianRed
Private Const MARTIAN_BACK_COLOR As Long = &H570        ' RGB(87, 0, 0)
Private Const MARTIAN_FORE_COLOR As Long = &H9292CB     ' RGB(203, 146, 146)
Private Const MARTIAN_CUR_DATE_COLOR As Long = &HF7B97A ' RGB(122, 185, 247)
Private Const MARTIAN_CUR_DATE_FORE As Long = &H0       ' RGB(0, 0, 0)
Private Const MARTIAN_NOT_CUR_COLOR As Long = &H740     ' RGB(116, 0, 0)

' Theme color constants - ArcticBlue
Private Const ARCTIC_BACK_COLOR As Long = &H5C302A      ' RGB(42, 48, 92)
Private Const ARCTIC_FORE_COLOR As Long = &HB3B3B3      ' RGB(179, 179, 179)
Private Const ARCTIC_CUR_DATE_COLOR As Long = &HF7B97A  ' RGB(122, 185, 247)
Private Const ARCTIC_CUR_DATE_FORE As Long = &H0        ' RGB(0, 0, 0)
Private Const ARCTIC_NOT_CUR_COLOR As Long = &H764742   ' RGB(66, 71, 118)

' Theme color constants - Greyscale
Private Const GREY_BACK_COLOR As Long = &HF0F0F0       ' RGB(240, 240, 240)
Private Const GREY_FORE_COLOR As Long = &H0            ' RGB(0, 0, 0)
Private Const GREY_CUR_DATE_COLOR As Long = &H87FF6    ' RGB(246, 127, 8)
Private Const GREY_CUR_DATE_FORE As Long = &H0         ' RGB(0, 0, 0)
Private Const GREY_NOT_CUR_COLOR As Long = &HE1E1E1    ' RGB(225, 225, 225)

'===============================================================================
' MODULE-LEVEL VARIABLES
'===============================================================================

' Public property for returning selected date
Public SelectedDate As String

' Private state variables
Private DateSet As Boolean
Private CurDate As Date
Private ThisDay As Integer
Private ThisMonth As Integer
Private ThisYear As Integer
Private ButtonsArray() As New CalendarButtons
Private NewXpos As Single
Private NewYpos As Single
Private Cal_theme As CalendarThemes
Private LdtFormat As String
Private SdtFormat As String
Private FormStyler As New UserFormStyler

' The title bar's clock: ticks every CLOCK_INTERVAL_MS while the form is
' loaded; Nothing when ShowTime is False (no timer at all)
Private WithEvents mClock As SafeTimer
Private mShowTime As Boolean

' Month and year on show (CalendarButtons reads and sets them through the
' Friend properties CurMonth and CurYear)
Private mCurMonth As Integer
Private mCurYear As Integer

' First and last year of the year picker's range
Private mFromYear As Integer
Private mToYear As Integer

' The theme's colours (SetThemeColors)
Private mBackColor As Long
Private mForeColor As Long
Private mCurDateColor As Long
Private mCurDateForeColor As Long
Private mNotCurDateColor As Long
'===============================================================================
' PUBLIC PROPERTIES
'===============================================================================

'-------------------------------------------------------------------------------
' Property: SetDate (Let)
' Purpose: Initialize the calendar with a specific date
' Parameters:
'   mDateStr - Date string to parse and display (empty = today's date)
' Usage:
'   frmETRcalendar.SetDate = mDateStr
'-------------------------------------------------------------------------------
Public Property Let SetDate(mDateStr As String)
    On Error GoTo ErrorHandler

    ' formats the caller set stay; defaults only where none is set
    If Len(LdtFormat) = 0 Then LdtFormat = DEFAULT_LONG_DATE_FORMAT
    If Len(SdtFormat) = 0 Then SdtFormat = GetCalendarDateFormat

    CurDate = Date
    If Len(mDateStr) > 0 Then
        ' ParseDate returns CDate(0) for text it cannot read: today, then
        CurDate = ParseDate(mDateStr, SdtFormat)
        If CurDate = CDate(0) Then CurDate = Date
    End If
    lblTitleCurDt.Caption = Format(CurDate, LdtFormat)

    ThisDay = Day(CurDate)
    ThisMonth = Month(CurDate)
    ThisYear = Year(CurDate)
    mCurYear = Year(CurDate)
    mCurMonth = Month(CurDate)
    
    PopulateCalendar CurDate
    DateSet = True
    
    Exit Property
ErrorHandler:
    HandleCalendarError "SetDate", Err.Number, Err.Description
End Property

'-------------------------------------------------------------------------------
' Function: Display
' Purpose: Shows the calendar and returns the date picked
'
' Description:
'   Opens at OldDate (read in DateFormat; today when it is empty or not a
'   date in that format) and waits. A click on a day returns that day in
'   DateFormat. Closing the calendar - its close label, Escape, Alt+F4 -
'   returns OldDate unchanged, so a caller can write the result back
'   without testing for a cancel. The form is unloaded before Display
'   returns. The theme and LongDateFormat are the form's own.
'
' Parameters:
'   OldDate    - the date to open at, as text in DateFormat (optional;
'                default today). Also what closing returns.
'   DateFormat - a Format pattern for OldDate and the result, e.g.
'                "m/d/yyyy" (optional; default the Windows short date,
'                UserForm_Calendar.GetCalendarDateFormat)
'   ShowTime   - True shows the ticking clock in the title bar; False
'                hides it and starts no timer at all (optional; default
'                True)
'
' Returns:
'   String - the date picked, in DateFormat, or OldDate
'
' Usage:
'   d = frmETRcalendar.Display(tbDate.Value, "m/d/yyyy")
'   d = frmETRcalendar.Display            ' today, Windows' format
'   d = frmETRcalendar.Display(tbDate.Value, "m/d/yyyy", ShowTime:=False)
'-------------------------------------------------------------------------------
Public Function Display(Optional ByVal OldDate As String, _
    Optional ByVal DateFormat As String, _
    Optional ByVal ShowTime As Boolean = True) As String
    On Error GoTo ErrorHandler

    Display = OldDate
    If Len(DateFormat) = 0 Then DateFormat = GetCalendarDateFormat
    SdtFormat = DateFormat
    SelectedDate = vbNullString
    SetDate = OldDate
    mShowTime = ShowTime                ' read by UserForm_Activate

    Me.Show
    If Len(SelectedDate) > 0 Then Display = SelectedDate

    Unload Me
    Exit Function

ErrorHandler:
    HandleCalendarError "Display", Err.Number, Err.Description
    On Error Resume Next
    Unload Me
End Function

'-------------------------------------------------------------------------------
' Property: LongDateFormat (Let/Get)
' Purpose: Set or get the long date display format for the title
' Parameters:
'   s - a Format pattern for the title's date, e.g. "dddd, mmm dd, yyyy"
' Usage:
'   frmETRcalendar.LongDateFormat = s
'-------------------------------------------------------------------------------
Public Property Let LongDateFormat(s As String)
    On Error GoTo ErrorHandler
    
    LdtFormat = s
    lblTitleCurDt.Caption = Format(CurDate, LdtFormat)
    
    Exit Property
ErrorHandler:
    HandleCalendarError "LongDateFormat Let", Err.Number, Err.Description
End Property

'-------------------------------------------------------------------------------
' Property: LongDateFormat (Get)
' Purpose: Reads LongDateFormat
' Returns: String
' Usage:
'   x = frmETRcalendar.LongDateFormat
'-------------------------------------------------------------------------------
Public Property Get LongDateFormat() As String
    LongDateFormat = LdtFormat
End Property

'-------------------------------------------------------------------------------
' Property: ShortDateFormat (Let/Get)
' Purpose: Set or get the short date format for returned values
' Parameters:
'   s - a Format pattern for SelectedDate, e.g. "dd/mm/yyyy"
' Usage:
'   frmETRcalendar.ShortDateFormat = s
'-------------------------------------------------------------------------------
Public Property Let ShortDateFormat(s As String)
    SdtFormat = s
End Property

'-------------------------------------------------------------------------------
' Property: ShortDateFormat (Get)
' Purpose: Reads ShortDateFormat
' Returns: String
' Usage:
'   x = frmETRcalendar.ShortDateFormat
'-------------------------------------------------------------------------------
Public Property Get ShortDateFormat() As String
    ShortDateFormat = SdtFormat
End Property

'-------------------------------------------------------------------------------
' Property: Caltheme (Let/Get)
' Purpose: Set or get the calendar color theme
' Parameters:
'   Theme - a CalendarThemes value (Venom, MartianRed, ArcticBlue, Greyscale)
' Usage:
'   frmETRcalendar.Caltheme = Theme
'-------------------------------------------------------------------------------
Public Property Let Caltheme(Theme As CalendarThemes)
    On Error GoTo ErrorHandler
    
    Cal_theme = Theme
    
    SetThemeColors Theme
    ApplyThemeToForm
    ApplyThemeToControls
    PopulateCalendar CurDate
    
    Exit Property
ErrorHandler:
    HandleCalendarError "Caltheme Let", Err.Number, Err.Description
End Property

'-------------------------------------------------------------------------------
' Property: Caltheme (Get)
' Purpose: Reads Caltheme
' Returns: CalendarThemes
' Usage:
'   x = frmETRcalendar.Caltheme
'-------------------------------------------------------------------------------
Public Property Get Caltheme() As CalendarThemes
    Caltheme = Cal_theme
End Property

'===============================================================================
' FRIEND PROPERTIES - for CalendarButtons
'===============================================================================

'-------------------------------------------------------------------------------
' Property: CurMonth (Get/Let)
' Purpose: The month on show; CalendarButtons sets it when a month is picked
' Parameters:
'   Value - month number, 1-12
' Usage:
'   parent.CurMonth = 3
' Returns: Integer
'-------------------------------------------------------------------------------
Friend Property Get CurMonth() As Integer
    CurMonth = mCurMonth
End Property

'-------------------------------------------------------------------------------
' Property: CurMonth (Let)
' Purpose: Sets CurMonth
' Parameters:
'   Value - month number, 1-12
' Usage:
'   CurMonth = Value
'-------------------------------------------------------------------------------
Friend Property Let CurMonth(ByVal Value As Integer)
    mCurMonth = Value
End Property

'-------------------------------------------------------------------------------
' Property: CurYear (Get/Let)
' Purpose: The year on show; CalendarButtons sets it when a year is picked
' Parameters:
'   Value - the year, e.g. 2026
' Usage:
'   parent.CurYear = 2026
' Returns: Integer
'-------------------------------------------------------------------------------
Friend Property Get CurYear() As Integer
    CurYear = mCurYear
End Property

'-------------------------------------------------------------------------------
' Property: CurYear (Let)
' Purpose: Sets CurYear
' Parameters:
'   Value - the year, e.g. 2026
' Usage:
'   CurYear = Value
'-------------------------------------------------------------------------------
Friend Property Let CurYear(ByVal Value As Integer)
    mCurYear = Value
End Property

'-------------------------------------------------------------------------------
' Property: ThemeForeColor (Get)
' Purpose: The theme's text colour, for CalendarButtons' hover reset
' Returns: Long - an RGB colour
' Usage:
'   Control.ForeColor = parent.ThemeForeColor
'-------------------------------------------------------------------------------
Friend Property Get ThemeForeColor() As Long
    ThemeForeColor = mForeColor
End Property

'===============================================================================
' THEME HELPER PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: SetThemeColors
' Purpose: Set module-level color variables based on selected theme
' Parameters:
'   Theme - CalendarThemes enum value
' Usage:
'   SetThemeColors Theme
'-------------------------------------------------------------------------------
Private Sub SetThemeColors(Theme As CalendarThemes)
    Select Case Theme
        Case CalendarThemes.Venom
            mBackColor = VENOM_BACK_COLOR
            mForeColor = VENOM_FORE_COLOR
            mCurDateColor = VENOM_CUR_DATE_COLOR
            mCurDateForeColor = VENOM_CUR_DATE_FORE
            mNotCurDateColor = VENOM_NOT_CUR_COLOR
            
        Case CalendarThemes.MartianRed
            mBackColor = MARTIAN_BACK_COLOR
            mForeColor = MARTIAN_FORE_COLOR
            mCurDateColor = MARTIAN_CUR_DATE_COLOR
            mCurDateForeColor = MARTIAN_CUR_DATE_FORE
            mNotCurDateColor = MARTIAN_NOT_CUR_COLOR
            
        Case CalendarThemes.ArcticBlue
            mBackColor = ARCTIC_BACK_COLOR
            mForeColor = ARCTIC_FORE_COLOR
            mCurDateColor = ARCTIC_CUR_DATE_COLOR
            mCurDateForeColor = ARCTIC_CUR_DATE_FORE
            mNotCurDateColor = ARCTIC_NOT_CUR_COLOR
            
        Case CalendarThemes.Greyscale
            mBackColor = GREY_BACK_COLOR
            mForeColor = GREY_FORE_COLOR
            mCurDateColor = GREY_CUR_DATE_COLOR
            mCurDateForeColor = GREY_CUR_DATE_FORE
            mNotCurDateColor = GREY_NOT_CUR_COLOR
    End Select
End Sub

'-------------------------------------------------------------------------------
' Sub: ApplyThemeToForm
' Purpose: Apply theme colors to form and frame backgrounds
' Usage:
'   ApplyThemeToForm
'-------------------------------------------------------------------------------
Private Sub ApplyThemeToForm()
    Me.BackColor = mBackColor
    FrameDay.BackColor = mBackColor
    FrameMonth.BackColor = mBackColor
    FrameYr.BackColor = mBackColor
    
    lblTitleCurDt.ForeColor = mCurDateColor
    lblTitleCurMY.ForeColor = mForeColor
    lblTitleCurMY.borderColor = mForeColor
    
    lblTitleClock.ForeColor = mForeColor
    lblTitleAMPM.ForeColor = mForeColor
    lblUnload.ForeColor = mForeColor
    lblThemes.ForeColor = mForeColor
    
    lblUP.ForeColor = mForeColor
    lblDOWN.ForeColor = mForeColor
End Sub

'-------------------------------------------------------------------------------
' Sub: ApplyThemeToControls
' Purpose: Apply theme colors to day, weekday, month, and year controls
' Usage:
'   ApplyThemeToControls
'-------------------------------------------------------------------------------
Private Sub ApplyThemeToControls()
    Dim i As Long
    
    ' Apply to day controls (D1 through D42)
    For i = 1 To DAY_CONTROL_COUNT
        With Me.Controls("D" & i)
            .ForeColor = mForeColor
            .borderColor = mForeColor
        End With
    Next i
    
    ' Apply to weekday controls (WD1 through WD7)
    For i = 1 To WEEKDAY_CONTROL_COUNT
        Me.Controls("WD" & i).ForeColor = mForeColor
    Next i
    
    ' Apply to month controls (M1 through M12)
    For i = 1 To MONTH_CONTROL_COUNT
        With Me.Controls("M" & i)
            .ForeColor = mForeColor
            .borderColor = mForeColor
        End With
    Next i
    
    ' Apply to year controls (Y1 through Y12)
    For i = 1 To YEAR_CONTROL_COUNT
        With Me.Controls("Y" & i)
            .ForeColor = mForeColor
            .borderColor = mForeColor
        End With
    Next i
End Sub

'===============================================================================
' EVENT HANDLERS
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UserForm_Initialize
' Purpose: Set up the calendar form on load
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error GoTo ErrorHandler
    
    RemoveLabelBorders
    FormStyler.HideTitleBar Me
    FormStyler.CenterUserForm
    SetupButtonEventArray
    InitializeClockDisplay
    mShowTime = True                    ' Display may turn the clock off; Activate starts it

    Me.ShortDateFormat = GetCalendarDateFormat
    SetDate = Format(Date, Me.ShortDateFormat)
    Me.LongDateFormat = "dddd, mmm dd, yyyy"
    
    Me.Caltheme = GetSetting(REG_APP_NAME, REG_SECTION, REG_KEY_THEME, 0)
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "UserForm_Initialize", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_Activate
' Purpose: Start the clock when the form is shown, unless Display's ShowTime
'          turned it off
'
' Description:
'   The clock starts here rather than in Initialize: Display runs only
'   after the form has loaded, so this is the first point at which
'   ShowTime is known. With ShowTime False no SafeTimer is made and the
'   clock labels are hidden. Showing the form again keeps a clock that
'   already runs.
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_Activate()
    On Error GoTo ErrorHandler

    Me.lblTitleClock.Visible = mShowTime
    Me.lblTitleAMPM.Visible = mShowTime
    If mShowTime Then
        If mClock Is Nothing Then
            InitializeClockDisplay
            Set mClock = New SafeTimer  ' the clock ticks (mClock_TimerCall)
            mClock.StartTimer CLOCK_INTERVAL_MS
        End If
    Else
        Set mClock = Nothing
    End If

    Exit Sub
ErrorHandler:
    HandleCalendarError "UserForm_Activate", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: cmdEscape_Click
' Purpose: Escape closes the calendar without picking a date (hides it)
'
' Description:
'   cmdEscape is the form's Cancel button, placed outside the visible
'   area with TabStop off, so Escape clicks it whichever control has the
'   focus. The labels have no key events of their own.
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub cmdEscape_Click()
    ' Hide, not Unload: Display (or a caller of Show) reads SelectedDate next
    Me.Hide
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_Terminate
' Purpose: Stop the clock on form close
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_Terminate()
    On Error Resume Next
    Set mClock = Nothing                ' releasing the SafeTimer kills it
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_QueryClose
' Purpose: Alt+F4 hides the calendar rather than unloading it; any unload
'          stops the clock's timer
'
' Parameters:
'   Cancel    - set True to keep the form loaded
'   CloseMode - vbFormControlMenu for Alt+F4 (the form has no title bar)
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    Else
        Set mClock = Nothing            ' releasing the SafeTimer kills it
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: mClock_TimerCall
' Purpose: Show the current time in the title bar, once a second
'
' Description:
'   SafeTimer raises it while Office processes messages - with the
'   calendar open, that is all the time. An error here would show VBA's
'   error box on every tick, so it is logged once and the clock stops.
'
' Parameters:
'   WTime   - tick time in ms (unused)
'   VarData - StartTimer's data (unused)
' Usage:
'   (event handler - raised by mClock)
'-------------------------------------------------------------------------------
Private Sub mClock_TimerCall(ByVal WTime As Long, ByRef VarData As Variant)
    On Error GoTo ErrorHandler
    InitializeClockDisplay
    Exit Sub
ErrorHandler:
    HandleCalendarError "mClock_TimerCall", Err.Number, Err.Description
    On Error Resume Next
    mClock.StartTimer 0
End Sub

'-------------------------------------------------------------------------------
' Sub: lblThemes_Click
' Purpose: Cycle through available themes when user clicks theme button
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub lblThemes_Click()
    On Error GoTo ErrorHandler
    
    Dim CurrentTheme As Byte
    
    CurrentTheme = GetSetting(REG_APP_NAME, REG_SECTION, REG_KEY_THEME, 0)
    CurrentTheme = CurrentTheme + 1
    
    If CurrentTheme > 3 Then CurrentTheme = 0
    
    Me.Caltheme = CurrentTheme
    Me.Repaint
    
    SaveSetting REG_APP_NAME, REG_SECTION, REG_KEY_THEME, CurrentTheme
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "lblThemes_Click", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: lblUnload_Click
' Purpose: Closes the calendar without picking a date (hides it)
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub lblUnload_Click()
    ' Hide, not Unload: Display (or a caller of Show) reads SelectedDate next
    Me.Hide
End Sub

'-------------------------------------------------------------------------------
' Sub: lblUP_Click
' Purpose: Navigate up (previous month or year range)
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub lblUP_Click()
    On Error GoTo ErrorHandler
    
    Select Case Val(Label5.Caption)
        Case NAV_MODE_DAY
            NavigatePreviousMonth
        Case NAV_MODE_MONTH
            ' Do nothing in month view
        Case NAV_MODE_YEAR
            NavigatePreviousYearRange
    End Select
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "lblUP_Click", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: lblDOWN_Click
' Purpose: Navigate down (next month or year range)
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub lblDOWN_Click()
    On Error GoTo ErrorHandler
    
    Select Case Val(Label5.Caption)
        Case NAV_MODE_DAY
            NavigateNextMonth
        Case NAV_MODE_MONTH
            ' Do nothing in month view
        Case NAV_MODE_YEAR
            NavigateNextYearRange
    End Select
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "lblDOWN_Click", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: lblTitleCurMY_Click
' Purpose: Toggle between day, month, and year selection views
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub lblTitleCurMY_Click()
    On Error GoTo ErrorHandler
    
    Select Case Val(Label5.Caption)
        Case NAV_MODE_DAY
            ShowMonthPicker
        Case NAV_MODE_MONTH
            ShowYearPicker
        Case NAV_MODE_YEAR
            ' Do nothing - already at year level
    End Select
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "lblTitleCurMY_Click", Err.Number, Err.Description
End Sub

'===============================================================================
' MOUSE EVENT HANDLERS FOR FORM DRAGGING
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UserForm_MouseDown
' Purpose: Remembers where a drag of the borderless form starts
' Parameters:
'   Button - the mouse button
'   Shift - Shift / Ctrl / Alt state
'   x - pointer position, horizontal
'   y - pointer position, vertical
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Button = 1 Then
        NewXpos = x
        NewYpos = y
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_MouseMove
' Purpose: Drags the form with the left button; resets the hover colours
' Parameters:
'   Button - the mouse button
'   Shift - Shift / Ctrl / Alt state
'   x - pointer position, horizontal
'   y - pointer position, vertical
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Button And 1 Then
        Me.Left = Me.Left + (x - NewXpos)
        Me.Top = Me.Top + (y - NewYpos)
    End If
    
    ResetControlColors
End Sub

'-------------------------------------------------------------------------------
' Sub: Frame1_MouseDown
' Purpose: Remembers where a drag of the borderless form starts
' Parameters:
'   Button - the mouse button
'   Shift - Shift / Ctrl / Alt state
'   x - pointer position, horizontal
'   y - pointer position, vertical
' Usage:
'   (event handler - raised by the control or form)
'-------------------------------------------------------------------------------
Private Sub Frame1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Button = 1 Then
        NewXpos = x
        NewYpos = y
    End If
End Sub

'===============================================================================
' NAVIGATION PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: NavigatePreviousMonth
' Purpose: Move calendar display to previous month
' Usage:
'   NavigatePreviousMonth
'-------------------------------------------------------------------------------
Private Sub NavigatePreviousMonth()
    Dim NewDate As Date
    
    NewDate = DateSerial(mCurYear, mCurMonth, 0)
    
    If NewDate >= DateSerial(MIN_CALENDAR_YEAR, 1, 1) Then
        CurDate = NewDate
        PopulateCalendar CurDate
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: NavigateNextMonth
' Purpose: Move calendar display to next month
' Usage:
'   NavigateNextMonth
'-------------------------------------------------------------------------------
Private Sub NavigateNextMonth()
    Dim NewDate As Date
    
    NewDate = DateAdd("m", 1, DateSerial(mCurYear, mCurMonth, 1))
    
    If NewDate <= DateSerial(MAX_CALENDAR_YEAR, 12, 31) Then
        CurDate = NewDate
        PopulateCalendar CurDate
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: NavigatePreviousYearRange
' Purpose: Move year picker to previous 12-year range
' Usage:
'   NavigatePreviousYearRange
'-------------------------------------------------------------------------------
Private Sub NavigatePreviousYearRange()
    Dim NewEndYear As Integer
    Dim i As Long
    
    If mFromYear <= MIN_CALENDAR_YEAR Then Exit Sub
    
    mToYear = mFromYear - 1
    NewEndYear = mFromYear - 1
    
    ClearYearControls
    
    For i = YEAR_CONTROL_COUNT To 1 Step -1
        If NewEndYear >= MIN_CALENDAR_YEAR Then
            SetYearControlValue i, NewEndYear
            NewEndYear = NewEndYear - 1
        End If
    Next i
    
    mFromYear = NewEndYear + 1
    lblTitleCurMY.Caption = (NewEndYear + 1) & " - " & mToYear
End Sub

'-------------------------------------------------------------------------------
' Sub: NavigateNextYearRange
' Purpose: Move year picker to next 12-year range
' Usage:
'   NavigateNextYearRange
'-------------------------------------------------------------------------------
Private Sub NavigateNextYearRange()
    Dim NewStartYear As Integer
    Dim i As Long
    
    mToYear = Val(Split(lblTitleCurMY.Caption, "-")(1))
    
    If mToYear >= MAX_CALENDAR_YEAR Then Exit Sub
    
    mFromYear = mToYear + 1
    NewStartYear = mToYear + 1
    
    ClearYearControls
    
    For i = 1 To YEAR_CONTROL_COUNT
        If NewStartYear < MAX_CALENDAR_YEAR Then
            SetYearControlValue i, NewStartYear
            NewStartYear = NewStartYear + 1
        ElseIf NewStartYear = MAX_CALENDAR_YEAR Then
            Me.Controls("Y" & i).Caption = NewStartYear
            NewStartYear = NewStartYear + 1
        End If
    Next i
    
    If NewStartYear = MAX_CALENDAR_YEAR Then
        mToYear = NewStartYear
    Else
        mToYear = NewStartYear - 1
    End If
    
    lblTitleCurMY.Caption = mFromYear & " - " & mToYear
End Sub

'-------------------------------------------------------------------------------
' Sub: ShowMonthPicker
' Purpose: Switch from day view to month selection view
' Usage:
'   ShowMonthPicker
'-------------------------------------------------------------------------------
Private Sub ShowMonthPicker()
    lblTitleCurMY.Caption = Split(lblTitleCurMY.Caption)(1)
    Label5.Caption = NAV_MODE_MONTH
    Me.MPmainDisplay.value = 1
    
    HiglightCurMonthControl
    
    lblDOWN.Visible = False
    lblUP.Visible = False
End Sub

'-------------------------------------------------------------------------------
' Sub: ShowYearPicker
' Purpose: Switch from month view to year selection view
' Usage:
'   ShowYearPicker
'-------------------------------------------------------------------------------
Private Sub ShowYearPicker()
    Dim i As Long
    
    lblDOWN.Visible = True
    lblUP.Visible = True
    Me.MPmainDisplay.value = 2
    
    mToYear = Val(lblTitleCurMY.Caption)
    mFromYear = mToYear - 11
    
    If mFromYear < MIN_CALENDAR_YEAR Then mFromYear = MIN_CALENDAR_YEAR
    
    lblTitleCurMY.Caption = mFromYear & " - " & mToYear
    Label5.Caption = NAV_MODE_YEAR
    
    ClearYearControls
    
    For i = YEAR_CONTROL_COUNT To 1 Step -1
        If mToYear >= MIN_CALENDAR_YEAR Then
            With Me.Controls("Y" & i)
                .Caption = mToYear
                .Visible = True
                
                If mToYear = ThisYear Then
                    .BackStyle = fmBackStyleOpaque
                    .BackColor = mCurDateColor
                    .ForeColor = mCurDateForeColor
                End If
                
                mToYear = mToYear - 1
            End With
        End If
    Next i
    
    Label5.Caption = NAV_MODE_YEAR
End Sub

'===============================================================================
' CALENDAR POPULATION PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: PopulateCalendar
' Purpose: Fill the calendar grid with dates for the specified month
' Parameters:
'   D - Date to display (uses month and year from this date)
' Usage:
'   frmETRcalendar.PopulateCalendar d
'-------------------------------------------------------------------------------
Sub PopulateCalendar(d As Date)
    On Error GoTo ErrorHandler
    
    Dim m As Integer, y As Integer
    Dim NextCounter As Long, PrevCounter As Long
    Dim LastDayOfMonth As Integer
    Dim DtOne As Date, DtLast As Date, DtNext As Date
    
    mCurYear = Year(d)
    mCurMonth = Month(d)
    m = Month(d)
    y = Year(d)
    
    ' Calculate key dates
    DtOne = DateSerial(y, m, 1)           ' First day of current month
    DtLast = DtOne - 1                     ' Last day of previous month
    DtNext = DateSerial(y, m + 1, 1)       ' First day of next month
    LastDayOfMonth = Day(DtNext - 1)       ' Last day of current month
    
    ' Calculate starting position (simplified from Select Case)
    NextCounter = Weekday(DtOne, vbSunday)
    PrevCounter = NextCounter - 1
    
    ' Populate current month days
    PopulateCurrentMonthDays d, NextCounter, LastDayOfMonth
    
    ' Populate next month days (overflow)
    PopulateNextMonthDays DtNext, NextCounter + LastDayOfMonth
    
    ' Populate previous month days (underflow)
    PopulatePreviousMonthDays DtLast, PrevCounter
    
    lblTitleCurMY.Caption = Format(d, "mmmm yyyy")
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "PopulateCalendar", Err.Number, Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: PopulateCurrentMonthDays
' Purpose: Fill day controls with current month's dates
' Parameters:
'   D - Reference date for the month
'   StartIndex - Starting control index
'   LastDay - Last day number of the month
' Usage:
'   PopulateCurrentMonthDays d, StartIndex, LastDay
'-------------------------------------------------------------------------------
Private Sub PopulateCurrentMonthDays(d As Date, ByRef StartIndex As Long, LastDay As Integer)
    Dim i As Long
    Dim ControlIndex As Long
    
    ControlIndex = StartIndex
    
    For i = 1 To LastDay
        With Me.Controls("D" & ControlIndex)
            .Caption = i
            .Tag = Format(DateSerial(Year(d), Month(d), i), Me.ShortDateFormat)
            
            If IsCurrentDay(i, Month(d), Year(d)) Then
                .BackStyle = fmBackStyleOpaque
                .BackColor = mCurDateColor
                .ForeColor = mCurDateForeColor
            Else
                .BackStyle = fmBackStyleTransparent
                .BackColor = mBackColor
                .ForeColor = mForeColor
            End If
        End With
        
        ControlIndex = ControlIndex + 1
    Next i
End Sub

'-------------------------------------------------------------------------------
' Sub: PopulateNextMonthDays
' Purpose: Fill remaining day controls with next month's dates
' Parameters:
'   DtNext - First day of next month
'   StartIndex - Starting control index
' Usage:
'   PopulateNextMonthDays DtNext, StartIndex
'-------------------------------------------------------------------------------
Private Sub PopulateNextMonthDays(DtNext As Date, StartIndex As Long)
    Dim i As Long
    Dim DayNumber As Long
    
    If StartIndex > DAY_CONTROL_COUNT Then Exit Sub
    
    DayNumber = 1
    
    For i = StartIndex To DAY_CONTROL_COUNT
        With Me.Controls("D" & i)
            .Caption = DayNumber
            .Tag = Format(DateSerial(Year(DtNext), Month(DtNext), DayNumber), Me.ShortDateFormat)
            .ForeColor = mNotCurDateColor
        End With
        DayNumber = DayNumber + 1
    Next i
End Sub

'-------------------------------------------------------------------------------
' Sub: PopulatePreviousMonthDays
' Purpose: Fill initial day controls with previous month's dates
' Parameters:
'   DtLast - Last day of previous month
'   EndIndex - Ending control index (fills from this down to 1)
' Usage:
'   PopulatePreviousMonthDays DtLast, EndIndex
'-------------------------------------------------------------------------------
Private Sub PopulatePreviousMonthDays(DtLast As Date, EndIndex As Long)
    Dim i As Long
    Dim LastDay As Integer
    
    If EndIndex < 1 Then Exit Sub
    
    LastDay = Day(DtLast)
    
    For i = EndIndex To 1 Step -1
        With Me.Controls("D" & i)
            .Caption = LastDay
            .Tag = Format(DateSerial(Year(DtLast), Month(DtLast), LastDay), Me.ShortDateFormat)
            .ForeColor = mNotCurDateColor
        End With
        LastDay = LastDay - 1
    Next i
End Sub

'-------------------------------------------------------------------------------
' Sub: HiglightCurMonthControl
' Purpose: Highlight the current month in the month picker
' Usage:
'   frmETRcalendar.HiglightCurMonthControl
'-------------------------------------------------------------------------------
Sub HiglightCurMonthControl()
    Dim i As Long
    
    For i = 1 To MONTH_CONTROL_COUNT
        If i = ThisMonth Then
            With Me.Controls("M" & i)
                .BackStyle = fmBackStyleOpaque
                .BackColor = mCurDateColor
                .ForeColor = mCurDateForeColor
            End With
        End If
    Next i
End Sub

'-------------------------------------------------------------------------------
' Sub: ShowSpecificMonth
' Purpose: Display the calendar for a specific month (called from CalendarButtons)
' Usage:
'   frmETRcalendar.ShowSpecificMonth
'-------------------------------------------------------------------------------
Sub ShowSpecificMonth()
    On Error GoTo ErrorHandler
    
    lblTitleCurMY.Caption = Format(DateSerial(mCurYear, mCurMonth, 1), "mmm yyyy")
    MPmainDisplay.value = 0
    PopulateCalendar DateSerial(mCurYear, mCurMonth, 1)
    Label5.Caption = NAV_MODE_DAY
    lblUP.Visible = True
    lblDOWN.Visible = True
    
    Exit Sub
ErrorHandler:
    HandleCalendarError "ShowSpecificMonth", Err.Number, Err.Description
End Sub

'===============================================================================
' INITIALIZATION HELPER PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: RemoveLabelBorders
' Purpose: Remove borders from All label controls (kept in designer for visibility)
' Usage:
'   RemoveLabelBorders
'-------------------------------------------------------------------------------
Private Sub RemoveLabelBorders()
    Dim LblCtrl As Control
    
    For Each LblCtrl In Me.Controls
        If TypeOf LblCtrl Is MSForms.label Then
            LblCtrl.BorderStyle = fmBorderStyleNone
        End If
    Next LblCtrl
End Sub

'-------------------------------------------------------------------------------
' Sub: SetupButtonEventArray
' Purpose: Create control array for label event handling (escape key support)
' Usage:
'   SetupButtonEventArray
'-------------------------------------------------------------------------------
Private Sub SetupButtonEventArray()
    Dim CBCtl As Control
    Dim i As Long
    
    i = 0
    
    For Each CBCtl In Me.Controls
        If TypeOf CBCtl Is MSForms.label Then
            i = i + 1
            ReDim Preserve ButtonsArray(1 To i)
            Set ButtonsArray(i).Control = CBCtl
            Set ButtonsArray(i).Parent = Me
        End If
    Next CBCtl
    
    Set CBCtl = Nothing
End Sub

'-------------------------------------------------------------------------------
' Sub: InitializeClockDisplay
' Purpose: Show the current time in the clock labels (on load and on every
'          tick of mClock)
' Usage:
'   InitializeClockDisplay
'-------------------------------------------------------------------------------
Private Sub InitializeClockDisplay()
    Dim TimeParts() As String
    
    TimeParts = Split(Format(Time, "h:mm:ss AM/PM"))
    
    Me.lblTitleClock.Caption = TimeParts(0)
    Me.lblTitleAMPM.Caption = TimeParts(1)
End Sub

'===============================================================================
' UTILITY PROCEDURES
'===============================================================================

'-------------------------------------------------------------------------------
' Function: IsCurrentDay
' Purpose: Check if a given date matches today's date
' Parameters:
'   DayNum - Day of month
'   MonthNum - Month number
'   YearNum - Year number
' Returns: True if the date is today
' Usage:
'   x = IsCurrentDay(DayNum, MonthNum, YearNum)
'-------------------------------------------------------------------------------
Private Function IsCurrentDay(DayNum As Long, MonthNum As Long, YearNum As Integer) As Boolean
    IsCurrentDay = (DayNum = ThisDay) And (MonthNum = ThisMonth) And (YearNum = ThisYear)
End Function

'-------------------------------------------------------------------------------
' Sub: ClearYearControls
' Purpose: Clear All year picker control captions
' Usage:
'   ClearYearControls
'-------------------------------------------------------------------------------
Private Sub ClearYearControls()
    Dim i As Long
    
    For i = 1 To YEAR_CONTROL_COUNT
        Me.Controls("Y" & i).Caption = ""
    Next i
End Sub

'-------------------------------------------------------------------------------
' Sub: SetYearControlValue
' Purpose: Set a year control's value and highlight if current year
' Parameters:
'   ControlIndex - Index of the year control (1-12)
'   YearValue - Year to display
' Usage:
'   SetYearControlValue ControlIndex, YearValue
'-------------------------------------------------------------------------------
Private Sub SetYearControlValue(ControlIndex As Long, YearValue As Integer)
    With Me.Controls("Y" & ControlIndex)
        .Caption = YearValue
        
        If YearValue = ThisYear Then
            .BackStyle = fmBackStyleOpaque
            .BackColor = mCurDateColor
        Else
            .BackStyle = fmBackStyleTransparent
        End If
    End With
End Sub

'-------------------------------------------------------------------------------
' Sub: ResetControlColors
' Purpose: Reset navigation control colors to default foreground color
' Usage:
'   ResetControlColors
'-------------------------------------------------------------------------------
Private Sub ResetControlColors()
    lblDOWN.ForeColor = mForeColor
    lblUP.ForeColor = mForeColor
    lblUnload.ForeColor = mForeColor
    lblThemes.ForeColor = mForeColor
End Sub

'===============================================================================
' ERROR HANDLING
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: HandleCalendarError
' Purpose: Centralized error handler for calendar form
' Parameters:
'   procedureName - Name of the procedure where error occurred
'   errNumber - Error number
'   ErrDescription - Error description
' Usage:
'   HandleCalendarError ProcedureName, ErrNumber, ErrDescription
'-------------------------------------------------------------------------------
Private Sub HandleCalendarError(ByVal ProcedureName As String, ByVal ErrNumber As Long, _
    ByVal ErrDescription As String)
    LogIt LOG_ERROR, ProcedureName, "Error " & ErrNumber & ": " & ErrDescription
End Sub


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

'===============================================================================
' END OF MODULE
'===============================================================================
