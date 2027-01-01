VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProgressBar 
   Caption         =   "Progress"
   ClientHeight    =   1455
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   7665
   OleObjectBlob   =   "frmProgressBar.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmProgressBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Form: frmProgressBar
' Library: VBA-Utilities
' Purpose: Multi-level progress bar with a spinner and a Cancel
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.11
' Platforms: Windows (kernel32 Sleep)
'
' Description:
'   A modeless progress form for long-running operations:
'   - one or more nested bars (e.g. overall + current), added at run time
'   - a spinner for progress of unknown length
'   - cancelling with the X button: Progress, Spin and Refresh then return
'     True, Canceled reads True, and the project's ProgressBarCanceled
'     is called if it has one (see Project supplies)
'   - redrawing every n-th step (RefreshRate) or every so many seconds
'     (RefreshInterval), and hiding the application while it runs
'
' Usage:
'   ' One bar:
'   frmProgressBar.BarsCount = 1
'   frmProgressBar.Dom(1) = 100
'   frmProgressBar.Show vbModeless
'   For i = 1 To 100
'       If frmProgressBar.Progress(1, "Processing item " & i) Then Exit For ' cancelled
'   Next
'   frmProgressBar.Finished "Complete"
'
'   ' Two bars (overall + current):
'   frmProgressBar.BarsCount = 2
'   frmProgressBar.Dom(1) = TotalFiles
'   frmProgressBar.Show vbModeless
'   For fileNum = 1 To TotalFiles
'       frmProgressBar.Dom(2) = LinesInFile
'       For lineNum = 1 To LinesInFile
'           If frmProgressBar.Progress(2, "Line " & lineNum) Then Exit For
'       Next
'       If frmProgressBar.Progress(1, "File " & fileNum) Then Exit For
'   Next
'   frmProgressBar.Finished
'
'   ' Call Progress on every item, redraw four times a second:
'   frmProgressBar.RefreshInterval = 0.25
'
'   ' Say what is happening without moving a bar:
'   frmProgressBar.Task = "Copying files..."
'
'   ' Header band: application name, then what is running:
'   frmProgressBar.SetHeader "My Workbook", "Rename by ID"
'
'   ' Start again from zero:
'   frmProgressBar.ResetBars
'
' Dependencies:
'   - UserFormStyler: FormatUserForm (1.6 or later, for SetHeader's AppName)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: CtrlEvents (through UserFormStyler)
'   - Indirectly: Tools_Colors (through UserFormStyler)
'   - Host: Any
'   - Project supplies: ProgressBarCanceled (optional) -
'       Public Sub ProgressBarCanceled(ByVal Bar As frmProgressBar)
'     called through Application.Run when the user cancels with X; a
'     project without it loses nothing. Type Bar as the project's own
'     frmProgressBar, never As Object: from an add-in (a Word template in
'     STARTUP, an Excel .xlam) the hook is also found by other files'
'     progress bars, and the type turns them away. It must handle its own
'     errors - one raised inside it shows VBA's error box.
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
'   v2.11 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.10 - 26-12-22
'       * No empty pixel row between the frame's lines and the bar: the bar
'         and the spinner have the frame's own position and size, and the
'         frame is in front of them.
'       * The task line starts as "Initializing ..." (was "Inializing ...").
'   v2.9 - 26-12-22
'       * The bars and the spinner show again in a project that sets
'         UserFormStyler's FormBackColor (they had the form's own color).
'       * They no longer cover the frame's top and bottom lines.
'   v2.8 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.7 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.6 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v2.5 - 26-10-13
'       * Progress takes an optional Force: redraw now, whatever
'         RefreshInterval / RefreshRate say.
'       * The task line's extra room is given back when any bar above the
'         bottom one moves on (was: bar 1 only), and the next task text then
'         sets the room to what it needs, smaller or larger.
'   v2.4 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'       * ProgressBarCanceled is given the form: Public Sub
'         ProgressBarCanceled(ByVal Bar As frmProgressBar). Typed as the
'         project's own form, an add-in's hook turns away other files' bars
'         (type mismatch, ignored); the old no-argument hook is logged.
'   v2.3 - 26-10-13
'       * Bar 1 ("Overall Progress") is on top and the bars under it count
'         inside it: the Create* procedures and UpdateControlTopPosition place
'         bar n at (n - 1) levels below the template, not (bars - n).
'       * The task line wraps and grows instead of being cut off (2.2): every
'         write goes through the new SetStatus, which moves the controls
'         below it and the form down when the text needs more room
'         (MoveBelowStatus). The room is kept while the text changes, and
'         given back when bar 1 moves on or is reset (ShrinkStatus).
'         mInitialFormHeight is a Single, so that move does not drift.
'       * SetHeader fills the header band: application name and title
'         (UserFormStyler 1.6's AppName).
'   v2.2 - 26-10-12
'       * With two or more bars the spinner of a bar was drawn one bar lower
'         (the Current bar's on the Overall bar): RefreshAllPositions moved
'         controls by (bars + 1 - n) levels, where the Create* procedures
'         use (bars - n), and found only the spinner templates ("Spin1_0")
'         since the others are named "bar0", "frmRatio0", ... without the
'         underscore. UpdateControlTopPosition now finds both and uses the
'         same offset.
'       * Dom shows the bar's count at once ("0 / 5 (0 %)") instead of the
'         template's text until the first Progress call.
'       * The status line (txtStatus00) stays on one line: a long text was
'         wrapped over the bar below it. New Task property sets it without
'         moving a bar.
'   Full wording and older entries: ChangeLogs/frmProgressBar.txt (VBA-Utilities repo)
'=======================================================

'-------------------------------------------------------------------------------
' Windows API Declarations
'-------------------------------------------------------------------------------
#If Win64 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)
#End If

'-------------------------------------------------------------------------------
' Module Constants
'-------------------------------------------------------------------------------
Private Const MODULE_NAME As String = "frmProgressBar"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Pause in Refresh, in milliseconds, so the form gets painted
Private Const NAP_DURATION As Long = 10

' The project's optional cancel hook, called through Application.Run
Private Const CANCEL_HOOK As String = "ProgressBarCanceled"

' Spinner configuration
Private Const SPINNERS_COUNT As Long = 3          ' Number of spinner segments
Private Const SPINNER_STEPS As Long = 20          ' Number of steps across the bar width
Private Const SPINNER_SPACING As Long = 0         ' Spacing between spinner segments
Private Const REFRESH_FREQUENCY As Long = 5       ' Spinner refresh rate (times per second)

' Layout configuration
Private Const LEVEL_SPACING As Long = 53          ' Vertical spacing between progress bars

'-------------------------------------------------------------------------------
' Module-Level Variables
'-------------------------------------------------------------------------------
' Progress tracking
Private mBarsCount As Long                        ' Number of active progress bars
Private mNumerators() As Long                     ' Current progress values (numerator)
Private mDenominators() As Long                   ' Total progress values (denominator)
Private mDivider As Long                          ' Refresh rate divider
Private mInterval As Single                       ' Seconds between redraws (0 = use mDivider)
Private mLastDraw As Single                       ' Timer value of the last Progress redraw

' Spinner tracking
Private mSpinnerPositions() As Long               ' Current spinner positions per bar
Private mLastSpinTime As Single                   ' Timer value for spinner frequency control

' Layout tracking
Private mMaxWidth As Long                         ' Maximum width for progress bar
Private mBoxLeft As Long                          ' Left position of progress box
Private mInitialFormHeight As Single              ' Initial form height before adding bars
Private mStatusRoom As Single                     ' Height the task line has room for now
Private mStatusBase As Single                     ' Its designed height (one line)
Private mStatusWidth As Single                    ' Its designed width, kept as it wraps
Private mFitStatus As Boolean                     ' Next task text sets the room exactly

' State tracking
Private mIsCancelled As Boolean                   ' User cancelled flag
Private mIsFinished As Boolean                    ' Process finished flag
Private mKeepAppHidden As Boolean                 ' Keep application hidden during progress
Private FormStyler As New UserFormStyler
'===============================================================================
' PUBLIC PROPERTIES
'===============================================================================

'-------------------------------------------------------------------------------
' Property: Canceled (Get)
' Purpose: Gets whether the user has cancelled the operation
' Returns: True if cancelled, False otherwise
' Usage:
'   x = frmProgressBar.Canceled
'-------------------------------------------------------------------------------
Public Property Get Canceled() As Boolean
    Canceled = mIsCancelled
End Property

'-------------------------------------------------------------------------------
' Property: BarsCount (Get)
' Purpose: Gets the number of active progress bars
' Returns: The count of progress bars currently configured
' Usage:
'   x = frmProgressBar.BarsCount
'-------------------------------------------------------------------------------
Public Property Get BarsCount() As Long
    BarsCount = mBarsCount
End Property

'-------------------------------------------------------------------------------
' Property: BarsCount (Let)
' Purpose: Sets the number of progress bars to display
' Parameters:
'   x - The number of progress bars (1 = single bar, 2 = overall + current, etc.)
' Usage:
'   frmProgressBar.BarsCount = x
'-------------------------------------------------------------------------------
Public Property Let BarsCount(ByVal x As Long)
    Dim n As Long
    
    On Error GoTo ErrorHandler
    
    mBarsCount = x
    
    ' Initialize tracking arrays
    ReDim mNumerators(1 To mBarsCount) As Long
    ReDim mDenominators(1 To mBarsCount) As Long
    ReDim mSpinnerPositions(1 To mBarsCount) As Long
    
    ' Create and initialize each progress bar
    For n = 1 To mBarsCount
        mNumerators(n) = 0
        mDenominators(n) = 1
        mSpinnerPositions(n) = 0
        AddProgressBar n
    Next n
    
    Exit Property
    
ErrorHandler:
    LogIt LOG_ERROR, "BarsCount_Let", "Error setting bar count: " & Err.Description
End Property

'-------------------------------------------------------------------------------
' Property: Dom (Let)
' Purpose: Sets the denominator (total count) for a specific progress bar
' Description:
'   Also shows the bar's count at once ("0 / 5 (0 %)"); it used to keep the
'   template's text until the first Progress call.
' Parameters:
'   n - The progress bar index (1-based). If 0, uses the last bar.
'   DomVal - The total number of steps for this progress bar
' Usage:
'   frmProgressBar.Dom(n) = DomVal
'-------------------------------------------------------------------------------
Public Property Let Dom(Optional ByVal n As Long, ByVal DomVal As Long)
    If n = 0 Then n = mBarsCount
    mDenominators(n) = DomVal
    If DomVal > 0 Then
        On Error Resume Next
        Me.Controls("txtRatio_" & n).Caption = mNumerators(n) & " / " & DomVal & _
            " (" & Format(mNumerators(n) / DomVal, "0 %") & ")"
        On Error GoTo 0
    End If
End Property

'-------------------------------------------------------------------------------
' Property: Task (Let)
' Purpose: Set the "Current Task" line without moving a bar
' Description:
'   A long text wraps, and the bars below move down to make room (see
'   SetStatus).
' Parameters:
'   Text - what the work is doing now
' Usage:
'   frmProgressBar.Task = "Copying files..."
'-------------------------------------------------------------------------------
Public Property Let Task(ByVal Text As String)
    SetStatus Text
    Me.Repaint
End Property

'-------------------------------------------------------------------------------
' Sub: SetHeader
' Purpose: Fill the header band UserFormStyler puts above the bars
' Description:
'   The band has two lines: an application name and, under it, what is
'   running - typically the caption of the button that started it.
' Parameters:
'   AppName - first line, e.g. the workbook's or the tool's name
'   Title   - second line, e.g. "Rename by ID"
' Usage:
'   frmProgressBar.SetHeader "My Workbook", "Rename by ID"
'-------------------------------------------------------------------------------
Public Sub SetHeader(ByVal AppName As String, ByVal Title As String)
    FormStyler.FormatUserForm Me, Title, , , AppName
End Sub

'-------------------------------------------------------------------------------
' Property: RefreshRate (Let)
' Purpose: Sets the refresh rate divider (higher = less frequent updates)
' Parameters:
'   n - The divider value. Progress updates occur every n-th step.
' Usage:
'   frmProgressBar.RefreshRate = n
'-------------------------------------------------------------------------------
Public Property Let RefreshRate(ByVal n As Long)
    mDivider = n
End Property

'-------------------------------------------------------------------------------
' Property: RefreshInterval (Let)
' Purpose: Redraw by time instead of by step count
' Description:
'   When set above 0, Progress redraws a bar only when at least this many
'   seconds have passed since its last redraw (and always when a bar
'   completes), whatever RefreshRate says. Every call stays cheap - a
'   Timer read - so a loop can call Progress on every item, and the bar
'   moves at a steady pace however fast the loop runs. Cancel is noticed
'   within one interval. 0 (the default) restores RefreshRate.
' Parameters:
'   Seconds - seconds between redraws, e.g. 0.25
' Usage:
'   frmProgressBar.RefreshInterval = 0.25
'-------------------------------------------------------------------------------
Public Property Let RefreshInterval(ByVal Seconds As Single)
    mInterval = Seconds
End Property

'-------------------------------------------------------------------------------
' Property: HideApplication (Let)
' Purpose: Sets whether to keep the application hidden during progress
' Parameters:
'   Hide - True to hide the application, False to allow it to be visible
' Usage:
'   frmProgressBar.HideApplication = Hide
'-------------------------------------------------------------------------------
Public Property Let HideApplication(ByVal Hide As Boolean)
    mKeepAppHidden = Hide
End Property

'===============================================================================
' PUBLIC METHODS
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: BarsColor
' Purpose: Sets the background color for All progress bars and spinners
' Parameters:
'   Clr - The color value to apply
' Usage:
'   frmProgressBar.BarsColor Clr
'-------------------------------------------------------------------------------
Public Sub BarsColor(ByVal Clr As Long)
    Dim Ctrl As MSForms.Control
    
    On Error Resume Next
    For Each Ctrl In Me.Controls
        If Ctrl.Name Like "bar*" Or Ctrl.Name Like "Spin*" Then
            Ctrl.BackColor = Clr
        End If
    Next Ctrl
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Function: Progress
' Purpose: Updates progress for a specific bar and displays status
' Parameters:
'   n - The progress bar index (1-based). If 0, uses the last bar.
'   Status - Optional status text to display
'   Step - The amount to increment progress (default = 1)
'   Force - True: redraw now, whatever RefreshInterval / RefreshRate say;
'       for a step that must show, such as a stage moving on (default False)
' Returns: True if user cancelled, False otherwise
' Usage:
'   x = frmProgressBar.Progress(n, Status, Step)
'   frmProgressBar.Progress 1, Force:=True   ' a stage done: always shown
'-------------------------------------------------------------------------------
Public Function Progress(Optional ByVal n As Long, _
    Optional ByVal Status As String, _
    Optional ByVal Step As Long = 1, _
    Optional ByVal Force As Boolean = False) As Boolean
    
    On Error GoTo ErrorHandler
    
    ' Handle application visibility
    If mKeepAppHidden Then
        If Application.Visible Then Application.Visible = False
    End If
    
    ' Ensure at least one bar exists
    If mBarsCount = 0 Then BarsCount = 1
    
    ' Default to last bar if not specified
    If n = 0 Then n = mBarsCount
    
    ' Update progress value
    mNumerators(n) = mNumerators(n) + Step
    
    ' Clamp to maximum
    If mNumerators(n) >= mDenominators(n) Then
        mNumerators(n) = mDenominators(n)
    End If
    
    ' Update display when forced or complete, else by refresh interval or rate
    If Force Or mNumerators(n) = mDenominators(n) Then
        UpdateProgressDisplay n, Status
        mLastDraw = Timer
    ElseIf mInterval > 0 Then
        ' Abs: Timer restarts from 0 at midnight
        If Abs(Timer - mLastDraw) >= mInterval Then
            UpdateProgressDisplay n, Status
            mLastDraw = Timer
        End If
    Else
        If mNumerators(n) Mod mDivider = 0 Then
            UpdateProgressDisplay n, Status
        End If
    End If

    ' A bar above the bottom one moving on is the next step: the task
    ' line's extra room goes, and the next text sets the room it needs
    If n < mBarsCount Then
        ShrinkStatus
        mFitStatus = True
    End If
    
    ' Handle completion or reset child bars (the last bar has none, and
    ' ResetBars repaints - a 10 ms nap - so it is not called for nothing)
    If n = 1 And mNumerators(n) = mDenominators(n) Then
        Finished
    ElseIf n < mBarsCount Then
        ResetBars n + 1
    End If
    
    Progress = mIsCancelled
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "Progress", "Error: " & Err.Description
    Progress = mIsCancelled
End Function

'-------------------------------------------------------------------------------
' Function: Spin
' Purpose: Displays a spinner animation for indeterminate progress
' Parameters:
'   n - The progress bar index (1-based). If 0, uses the last bar.
'   Status - Optional status text to display
'   SpinDivider - Optional frequency divider for spinner updates
' Returns: True if user cancelled, False otherwise
' Usage:
'   x = frmProgressBar.Spin(n, Status, SpinDivider)
'-------------------------------------------------------------------------------
Public Function Spin(Optional ByVal n As Long, _
    Optional ByVal Status As String, _
    Optional ByVal SpinDivider As Long) As Boolean
    
    On Error GoTo ErrorHandler
    
    ' Handle application visibility
    If mKeepAppHidden Then
        If Application.Visible Then Application.Visible = False
    End If
    
    ' Ensure at least one bar exists
    If mBarsCount = 0 Then BarsCount = 1
    
    ' Default to last bar if not specified
    If n = 0 Then n = mBarsCount
    
    ' Increment spinner position
    mSpinnerPositions(n) = mSpinnerPositions(n) + 1
    
    ' Update spinner based on frequency or divider
    If SpinDivider = 0 Then
        If Abs(Timer - mLastSpinTime) > (1 / REFRESH_FREQUENCY) Then
            UpdateSpinnerDisplay n, Status
            mLastSpinTime = Timer
        End If
    ElseIf mSpinnerPositions(n) Mod SpinDivider = 0 Then
        UpdateSpinnerDisplay n, Status
    End If
    
    ' Update status text
    If Len(Status) > 0 Then SetStatus Status
    
    Spin = mIsCancelled
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "Spin", "Error: " & Err.Description
    Spin = mIsCancelled
End Function

'-------------------------------------------------------------------------------
' Sub: ResetBars
' Purpose: Resets progress for specified bar and All child bars
' Parameters:
'   n - The starting bar index to reset. If -1, resets All bars.
' Usage:
'   frmProgressBar.ResetBars n
'-------------------------------------------------------------------------------
Public Sub ResetBars(Optional ByVal n As Long = -1)
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' Ensure at least one bar exists
    If mBarsCount = 0 Then BarsCount = 1
    
    ' Default to first bar
    If n = -1 Then n = 1
    
    ' Reset specified bar and All bars after it
    For i = n To mBarsCount
        mNumerators(i) = 0
        Me.Controls("bar_" & i).Width = 0
        Me.Controls("txtRatio_" & i).Caption = "0 %"
        If i = 1 Then SetStatus ""
    Next i

    If n <= 1 Then ShrinkStatus
    
    ' Repaint only when a bar was reset
    If n <= mBarsCount Then Refresh
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "ResetBars", "Error: " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: Finished
' Purpose: Marks the progress as finished and updates All bars to 100%
' Parameters:
'   Status - Optional final status message (default = "Done")
' Usage:
'   frmProgressBar.Finished Status
'-------------------------------------------------------------------------------
Public Sub Finished(Optional ByVal Status As String = "Done")
    Dim n As Long
    
    On Error GoTo ErrorHandler
    
    ' Set All bars to complete
    For n = 1 To mBarsCount
        mNumerators(n) = mDenominators(n)
        If n = 1 Then SetStatus Status
        UpdateProgressDisplay n
    Next n
    
    ' Update state
    mIsFinished = True
    Me.MousePointer = fmMousePointerDefault
    mKeepAppHidden = False
    Application.Visible = True
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "Finished", "Error: " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Function: Refresh
' Purpose: Repaints the form and processes events
' Returns: True if user cancelled, False otherwise
' Usage:
'   x = frmProgressBar.Refresh()
'-------------------------------------------------------------------------------
Public Function Refresh() As Boolean
    On Error Resume Next
    Me.Repaint
    Sleep NAP_DURATION
    DoEvents
    On Error GoTo 0
    Refresh = mIsCancelled
End Function

'===============================================================================
' PRIVATE METHODS - Initialization
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UserForm_Initialize
' Purpose: Initializes the form when loaded
' Description:
'   bar0 keeps its design color through the styling: with FormBackColor
'   set, UserFormStyler paints every control that has a system color in the
'   form's own color, and the bars and spinners copy theirs from bar0.
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim BarClr As Long

    On Error GoTo ErrorHandler
    
    LogIt LOG_INFO, "UserForm_Initialize", "Progress Bar Form Initialized"
    BarClr = bar0.BackColor
    FormStyler.FormatUserForm Me
    bar0.BackColor = BarClr

    InitializeModuleVariables
    CalculateAndSetDimensions
    CreateBaseSpinnerControls

    ' The task line wraps and grows; SetStatus moves what is below it
    mStatusRoom = txtStatus00.Height
    mStatusBase = mStatusRoom
    mStatusWidth = txtStatus00.Width
    txtStatus00.WordWrap = True
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "UserForm_Initialize", "Error: " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: InitializeModuleVariables
' Purpose: Initializes All module-level variables to default values
' Usage:
'   InitializeModuleVariables
'-------------------------------------------------------------------------------
Private Sub InitializeModuleVariables()
    mKeepAppHidden = False
    mDivider = 1
    mInterval = 0
    mLastDraw = 0
    mIsCancelled = False
    mIsFinished = False
    mInitialFormHeight = Me.Height - LEVEL_SPACING
    mLastSpinTime = 0
End Sub

'-------------------------------------------------------------------------------
' Sub: CalculateAndSetDimensions
' Purpose: Calculates and sets initial dimensions for progress bar elements
' Usage:
'   CalculateAndSetDimensions
'-------------------------------------------------------------------------------
Private Sub CalculateAndSetDimensions()
    ' Calculate maximum width aligned to spinner steps
    mMaxWidth = Fix(frmRatio0.Width / SPINNER_STEPS) * SPINNER_STEPS
    
    ' Calculate centered left position
    mBoxLeft = frmRatio0.Left + ((frmRatio0.Width - mMaxWidth) / 2)
    
    ' Position labels
    LbT00.Left = mBoxLeft
    LbT0.Left = mBoxLeft
    txtStatus00.Left = mBoxLeft + LbT00.Width
    
    ' Position frame
    frmRatio0.Left = mBoxLeft
    frmRatio0.Width = mMaxWidth
    
    ' The bar takes the frame's own rectangle; the frame, in front of it,
    ' draws its lines over the bar's edge (AddProgressBar)
    bar0.Left = frmRatio0.Left
    bar0.Top = frmRatio0.Top
    bar0.Height = frmRatio0.Height
    bar0.Width = 0
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateBaseSpinnerControls
' Purpose: Creates the base spinner controls for the template bar
' Usage:
'   CreateBaseSpinnerControls
'-------------------------------------------------------------------------------
Private Sub CreateBaseSpinnerControls()
    Dim i As Long
    Dim Ctrl As MSForms.Control
    Dim SpinnerWidth As Single
    
    SpinnerWidth = (mMaxWidth / SPINNER_STEPS) - SPINNER_SPACING
    
    For i = 1 To SPINNERS_COUNT
        Set Ctrl = Me.Controls.Add("Forms.Label.1", "Spin" & i & "_0", True)
        With Ctrl
            .Visible = False
            .Top = bar0.Top
            .Width = SpinnerWidth
            .Height = bar0.Height
            .Left = mBoxLeft - SpinnerWidth
            .BackColor = bar0.BackColor
        End With
    Next i
End Sub

'===============================================================================
' PRIVATE METHODS - Progress Bar Creation
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: AddProgressBar
' Purpose: Adds a new progress bar at the specified index
' Parameters:
'   BarIndex - The 1-based index for the new progress bar
' Usage:
'   AddProgressBar BarIndex
'-------------------------------------------------------------------------------
Private Sub AddProgressBar(ByVal BarIndex As Long)
    On Error GoTo ErrorHandler
    
    CreateFrameControl BarIndex
    CreateBarControl BarIndex
    CreateLabelControl BarIndex
    CreateRatioTextControl BarIndex
    CreateSpinnerControls BarIndex
    ' In front of the bar and the spinner, so its lines are never covered
    Me.Controls("frmRatio_" & BarIndex).ZOrder fmZOrderFront
    RefreshAllPositions
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "AddProgressBar", "Error creating bar " & BarIndex & ": " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateFrameControl
' Purpose: Creates the frame (border) control for a progress bar
' Parameters:
'   BarIndex - The 1-based index for the progress bar
' Usage:
'   CreateFrameControl BarIndex
'-------------------------------------------------------------------------------
Private Sub CreateFrameControl(ByVal BarIndex As Long)
    Dim Ctrl As MSForms.Control
    Dim VerticalOffset As Long
    
    VerticalOffset = LEVEL_SPACING * (BarIndex - 1)
    
    Set Ctrl = GetOrCreateControl("frmRatio_" & BarIndex, "Forms.Label.1")
    With Ctrl
        .Left = frmRatio0.Left
        .Width = frmRatio0.Width
        .Top = frmRatio0.Top + VerticalOffset
        .BorderStyle = frmRatio0.BorderStyle
        .borderColor = frmRatio0.borderColor
        .BackStyle = frmRatio0.BackStyle
        .Enabled = False
        .Height = frmRatio0.Height
        .Visible = True
    End With
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateBarControl
' Purpose: Creates the progress bar fill control
' Parameters:
'   BarIndex - The 1-based index for the progress bar
' Usage:
'   CreateBarControl BarIndex
'-------------------------------------------------------------------------------
Private Sub CreateBarControl(ByVal BarIndex As Long)
    Dim Ctrl As MSForms.Control
    Dim VerticalOffset As Long
    
    VerticalOffset = LEVEL_SPACING * (BarIndex - 1)
    
    Set Ctrl = GetOrCreateControl("bar_" & BarIndex, "Forms.Label.1")
    With Ctrl
        .Left = bar0.Left
        .Top = bar0.Top + VerticalOffset
        .Height = bar0.Height
        .BackColor = bar0.BackColor
        .Width = 0
        .Visible = True
    End With
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateLabelControl
' Purpose: Creates the label control for a progress bar
' Parameters:
'   BarIndex - The 1-based index for the progress bar
' Usage:
'   CreateLabelControl BarIndex
'-------------------------------------------------------------------------------
Private Sub CreateLabelControl(ByVal BarIndex As Long)
    Dim Ctrl As MSForms.Control
    Dim VerticalOffset As Long
    
    VerticalOffset = LEVEL_SPACING * (BarIndex - 1)
    
    Set Ctrl = GetOrCreateControl("LbT_" & BarIndex, "Forms.Label.1")
    With Ctrl
        .Left = LbT0.Left
        .Top = LbT0.Top + VerticalOffset
        .Height = LbT0.Height
        .Font.Name = LbT0.Font.Name
        .Font.Size = LbT0.Font.Size
        .Caption = IIf(BarIndex = 1, "Overall Progress", "Current Progress")
        .Width = LbT0.Width
        .Visible = True
    End With
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateRatioTextControl
' Purpose: Creates the ratio text control for a progress bar
' Parameters:
'   BarIndex - The 1-based index for the progress bar
' Usage:
'   CreateRatioTextControl BarIndex
'-------------------------------------------------------------------------------
Private Sub CreateRatioTextControl(ByVal BarIndex As Long)
    Dim Ctrl As MSForms.Control
    Dim VerticalOffset As Long
    
    VerticalOffset = LEVEL_SPACING * (BarIndex - 1)
    
    Set Ctrl = GetOrCreateControl("txtRatio_" & BarIndex, "Forms.Label.1")
    With Ctrl
        .Left = txtRatio0.Left
        .Top = txtRatio0.Top + VerticalOffset
        .Height = txtRatio0.Height
        .Width = txtRatio0.Width
        .Font.Name = txtRatio0.Font.Name
        .Font.Size = txtRatio0.Font.Size
        .Caption = txtRatio0.Caption
        .Visible = True
    End With
End Sub

'-------------------------------------------------------------------------------
' Sub: CreateSpinnerControls
' Purpose: Creates spinner controls for a progress bar
' Parameters:
'   BarIndex - The 1-based index for the progress bar
' Usage:
'   CreateSpinnerControls BarIndex
'-------------------------------------------------------------------------------
Private Sub CreateSpinnerControls(ByVal BarIndex As Long)
    Dim Ctrl As MSForms.Control
    Dim BaseSpinner As MSForms.Control
    Dim i As Long
    Dim VerticalOffset As Long
    
    VerticalOffset = LEVEL_SPACING * (BarIndex - 1)
    Set BaseSpinner = Me.Controls("Spin1_0")
    
    For i = 1 To SPINNERS_COUNT
        Set Ctrl = GetOrCreateControl("Spin" & i & "_" & BarIndex, "Forms.Label.1")
        With Ctrl
            .Visible = False
            .Top = BaseSpinner.Top + VerticalOffset
            .Width = BaseSpinner.Width
            .Height = BaseSpinner.Height
            .BackColor = BaseSpinner.BackColor
            .Left = BaseSpinner.Left
        End With
    Next i
End Sub

'===============================================================================
' PRIVATE METHODS - Display Updates
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UpdateProgressDisplay
' Purpose: Updates the progress display for a specific bar
' Parameters:
'   BarIndex - The 1-based index of the progress bar
'   Status - Optional status text to display
' Usage:
'   UpdateProgressDisplay BarIndex, Status
'-------------------------------------------------------------------------------
Private Sub UpdateProgressDisplay(ByVal BarIndex As Long, Optional ByVal Status As String)
    Dim RatioString As String
    Dim RatioValue As Single
    Dim BarWidth As Single
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' Prevent division by zero
    If mDenominators(BarIndex) = 0 Then
        mNumerators(BarIndex) = 1
        mDenominators(BarIndex) = 1
    End If
    
    ' Calculate ratio
    RatioValue = mNumerators(BarIndex) / mDenominators(BarIndex)
    RatioString = mNumerators(BarIndex) & " / " & mDenominators(BarIndex) & " (" & Format(RatioValue, "0 %") & ")"
    
    ' Calculate bar width
    BarWidth = mMaxWidth * RatioValue
    
    ' Update bar
    Me.Controls("bar_" & BarIndex).Width = BarWidth
    
    ' Hide spinners
    For i = 1 To SPINNERS_COUNT
        If Me.Controls("Spin" & i & "_" & BarIndex).Visible Then
            Me.Controls("Spin" & i & "_" & BarIndex).Visible = False
        End If
    Next i
    
    ' Update text
    Me.Controls("txtRatio_" & BarIndex).Caption = RatioString
    
    ' Update status for first bar only
    If Len(Status) > 0 And BarIndex = 1 Then
        SetStatus Status
    End If
    
    Refresh
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "UpdateProgressDisplay", "Error: " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: UpdateSpinnerDisplay
' Purpose: Updates the spinner display for a specific bar
' Parameters:
'   BarIndex - The 1-based index of the progress bar
'   Status - Optional status text to display
' Usage:
'   UpdateSpinnerDisplay BarIndex, Status
'-------------------------------------------------------------------------------
Private Sub UpdateSpinnerDisplay(ByVal BarIndex As Long, Optional ByVal Status As String)
    Dim i As Long
    Dim Ctrl As MSForms.Control
    Dim PrevCtrl As MSForms.Control
    Dim NewLeft As Single
    Dim FrameRight As Single
    
    On Error GoTo ErrorHandler
    
    ' Clear ratio text and bar when showing spinner
    If Len(Me.Controls("txtRatio_" & BarIndex).Caption) > 0 Then
        Me.Controls("txtRatio_" & BarIndex).Caption = ""
    End If
    If Me.Controls("bar_" & BarIndex).Width > 0 Then
        Me.Controls("bar_" & BarIndex).Width = 0
    End If
    
    ' Update status text
    If Len(Status) > 0 And BarIndex = 1 Then
        SetStatus Status
    End If
    
    ' Calculate frame right edge
    FrameRight = Me.Controls("frmRatio_" & BarIndex).Left + _
        Me.Controls("frmRatio_" & BarIndex).Width
    
    ' Animate spinner segments
    For i = 1 To SPINNERS_COUNT
        Set Ctrl = Me.Controls("Spin" & i & "_" & BarIndex)
        
        ' Calculate new position based on previous spinner or current position
        If i = 1 Then
            NewLeft = Ctrl.Left
        Else
            Set PrevCtrl = Me.Controls("Spin" & (i - 1) & "_" & BarIndex)
            NewLeft = PrevCtrl.Left + SPINNER_SPACING
        End If
        
        Ctrl.Left = NewLeft + Ctrl.Width
        
        ' Check if spinner is within visible bounds
        If Ctrl.Left + Ctrl.Width <= FrameRight Then
            Ctrl.Visible = True
        Else
            Ctrl.Visible = False
            Ctrl.Left = Me.Controls("frmRatio_" & BarIndex).Left - Ctrl.Width
        End If
    Next i
    
    Refresh
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "UpdateSpinnerDisplay", "Error: " & Err.Description
End Sub

'===============================================================================
' PRIVATE METHODS - Layout Management
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: RefreshAllPositions
' Purpose: Refreshes positions of All controls after adding bars
' Usage:
'   RefreshAllPositions
'-------------------------------------------------------------------------------
Private Sub RefreshAllPositions()
    Dim Ctrl As MSForms.Control
    
    On Error GoTo ErrorHandler
    
    ' Adjust form height for number of bars
    Me.Height = mInitialFormHeight + (LEVEL_SPACING * mBarsCount)
    
    ' Update positions of All indexed controls
    For Each Ctrl In Me.Controls
        UpdateControlTopPosition Ctrl
    Next Ctrl
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "RefreshAllPositions", "Error: " & Err.Description
End Sub

'-------------------------------------------------------------------------------
' Sub: UpdateControlTopPosition
' Purpose: Updates the top position of a control based on its index suffix
' Parameters:
'   Ctrl - The control to update
' Usage:
'   UpdateControlTopPosition Ctrl
'-------------------------------------------------------------------------------
Private Sub UpdateControlTopPosition(ByRef Ctrl As MSForms.Control)
    Dim UnderscorePos As Long
    Dim BarIndex As Long
    Dim ControlName As String
    Dim BaseControlName As String
    Dim BaseControl As MSForms.Control
    
    On Error Resume Next
    
    ControlName = Ctrl.Name
    UnderscorePos = InStrRev(ControlName, "_")
    
    If UnderscorePos > 0 Then
        ' Check if suffix is numeric
        If IsNumeric(Mid(ControlName, UnderscorePos + 1)) Then
            BarIndex = CLng(Mid(ControlName, UnderscorePos + 1))
            
            ' Only adjust non-zero indexed controls
            If BarIndex > 0 Then
                ' The templates are named "bar0", "frmRatio0", "LbT0",
                ' "txtRatio0" - but "Spin1_0" for the spinners
                BaseControlName = Left(ControlName, UnderscorePos - 1) & "0"
                Set BaseControl = Me.Controls(BaseControlName)
                If BaseControl Is Nothing Then
                    BaseControlName = Left(ControlName, UnderscorePos) & "0"
                    Set BaseControl = Me.Controls(BaseControlName)
                End If

                ' Same offset as the Create* procedures: bar 1 on top
                If Not BaseControl Is Nothing Then
                    Ctrl.Top = BaseControl.Top + (LEVEL_SPACING * (BarIndex - 1))
                End If
            End If
        End If
    End If

    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Sub: SetStatus
' Purpose: Write the task line, and make room when it wraps
' Description:
'   The line (txtStatus00) word-wraps and auto-sizes its height. When it
'   needs more room than it has, everything below it - bars, templates,
'   spinners - and the form move down by the difference (MoveBelowStatus).
'   It does not give the room back when the text gets shorter, so the
'   window does not jump while the text changes; ShrinkStatus does that
'   when a bar above the bottom one moves on, or bar 1 is reset. The first
'   text after such a step (mFitStatus) sets the room to what it needs,
'   smaller or larger.
' Parameters:
'   Text - the line's text
' Usage:
'   SetStatus Status
'-------------------------------------------------------------------------------
Private Sub SetStatus(ByVal Text As String)
    Dim Needed As Single

    ' AutoSize alone narrows the label to its text, which then wraps every
    ' few words: pin the width first, so only the height follows the text
    txtStatus00.AutoSize = False
    txtStatus00.Width = mStatusWidth
    txtStatus00.Caption = Text
    txtStatus00.AutoSize = True
    If mFitStatus Then
        ' First text of a new step: exactly the room it needs
        mFitStatus = False
        Needed = txtStatus00.Height
        If Needed < mStatusBase Then Needed = mStatusBase
        If Needed <> mStatusRoom Then
            MoveBelowStatus Needed - mStatusRoom
            mStatusRoom = Needed
        End If
    ElseIf txtStatus00.Height > mStatusRoom Then
        MoveBelowStatus txtStatus00.Height - mStatusRoom
        mStatusRoom = txtStatus00.Height
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: ShrinkStatus
' Purpose: Give back the task line's extra room, down to what it needs now
' Usage:
'   If n < mBarsCount Then ShrinkStatus
'-------------------------------------------------------------------------------
Private Sub ShrinkStatus()
    Dim Needed As Single
    Needed = txtStatus00.Height
    If Needed < mStatusBase Then Needed = mStatusBase
    If mStatusRoom > Needed Then
        MoveBelowStatus Needed - mStatusRoom
        mStatusRoom = Needed
    End If
End Sub

'-------------------------------------------------------------------------------
' Sub: MoveBelowStatus
' Purpose: Move every control below the task line, and the form's bottom
' Description:
'   mInitialFormHeight moves too, so RefreshAllPositions keeps the room.
' Parameters:
'   Delta - points to move down (negative: up)
' Usage:
'   MoveBelowStatus txtStatus00.Height - mStatusRoom
'-------------------------------------------------------------------------------
Private Sub MoveBelowStatus(ByVal Delta As Single)
    Dim Ctrl As MSForms.Control
    For Each Ctrl In Me.Controls
        If Ctrl.Top > txtStatus00.Top + 1 Then Ctrl.Top = Ctrl.Top + Delta
    Next Ctrl
    mInitialFormHeight = mInitialFormHeight + Delta
    Me.Height = Me.Height + Delta
End Sub

'===============================================================================
' PRIVATE METHODS - Control Helpers
'===============================================================================

'-------------------------------------------------------------------------------
' Function: GetControl
' Purpose: Retrieves a control by name, returning Nothing if not found
' Parameters:
'   ControlName - The name of the control to find
' Returns: The control if found, Nothing otherwise
' Usage:
'   x = GetControl(ControlName)
'-------------------------------------------------------------------------------
Private Function GetControl(ByVal ControlName As String) As MSForms.Control
    On Error Resume Next
    Set GetControl = Me.Controls(ControlName)
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
' Function: GetOrCreateControl
' Purpose: Gets an existing control or creates a new one if not found
' Parameters:
'   ControlName - The name of the control
'   ControlType - The progID of the control type to create (e.g., "Forms.Label.1")
' Returns: The existing or newly created control
' Usage:
'   x = GetOrCreateControl(ControlName, ControlType)
'-------------------------------------------------------------------------------
Private Function GetOrCreateControl(ByVal ControlName As String, _
    ByVal ControlType As String) As MSForms.Control
    Dim Ctrl As MSForms.Control
    
    On Error Resume Next
    Set Ctrl = Me.Controls(ControlName)
    On Error GoTo 0
    
    If Ctrl Is Nothing Then
        Set Ctrl = Me.Controls.Add(ControlType, ControlName, True)
    End If
    
    Set GetOrCreateControl = Ctrl
End Function

'===============================================================================
' FORM EVENT HANDLERS
'===============================================================================

'-------------------------------------------------------------------------------
' Sub: UserForm_QueryClose
' Purpose: Handles the form close event, allowing cancellation
' Parameters:
'   Cancel - set True to keep the form open
'   CloseMode - how the close was asked for (vbFormControlMenu = the X button)
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error GoTo ErrorHandler
    
    ' CloseMode 0 = user clicked X button
    If CloseMode = 0 Then
        If Not mIsFinished Then
            LogIt LOG_INFO, "UserForm_QueryClose", "User Cancelled"
            Cancel = True
            Progress 1, "Cancelling...", 0
            mIsCancelled = True
            CancelHook
        End If
    End If
    
    Application.Visible = True
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "UserForm_QueryClose", "Error: " & Err.Description
    Application.Visible = True
End Sub

'-------------------------------------------------------------------------------
' Sub: UserForm_Terminate
' Purpose: Handles form termination, ensuring application is visible
' Usage:
'   (event handler - the form raises it)
'-------------------------------------------------------------------------------
Private Sub UserForm_Terminate()
    On Error Resume Next
    Application.Visible = True
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
' Sub: CancelHook
' Purpose: Tells the project the user cancelled, when it wants to know
'
' Description:
'   Runs the project's ProgressBarCanceled through Application.Run,
'   passing this form. Ignored, silently: no hook in the project ("no
'   such macro"), or another project's hook, typed for its own form (type
'   mismatch, 13) - the hook is optional, and Canceled / the True return
'   values say the same. Any other failure (a hook with the old, no-
'   argument signature, say) is logged as a warning.
' Usage:
'   CancelHook
'-------------------------------------------------------------------------------
Private Sub CancelHook()
    Dim ErrNum As Long
    Dim ErrText As String

    On Error Resume Next
    Application.Run CANCEL_HOOK, Me
    ErrNum = Err.Number
    ErrText = Err.Description
    On Error GoTo 0
    Select Case ErrNum
    Case 0, 13, -2147352573, 1004, 2517   ' ran; another project's hook; no hook
    Case Else
        LogIt LOG_WARNING, "CancelHook", CANCEL_HOOK & " could not be run - Error " & _
            ErrNum & ": " & ErrText & " (expected: Public Sub " & CANCEL_HOOK & _
            "(ByVal Bar As frmProgressBar))"
    End Select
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
'   LogIt LOG_ERROR, "Progress", "Error: " & Err.Description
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
