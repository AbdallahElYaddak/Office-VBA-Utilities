VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWeb 
   ClientHeight    =   13815
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9360.001
   OleObjectBlob   =   "frmWeb.frx":0000
   ShowModal       =   0   'False
End
Attribute VB_Name = "frmWeb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'=======================================================
' Module: frmWeb
' Library: VBA-Utilities
' Purpose: Modal UserForm that hosts a WebView2 browser showing a web page
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.13
' Platforms: Windows (x64 only; Microsoft Edge WebView2)
'
' Description:
'   Code-behind for the web window shown by
'   Tools_WebView2_Modal.ShowWebpageModal (vbModal). On first
'   Activate it lays Frame1 over the whole form and creates a WebView2
'   browser inside it. The WebView2 class navigates by itself as soon as
'   it is ready, to Tools_WebView2_Modal.GetUserformURL, with
'   the Edge profile from GetUserDataFolder - this form does not navigate.
'
'   The form starts off-screen and is revealed only once the first page
'   has loaded (NavigationCompleted, successful): browser made visible
'   and focused, title bar dropped when the caller asked for Borderless,
'   and the form placed - under the ribbon control in the caller's
'   Anchor, spanning the host window, or else centred on the host window
'   - at its designed size, or with ShowWebpageModal's WidthShare /
'   HeightShare as shares of the work area of the monitor the host
'   window is on, moved back inside that area where it would cross an
'   edge (SizeToMonitor, as frmWv2Browser 1.1). If the first page fails (a failed navigation,
'   or the browser process failing) or has not loaded within
'   LOAD_TIMEOUT_SECS, the form shows a message and closes without
'   coming on-screen; so the user is never left with an empty or error
'   page and no way to close it. With CloseOnFail False
'   (ShowWebpageModal), a failed first page is shown as Edge's error
'   page instead; the other two still close the form. A close from
'   outside while the first page loads (X, Alt+F4, a WM_CLOSE another
'   program posts) stops the wait and closes the form quietly, with no
'   message (UserForm_QueryClose, CloseAfterAsk). Edge's
'   overlay scrollbars are disabled through the
'   WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS environment variable before the
'   browser starts. Focus is handed back to the browser whenever the
'   pointer moves over the form, so wheel scrolling keeps working.
'
'   The page closes the window by posting ShowWebpageModal's CloseMessage
'   (window.chrome.webview.postMessage) or by calling window.close().
'
'   With ShowWebpageModal's AppLinks True, a link the page follows to an
'   application (any scheme but http, https, about, data, blob and file,
'   e.g. ms-word:) is cancelled before Edge's "open this
'   application?" prompt; the form hides with the link in AppLink, and
'   Tools_WebView2_Modal hands it to the project's WebView_OnAppLink.
'   On close the WebView2 wrapper is finalized.
'
'   Form setup (one time, only if the form has to be rebuilt without its
'   .frx): Insert > UserForm, (Name) = frmWeb, ShowModal = False (the
'   caller uses .Show vbModal), Caption blank, Width about 480, Height
'   about 720. Drop ONE Frame control on it named Frame1 - position and
'   size do not matter, the code lays it out to fill the form. Then paste
'   this code into the form's code window.
'
' Usage:
'   ShowWebpageModal "https://example.com"   ' shows this form, modal
'   ShowWebpageModal URL, "Tasks", _
'       Anchor:=GetCustomControlLocation("Tasks"), Borderless:=True
'
' Module Variables:
'   WV2               - the WebView2 browser (WithEvents) hosted in Frame1
'   m_started         - True once the browser has been created (Activate runs once)
'   m_revealed        - True once the form has been moved on-screen
'   m_failed          - True once the first page has failed to load
'   m_failReason      - what failed, for the log
'   m_appLink         - the app link the page followed (AppLinks only)
'   m_closeAsked      - a close came from outside while the first page loaded
'   FormStyler       - UserFormStyler, created only for a Borderless form
'   MODULE_NAME       - module name constant, for LogIt
'   OFFSCREEN_LEFT    - Left position used to keep the form hidden while loading
'   LOAD_TIMEOUT_SECS - seconds to wait for the first page before giving up
'   PTS_PER_PX        - points per pixel at 100%, for the anchor's rectangles
'   PTS_PER_INCH, GW_OWNER, GA_ROOT - for SizeToMonitor
'   NAV_ARGS_*        - vtable indexes in the NavigationCompleted args
'   NAV_START_ARGS_*  - vtable indexes in the NavigationStarting args
'   LOG_INFO, LOG_WARNING - Tools_Log's llInfo / llWarning, as numbers
'
' Dependencies:
'   - WebView2: WithEvents WV2 - CreateWebView2Environment,
'     Controller_IsVisible, Controller_NotifyParentWindowPositionChanged,
'     Controller_MoveFocus, ResizeWebView, Finalize; events
'     NavigationStarting, NavigationCompleted, ProcessFailed,
'     WebMessageReceived, WindowCloseRequested
'   - Tools_WebView2_Api: COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC,
'     COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED
'   - Tools_WebView2_Helper: GetBoolProperty, GetLongProperty
'     (the NavigationCompleted args), GetStringProperty, LetBoolProperty
'     (the NavigationStarting args)
'   - Tools_WebView2_Modal: GetWebAnchor, IsWebBorderless, GetWebTitle,
'     GetUserformURL, IsWebCloseOnFail, IsWebAppLinks (1.11 or later),
'     GetWebCloseMessage (3.0 or later),
'     GetWebWidthShare, GetWebHeightShare (1.12 or later)
'   - Tools_MonitorInfo: GetWindowMonitorInfo, GetWindowDpi (SizeToMonitor)
'   - UserFormStyler: HideTitleBar, TransparentColor (Borderless only)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 (Frame1, fmBorderStyleNone, fmSpecialEffectFlat)
'   - Reference: kernel32 API (SetEnvironmentVariableW), x64 only
'   - Reference: user32 API (GetWindow, GetAncestor, GetWindowRect), x64 only
'   - Host: Any (x64 Office)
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
'                     the Office file: importing this form never
'                     sets it.
'
' Change Log:
'   v1.13 - 27-01-01
'       * The web message that closes the form is ShowWebpageModal's CloseMessage
'         (Tools_WebView2_Modal 3.0), not a fixed message name; with none given, no
'         message closes it.
'   v1.12 - 26-12-22
'       * The wait for the first page sleeps 1 ms on every pass; it kept a
'         CPU core busy.
'   v1.11 - 26-11-10
'       * A close from outside while the first page loads (X, Alt+F4, a posted
'         WM_CLOSE, Task Manager) is cancelled in QueryClose and ends the wait:
'         the form closes quietly (new CloseAfterAsk). It used to be lost: the
'         form waited 30 s and said the page could not be loaded.
'   v1.10 - 26-11-10
'       * Without an Anchor, ShowWebpageModal's WidthShare and HeightShare
'         size the form as shares of the host monitor's work area, centred on
'         the host window and kept inside the work area (SizeToMonitor, as
'         frmWv2Browser 1.1). Needs Tools_WebView2_Modal 1.12 and
'         Tools_MonitorInfo.
'   v1.9 - 26-11-09
'       * App links (myapp:, mailto:, ...) are cancelled and handed to the project
'         instead of Edge's "open this application?" prompt, when ShowWebpageModal's
'         AppLinks is True (IsWebAppLinks): new WV2_NavigationStarting, IsAppLink,
'         AppLink, ReleaseBrowser. Needs Tools_WebView2_Modal 1.11.
'       * LogIt under NO_TOOLS_LOG prints INFO for an info entry (it
'         printed WARNING for every entry).
'   v1.8 - 26-10-25
'       * A failed first page is shown (Edge's error page) instead of
'         closing the form when ShowWebpageModal's CloseOnFail is False
'         (IsWebCloseOnFail). Needs Tools_WebView2_Modal 1.10.
'   v1.7 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.6 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.5 - 26-10-23
'       * Optional placement under a ribbon control (the caller's Anchor,
'         through GetWebAnchor) and Borderless (UserFormStyler), both from
'         ShowWebpageModal; without them, centred as in 1.4.
'       * Revealed only once the first page has loaded. A failed first
'         page, a failed browser process or no page within 30 s
'         (LOAD_TIMEOUT_SECS, was 8) shows a message and closes the form
'         unseen (FailLoad), where it used to be revealed anyway.
'       * Logs through LogIt (Tools_Log, or NO_TOOLS_LOG).
'   v1.4 - 26-10-22
'       * Opens: the form is centred on the host window at its designed size
'         (CentreOnHost) instead of laid out under a ribbon button from LocDict, which
'         was never set (error 91).
'       * Removed LocDict, SizeUserform and PixelsToPts; no longer needs
'         Dictionary or Tools_MonitorInfo.
'   Full wording and older entries: ChangeLogs/frmWeb.txt (VBA-Utilities repo)
'=======================================================

' A screen rectangle in pixels (GetWindowRect). Private, so neither
' Tools_MonitorInfo's Public Type RECT nor the Rect class is needed.
Private Type WEB_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare PtrSafe Function GetWindow Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function GetAncestor Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal gaFlags As Long) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
    ByVal hwnd As LongPtr, ByRef lpRect As WEB_RECT) As Long

    
Private WithEvents WV2 As WebView2
Attribute WV2.VB_VarHelpID = -1
Private m_started As Boolean
Private m_revealed As Boolean
Private m_failed As Boolean
Private m_failReason As String
Private m_appLink As String
Private m_closeAsked As Boolean
Private FormStyler As UserFormStyler
Private Const MODULE_NAME As String = "frmWeb"
Private Const OFFSCREEN_LEFT As Single = -20000
Private Const LOAD_TIMEOUT_SECS As Single = 30
' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1
' GetCustomControlLocation's rectangles are pixels at 100% (96 DPI)
Private Const PTS_PER_PX As Single = 0.75
Private Const PTS_PER_INCH As Single = 72
' GetWindow: the window that owns this one (the host's window)
Private Const GW_OWNER As Long = 4
' GetAncestor: the top-level window (the form's own)
Private Const GA_ROOT As Long = 2
' ICoreWebView2NavigationCompletedEventArgs vtable: get_IsSuccess, get_WebErrorStatus
Private Const NAV_ARGS_IS_SUCCESS As Long = 3
Private Const NAV_ARGS_WEB_ERROR_STATUS As Long = 4
' ICoreWebView2NavigationStartingEventArgs vtable: get_Uri, put_Cancel
Private Const NAV_START_ARGS_URI As Long = 3
Private Const NAV_START_ARGS_PUT_CANCEL As Long = 8

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning

'=======================================================
' Sub: UserForm_Initialize
' Purpose: Prepare the form before it is shown: blank the caption, move it off-screen
'
' Usage:
'   ' Raised by VBA when frmWeb is loaded (frmWeb.Show vbModal)
'=======================================================
Private Sub UserForm_Initialize()
    Me.Caption = ""                       ' blank the title-bar text
    Me.Left = OFFSCREEN_LEFT
'    Me.Hide
End Sub
'Public Sub LoadURL()
'    If m_started Then Exit Sub
'    m_started = True
'    LayoutFrame
'    Set WV2 = New WebView2
''    Me.Hide
'    WV2.CreateWebView2Environment Frame1   ' async; navigates to GetUserformURL()
'    Dim T0 As Single
'    T0 = Timer
'    Do While Not m_revealed And (Timer - T0) < LOAD_TIMEOUT_SECS
'        DoEvents
'    Loop
'    RevealForm
'
'    On Error Resume Next
''    Me.Show vbModal
'End Sub

'=======================================================
' Sub: UserForm_Activate
' Purpose: Create the WebView2 browser in Frame1 the first time the form activates, then reveal the form
'
' Description:
'   Runs once (m_started). Activate is used because the form and Frame1
'   have window handles by then; Initialize is too early. Sets
'   WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS before the browser process
'   starts, then waits until the first page has loaded (NavigationCompleted
'   reveals the form) or has failed. A failure, or no page within
'   LOAD_TIMEOUT_SECS, ends in FailLoad: a message, and the form closes
'   without ever coming on-screen. A close asked for from outside while
'   it waits (m_closeAsked, see UserForm_QueryClose) ends the wait too:
'   the form closes quietly (CloseAfterAsk), with no message.
'
' Usage:
'   ' Raised by VBA when frmWeb is shown
'=======================================================
Private Sub UserForm_Activate()
    ' Create the browser once, after the form and Frame1 actually have window
    ' handles (Activate fires after the window exists; Initialize does not).
    If m_started Then Exit Sub
    m_started = True
    LayoutFrame
    ' Edge's "fluent" overlay scrollbars fade out whenever the pointer leaves
    ' the window AND ignore the page's ::-webkit-scrollbar styling, so the
    ' pane looks unscrollable. Disable the feature for the browser this form
    ' starts - must be set BEFORE the browser process is created.
    SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), _
        StrPtr("--disable-features=msOverlayScrollbarWinStyle,msOverlayScrollbarWinStyleAnimation,OverlayScrollbar,FluentOverlayScrollbar,FluentScrollbar")
'        StrPtr ("--disable-features=msOverlayScrollbarWinStyle,msOverlayScrollbarWinStyleAnimation,OverlayScrollbar,FluentOverlayScrollbar,FluentScrollbar")
        
    Set WV2 = New WebView2
'    Me.Hide
    WV2.CreateWebView2Environment Frame1   ' async; navigates to GetUserformURL()
    Dim T0 As Single
    T0 = Timer
    Do While Not m_revealed And Not m_failed And Len(m_appLink) = 0 And Not m_closeAsked
        If Timer < T0 Then T0 = T0 - 86400   ' Timer went back to 0 at midnight
        If Timer - T0 >= LOAD_TIMEOUT_SECS Then Exit Do
        DoEvents
        Sleep WAIT_PAUSE_MS
    Loop
    ' A close from outside while loading wins, even if the page completed since
    If m_closeAsked Then
        CloseAfterAsk
        Exit Sub
    End If
    ' An app link as the very first page hides the form for the hand-off
    If m_revealed Or Len(m_appLink) > 0 Then Exit Sub
    If Not m_failed Then m_failReason = "no page within " & LOAD_TIMEOUT_SECS & " seconds"
    FailLoad
'    On Error Resume Next
'    Me.Show vbModal
End Sub

'=======================================================
' Sub: FailLoad
' Purpose: Tell the user the page did not load, and close the form unseen
'
' Description:
'   Logs m_failReason, shows a message captioned with GetWebTitle, then
'   unloads the form; QueryClose releases the browser. The form is still
'   off-screen, so the user never sees an empty or error page.
'
' Usage:
'   FailLoad   ' from UserForm_Activate, once the wait has ended unrevealed
'=======================================================
Private Sub FailLoad()
    LogIt LOG_WARNING, "FailLoad", "The page did not load: " & m_failReason & _
        " (" & GetUserformURL() & ")"
    MsgBox "The page could not be loaded. Check your connection and try again.", _
        vbExclamation, GetWebTitle()
    Unload Me
End Sub

'=======================================================
' Sub: CloseAfterAsk
' Purpose: Close quietly when a close was asked for before the page loaded
'
' Description:
'   From UserForm_Activate, once it has stopped waiting. Logs it and
'   unloads the form (QueryClose, now with CloseMode vbFormCode, releases
'   the browser). No message: the close was asked for. The form never
'   came on-screen.
'
' Usage:
'   CloseAfterAsk   ' from UserForm_Activate
'=======================================================
Private Sub CloseAfterAsk()
    LogIt LOG_INFO, "CloseAfterAsk", "Closed before the page loaded (" & GetUserformURL() & ")"
    Unload Me
End Sub
'=======================================================
' Sub: RevealForm
' Purpose: Bring the form on-screen with the browser visible and focused
'
' Description:
'   Runs once (m_revealed). Makes the browser visible, drops the title
'   bar and makes the back colour transparent when IsWebBorderless
'   (UserFormStyler), places the form (PlaceForm), tells the browser its
'   parent moved, and gives it keyboard focus so wheel scrolling works
'   straight away.
'
' Usage:
'   RevealForm   ' from NavigationCompleted, once the first page has loaded
'=======================================================
Private Sub RevealForm()
    If m_revealed Then Exit Sub
    m_revealed = True
    On Error Resume Next
    If Not WV2 Is Nothing Then WV2.Controller_IsVisible = True
    If IsWebBorderless() Then
        Set FormStyler = New UserFormStyler
        FormStyler.HideTitleBar Me
        FormStyler.TransparentColor
    End If
    PlaceForm
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, "RevealForm", "Error " & Err.Number & ": " & Err.Description
        Err.Clear
    End If
    If Not WV2 Is Nothing Then WV2.Controller_NotifyParentWindowPositionChanged
    ' Hand keyboard focus to the browser straight away. Until it has focus
    ' the mouse wheel does nothing (the form swallows it) and Edge's overlay
    ' scrollbar stays hidden, so the pane reads as unscrollable.
    If Not WV2 Is Nothing Then WV2.Controller_MoveFocus COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC
End Sub

'=======================================================
' Sub: UserForm_MouseMove
' Purpose: Give keyboard focus back to the browser when the pointer returns to the form
'
' Description:
'   The browser loses keyboard focus - and with it wheel scrolling - when
'   the user clicks elsewhere. MouseMove fires on any strip of the form
'   the browser does not cover, so refocus as soon as the pointer is back.
'
' Parameters:
'   Button - mouse buttons pressed. Supplied by VBA.
'   Shift  - Shift/Ctrl/Alt state. Supplied by VBA.
'   x      - pointer X in points. Supplied by VBA.
'   y      - pointer Y in points. Supplied by VBA.
'
' Usage:
'   ' Raised by VBA on mouse move over the form
'=======================================================
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    RefocusBrowser
End Sub
'=======================================================
' Sub: Frame1_MouseMove
' Purpose: Give keyboard focus back to the browser when the pointer moves over Frame1
'
' Description:
'   Same as UserForm_MouseMove, for the parts of Frame1 the browser does
'   not cover.
'
' Parameters:
'   Button - mouse buttons pressed. Supplied by VBA.
'   Shift  - Shift/Ctrl/Alt state. Supplied by VBA.
'   x      - pointer X in points. Supplied by VBA.
'   y      - pointer Y in points. Supplied by VBA.
'
' Usage:
'   ' Raised by VBA on mouse move over Frame1
'=======================================================
Private Sub Frame1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    RefocusBrowser
End Sub
'=======================================================
' Sub: RefocusBrowser
' Purpose: Move keyboard focus into the browser, once the form has been revealed
'
' Usage:
'   RefocusBrowser   ' from the MouseMove handlers
'=======================================================
Private Sub RefocusBrowser()
    On Error Resume Next
    If m_revealed And Not WV2 Is Nothing Then
        WV2.Controller_MoveFocus COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC
    End If
End Sub
'=======================================================
' Sub: PlaceForm
' Purpose: Place the form under the anchor control, or centre it on the host window
'
' Description:
'   With an anchor (GetWebAnchor) holding both "Element" and
'   "Application", the form is laid out as a pane under a ribbon button always
'   was: its top a third of the control's height below the control, its
'   left edge in from the window's by that same top, as wide as the
'   window less that margin on each side, reaching to just above the
'   window's bottom. The arithmetic is kept exactly as it was, including
'   where it adds a length in points (.Top) to one in pixels. The
'   rectangles are pixels at 100% and converted at PTS_PER_PX, which
'   holds at any display scaling. Without a usable anchor: CentreOnHost.
'
' Usage:
'   PlaceForm   ' from RevealForm
'=======================================================
Private Sub PlaceForm()
    Dim Anchor As Object

    Set Anchor = GetWebAnchor()
    If Not AnchorUsable(Anchor) Then
        CentreOnHost
        Exit Sub
    End If
    With Me
        .Top = PTS_PER_PX * (Anchor("Element").Bottom + (0.333 * Anchor("Element").Height))
        .Height = PTS_PER_PX * (Anchor("Application").Bottom - .Top - (1.1 * Anchor("Element").Height))
        .Left = PTS_PER_PX * (Anchor("Application").Left + .Top)
        .Width = PTS_PER_PX * (Anchor("Application").Width - (2 * .Top))
    End With
End Sub

'=======================================================
' Function: AnchorUsable
' Purpose: Tell whether an anchor holds both rectangles PlaceForm needs
'
' Parameters:
'   Anchor - a GetCustomControlLocation Dictionary, or Nothing. Required.
'
' Returns:
'   Boolean - True when Anchor has both "Element" and "Application";
'             False for Nothing, or an object without an Exists method
'
' Usage:
'   If AnchorUsable(Anchor) Then ...
'=======================================================
Private Function AnchorUsable(ByVal Anchor As Object) As Boolean
    If Anchor Is Nothing Then Exit Function
    On Error GoTo NotUsable
    AnchorUsable = Anchor.Exists("Element") And Anchor.Exists("Application")
    Exit Function
NotUsable:
    LogIt LOG_WARNING, "AnchorUsable", "Anchor is not a Dictionary (error " & _
        Err.Number & ": " & Err.Description & "); centring on the host window"
End Function

'=======================================================
' Sub: CentreOnHost
' Purpose: Centre the form on the host application's window
'
' Description:
'   With a WidthShare or HeightShare (ShowWebpageModal), SizeToMonitor
'   sizes and places the form. Otherwise, or when that fails, the form
'   keeps its designed size and is centred using Application.Top, Left,
'   Width and Height, which Word and Excel both give in points, as the
'   form's own Top and Left are. Then it is not kept inside the window:
'   one taller or wider than the host window overhangs it evenly on both
'   sides.
'
' Usage:
'   CentreOnHost   ' from PlaceForm
'=======================================================
Private Sub CentreOnHost()
    If GetWebWidthShare() > 0 Or GetWebHeightShare() > 0 Then
        If SizeToMonitor() Then Exit Sub
    End If
    Me.Top = Application.Top + (0.5 * (Application.Height - Me.Height))
    Me.Left = Application.Left + (0.5 * (Application.Width - Me.Width))
End Sub

'=======================================================
' Function: SizeToMonitor
' Purpose: Size the form as shares of the host monitor's work area, centred on the host window
'
' Description:
'   frmWv2Browser 1.1's SizeToMonitor. The host window is the one that
'   owns the form (GetWindow GW_OWNER on the form's top-level window,
'   found from Frame1); the monitor is the one it is on
'   (GetWindowMonitorInfo), and its work area leaves the taskbar out.
'   Width and height are GetWebWidthShare and GetWebHeightShare of that
'   work area (a share of 0 keeps the designed size). The form is
'   centred on the host window, then moved back inside the work area
'   where it would cross an edge. Pixels become points at the host
'   window's DPI (GetWindowDpi).
'
' Returns:
'   Boolean - True when the form was sized and placed; False (logged)
'             when the host window or its monitor could not be read
'
' Usage:
'   If SizeToMonitor() Then Exit Sub   ' from CentreOnHost
'=======================================================
Private Function SizeToMonitor() As Boolean
    Dim hHost As LongPtr
    Dim Info As Collection
    Dim Host As WEB_RECT
    Dim PtsPerPx As Single
    Dim AreaL As Long
    Dim AreaT As Long
    Dim AreaR As Long
    Dim AreaB As Long
    Dim w As Double
    Dim h As Double
    Dim x As Double
    Dim y As Double

    On Error GoTo Failed
    hHost = GetWindow(GetAncestor(Frame1.[_GethWnd], GA_ROOT), GW_OWNER)
    If hHost = 0 Then
        LogIt LOG_WARNING, "SizeToMonitor", "The form has no owner window; centring at the designed size"
        Exit Function
    End If
    Set Info = GetWindowMonitorInfo(hHost)
    If Info Is Nothing Then
        LogIt LOG_WARNING, "SizeToMonitor", "The host's monitor could not be read; centring at the designed size"
        Exit Function
    End If
    If GetWindowRect(hHost, Host) = 0 Then
        LogIt LOG_WARNING, "SizeToMonitor", "GetWindowRect failed on the host window; centring at the designed size"
        Exit Function
    End If
    PtsPerPx = PTS_PER_INCH / GetWindowDpi(hHost)
    AreaL = Info("Work area Left")
    AreaT = Info("Work area Top")
    AreaR = Info("Work area Right")
    AreaB = Info("Work area Bottom")

    ' size, in pixels
    w = Me.Width / PtsPerPx
    h = Me.Height / PtsPerPx
    If GetWebWidthShare() > 0 Then w = GetWebWidthShare() * (AreaR - AreaL)
    If GetWebHeightShare() > 0 Then h = GetWebHeightShare() * (AreaB - AreaT)
    If w > AreaR - AreaL Then w = AreaR - AreaL
    If h > AreaB - AreaT Then h = AreaB - AreaT
    ' centred on the host window, then back inside the work area
    x = Host.Left + 0.5 * ((Host.Right - Host.Left) - w)
    y = Host.Top + 0.5 * ((Host.Bottom - Host.Top) - h)
    If x + w > AreaR Then x = AreaR - w
    If y + h > AreaB Then y = AreaB - h
    If x < AreaL Then x = AreaL
    If y < AreaT Then y = AreaT

    Me.Width = w * PtsPerPx
    Me.Height = h * PtsPerPx
    Me.Left = x * PtsPerPx
    Me.Top = y * PtsPerPx
    SizeToMonitor = True
    Exit Function
Failed:
    LogIt LOG_WARNING, "SizeToMonitor", "Error " & Err.Number & ": " & Err.Description & _
        "; centring at the designed size"
End Function
'Private Sub DebugPos(Name As String)
'    With Me
'        Debug.Print Name & Chr(10) & "T=" & .Top & " H=" & .Height & " L=" & .Left & " W=" & .Width
'        Debug.Print "MoveCursor " & .Left & ", " & .Top
'        Debug.Print "MoveCursor " & .Left + .Width & ", " & .Top + .Height
'    End With
'End Sub

'=======================================================
' Sub: WV2_NavigationCompleted
' Purpose: Reveal the form once the first page has loaded; flag a failed first page
'
' Description:
'   Only the first page matters: once the form is revealed, later
'   navigations are left to the page. Before that, a navigation that
'   failed (IsSuccess False: no network, DNS, an HTTP error, ...) sets
'   m_failed, and UserForm_Activate closes the form through FailLoad;
'   with IsWebCloseOnFail False it is logged and the form revealed on
'   Edge's error page instead. A
'   navigation cancelled because another replaced it
'   (COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED) is not a failure:
'   the replacing one completes in its turn. With no args the result
'   cannot be read and the page is taken as loaded.
'
' Parameters:
'   Sender - ICoreWebView2 pointer. Supplied by WebView2.
'   Args   - ICoreWebView2NavigationCompletedEventArgs pointer. Supplied by WebView2.
'
' Usage:
'   ' Raised by the WebView2 class (WithEvents WV2)
'=======================================================
Private Sub WV2_NavigationCompleted(ByVal Sender As LongPtr, ByVal Args As LongPtr)
    Dim Status As Long

    If m_revealed Or m_failed Then Exit Sub
    If Args <> 0 Then
        If Not GetBoolProperty(Args, NAV_ARGS_IS_SUCCESS) Then
            Status = GetLongProperty(Args, NAV_ARGS_WEB_ERROR_STATUS)
            If Status = COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED Then Exit Sub
            m_failReason = "navigation failed, WebErrorStatus " & Status
            If Not IsWebCloseOnFail() Then
                LogIt LOG_WARNING, "WV2_NavigationCompleted", "The page did not load: " & _
                    m_failReason & " (" & GetUserformURL() & "); showing the error page (CloseOnFail False)"
                RevealForm
                Exit Sub
            End If
            m_failed = True
            Exit Sub
        End If
    End If
    RevealForm
End Sub
'=======================================================
' Sub: WV2_ProcessFailed
' Purpose: Flag a browser process failure before the page has loaded
'
' Description:
'   Before the form is revealed this ends the wait in UserForm_Activate,
'   which closes the form through FailLoad. After it, the page is
'   already on screen and is left as it is.
'
' Parameters:
'   Sender - ICoreWebView2 pointer. Supplied by WebView2.
'   Args   - event arguments pointer. Supplied by WebView2.
'
' Usage:
'   ' Raised by the WebView2 class (WithEvents WV2)
'=======================================================
Private Sub WV2_ProcessFailed(ByVal Sender As LongPtr, ByVal Args As LongPtr)
    If m_revealed Or m_failed Then Exit Sub
    m_failReason = "the browser process failed"
    m_failed = True
End Sub
'=======================================================
' Sub: UserForm_Resize
' Purpose: Keep Frame1 and the browser filling the form when it is resized
'
' Usage:
'   ' Raised by VBA when the form is resized
'=======================================================
Private Sub UserForm_Resize()
    On Error Resume Next
    LayoutFrame
    If Not WV2 Is Nothing Then WV2.ResizeWebView
End Sub

'=======================================================
' Sub: LayoutFrame
' Purpose: Make Frame1 borderless and stretch it over the form's inside area
'
' Usage:
'   LayoutFrame   ' from UserForm_Activate and UserForm_Resize
'=======================================================
Private Sub LayoutFrame()
    On Error Resume Next
    With Frame1
        .BorderStyle = fmBorderStyleNone
        .SpecialEffect = fmSpecialEffectFlat
        .Left = 0
        .Top = 0
        .Width = Me.InsideWidth
        .Height = Me.InsideHeight
    End With
End Sub

'=======================================================
' Sub: WV2_WebMessageReceived
' Purpose: Close the form when the page posts the caller's CloseMessage
'
' Description:
'   For a page with a close button of its own, which posts the text given
'   to ShowWebpageModal as CloseMessage through
'   window.chrome.webview.postMessage. With none given, messages are ignored.
'
' Parameters:
'   Source        - URL of the page that sent the message. Supplied by WebView2.
'   MessageJson   - the message as JSON. Supplied by WebView2.
'   MessageString - the message as a string, when it is one. Supplied by WebView2.
'
' Usage:
'   ' Raised by the WebView2 class (WithEvents WV2)
'=======================================================
Private Sub WV2_WebMessageReceived(ByVal Source As String, ByVal MessageJson As String, ByVal MessageString As String)
    Dim CloseMessage As String

    CloseMessage = GetWebCloseMessage()
    If LenB(CloseMessage) = 0 Then Exit Sub
    If MessageString = CloseMessage Or MessageJson = """" & CloseMessage & """" Then Unload Me
End Sub

'=======================================================
' Sub: WV2_WindowCloseRequested
' Purpose: Close the form when the page calls window.close()
'
' Description:
'   Two parameters only: the class's Event declaration is (sender, args);
'   a third "this" parameter will not compile.
'
' Parameters:
'   Sender - ICoreWebView2 pointer. Supplied by WebView2.
'   Args   - event arguments pointer. Supplied by WebView2.
'
' Usage:
'   ' Raised by the WebView2 class (WithEvents WV2)
'=======================================================
Private Sub WV2_WindowCloseRequested(ByVal Sender As LongPtr, ByVal Args As LongPtr)
    Unload Me
End Sub

'=======================================================
' Sub: UserForm_QueryClose
' Purpose: Defer a close from outside while the page loads; release the WebView2 wrapper before the form closes
'
' Description:
'   While UserForm_Activate is still waiting for the first page, a close from outside
'   (CloseMode vbFormControlMenu: the X button, Alt+F4, a WM_CLOSE another program
'   posts; or vbAppTaskManager) is cancelled and only sets m_closeAsked: the wait stops
'   and the form closes quietly (CloseAfterAsk). Let through, it released the browser
'   but the wait ran on to "The page could not be loaded" 30 s later. Any other close,
'   and every close once the page is on-screen, goes ahead and releases the browser.
'
' Parameters:
'   Cancel    - set non-zero to keep the form open. Supplied by VBA.
'   CloseMode - how the close was requested. Supplied by VBA.
'
' Usage:
'   ' Raised by VBA before the form unloads
'=======================================================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If (CloseMode = vbFormControlMenu Or CloseMode = vbAppTaskManager) And m_started _
            And Not m_revealed And Not m_failed And Len(m_appLink) = 0 Then
        Cancel = 1
        m_closeAsked = True
        Exit Sub
    End If
    ReleaseBrowser
End Sub

'=======================================================
' Sub: ReleaseBrowser
' Purpose: Release the WebView2 browser and the styler; the form stays loaded
'
' Description:
'   Finalizes the WebView2 wrapper (every COM interface and callback it
'   holds). Run by QueryClose, and by Tools_WebView2_Modal before it hands
'   an app link to the project, so the browser is gone while the project
'   works. Safe to run twice.
'
' Usage:
'   Frm.ReleaseBrowser   ' Tools_WebView2_Modal, before the hand-off
'=======================================================
Public Sub ReleaseBrowser()
    On Error Resume Next
    If Not WV2 Is Nothing Then WV2.Finalize
    Set WV2 = Nothing
    Set FormStyler = Nothing
End Sub

'=======================================================
' Property: AppLink
' Purpose: The app link the page followed, which closed the form
'
' Returns:
'   String - the link, e.g. "ms-word:ofe|u|https://...", or "" when
'            the form closed any other way
'
' Usage:
'   Link = Frm.AppLink   ' Tools_WebView2_Modal, after Show returns
'=======================================================
Public Property Get AppLink() As String
    AppLink = m_appLink
End Property

'=======================================================
' Sub: WV2_NavigationStarting
' Purpose: Catch an app link and hand it to the project instead of Edge
'
' Description:
'   Only when ShowWebpageModal was called with AppLinks:=True
'   (IsWebAppLinks); otherwise every navigation goes ahead as before, and
'   Edge asks the user whether to open the application. An app link is
'   any address whose scheme is not one a web page uses (IsAppLink), such
'   as ms-word:. It is cancelled before Edge's prompt, kept in
'   m_appLink, and the form hides, which ends the modal Show;
'   Tools_WebView2_Modal then passes it to the project's hook. A second
'   app link while the first is pending is cancelled and dropped.
'
' Parameters:
'   Sender - ICoreWebView2 pointer. Supplied by WebView2.
'   Args   - ICoreWebView2NavigationStartingEventArgs pointer. Supplied by WebView2.
'
' Usage:
'   ' Raised by the WebView2 class (WithEvents WV2)
'=======================================================
Private Sub WV2_NavigationStarting(ByVal Sender As LongPtr, ByVal Args As LongPtr)
    Dim Uri As String

    If Args = 0 Then Exit Sub
    If Not IsWebAppLinks() Then Exit Sub
    Uri = GetStringProperty(Args, NAV_START_ARGS_URI, "get_Uri")
    If Not IsAppLink(Uri) Then Exit Sub

    LetBoolProperty Args, NAV_START_ARGS_PUT_CANCEL, True
    If Len(m_appLink) > 0 Then Exit Sub
    m_appLink = Uri
    LogIt LOG_INFO, "WV2_NavigationStarting", "App link, handed to the project: " & Uri
    Me.Hide
End Sub

'=======================================================
' Function: IsAppLink
' Purpose: Whether an address leaves the browser for an application
'
' Description:
'   True for any scheme a web page does not load itself: anything but
'   http, https, about, data, blob and file. An address with no scheme
'   is not an app link.
'
' Parameters:
'   Uri - the address being navigated to
'
' Returns:
'   Boolean - True for an app link (mailto:, ms-word:, ...)
'
' Usage:
'   If IsAppLink(Uri) Then ...
'=======================================================
Private Function IsAppLink(ByVal Uri As String) As Boolean
    Dim Colon As Long
    Dim Scheme As String

    Colon = InStr(Uri, ":")
    If Colon < 2 Then Exit Function
    Scheme = LCase$(Left$(Uri, Colon - 1))
    Select Case Scheme
        Case "http", "https", "about", "data", "blob", "file"
            IsAppLink = False
        Case Else
            IsAppLink = True
    End Select
End Function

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
'   before calling, as the usual "Error " & Err.Number argument does.
'
'   Its entries are marked as a library's (SourceIsLibrary:=True): with
'   Tools_Log's source filter at lsProjectOnly, their INFO lines are
'   left out.
'
' Parameters:
'   Level    - LOG_WARNING. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_WARNING, "FailLoad", "The page did not load: " & m_failReason
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & _
        IIf(Level = LOG_INFO, " INFO ", " WARNING ") & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub

