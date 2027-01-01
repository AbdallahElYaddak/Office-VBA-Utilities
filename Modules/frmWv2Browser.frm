VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmWv2Browser
   ClientHeight    =   13815
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   9360.001
   OleObjectBlob   =   "frmWv2Browser.frx":0000
   ShowModal       =   0   'False
End
Attribute VB_Name = "frmWv2Browser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'=======================================================
' Module: frmWv2Browser
' Library: VBA-Utilities
' Purpose: UserForm hosting a Wv2Browser (tabs, optional tab bar and nav bar), modal or modeless
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   The window Tools_Wv2Modal.ShowWv2Browser shows. Built on frmWeb's
'   shell, with the Wv2 engine (Wv2Browser) in place of the WebView2
'   class, and the layout of tarboh's UserForm1 (WebView2-For-Excel-VBA).
'
'   Configure gives it the URL and the options before Show. On first
'   Activate it stretches Frame1 over the form, creates a Wv2Browser in
'   Frame1's window with the project's Edge profile
'   (Wv2DataFolder("Profile")), opens the URL in the first tab and, when
'   asked, a tab bar (36 px) and a nav bar (34 px) above the content, each
'   a WebView2 page of its own (Wv2DataFolder("TabBar"), ("NavBar")).
'
'   The form starts off-screen and comes on-screen only once the first
'   page has completed: browser focused, title bar dropped when
'   Borderless, and placed under the ribbon control in Anchor or centred
'   on the host window - at its designed size, or with a WidthShare /
'   HeightShare as shares of the work area of the monitor the host
'   window is on, moved back inside that area where it would cross an
'   edge (SizeToMonitor). With no page within LOAD_TIMEOUT_SECS, when the
'   browser cannot start, or when the first page fails (no network, DNS,
'   an HTTP error: Wv2Pane.LastNavSucceeded), it shows a message and
'   closes without coming on-screen. A first page that fails while a
'   newer navigation is already under way (the page's script moved on,
'   Wv2Pane.NewerNavPending) is not a failure: the form waits for that
'   one. With CloseOnFail False, a failed first page is shown as Edge's
'   error page instead; the other two still close the form.
'
'   Without Borderless the window has a resizable border (WS_THICKFRAME) and the bars
'   and the content follow its size. The page closes the window by posting the web
'   message given as Configure's CloseMessage ("" = no message closes it); the close
'   runs one tick later (SafeTimer), outside the WebView2 callback. window.close() is
'   not handled by the engine. Every close the form does itself goes that way
'   (CloseOnNextTick), and so does a close from outside (the X button, Alt+F4, a
'   WM_CLOSE from another program): QueryClose cancels it and closes one tick later, or
'   - while the page is still loading - stops the wait and closes quietly. A raw
'   WM_CLOSE handled inside the message crashed Word.
'
'   Close keys (Configure's CloseKeys True): Ctrl+W, Ctrl+Shift+W and
'   Ctrl+F4 close the window while its page has the keyboard
'   (OnPaneKeyDown); neither the page nor Edge gets them. With a tab bar
'   they are left alone: there Ctrl+W would mean the tab, not the window.
'
'   Unsaved text (Configure's AskUnsaved True): a script in the first
'   tab's pages and their frames remembers what each text box held before
'   the user typed in it (WatchTypingJs). A close by key, by
'   the page's message, the X button or Alt+F4 asks the page first
'   (RequestClose, TypedTextJs) and shows "Close without saving?" when a
'   box still holds something else, when a TinyMCE editor is dirty, or
'   when the page gives no answer within ASK_TIMEOUT_MS. Boxes for
'   searching or filtering do not count (input type search, or "search"
'   or "filter" in its name, id, placeholder or label), nor does
'   anything inside an element with the attribute data-no-unsaved.
'   Ticks and picked options do not count: only text. Text saved
'   without the page reloading or emptying the box still counts. Not
'   asked: Unload from code, an app link, the host quitting.
'
'   App links (Configure's AppLinks True): a link the first tab follows
'   to an application (ms-word:, mailto:, ...; IsAppLink) is cancelled
'   before Edge's "open this application?" prompt and goes to the
'   project's Wv2_OnAppLink (see Dependencies). A modal window hides,
'   Show returns, and Tools_Wv2Modal shuts the browser down, runs the
'   hook and unloads the form, as frmWeb does. A modeless window stays
'   open: the hook runs one tick later (m_linkTimer), outside the
'   WebView2 callback. A second link while one is pending is cancelled
'   and dropped. Links in other tabs or in frames are not caught; one
'   opening a new window is caught with ExternalLinks (below).
'
'   External links (Configure's ExternalLinks True): a web page on
'   another host than the first page's (IsOffSite; scheme and port not
'   compared) is cancelled in the first tab and opened in the default
'   browser one tick later (m_outTimer, Tools_GoToLink.GoToLocation). A
'   new window the first tab asks for (target="_blank", window.open;
'   OnPaneNewWindowRequested, Wv2Pane 1.7) never becomes a hidden tab:
'   off-site it goes to the browser, on the site (or an app link, with
'   AppLinks) it opens in the first tab. Frames are not affected.
'
'   Owner (Configure's Owned): VBA makes the host's window the form's
'   owner, so the form always stays above it and minimizes with it.
'   With Owned False the first Activate takes the owner off (UnOwn,
'   while the form is still off-screen) and gives the window its own
'   taskbar button (hidden and shown again): the host's window can then come
'   in front of it when clicked. The host's window is read before
'   that (m_hHost), so WidthShare / HeightShare still size the form on
'   the host's monitor. An un-owned window also gets minimize and
'   maximize buttons; BringToFront restores it when minimized and brings
'   it forward (the caller's "show it again").
'
'   Icon: the first tab's favicon becomes the window's icon (title bar,
'   taskbar, Alt+Tab), owned or not, and follows the page as it changes
'   (Wv2Pane's favicon sink, OnPaneFavicon; GDI+ makes the icon). A
'   runtime without ICoreWebView2_15 keeps VBA's icon.
'
'   Callers reach the engine through Browser - Wv2Browser's events
'   (TabAdded, TabTitleChanged, TabUrlChanged...) with WithEvents, on a
'   modeless window. Closing the form shuts the bars and the browser
'   down; the thunk region (Tools_Wv2Thunks) stays for the next window.
'
'   Form setup (only if the form has to be rebuilt without its .frx): as
'   frmWeb - Insert > UserForm, (Name) = frmWv2Browser, ShowModal =
'   False, about 480 x 720, ONE Frame control named Frame1; the code
'   lays it out.
'
' Usage:
'   ShowWv2Browser "https://example.com"                  ' Tools_Wv2Modal
'   Set Frm = ShowWv2Browser(URL, "Docs", Modal:=False, TabBar:=True, NavBar:=True)
'   Set Brw = Frm.Browser                                 ' WithEvents Brw As Wv2Browser
'
' Module Variables:
'   m_browser   - the Wv2Browser in Frame1
'   m_tabBar    - the tab bar, or Nothing
'   m_navBar    - the nav bar, or Nothing
'   m_closeTimer - one-shot SafeTimer that closes the form (CloseOnNextTick)
'   m_askTimer  - one-shot SafeTimer that acts on the page's answer about
'                 typed text, or on none within ASK_TIMEOUT_MS (AskUnsaved)
'   m_askPane   - the first tab, for its ExecuteScriptCompleted (AskUnsaved)
'   m_askId     - the callback id of the question to the page; 0 = none
'   m_askAnswer - its answer, "true" or "false"; "" when none came
'   m_asking    - the "Close without saving?" message is on-screen
'   m_linkTimer - one-shot SafeTimer that hands an app link over (AppLinks)
'   m_outTimer  - one-shot SafeTimer that opens m_outQueue (ExternalLinks)
'   m_outQueue  - addresses waiting for m_outTimer: Array(kind, uri, pane)
'   m_siteHost  - the first page's host, lower case (ExternalLinks)
'   m_hFrame    - Frame1's window handle (the WebView2 parent)
'   m_url, m_title, m_anchor, m_borderless, m_wantTabBar, m_wantNavBar,
'   m_closeOnFail, m_widthShare, m_heightShare, m_modal, m_appLinks,
'   m_owned, m_externalLinks, m_closeKeys, m_askUnsaved,
'   m_closeMessage - Configure's arguments
'   m_hHost     - the host's window, the form's owner when it first
'                 activated (SizeToMonitor)
'   m_started, m_revealed, m_failed, m_failReason - load state
'   m_closeAsked - a close came from outside while the page was loading
'   m_appLink   - the app link being handed over ("" when none)
'   m_hIcon     - the favicon icon set on the window, or 0
'   m_loadT0    - Timer when the browser started loading (RevealForm's line)
'   m_placedHow - how PlaceForm placed the form, for RevealForm's line
'   m_status    - the caller's Collection; "revealed", "failed", "closed"
'                 or "applink" (the link, modal only) added
'   FormStyler  - UserFormStyler, Borderless only
'
' Dependencies:
'   - Wv2Browser: Init, AddTabWithUrl, ActivePane, PaneAt, TabCount,
'     ResizeAll, Shutdown, NewWindowMode (1.3 or later: no spare pane
'     in mode 0)
'   - Wv2Pane: IsPageLoaded, LastNavSucceeded, LastNavErrorStatus,
'     CtrlPtr, SetWebMsgSink, View_AddWebMessageReceived (it calls OnPaneWebMessage back),
'     SetNavSink, version 1.1 or later (it calls OnPaneNavigationStarting back),
'     SetFaviconSink, View15_AddFaviconChanged, version 1.5 or later (it
'     calls OnPaneFavicon back), NewerNavPending, version 1.6 or later,
'     View_Navigate; version 1.7 or later for ExternalLinks (it calls
'     OnPaneNewWindowRequested back); version 1.10 or later: SetKeySink,
'     Ctrl_AddAcceleratorKeyPressed (it calls OnPaneKeyDown back),
'     View_AddScriptToExecuteOnDocumentCreated, View_ExecuteScript,
'     ExecuteScriptCompleted event
'   - Tools_GoToLink: GoToLocation (ExternalLinks)
'   - Wv2TabBar: Init, Resize, Shutdown
'   - Wv2NavBar: Init, Resize, Shutdown
'   - Tools_Wv2Thunks: Wv2Dcf, WV2_RECT, GetClientRect, GetAncestor,
'     GetWindowLongPtrW, SetWindowLongPtrW, SetWindowPos, GA_ROOT,
'     WV2_GWL_STYLE, WV2_WS_THICKFRAME, SWP_* (also UnOwn), ComRelease
'   - Tools_Wv2Loader: Wv2DataFolder
'   - Tools_MonitorInfo: GetWindowMonitorInfo, GetWindowDpi (SizeToMonitor)
'   - SafeTimer: StartTimer, TimerCall event (m_closeTimer, m_linkTimer,
'     m_outTimer, m_askTimer)
'   - UserFormStyler: HideTitleBar, TransparentColor (Borderless only)
'   - Indirectly: Wv2Environment (through Wv2Browser)
'   - Indirectly: ComCallbackHandler (through Wv2Browser)
'   - Indirectly: Wv2Element (through Wv2Browser)
'   - Indirectly: Wv2SettingsBridge (through Wv2Browser)
'   - Indirectly: Tools_Wv2Json (through Wv2Browser)
'   - Indirectly: Tools_Wv2Log (through Wv2Browser)
'   - Indirectly: Tools_Wv2Url (through Wv2Browser)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 (Frame1)
'   - Reference: kernel32 API (SetEnvironmentVariableW), x64 only
'   - Reference: user32 API (GetWindow, GetWindowRect, ShowWindow, IsIconic,
'     BringWindowToTop, SetForegroundWindow, SendMessageW, DestroyIcon),
'     x64 only
'   - Reference: gdiplus API (OnPaneFavicon), x64 only
'   - Reference: shlwapi API (SHCreateMemStream, OnPaneFavicon), x64 only
'   - Host: Any (x64 Office)
'   - Project supplies: only when it shows the window with AppLinks -
'       Public Sub Wv2_OnAppLink(ByVal Caller As frmWv2Browser, _
'           ByVal Link As String)
'     (does what the link asks; a modal window is already closed, a
'     modeless one is still open). Called through Application.Run. Type
'     Caller as the project's own frmWv2Browser, never As Object: from an
'     add-in the hook is also found by other files' windows, and the type
'     turns them away. It handles its own errors. Missing, the link is
'     logged and dropped.
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). Set it in
'                     Tools > <project> Properties > General >
'                     Conditional Compilation Arguments; it is stored
'                     in the Office file, so importing never sets it.
'
' Change Log:
'   v2.0 - 27-01-01
'       * Configure: new optional CloseMessage, the web message that closes the window.
'         Default "": no message does; it was always one fixed message.
'   v1.11 - 26-12-26
'       * Configure: optional CloseKeys (default False). True: Ctrl+W,
'         Ctrl+Shift+W and Ctrl+F4 in the page close the window (no tab bar).
'       * Configure: optional AskUnsaved (default False). True: a close by key, by the
'         page's close message, X or Alt+F4 first asks "Close without saving?" when text
'         was typed in the page (RequestClose).
'   v1.10 - 26-12-22
'       * The wait for the first page sleeps 1 ms on every pass; it kept a
'         CPU core busy.
'   v1.9 - 26-12-17
'       * With ExternalLinks and no tab bar the browser gets NewWindowMode 0
'         before Init (needs Wv2Browser 1.3): the form takes the first tab's
'         new windows itself, so the hidden spare pane, one more WebView2
'         process for as long as the window was open, was never used.
'   v1.8 - 26-12-11
'       * RevealForm logs one line when the window comes on-screen: the
'         seconds since it started loading, where it was placed (under the
'         anchor control, sized to the monitor, or centred at its designed
'         size, with the reason when an anchor was given but not usable)
'         and the first page. Until now a pane that opened left no line.
'   v1.7 - 26-12-11
'       * Configure: optional ExternalLinks (default False). True: a web page
'         on another host than the first page's opens in the default
'         browser; a new window from the first tab opens in that tab when on
'         the site (needs Wv2Pane 1.7). New OnPaneNewWindowRequested.
'   v1.6 - 26-12-07
'       * A first page that fails while a newer navigation is under way
'         (Wv2Pane.NewerNavPending; needs Wv2Pane 1.6) is waited past,
'         whatever its status: such a site's "/" no longer ends in "The page
'         could not be loaded" (status 9 when its script moves on).
'   v1.5 - 26-12-06
'       * Owned False also adds minimize and maximize buttons (UnOwn).
'       * New BringToFront: restores a minimized window and brings it forward.
'       * The first tab's favicon is the window's icon (OnPaneFavicon, DropIcon;
'         needs Wv2Pane 1.5).
'   v1.4 - 26-12-06
'       * Configure: optional Owned (default True). False: the window has no
'         owner and its own taskbar button, so the host's window can come in
'         front of it (UnOwn). SizeToMonitor reads the host's window saved at
'         the first Activate (m_hHost), not the owner.
'   v1.3 - 26-11-10
'       * Configure: optional Modal and AppLinks. With AppLinks, an app link
'         the first tab follows goes to the project's Wv2_OnAppLink instead of
'         Edge's prompt; modal closes, modeless stays open. New
'         OnPaneNavigationStarting, AppLink, RunAppLinkHook, ShutdownBrowser.
'   Full wording and older entries: ChangeLogs/frmWv2Browser.txt (VBA-Utilities repo)
'=======================================================

' GDI+ start-up input (gdiplusinit.h GdiplusStartupInput), for the favicon
Private Type FAV_GDIPLUS_INPUT
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare PtrSafe Function GetWindow Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal uCmd As Long) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
    ByVal hwnd As LongPtr, ByRef lpRect As WV2_RECT) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function BringWindowToTop Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function SendMessageW Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyIcon Lib "user32" (ByVal hIcon As LongPtr) As Long
Private Declare PtrSafe Function SHCreateMemStream Lib "shlwapi" ( _
    ByRef pInit As Byte, ByVal cbInit As Long) As LongPtr
Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" ( _
    ByRef token As LongPtr, ByRef inputbuf As FAV_GDIPLUS_INPUT, ByVal outputbuf As LongPtr) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
Private Declare PtrSafe Function GdipCreateBitmapFromStream Lib "gdiplus" ( _
    ByVal stream As LongPtr, ByRef bitmap As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateHICONFromBitmap Lib "gdiplus" ( _
    ByVal bitmap As LongPtr, ByRef hbmReturn As LongPtr) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal image As LongPtr) As Long

Private m_browser As Wv2Browser
Private m_tabBar As Wv2TabBar
Private m_navBar As Wv2NavBar
Private WithEvents m_closeTimer As SafeTimer
Private WithEvents m_askTimer As SafeTimer
Private WithEvents m_askPane As Wv2Pane
Private m_askId As Long
Private m_askAnswer As String
Private m_asking As Boolean
Private m_closeKeys As Boolean
Private m_askUnsaved As Boolean
Private m_closeMessage As String
Private WithEvents m_linkTimer As SafeTimer
Private m_hFrame As LongPtr
Private m_url As String
Private m_title As String
Private m_anchor As Object
Private m_borderless As Boolean
Private m_wantTabBar As Boolean
Private m_wantNavBar As Boolean
Private m_closeOnFail As Boolean
Private m_started As Boolean
Private m_revealed As Boolean
Private m_failed As Boolean
Private m_failReason As String
Private m_closeAsked As Boolean
Private m_status As Collection
Private m_widthShare As Single
Private m_heightShare As Single
Private m_modal As Boolean
Private m_appLinks As Boolean
Private m_appLink As String
Private m_owned As Boolean
Private m_externalLinks As Boolean
Private m_siteHost As String
Private m_outQueue As Collection
Private WithEvents m_outTimer As SafeTimer
Private m_hHost As LongPtr
Private m_hIcon As LongPtr
Private m_loadT0 As Single
Private m_placedHow As String
Private FormStyler As UserFormStyler

Private Const MODULE_NAME As String = "frmWv2Browser"
Private Const OFFSCREEN_LEFT As Single = -20000
Private Const LOAD_TIMEOUT_SECS As Single = 30
' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1
Private Const TABBAR_HEIGHT_PX As Long = 36
Private Const NAVBAR_HEIGHT_PX As Long = 34
' GetCustomControlLocation's rectangles are pixels at 100% (96 DPI)
Private Const PTS_PER_PX As Single = 0.75
' ICoreWebView2Controller vtable: MoveFocus, NotifyParentWindowPositionChanged
Private Const CTRL_MOVE_FOCUS As Long = 12
Private Const CTRL_NOTIFY_PARENT_MOVED As Long = 23
Private Const MOVE_FOCUS_PROGRAMMATIC As Long = 0
' Longest wait for the page's answer about typed text (AskUnsaved)
Private Const ASK_TIMEOUT_MS As Long = 2000
' Virtual keys of the close keys (CloseKeys)
Private Const VK_W As Long = &H57
Private Const VK_F4 As Long = &H73
' COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED: documented for a
' navigation the host cancelled; waited past as before 1.6
Private Const WEB_ERROR_OPERATION_CANCELED As Long = 14
' GetWindow: the window that owns this one (the host's window)
Private Const GW_OWNER As Long = 4
' SetWindowLongPtrW: the owner slot of a top-level window, the extended
' style, and the style that gives an owned or plain window a taskbar button
Private Const GWLP_HWNDPARENT As Long = -8
Private Const GWL_EXSTYLE As Long = -20
Private Const WS_EX_APPWINDOW As Long = &H40000
' ShowWindow: hide, then show without activating (UnOwn)
Private Const SW_HIDE As Long = 0
Private Const SW_SHOWNA As Long = 8
Private Const SW_RESTORE As Long = 9
' Window style: the title bar's minimize and maximize buttons (UnOwn)
Private Const WS_MINIMIZEBOX As Long = &H20000
Private Const WS_MAXIMIZEBOX As Long = &H10000
' WM_SETICON and its wParam values (the favicon)
Private Const WM_SETICON As Long = &H80
Private Const ICON_SMALL As Long = 0
Private Const ICON_BIG As Long = 1
Private Const PTS_PER_INCH As Single = 72
' The project's hook for an app link (AppLinks only)
Private Const HOOK_APP_LINK As String = "Wv2_OnAppLink"
' Where a queued address opens (QueueOutgoing; ExternalLinks only)
Private Const OUT_BROWSER As Long = 1
Private Const OUT_THIS_TAB As Long = 2

' Log levels, numbered as Tools_Log's LogLevel enum
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' Sub: Configure
' Purpose: Set what the form shows and how, before Show
'
' Description:
'   Called by Tools_Wv2Modal.ShowWv2Browser. Calling it after the form
'   has started has no effect on the running browser.
'
' Parameters:
'   URL        - the page for the first tab. Required.
'   Title      - the window caption and the caption of its messages. Required.
'   TabBar     - show the tab bar. Required.
'   NavBar     - show the nav bar (back, forward, reload, address). Required.
'   Anchor     - a GetCustomControlLocation Dictionary to place the form
'                under, or Nothing to centre it. Required.
'   Borderless - drop the title bar and border (no resizing). Required.
'   CloseOnFail - True: a failed first page ends in a message and the
'                form closes; False: the form comes on-screen with Edge's
'                error page. Required.
'   Status     - a Collection the form adds "revealed" to once it is
'                on-screen, "failed" when it gives up, or "closed" when it
'                was closed before the page loaded, so the caller can tell
'                without touching a form that may have unloaded itself.
'                Required.
'   WidthShare - the form's width as a share of the usable area (the
'                work area, without the taskbar) of the monitor the host
'                window is on: 0.75 = 75%. 0 keeps the designed width.
'                Not used with an Anchor. Optional, default 0.
'   HeightShare - the same for the height. Optional, default 0.
'   Modal      - True when the caller shows the form vbModal: an app link
'                then closes it. Optional, default True.
'   AppLinks   - True: an app link the first tab follows goes to the
'                project's Wv2_OnAppLink instead of Edge's prompt.
'                Optional, default False.
'   Owned      - True: the host's window owns the form, which stays above
'                it and minimizes with it. False: no owner and a taskbar
'                button of its own, minimize and maximize buttons; clicking
'                the host's window brings it in front of the form (UnOwn).
'                Optional, default True.
'   ExternalLinks - True: a web page on another host than URL's opens in
'                the default browser, not in the window; a new window
'                the first tab asks for opens in that tab when it is on
'                the site. Optional, default False.
'   CloseKeys  - True: Ctrl+W, Ctrl+Shift+W and Ctrl+F4 in the page close
'                the window. No effect with TabBar. Optional, default False.
'   AskUnsaved - True: a close by key, page message, X or Alt+F4 asks
'                first when text was typed in the page. Optional,
'                default False.
'   CloseMessage - the web message with which the first tab's page closes
'                the window. Optional, default "" (no message closes it).
'
' Usage:
'   Frm.Configure URL, "Docs", False, False, Nothing, False, True, Status
'   Frm.Configure URL, "Docs", False, True, Nothing, False, True, Status, 0.75, 0.75
'   Frm.Configure URL, "Docs", False, True, Nothing, False, True, Status, 0, 0, False, True
'   Frm.Configure URL, "Docs", False, True, Nothing, False, True, Status, Modal:=False, Owned:=False
'   Frm.Configure URL, "Docs", False, False, Nothing, True, True, Status, ExternalLinks:=True
'   Frm.Configure URL, "Docs", False, False, Nothing, True, True, Status, CloseKeys:=True, AskUnsaved:=True
'   Frm.Configure URL, "Docs", False, False, Nothing, True, True, Status, CloseMessage:="my-close"
'=======================================================
Public Sub Configure(ByVal URL As String, ByVal Title As String, ByVal TabBar As Boolean, _
        ByVal NavBar As Boolean, ByVal Anchor As Object, ByVal Borderless As Boolean, _
        ByVal CloseOnFail As Boolean, ByVal Status As Collection, _
        Optional ByVal WidthShare As Single = 0, Optional ByVal HeightShare As Single = 0, _
        Optional ByVal Modal As Boolean = True, Optional ByVal AppLinks As Boolean = False, _
        Optional ByVal Owned As Boolean = True, Optional ByVal ExternalLinks As Boolean = False, _
        Optional ByVal CloseKeys As Boolean = False, Optional ByVal AskUnsaved As Boolean = False, _
        Optional ByVal CloseMessage As String = "")
    m_url = URL
    m_title = Title
    m_wantTabBar = TabBar
    m_wantNavBar = NavBar
    Set m_anchor = Anchor
    m_borderless = Borderless
    m_closeOnFail = CloseOnFail
    Set m_status = Status
    m_widthShare = WidthShare
    m_heightShare = HeightShare
    m_modal = Modal
    m_appLinks = AppLinks
    m_owned = Owned
    m_externalLinks = ExternalLinks
    m_closeKeys = CloseKeys And Not TabBar
    m_askUnsaved = AskUnsaved
    m_closeMessage = CloseMessage
    m_siteHost = HostOf(URL)
    If m_externalLinks And Len(m_siteHost) = 0 Then
        LogIt LOG_WARNING, "Configure", "ExternalLinks has no effect: the first page has no host (" & URL & ")"
    End If
End Sub

'=======================================================
' Property Get: Browser
' Purpose: The Wv2Browser this form hosts, for a caller's WithEvents
'
' Returns:
'   Wv2Browser - the browser; Nothing before the form has started or
'                after it closed
'
' Usage:
'   Set m_brw = Frm.Browser   ' Private WithEvents m_brw As Wv2Browser
'=======================================================
Public Property Get Browser() As Wv2Browser
    Set Browser = m_browser
End Property

'=======================================================
' Sub: UserForm_Initialize
' Purpose: Move the form off-screen before it is shown
'
' Usage:
'   ' Raised by VBA when the form is loaded
'=======================================================
Private Sub UserForm_Initialize()
    Me.Left = OFFSCREEN_LEFT
End Sub

'=======================================================
' Sub: UserForm_Activate
' Purpose: Start the browser the first time the form activates, then reveal the form
'
' Description:
'   Runs once (m_started); the form and Frame1 have windows by then. Sets the caption,
'   saves the host's window (m_hHost, the form's owner) and, with Owned False, takes the
'   owner off (UnOwn); unless Borderless, adds a resizable border; sets
'   WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS (Edge's overlay scrollbars off) before the
'   browser process starts; starts the browser (StartBrowser) and waits, running
'   DoEvents, until the first tab's page has completed (RevealForm) or LOAD_TIMEOUT_SECS
'   have passed (FailLoad). A page that completed with an error ends in FailLoad too, or
'   with CloseOnFail False is logged and revealed; one cancelled (14), or one that
'   failed while a newer navigation is under way (Pane.NewerNavPending: its script moved
'   on, as some sites' "/" does), is waited past. A close asked for while it loads
'   (m_closeAsked, see UserForm_QueryClose) ends the wait: the form closes quietly
'   (CloseAfterAsk), with no message. In a modal window, an app link while it loads ends
'   the wait too: the form hides, Show returns, and Tools_Wv2Modal hands the link over.
'
' Usage:
'   ' Raised by VBA when the form is shown
'=======================================================
Private Sub UserForm_Activate()
    Dim T0 As Single
    Dim Pane As Wv2Pane

    If m_started Then Exit Sub
    m_started = True
    Me.Caption = m_title
    LayoutFrame
    m_hFrame = Frame1.[_GethWnd]
    m_hHost = GetWindow(GetAncestor(m_hFrame, GA_ROOT), GW_OWNER)
    If Not m_owned Then UnOwn
    If Not m_borderless Then AddResizeBorder
    ' Edge's "fluent" overlay scrollbars fade out when the pointer leaves
    ' and ignore the page's scrollbar styling: off, before the browser
    ' process starts (as frmWeb).
    SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), _
        StrPtr("--disable-features=msOverlayScrollbarWinStyle,msOverlayScrollbarWinStyleAnimation,OverlayScrollbar,FluentOverlayScrollbar,FluentScrollbar")

    m_loadT0 = Timer
    If StartBrowser() Then
        Set Pane = m_browser.ActivePane
        T0 = Timer
        Do While Not m_failed
            If m_closeAsked Then Exit Do
            If m_modal And Len(m_appLink) > 0 Then Exit Do
            If Pane.IsPageLoaded Then
                If Pane.LastNavSucceeded Then
                    RevealForm
                    Exit Sub
                End If
                If Pane.LastNavErrorStatus <> WEB_ERROR_OPERATION_CANCELED And Not Pane.NewerNavPending Then
                    m_failReason = "navigation failed, WebErrorStatus " & Pane.LastNavErrorStatus
                    If Not m_closeOnFail Then
                        LogIt LOG_WARNING, "UserForm_Activate", "The page did not load: " & m_failReason & _
                            " (" & m_url & "); showing the error page (CloseOnFail False)"
                        RevealForm
                        Exit Sub
                    End If
                    Exit Do
                End If
            End If
            If Timer < T0 Then T0 = T0 - 86400   ' Timer went back to 0 at midnight
            If Timer - T0 >= LOAD_TIMEOUT_SECS Then
                m_failReason = "no page within " & LOAD_TIMEOUT_SECS & " seconds"
                Exit Do
            End If
            DoEvents
            Sleep WAIT_PAUSE_MS
        Loop
    End If
    If m_modal And Len(m_appLink) > 0 Then
        Me.Hide                 ' Show returns; Tools_Wv2Modal hands the link over
    ElseIf m_closeAsked Then
        CloseAfterAsk
    Else
        FailLoad
    End If
End Sub

'=======================================================
' Function: StartBrowser
' Purpose: Create the browser, its first tab and the bars asked for, and lay them out
'
' Description:
'   Wv2Browser.Init waits for the environment; AddTabWithUrl waits for
'   the tab's controller and starts the navigation. The form becomes the
'   first tab's web-message sink (OnPaneWebMessage) and, with AppLinks or
'   ExternalLinks, its navigation sink (OnPaneNavigationStarting,
'   OnPaneNewWindowRequested). A bar that fails is
'   logged and left out; the browser still opens. Any failure before
'   that sets m_failReason and returns False.
'
' Returns:
'   Boolean - True when the first tab is navigating
'
' Usage:
'   If StartBrowser() Then ...   ' from UserForm_Activate
'=======================================================
Private Function StartBrowser() As Boolean
    Dim Pane As Wv2Pane
    Dim Profile As String

    On Error GoTo Failed
    Profile = Wv2DataFolder("Profile")
    If LenB(Profile) = 0 Then
        m_failReason = "no WebView2 data folder (LOCALAPPDATA)"
        Exit Function
    End If
    Set m_browser = New Wv2Browser
    ' The form takes the first tab's new windows itself (ExternalLinks) and
    ' there is no tab bar to open others from: no spare pane is needed.
    ' Before Init, which would schedule one.
    If m_externalLinks And Not m_wantTabBar Then m_browser.NewWindowMode = 0
    If Not m_browser.Init(m_hFrame, Profile) Then
        m_failReason = "the WebView2 environment did not start"
        Exit Function
    End If
    Set Pane = m_browser.AddTabWithUrl(m_url)
    If Pane Is Nothing Then
        m_failReason = "the first tab could not be created"
        Exit Function
    End If
    Pane.SetWebMsgSink Me
    If Pane.View_AddWebMessageReceived() <> 0 Then
        LogIt LOG_WARNING, "StartBrowser", "Web messages not received: the page's own close message will not close the window"
    End If
    If m_appLinks Or m_externalLinks Then Pane.SetNavSink Me
    If m_closeKeys Then
        Pane.SetKeySink Me
        If Pane.Ctrl_AddAcceleratorKeyPressed() <> 0 Then
            LogIt LOG_WARNING, "StartBrowser", "Shortcut keys not received: Ctrl+W will not close the window"
        End If
    End If
    If m_askUnsaved Then
        Set m_askPane = Pane
        ' For the pages after this one; RevealForm gives it to the first page
        If Pane.View_AddScriptToExecuteOnDocumentCreated(WatchTypingJs()) <> 0 Then
            LogIt LOG_WARNING, "StartBrowser", "Typing is watched in the first page only (AskUnsaved)"
        End If
    End If
    ' The page's favicon becomes the window's icon (OnPaneFavicon); a runtime
    ' without ICoreWebView2_15 keeps VBA's icon (Wv2Pane logs it)
    Pane.SetFaviconSink Me
    Pane.View15_AddFaviconChanged

    If m_wantTabBar Then
        Set m_tabBar = New Wv2TabBar
        If Not m_tabBar.Init(m_browser, m_hFrame, Wv2DataFolder("TabBar")) Then
            LogIt LOG_WARNING, "StartBrowser", "The tab bar did not start; left out"
            Set m_tabBar = Nothing
        End If
    End If
    If m_wantNavBar Then
        Set m_navBar = New Wv2NavBar
        If Not m_navBar.Init(m_browser, m_hFrame, Wv2DataFolder("NavBar")) Then
            LogIt LOG_WARNING, "StartBrowser", "The nav bar did not start; left out"
            Set m_navBar = Nothing
        End If
    End If
    LayoutPanes
    StartBrowser = True
    Exit Function
Failed:
    m_failReason = "error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: AddResizeBorder
' Purpose: Give the form's window a resizable border (WS_THICKFRAME)
'
' Description:
'   A UserForm has a fixed border. As tarboh's UserForm1: the form's
'   window is Frame1's root ancestor; the style is changed and the frame
'   redrawn (SWP_FRAMECHANGED). UserForm_Resize then lays the panes out.
'
' Usage:
'   AddResizeBorder   ' from UserForm_Activate, unless Borderless
'=======================================================
Private Sub AddResizeBorder()
    Dim HForm As LongPtr
    Dim Style As LongPtr

    HForm = GetAncestor(m_hFrame, GA_ROOT)
    If HForm = 0 Then Exit Sub
    Style = GetWindowLongPtrW(HForm, WV2_GWL_STYLE)
    SetWindowLongPtrW HForm, WV2_GWL_STYLE, Style Or WV2_WS_THICKFRAME
    SetWindowPos HForm, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED
End Sub

'=======================================================
' Sub: UnOwn
' Purpose: Take the host's window off as the form's owner and give the form a taskbar button
'
' Description:
'   An owned window always stays above its owner, so the host's window cannot come in
'   front of the form. SetWindowLongPtrW GWLP_HWNDPARENT 0 removes the owner and
'   WS_EX_APPWINDOW is added. The taskbar decides on a button when a window is shown,
'   and the form was shown while owned: it is hidden and shown again (SW_SHOWNA, not
'   activated) so the taskbar gives it a button of its own. Without that it had none
'   until a later Show. The title bar also gets the minimize and maximize buttons
'   (WS_MINIMIZEBOX, WS_MAXIMIZEBOX): an owned window would minimize into a stub above
'   the taskbar, an un-owned one to its taskbar button. Runs in the first Activate,
'   while the form is still off-screen. Failing, it logs and the form keeps its owner.
'
' Usage:
'   If Not m_owned Then UnOwn   ' from UserForm_Activate
'=======================================================
Private Sub UnOwn()
    Dim HForm As LongPtr
    Dim ExStyle As LongPtr
    Dim Style As LongPtr

    On Error GoTo Failed
    HForm = GetAncestor(m_hFrame, GA_ROOT)
    If HForm = 0 Then
        LogIt LOG_WARNING, "UnOwn", "The form's window was not found; the host's window stays its owner"
        Exit Sub
    End If
    SetWindowLongPtrW HForm, GWLP_HWNDPARENT, 0
    ExStyle = GetWindowLongPtrW(HForm, GWL_EXSTYLE)
    SetWindowLongPtrW HForm, GWL_EXSTYLE, ExStyle Or WS_EX_APPWINDOW
    Style = GetWindowLongPtrW(HForm, WV2_GWL_STYLE)
    SetWindowLongPtrW HForm, WV2_GWL_STYLE, Style Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX
    SetWindowPos HForm, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED
    ShowWindow HForm, SW_HIDE
    ShowWindow HForm, SW_SHOWNA
    Exit Sub
Failed:
    LogIt LOG_ERROR, "UnOwn", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: BringToFront
' Purpose: Bring the open window in front, restoring it when it is minimized
'
' Description:
'   For a caller that shows an open window again (a button that opens the page when it
'   is not open, and brings it forward when it is). Restores a minimized window
'   (ShowWindow SW_RESTORE), then BringWindowToTop and SetForegroundWindow, and gives
'   the page the focus. Unlike Show vbModeless it leaves the window's style alone (Show
'   clears WS_EX_APPWINDOW; it also restores a minimized window). Windows hands the
'   foreground over only when the host is the foreground program, as when the user
'   clicked its button; otherwise the window is restored but another program keeps the
'   foreground. Nothing happens before the form is on-screen, or after it closed.
'
' Usage:
'   If IsOpen Then Frm.BringToFront Else Set Frm = ShowWv2Browser(...)
'=======================================================
Public Sub BringToFront()
    Dim HForm As LongPtr

    On Error GoTo Failed
    If Not m_revealed Or m_hFrame = 0 Then Exit Sub
    HForm = GetAncestor(m_hFrame, GA_ROOT)
    If HForm = 0 Then Exit Sub
    If IsIconic(HForm) <> 0 Then ShowWindow HForm, SW_RESTORE
    BringWindowToTop HForm
    SetForegroundWindow HForm
    RefocusBrowser
    Exit Sub
Failed:
    LogIt LOG_ERROR, "BringToFront", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: FailLoad
' Purpose: Tell the user the page did not load, and close the form unseen
'
' Description:
'   Logs m_failReason, shows a message captioned with the title, then
'   starts m_closeTimer, which unloads the form a tick later, after Show
'   has returned; QueryClose shuts the browser down. The form is still
'   off-screen.
'
' Usage:
'   FailLoad   ' from UserForm_Activate
'=======================================================
Private Sub FailLoad()
    LogIt LOG_WARNING, "FailLoad", "The page did not load: " & m_failReason & " (" & m_url & ")"
    If Not m_status Is Nothing Then
        On Error Resume Next
        m_status.Add True, "failed"
        On Error GoTo 0
    End If
    MsgBox "The page could not be loaded. Check your connection and try again.", _
        vbExclamation, m_title
    ' Not Unload Me: this runs inside Activate, while Show is still running,
    ' and the lab saw the form load again and fail a second time (two
    ' messages, 26-10-25). Close one tick later, as for the page's message.
    CloseOnNextTick
End Sub

'=======================================================
' Sub: RevealForm
' Purpose: Bring the form on-screen with the browser focused
'
' Description:
'   Runs once (m_revealed). Drops the title bar and makes the back
'   colour transparent when Borderless (UserFormStyler), places the form
'   (PlaceForm), lays the panes out for the final size, tells every tab
'   its parent window moved, and gives the active tab keyboard focus so
'   wheel scrolling works straight away. Logs one line: the seconds
'   since the browser started, where the form was placed (m_placedHow)
'   and the first page.
'
' Usage:
'   RevealForm   ' from UserForm_Activate, once the first page has completed
'=======================================================
Private Sub RevealForm()
    Dim i As Long
    Dim Secs As Single

    If m_revealed Then Exit Sub
    m_revealed = True
    If Not m_status Is Nothing Then m_status.Add True, "revealed"
    On Error Resume Next
    If m_borderless Then
        Set FormStyler = New UserFormStyler
        FormStyler.HideTitleBar Me
        FormStyler.TransparentColor
    End If
    PlaceForm
    LayoutFrame
    LayoutPanes
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, "RevealForm", "Error " & Err.Number & ": " & Err.Description
        Err.Clear
    End If
    For i = 1 To m_browser.TabCount
        Wv2Dcf m_browser.PaneAt(i).CtrlPtr, CTRL_NOTIFY_PARENT_MOVED, ""
    Next i
    If Not m_askPane Is Nothing Then m_askPane.View_ExecuteScript WatchTypingJs()
    RefocusBrowser
    Secs = Timer - m_loadT0
    If Secs < 0 Then Secs = Secs + 86400       ' Timer went back to 0 at midnight
    LogIt LOG_INFO, "RevealForm", "Shown after " & Format$(Secs, "0.00") & " s, " & _
        m_placedHow & " (" & Format$(Me.Left, "0") & ", " & Format$(Me.Top, "0") & ", " & _
        Format$(Me.Width, "0") & " x " & Format$(Me.Height, "0") & " pt): " & m_url
End Sub

'=======================================================
' Sub: UserForm_MouseMove
' Purpose: Give keyboard focus back to the browser when the pointer returns to the form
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
' Purpose: Move keyboard focus into the active tab, once the form is on-screen
'
' Description:
'   ICoreWebView2Controller::MoveFocus (vtable 12), reason PROGRAMMATIC.
'   Until the browser has focus the wheel does nothing.
'
' Usage:
'   RefocusBrowser   ' from RevealForm and the MouseMove handlers
'=======================================================
Private Sub RefocusBrowser()
    Dim Pane As Wv2Pane

    On Error Resume Next
    If Not m_revealed Or m_browser Is Nothing Then Exit Sub
    Set Pane = m_browser.ActivePane
    If Not Pane Is Nothing Then Wv2Dcf Pane.CtrlPtr, CTRL_MOVE_FOCUS, "", MOVE_FOCUS_PROGRAMMATIC
End Sub

'=======================================================
' Sub: PlaceForm
' Purpose: Place the form under the anchor control, or centre it on the host window
'
' Description:
'   As frmWeb: with an anchor holding "Element" and "Application" the
'   form sits a third of the control's height below it and spans the
'   window, the arithmetic kept exactly as frmWeb's (rectangles in
'   pixels at 100%, converted at PTS_PER_PX). Otherwise CentreOnHost.
'
' Usage:
'   PlaceForm   ' from RevealForm
'=======================================================
Private Sub PlaceForm()
    If Not AnchorUsable(m_anchor) Then
        CentreOnHost
        If Not m_anchor Is Nothing Then m_placedHow = m_placedHow & " (the anchor had no control's place)"
        Exit Sub
    End If
    m_placedHow = "under the anchor control"
    With Me
        .Top = PTS_PER_PX * (m_anchor("Element").Bottom + (0.333 * m_anchor("Element").Height))
        .Height = PTS_PER_PX * (m_anchor("Application").Bottom - .Top - (1.1 * m_anchor("Element").Height))
        .Left = PTS_PER_PX * (m_anchor("Application").Left + .Top)
        .Width = PTS_PER_PX * (m_anchor("Application").Width - (2 * .Top))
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
'   Boolean - True when Anchor has both "Element" and "Application"
'
' Usage:
'   If AnchorUsable(m_anchor) Then ...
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
'   With a WidthShare or HeightShare (Configure), SizeToMonitor sizes
'   and places the form. Otherwise, or when that fails, the form keeps
'   its designed size and is centred on Application's window.
'
' Usage:
'   CentreOnHost   ' from PlaceForm
'=======================================================
Private Sub CentreOnHost()
    If m_widthShare > 0 Or m_heightShare > 0 Then
        m_placedHow = "sized to the monitor"
        If SizeToMonitor() Then Exit Sub
    End If
    m_placedHow = "centred at its designed size"
    Me.Top = Application.Top + (0.5 * (Application.Height - Me.Height))
    Me.Left = Application.Left + (0.5 * (Application.Width - Me.Width))
End Sub

'=======================================================
' Function: SizeToMonitor
' Purpose: Size the form as shares of the host monitor's work area, centred on the host window
'
' Description:
'   The host window is the form's owner when it first activated
'   (m_hHost; with Owned False the owner is gone by now); the monitor
'   is the one it is on (GetWindowMonitorInfo), and its work
'   area leaves the taskbar out. Width and height are WidthShare and
'   HeightShare of that work area (a share of 0 keeps the designed
'   size). The form is centred on the host window, then moved back
'   inside the work area where it would cross an edge. Pixels become
'   points at the host window's DPI (GetWindowDpi).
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
    Dim Host As WV2_RECT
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
    hHost = m_hHost
    If hHost = 0 Then
        LogIt LOG_WARNING, "SizeToMonitor", "The form had no owner window when it activated; centring at the designed size"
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
    If m_widthShare > 0 Then w = m_widthShare * (AreaR - AreaL)
    If m_heightShare > 0 Then h = m_heightShare * (AreaB - AreaT)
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

'=======================================================
' Sub: UserForm_Resize
' Purpose: Keep Frame1, the bars and the content filling the form when it is resized
'
' Usage:
'   ' Raised by VBA when the form is resized
'=======================================================
Private Sub UserForm_Resize()
    On Error Resume Next
    LayoutFrame
    LayoutPanes
End Sub

'=======================================================
' Sub: LayoutFrame
' Purpose: Make Frame1 borderless and stretch it over the form's inside area
'
' Usage:
'   LayoutFrame   ' from UserForm_Activate, RevealForm and UserForm_Resize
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
' Sub: LayoutPanes
' Purpose: Stack the tab bar, the nav bar and the content inside Frame1's client area
'
' Description:
'   As tarboh's UserForm1: from Frame1's client rectangle (pixels), the
'   tab bar takes TABBAR_HEIGHT_PX at the top, the nav bar
'   NAVBAR_HEIGHT_PX below it, and every tab the rest (ResizeAll). A bar
'   that is not there takes no room.
'
' Usage:
'   LayoutPanes   ' from StartBrowser, RevealForm and UserForm_Resize
'=======================================================
Private Sub LayoutPanes()
    Dim Rc As WV2_RECT
    Dim Bar As WV2_RECT
    Dim y As Long

    If m_browser Is Nothing Or m_hFrame = 0 Then Exit Sub
    GetClientRect m_hFrame, Rc
    y = Rc.Top
    If Not m_tabBar Is Nothing Then
        Bar = Rc
        Bar.Top = y
        Bar.Bottom = y + TABBAR_HEIGHT_PX
        If Bar.Bottom > Rc.Bottom Then Bar.Bottom = Rc.Bottom
        m_tabBar.Resize Bar
        y = Bar.Bottom
    End If
    If Not m_navBar Is Nothing Then
        Bar = Rc
        Bar.Top = y
        Bar.Bottom = y + NAVBAR_HEIGHT_PX
        If Bar.Bottom > Rc.Bottom Then Bar.Bottom = Rc.Bottom
        m_navBar.Resize Bar
        y = Bar.Bottom
    End If
    Bar = Rc
    Bar.Top = y
    If Bar.Top > Bar.Bottom Then Bar.Top = Bar.Bottom
    m_browser.ResizeAll Bar
End Sub

'=======================================================
' Sub: OnPaneWebMessage
' Purpose: Close the form when the page posts Configure's CloseMessage
'
' Description:
'   Called late-bound by Wv2Pane (the form is the first tab's web-message
'   sink), inside the WebView2 callback - so RequestClose only starts a
'   one-shot SafeTimer or, with AskUnsaved, asks the page about typed
'   text first. Must stay Public.
'
' Parameters:
'   Pane   - the tab that received the message. Required.
'   Source - the page's URL. Required.
'   Msg    - the message. Required.
'
' Usage:
'   ' Called by Wv2Pane on WebMessageReceived
'=======================================================
Public Sub OnPaneWebMessage(ByVal Pane As Wv2Pane, ByVal Source As String, ByVal Msg As String)
    If LenB(m_closeMessage) = 0 Then Exit Sub
    If Msg <> m_closeMessage And Msg <> """" & m_closeMessage & """" Then Exit Sub
    RequestClose
End Sub

'=======================================================
' Function: OnPaneKeyDown
' Purpose: Close the form on Ctrl+W, Ctrl+Shift+W or Ctrl+F4
'
' Description:
'   Called late-bound by Wv2Pane (the form is the first tab's key sink,
'   CloseKeys only), inside the WebView2 callback. AltGr arrives as
'   Ctrl+Alt, so a key with Alt is never a close key. A held key repeats:
'   RequestClose ignores the repeats. Must stay Public.
'
' Parameters:
'   Pane       - the tab the key was pressed in. Required.
'   VirtualKey - the key's virtual-key code. Required.
'   CtrlDown   - Ctrl is held. Required.
'   ShiftDown  - Shift is held. Required.
'   AltDown    - Alt is held. Required.
'
' Returns:
'   Boolean - True for a close key: neither the page nor Edge gets it
'
' Usage:
'   ' Called by Wv2Pane on AcceleratorKeyPressed
'=======================================================
Public Function OnPaneKeyDown(ByVal Pane As Wv2Pane, ByVal VirtualKey As Long, _
        ByVal CtrlDown As Boolean, ByVal ShiftDown As Boolean, ByVal AltDown As Boolean) As Boolean
    If Not CtrlDown Or AltDown Then Exit Function
    If VirtualKey <> VK_W And Not (VirtualKey = VK_F4 And Not ShiftDown) Then Exit Function
    OnPaneKeyDown = True
    If m_revealed Then RequestClose
End Function

'=======================================================
' Sub: OnPaneFavicon
' Purpose: Make the page's favicon the window's icon (title bar, taskbar, Alt+Tab)
'
' Description:
'   Called late-bound by Wv2Pane (the form is the first tab's favicon
'   sink) inside the GetFavicon callback, with the favicon as PNG bytes.
'   GDI+ turns them into an icon (SHCreateMemStream,
'   GdipCreateBitmapFromStream, GdipCreateHICONFromBitmap), which goes
'   to the window as its small and big icon (WM_SETICON). The icon it
'   replaces is destroyed; the last one goes in UserForm_QueryClose. A
'   failure is logged and the window keeps the icon it had. Must stay
'   Public.
'
' Parameters:
'   Pane - the tab whose favicon it is. Required.
'   Png  - the favicon, PNG bytes. Required.
'
' Usage:
'   ' Called by Wv2Pane when the page's favicon arrives
'=======================================================
Public Sub OnPaneFavicon(ByVal Pane As Wv2Pane, ByRef Png() As Byte)
    Dim HForm As LongPtr
    Dim hNew As LongPtr
    Dim pStream As LongPtr
    Dim Token As LongPtr
    Dim Bitmap As LongPtr
    Dim Inp As FAV_GDIPLUS_INPUT
    Dim Step As String

    On Error GoTo Failed
    If m_hFrame = 0 Then Exit Sub
    HForm = GetAncestor(m_hFrame, GA_ROOT)
    If HForm = 0 Then Exit Sub

    Inp.GdiplusVersion = 1
    Step = "GdiplusStartup"
    If GdiplusStartup(Token, Inp, 0) <> 0 Then GoTo Refused
    Step = "SHCreateMemStream"
    pStream = SHCreateMemStream(Png(LBound(Png)), UBound(Png) - LBound(Png) + 1)
    If pStream <> 0 Then
        Step = "GdipCreateBitmapFromStream"
        If GdipCreateBitmapFromStream(pStream, Bitmap) = 0 Then
            Step = "GdipCreateHICONFromBitmap"
            If GdipCreateHICONFromBitmap(Bitmap, hNew) <> 0 Then hNew = 0
            GdipDisposeImage Bitmap
        End If
        ComRelease pStream
    End If
    GdiplusShutdown Token
    If hNew = 0 Then GoTo Refused

    SendMessageW HForm, WM_SETICON, ICON_SMALL, hNew
    SendMessageW HForm, WM_SETICON, ICON_BIG, hNew
    If m_hIcon <> 0 Then DestroyIcon m_hIcon
    m_hIcon = hNew
    Exit Sub
Refused:
    LogIt LOG_WARNING, "OnPaneFavicon", "The favicon could not be made an icon (" & Step & "); the window keeps its icon"
    Exit Sub
Failed:
    LogIt LOG_ERROR, "OnPaneFavicon", "Error " & Err.Number & " at " & Step & ": " & Err.Description
End Sub

'=======================================================
' Sub: DropIcon
' Purpose: Take the favicon off the window and destroy it
'
' Usage:
'   DropIcon   ' from UserForm_QueryClose
'=======================================================
Private Sub DropIcon()
    Dim HForm As LongPtr

    On Error Resume Next
    If m_hIcon = 0 Then Exit Sub
    If m_hFrame <> 0 Then HForm = GetAncestor(m_hFrame, GA_ROOT)
    If HForm <> 0 Then
        SendMessageW HForm, WM_SETICON, ICON_SMALL, 0
        SendMessageW HForm, WM_SETICON, ICON_BIG, 0
    End If
    DestroyIcon m_hIcon
    m_hIcon = 0
End Sub

'=======================================================
' Function: OnPaneNavigationStarting
' Purpose: Catch an app link or an off-site page in the first tab
'
' Description:
'   Called late-bound by Wv2Pane (the form is the first tab's navigation
'   sink, AppLinks or ExternalLinks), inside the WebView2 callback, so
'   nothing here waits. With ExternalLinks, an off-site web page
'   (IsOffSite) is cancelled and queued for the default browser
'   (QueueOutgoing). Any other address that is not an app link
'   (IsAppLink) goes ahead. With AppLinks, an app link is cancelled
'   (returns True) and kept in m_appLink (TakeAppLink):
'   - modal, still loading: UserForm_Activate's wait sees it and hides
'     the form;
'   - modal, on-screen: m_linkTimer hides the form one tick later;
'   - modeless: m_linkTimer runs the hook one tick later, the form stays.
'   A modal window adds the link to Status under "applink" for
'   Tools_Wv2Modal. A second app link while one is pending is cancelled
'   and dropped. Must stay Public.
'
' Parameters:
'   Pane - the tab that is navigating. Required.
'   Uri  - the address it is navigating to. Required.
'
' Returns:
'   Boolean - True to cancel the navigation (an app link, an off-site page)
'
' Usage:
'   ' Called by Wv2Pane on NavigationStarting
'=======================================================
Public Function OnPaneNavigationStarting(ByVal Pane As Wv2Pane, ByVal Uri As String) As Boolean
    On Error GoTo Failed
    If m_appLinks Then
        If IsAppLink(Uri) Then
            OnPaneNavigationStarting = True
            TakeAppLink Uri
            Exit Function
        End If
    End If
    If m_externalLinks Then
        If IsOffSite(Uri) Then
            OnPaneNavigationStarting = True
            QueueOutgoing OUT_BROWSER, Uri, Pane
        End If
    End If
    Exit Function
Failed:
    LogIt LOG_ERROR, "OnPaneNavigationStarting", "Error " & Err.Number & ": " & Err.Description & _
        " (" & Uri & ")"
End Function

'=======================================================
' Sub: TakeAppLink
' Purpose: Keep an app link and start handing it to the project
'
' Description:
'   The second half of OnPaneNavigationStarting, for an app link it has
'   cancelled: see there. Nothing here waits.
'
' Parameters:
'   Uri - the app link. Required.
'
' Usage:
'   TakeAppLink Uri   ' OnPaneNavigationStarting
'=======================================================
Private Sub TakeAppLink(ByVal Uri As String)
    If Len(m_appLink) > 0 Then
        LogIt LOG_WARNING, "OnPaneNavigationStarting", "App link dropped, another is being handed over: " & Uri
        Exit Sub
    End If
    m_appLink = Uri
    LogIt LOG_INFO, "OnPaneNavigationStarting", "App link, handed to the project: " & Uri
    If m_modal Then
        If Not m_status Is Nothing Then m_status.Add Uri, "applink"
        If Not m_revealed Then Exit Sub    ' UserForm_Activate hides the form
    End If
    If m_linkTimer Is Nothing Then Set m_linkTimer = New SafeTimer
    m_linkTimer.StartTimer 1
End Sub

'=======================================================
' Function: OnPaneNewWindowRequested
' Purpose: Keep a new window the first tab asks for out of a hidden tab (ExternalLinks)
'
' Description:
'   Called late-bound by Wv2Pane 1.7 (the form is the first tab's
'   navigation sink) for target="_blank" links and window.open, inside
'   the WebView2 callback, so nothing here waits. Without ExternalLinks
'   it returns False and the request goes on as before. With it:
'   - an off-site address (IsOffSite) goes to the default browser;
'   - an address on the site, or an app link when AppLinks is on, opens
'     in this tab instead, where OnPaneNavigationStarting sees it;
'   both one tick later (m_outTimer), and the result is True.
'   Anything else (no address, about:blank) returns False.
'   Must stay Public.
'
' Parameters:
'   Pane - the tab asking for the window. Required.
'   Uri  - the address the window would open. Required; may be "".
'
' Returns:
'   Boolean - True when the form has taken the request (no new tab)
'
' Usage:
'   ' Called by Wv2Pane on NewWindowRequested
'=======================================================
Public Function OnPaneNewWindowRequested(ByVal Pane As Wv2Pane, ByVal Uri As String) As Boolean
    On Error GoTo Failed
    If Not m_externalLinks Then Exit Function
    If IsOffSite(Uri) Then
        QueueOutgoing OUT_BROWSER, Uri, Pane
        OnPaneNewWindowRequested = True
    ElseIf IsWebAddress(Uri) Or (m_appLinks And IsAppLink(Uri)) Then
        QueueOutgoing OUT_THIS_TAB, Uri, Pane
        OnPaneNewWindowRequested = True
    End If
    Exit Function
Failed:
    LogIt LOG_ERROR, "OnPaneNewWindowRequested", "Error " & Err.Number & ": " & Err.Description & _
        " (" & Uri & ")"
    OnPaneNewWindowRequested = False
End Function

'=======================================================
' Sub: QueueOutgoing
' Purpose: Keep an address to open one tick later, outside the WebView2 callback
'
' Parameters:
'   Kind - OUT_BROWSER (the default browser) or OUT_THIS_TAB. Required.
'   Uri  - the address. Required.
'   Pane - the tab it came from (OUT_THIS_TAB navigates it). Required.
'
' Usage:
'   QueueOutgoing OUT_BROWSER, Uri, Pane
'=======================================================
Private Sub QueueOutgoing(ByVal Kind As Long, ByVal Uri As String, ByVal Pane As Wv2Pane)
    If m_outQueue Is Nothing Then Set m_outQueue = New Collection
    m_outQueue.Add Array(Kind, Uri, Pane)
    If m_outTimer Is Nothing Then Set m_outTimer = New SafeTimer
    m_outTimer.StartTimer 1
End Sub

'=======================================================
' Sub: m_outTimer_TimerCall
' Purpose: Open the queued addresses: off-site ones in the default browser, the rest in their tab
'
' Description:
'   Takes the whole queue first, so an address added while one opens
'   waits for the next tick. OUT_BROWSER goes to
'   Tools_GoToLink.GoToLocation (which logs, and tells the user when
'   nothing opens it); OUT_THIS_TAB is Pane.View_Navigate. Each is
'   logged.
'
' Parameters:
'   Tick - timer tick, not used. Supplied by SafeTimer.
'   Data - SafeTimer's data, not used. Supplied by SafeTimer.
'
' Usage:
'   ' Raised by SafeTimer, started by QueueOutgoing
'=======================================================
Private Sub m_outTimer_TimerCall(ByVal Tick As Long, ByRef Data As Variant)
    Dim Queue As Collection
    Dim Entry As Variant
    Dim Pane As Wv2Pane
    Dim Uri As String
    Dim Hr As Long

    On Error GoTo Failed
    m_outTimer.StartTimer 0
    Set Queue = m_outQueue
    Set m_outQueue = Nothing
    If Queue Is Nothing Then Exit Sub
    For Each Entry In Queue
        Uri = Entry(1)
        If Entry(0) = OUT_BROWSER Then
            LogIt LOG_INFO, "m_outTimer_TimerCall", "Off-site link, opened in the default browser: " & Uri
            GoToLocation Uri
        Else
            Set Pane = Entry(2)
            LogIt LOG_INFO, "m_outTimer_TimerCall", "New window opened in this tab: " & Uri
            Hr = Pane.View_Navigate(Uri)
            If Hr <> 0 Then
                LogIt LOG_ERROR, "m_outTimer_TimerCall", "View_Navigate failed, HRESULT &H" & Hex(Hr) & " (" & Uri & ")"
            End If
        End If
    Next Entry
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_outTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description & " (" & Uri & ")"
End Sub

'=======================================================
' Function: IsWebAddress
' Purpose: Whether an address is http or https
'
' Parameters:
'   Uri - the address. Required.
'
' Returns:
'   Boolean - True for an http: or https: address
'
' Usage:
'   If IsWebAddress(Uri) Then ...
'=======================================================
Private Function IsWebAddress(ByVal Uri As String) As Boolean
    Dim Lower As String

    Lower = LCase$(Uri)
    IsWebAddress = (Left$(Lower, 7) = "http://") Or (Left$(Lower, 8) = "https://")
End Function

'=======================================================
' Function: HostOf
' Purpose: The host of an http or https address, in lower case
'
' Description:
'   The part after "//" up to the first "/", "?" or "#", without a
'   "user@" in front or a ":port" after it. An IPv6 host keeps its
'   brackets. "" for anything that is not http or https.
'
' Parameters:
'   Uri - the address. Required.
'
' Returns:
'   String - e.g. "project.example.com"; "" when there is none
'
' Usage:
'   m_siteHost = HostOf(URL)
'=======================================================
Private Function HostOf(ByVal Uri As String) As String
    Dim Rest As String
    Dim Pos As Long
    Dim Cut As Long

    If Not IsWebAddress(Uri) Then Exit Function
    Rest = Mid$(Uri, InStr(Uri, "//") + 2)
    Cut = Len(Rest) + 1
    For Pos = 1 To Len(Rest)
        Select Case Mid$(Rest, Pos, 1)
            Case "/", "?", "#"
                Cut = Pos
                Exit For
        End Select
    Next Pos
    Rest = Left$(Rest, Cut - 1)
    Pos = InStrRev(Rest, "@")
    If Pos > 0 Then Rest = Mid$(Rest, Pos + 1)
    If Left$(Rest, 1) = "[" Then
        Pos = InStr(Rest, "]")
        If Pos > 0 Then Rest = Left$(Rest, Pos)
    Else
        Pos = InStr(Rest, ":")
        If Pos > 0 Then Rest = Left$(Rest, Pos - 1)
    End If
    HostOf = LCase$(Rest)
End Function

'=======================================================
' Function: IsOffSite
' Purpose: Whether an address is a web page on another host than the window's first page
'
' Description:
'   True for an http or https address whose host (HostOf) is not the
'   host of Configure's URL (m_siteHost). The scheme and the port are
'   not compared. False when the first page has no host.
'
' Parameters:
'   Uri - the address. Required.
'
' Returns:
'   Boolean - True for an off-site web page
'
' Usage:
'   If IsOffSite(Uri) Then ...
'=======================================================
Private Function IsOffSite(ByVal Uri As String) As Boolean
    Dim Host As String

    If Len(m_siteHost) = 0 Then Exit Function
    Host = HostOf(Uri)
    If Len(Host) = 0 Then Exit Function
    IsOffSite = (Host <> m_siteHost)
End Function

'=======================================================
' Function: IsAppLink
' Purpose: Whether an address leaves the browser for an application
'
' Description:
'   As frmWeb: True for any scheme a web page does not load itself -
'   anything but http, https, about, data, blob and file. An address
'   with no scheme is not an app link.
'
' Parameters:
'   Uri - the address being navigated to. Required.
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
' Sub: m_linkTimer_TimerCall
' Purpose: Hand an app link over, outside the WebView2 callback that caught it
'
' Description:
'   Modal: hides the form, which ends Show; Tools_Wv2Modal then shuts the
'   browser down, runs the hook and unloads the form. Modeless: runs the
'   hook with the form still open (RunAppLinkHook). m_appLink is cleared
'   first, so the next app link is caught; the hook may unload the form.
'
' Parameters:
'   Tick - timer tick, not used. Supplied by SafeTimer.
'   Data - SafeTimer's data, not used. Supplied by SafeTimer.
'
' Usage:
'   ' Raised by SafeTimer, started by OnPaneNavigationStarting
'=======================================================
Private Sub m_linkTimer_TimerCall(ByVal Tick As Long, ByRef Data As Variant)
    Dim Link As String

    On Error GoTo Failed
    m_linkTimer.StartTimer 0
    If m_modal Then
        Me.Hide
    Else
        Link = m_appLink
        m_appLink = ""
        RunAppLinkHook Link
    End If
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_linkTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Property Get: AppLink
' Purpose: The app link a modal window closed on
'
' Returns:
'   String - the link, e.g. "ms-word:ofe|u|https://...", while a modal
'            window hands it over; "" otherwise (a modeless window's hook
'            gets the link as its Link argument)
'
' Usage:
'   Link = Caller.AppLink   ' in Wv2_OnAppLink
'=======================================================
Public Property Get AppLink() As String
    AppLink = m_appLink
End Property

'=======================================================
' Sub: RunAppLinkHook
' Purpose: Pass an app link to the project's Wv2_OnAppLink
'
' Description:
'   Application.Run HOOK_APP_LINK, Me, Link. A missing hook, another
'   project's (typed for its own frmWv2Browser), or one that raises an
'   error Application.Run passes back is logged as a warning and the
'   link is dropped. Run from m_linkTimer (modeless) and by
'   Tools_Wv2Modal after a modal window hid itself.
'
' Parameters:
'   Link - the app link. Required; "" does nothing.
'
' Usage:
'   Frm.RunAppLinkHook Link   ' Tools_Wv2Modal, modal hand-off
'=======================================================
Public Sub RunAppLinkHook(ByVal Link As String)
    Dim ErrText As String

    If Len(Link) = 0 Then Exit Sub
    On Error Resume Next
    Application.Run HOOK_APP_LINK, Me, Link
    If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
    If Len(ErrText) > 0 Then
        LogIt LOG_WARNING, "RunAppLinkHook", HOOK_APP_LINK & " failed or is missing - " & ErrText & _
            " (expected: Public Sub " & HOOK_APP_LINK & _
            "(ByVal Caller As frmWv2Browser, ByVal Link As String)); dropped " & Link
    End If
End Sub

'=======================================================
' Sub: ShutdownBrowser
' Purpose: Stop the timers and shut the bars and the browser down; the form stays loaded
'
' Description:
'   Nav bar, tab bar, then the browser, as tarboh's UserForm1. Run by
'   QueryClose, and by Tools_Wv2Modal before it hands a modal window's
'   app link to the project, so the browser is gone while the project
'   works. Safe to run twice. The thunk region stays allocated
'   (FinalizeWebView2Environment is the host's call, once no window is
'   open).
'
' Usage:
'   Frm.ShutdownBrowser   ' Tools_Wv2Modal, before the hand-off
'=======================================================
Public Sub ShutdownBrowser()
    On Error GoTo Failed
    If Not m_closeTimer Is Nothing Then m_closeTimer.StartTimer 0
    Set m_closeTimer = Nothing
    If Not m_askTimer Is Nothing Then m_askTimer.StartTimer 0
    Set m_askTimer = Nothing
    Set m_askPane = Nothing
    If Not m_linkTimer Is Nothing Then m_linkTimer.StartTimer 0
    Set m_linkTimer = Nothing
    If Not m_outTimer Is Nothing Then m_outTimer.StartTimer 0
    Set m_outTimer = Nothing
    Set m_outQueue = Nothing
    If Not m_navBar Is Nothing Then m_navBar.Shutdown
    Set m_navBar = Nothing
    If Not m_tabBar Is Nothing Then m_tabBar.Shutdown
    Set m_tabBar = Nothing
    If Not m_browser Is Nothing Then m_browser.Shutdown
    Set m_browser = Nothing
    Exit Sub
Failed:
    LogIt LOG_ERROR, "ShutdownBrowser", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: RequestClose
' Purpose: Close the form as the user asked, after checking for typed text
'
' Description:
'   For a close the user asks for: a close key, the page's
'   CloseMessage, the X button, Alt+F4. Without AskUnsaved, or before
'   the form is on-screen, it closes on the next tick. With it, the page
'   is asked whether typed text is left (TypedTextJs); the answer arrives
'   in m_askPane_ExecuteScriptCompleted and m_askTimer acts on it.
'   Nothing waits here, so it is safe inside a WebView2 callback. A
'   second request while one is pending changes nothing.
'
' Usage:
'   RequestClose   ' from OnPaneWebMessage, OnPaneKeyDown, UserForm_QueryClose
'=======================================================
Private Sub RequestClose()
    If Not m_closeTimer Is Nothing Then Exit Sub
    If Not m_revealed Or m_askPane Is Nothing Then
        CloseOnNextTick
        Exit Sub
    End If
    If m_asking Or Not m_askTimer Is Nothing Then Exit Sub
    m_askAnswer = ""
    Set m_askTimer = New SafeTimer
    m_askId = m_askPane.View_ExecuteScript(TypedTextJs())
    If m_askId > 0 Then
        m_askTimer.StartTimer ASK_TIMEOUT_MS
    Else
        m_askTimer.StartTimer 1
    End If
End Sub

'=======================================================
' Sub: m_askPane_ExecuteScriptCompleted
' Purpose: Take the page's answer to RequestClose's question
'
' Description:
'   Runs inside the WebView2 callback, so it only keeps the answer and
'   brings m_askTimer's tick forward. Other scripts' results are ignored.
'
' Parameters:
'   callbackId - the script's id. Supplied by Wv2Pane.
'   errorCode  - its HRESULT. Supplied by Wv2Pane.
'   resultJson - its result, "true" or "false". Supplied by Wv2Pane.
'
' Usage:
'   ' Raised by Wv2Pane when a script has run
'=======================================================
Private Sub m_askPane_ExecuteScriptCompleted(ByVal callbackId As Long, ByVal errorCode As Long, ByVal resultJson As String)
    On Error GoTo Failed
    If m_askId <= 0 Or callbackId <> m_askId Or m_askTimer Is Nothing Then Exit Sub
    m_askId = 0
    If errorCode = 0 Then m_askAnswer = resultJson
    m_askTimer.StartTimer 0
    m_askTimer.StartTimer 1
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_askPane_ExecuteScriptCompleted", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: m_askTimer_TimerCall
' Purpose: Close the form, asking first when the page holds typed text
'
' Description:
'   "false" from the page closes at once. "true", or no usable answer,
'   shows "Close without saving?" with No as the default button; Yes
'   closes, No gives the keyboard back to the page. The form can be
'   unloaded from code while the message is up: m_browser is then
'   Nothing, and nothing more is done.
'
' Parameters:
'   Tick - timer tick, not used. Supplied by SafeTimer.
'   Data - SafeTimer's data, not used. Supplied by SafeTimer.
'
' Usage:
'   ' Raised by SafeTimer, started by RequestClose
'=======================================================
Private Sub m_askTimer_TimerCall(ByVal Tick As Long, ByRef Data As Variant)
    Dim Question As String
    Dim Answer As VbMsgBoxResult

    On Error GoTo Failed
    If m_asking Then Exit Sub
    m_askTimer.StartTimer 0
    m_askId = 0
    If m_askAnswer = "false" Then
        Set m_askTimer = Nothing
        CloseOnNextTick
        Exit Sub
    End If
    If m_askAnswer = "true" Then
        Question = "You typed text on this page that has not been saved."
    Else
        LogIt LOG_WARNING, "m_askTimer_TimerCall", "The page did not say whether typed text is left (answer: " & m_askAnswer & ")"
        Question = "This page may hold text that has not been saved."
    End If
    m_asking = True
    Answer = MsgBox(Question & vbNewLine & vbNewLine & "Close without saving?", _
        vbYesNo Or vbExclamation Or vbDefaultButton2, m_title)
    m_asking = False
    Set m_askTimer = Nothing
    If m_browser Is Nothing Then Exit Sub
    LogIt LOG_INFO, "m_askTimer_TimerCall", "Close without saving? " & IIf(Answer = vbYes, "Yes", "No")
    If Answer = vbYes Then CloseOnNextTick Else RefocusBrowser
    Exit Sub
Failed:
    m_asking = False
    LogIt LOG_ERROR, "m_askTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
    Set m_askTimer = Nothing
End Sub

'=======================================================
' Function: WatchTypingJs
' Purpose: The script that remembers what text boxes held before typing
'
' Description:
'   Runs once per page and frame (window.__wv2Typed). beforeinput and
'   input events the user causes (isTrusted) keep the box's text from
'   before its first change; window.__wv2Typed() is true while a box
'   still in the page holds something else. Boxes that search or filter
'   and anything under data-no-unsaved are left out (see the banner).
'
' Returns:
'   String - the script
'
' Usage:
'   Pane.View_ExecuteScript WatchTypingJs()
'=======================================================
Private Function WatchTypingJs() As String
    Dim s As String

    s = "(function(){if(window.__wv2Typed)return;var first=new Map();"
    s = s & "var skip=/^(button|checkbox|color|file|hidden|image|radio|range|reset|search|submit)$/;"
    s = s & "function box(e){var t=e.composedPath?e.composedPath()[0]:e.target;"
    s = s & "if(t&&t.nodeType===3)t=t.parentElement;if(!t||t.nodeType!==1)return null;"
    s = s & "if(t.tagName==='INPUT'){if(skip.test(t.type))return null}"
    s = s & "else if(t.tagName!=='TEXTAREA'){if(!t.isContentEditable)return null;"
    s = s & "while(t.parentElement&&t.parentElement.isContentEditable)t=t.parentElement}"
    s = s & "if(t.closest('[role=search],[role=searchbox],[data-no-unsaved]'))return null;"
    s = s & "var n=[t.getAttribute('name'),t.id,t.getAttribute('placeholder'),t.getAttribute('aria-label')].join(' ');"
    s = s & "return /search|filter/i.test(n)?null:t}"
    s = s & "function read(t){return /^(INPUT|TEXTAREA)$/.test(t.tagName)?t.value:t.textContent}"
    s = s & "function note(e){if(!e.isTrusted)return;var t=box(e);if(!t||first.has(t))return;"
    s = s & "first.set(t,e.type==='beforeinput'?read(t):(t.defaultValue===undefined?null:t.defaultValue))}"
    s = s & "window.addEventListener('beforeinput',note,true);window.addEventListener('input',note,true);"
    s = s & "Object.defineProperty(window,'__wv2Typed',{value:function(){var d=false;"
    s = s & "first.forEach(function(v,t){if(t.isConnected&&read(t)!==v)d=true});return d}})})();"
    WatchTypingJs = s
End Function

'=======================================================
' Function: TypedTextJs
' Purpose: The script that says whether typed text is left in the page
'
' Description:
'   Asks __wv2Typed (WatchTypingJs) and every TinyMCE editor's isDirty in
'   the page and in each frame of the same site; a frame of another site
'   cannot be read and is left out.
'
' Returns:
'   String - the script; its result is true or false
'
' Usage:
'   m_askId = m_askPane.View_ExecuteScript(TypedTextJs())
'=======================================================
Private Function TypedTextJs() As String
    Dim s As String

    s = "(function(){function left(w){var i,a;"
    s = s & "try{if(w.__wv2Typed&&w.__wv2Typed())return true}catch(x){}"
    s = s & "try{a=w.tinymce?w.tinymce.get():[];for(i=0;i<a.length;i++)if(a[i].isDirty())return true}catch(x){}"
    s = s & "for(i=0;i<w.frames.length;i++){try{if(left(w.frames[i]))return true}catch(x){}}"
    s = s & "return false}return left(window)})()"
    TypedTextJs = s
End Function

'=======================================================
' Sub: CloseOnNextTick
' Purpose: Unload the form one tick later, through m_closeTimer_TimerCall
'
' Description:
'   The one way the form closes itself: Unload from a SafeTimer tick, outside any window
'   message, WebView2 callback or Show. Closing inside a raw WM_CLOSE crashed Word; this
'   path never did. A second call while a close is pending changes nothing.
'
' Usage:
'   CloseOnNextTick   ' from RequestClose, m_askTimer_TimerCall, FailLoad, CloseAfterAsk
'=======================================================
Private Sub CloseOnNextTick()
    If Not m_closeTimer Is Nothing Then Exit Sub
    Set m_closeTimer = New SafeTimer
    m_closeTimer.StartTimer 1
End Sub

'=======================================================
' Sub: CloseAfterAsk
' Purpose: Close quietly when a close was asked for before the page loaded
'
' Description:
'   From UserForm_Activate, once it has stopped waiting. Tells the
'   caller (Status "closed") so ShowWv2Browser stops waiting, logs it,
'   and closes one tick later. No message: the user asked for it.
'
' Usage:
'   CloseAfterAsk   ' from UserForm_Activate
'=======================================================
Private Sub CloseAfterAsk()
    LogIt LOG_INFO, "CloseAfterAsk", "Closed before the page loaded (" & m_url & ")"
    If Not m_status Is Nothing Then
        On Error Resume Next
        m_status.Add True, "closed"
        On Error GoTo 0
    End If
    CloseOnNextTick
End Sub

'=======================================================
' Sub: m_closeTimer_TimerCall
' Purpose: Unload the form, outside the WebView2 callback or the Show that asked for it
'
' Parameters:
'   Tick - timer tick, not used. Supplied by SafeTimer.
'   Data - SafeTimer's data, not used. Supplied by SafeTimer.
'
' Usage:
'   ' Raised by SafeTimer, started by CloseOnNextTick
'=======================================================
Private Sub m_closeTimer_TimerCall(ByVal Tick As Long, ByRef Data As Variant)
    On Error GoTo Failed
    m_closeTimer.StartTimer 0
    Unload Me
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_closeTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: UserForm_QueryClose
' Purpose: Defer a close from outside to the next tick; shut the bars and the browser down when the form closes
'
' Description:
'   A close from the window itself or from outside (CloseMode vbFormControlMenu: the X
'   button, Alt+F4, or a WM_CLOSE another program posts; or vbAppTaskManager) is
'   cancelled and done again one tick later from code: a raw WM_CLOSE closed the form
'   inside the message and crashed Word, loading or loaded, while Unload from code never
'   did. With AskUnsaved the user may be asked first (RequestClose). While the page is
'   still loading, the request only sets m_closeAsked: UserForm_Activate stops waiting
'   and closes (CloseAfterAsk). Unload from code (vbFormCode) and Windows ending its
'   session (vbAppWindows) close at once. On closing: ShutdownBrowser (the timers, nav
'   bar, tab bar, then the browser), then the caller's anchor and Status are released.
'
' Parameters:
'   Cancel    - set non-zero to keep the form open. Supplied by VBA.
'   CloseMode - how the close was requested. Supplied by VBA.
'
' Usage:
'   ' Raised by VBA before the form unloads
'=======================================================
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error GoTo Failed
    If (CloseMode = vbFormControlMenu Or CloseMode = vbAppTaskManager) And m_started Then
        Cancel = 1
        If m_revealed Or m_failed Then
            RequestClose
        Else
            m_closeAsked = True
        End If
        Exit Sub
    End If
    ShutdownBrowser
    DropIcon
    Set m_anchor = Nothing
    Set m_status = Nothing
    Set FormStyler = Nothing
    Exit Sub
Failed:
    LogIt LOG_ERROR, "UserForm_QueryClose", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in is never the
'   one reached. A project without Tools_Log defines NO_TOOLS_LOG = 1
'   (see Conditional compilation) and the line goes to the Immediate
'   window (Debug.Print). Entries are marked as a library's
'   (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_WARNING, "FailLoad", "The page did not load: " & m_failReason
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & IIf(Level = LOG_WARNING, "WARNING", "ERROR") & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
