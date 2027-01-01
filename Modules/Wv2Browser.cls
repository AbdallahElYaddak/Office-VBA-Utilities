VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2Browser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2Browser
' Library: VBA-Utilities
' Purpose: Multi-tab WebView2 browser: one shared environment, one Wv2Pane per tab
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.6
' Platforms: Windows (x64 only, through Tools_Wv2Thunks and Wv2Pane;
'            Microsoft Edge WebView2 Runtime)
'
' Description:
'   The browser behind the Wv2 UserForm. It creates one Wv2Environment
'   (shared by every tab) and any number of Wv2Pane objects, one per
'   tab, kept in a 1-based Collection. All tabs sit on the same host
'   window; only the active one is visible, and ActivateTab is the one
'   place that sets visibility. Init and AddTab wait for the
'   asynchronous environment / controller creation themselves (a
'   DoEvents loop, READY_TIMEOUT seconds), so callers need no wait loop.
'
'   It knows nothing about a tab bar or navigation bar. State changes
'   go out as events (TabAdded, TabClosed, ActiveChanged,
'   TabTitleChanged, TabUrlChanged); adding a tab raises TabAdded and
'   then ActiveChanged. A nav bar works the active tab through
'   NavigateActive, GoBackActive, GoForwardActive, ReloadActive,
'   StopActive and GetActive*: none of them waits for completion, so
'   they are safe to call from inside a WebView2 event handler.
'
'   Deferred work: creating a controller inside a WebView2 event
'   handler (NewWindowRequested, WebMessageReceived) deadlocks, because
'   the creation-completed callback is not delivered until the handler
'   returns. New tabs requested from a handler, the settings tab and
'   the settings-page sync are therefore run from a one-shot SafeTimer
'   after the handler has returned. A new SafeTimer is created for
'   every request: StartTimer ignores a restart with the same interval
'   and keeps that interval after a stop, so a reused instance may
'   never fire again. Likewise a JavaScript -> VBA host-object call
'   blocks the calling page's script, so the settings sync (which runs
'   EvalSync in those pages) must not run inside it.
'
'   New windows (NewWindowMode, read by Wv2Pane on every request):
'     0 - legacy: Wv2Pane takes the URL only, cancels the runtime's
'         navigation (put_Handled) and opens a new tab with it. That
'         is always a GET, so links that POST fail (HTTP 405, say).
'     1 - popup: the runtime opens its own popup window; POST is kept
'         but the window is not one of our tabs.
'     2 - prewarm (default): a hidden spare pane, outside m_tabs, is
'         kept ready. Wv2Pane hands its CoreWebView2 to
'         args.put_NewWindow, the runtime loads the original request
'         (POST body included) into it, and a one-shot timer adopts it
'         as a normal tab and then creates the next spare. Nothing
'         waits inside the event handler and no deferral is used. The
'         first spare is created PREWARM_DELAY_MS after Init, away from
'         the busy start-up; until it exists, and whenever it is
'         missing, claimed or put_NewWindow fails, Wv2Pane falls back
'         to mode 0. Cost: one extra WebView2 process all the time.
'     The spare exists only in mode 2: set NewWindowMode 0 or 1 before
'     Init and none is ever created.
'
'   Address bar: NavigateActive keeps input that has a scheme, puts
'   https:// in front of a dotted word with no spaces, and sends
'   anything else to the search engine: SearchEngine is a URL prefix
'   the encoded search words are appended to (default Google). The
'   engine saved by Wv2SettingsBridge is restored in Class_Initialize.
'
'   Settings page: OpenSettingsTab builds the search-engine page as
'   HTML (BuildSettingsHtml) and exposes a Wv2SettingsBridge to it as
'   the host object "Settings"; the page calls the bridge directly.
'   The page marks itself with window.__wv2Settings = true, and the
'   browser finds settings tabs by asking each page (IsSettingsView),
'   not by the Wv2Pane.IsSettings flag, which stays True after the tab
'   navigates away. When the engine changes, every tab showing the
'   settings page is updated (SyncSettingsViewsNow).
'
'   Lifetime: every Wv2Pane holds a back reference to its browser, a
'   circular reference. Call Shutdown before releasing the browser
'   (from UserForm_Terminate). It first sends every pane to
'   about:blank (QuietOnShutdown): while a page is running each COM
'   call during release takes 300-500 ms; measured by tarboh, release
'   went from 5.05 s to 1.98 s, with no gain from waiting after the
'   navigation. It then stops the timers, clears every back reference
'   and closes the spare pane and every tab (Ctrl_Close), so their
'   WebView2 processes end there and not only if every COM reference
'   happens to be released. Class_Terminate then releases the panes
'   before the environment (children before parent).
'
' Usage:
'   Private WithEvents m_browser As Wv2Browser    ' in the host UserForm
'   Set m_browser = New Wv2Browser
'   If m_browser.Init(hWndFrame, userDataPath) Then
'       m_browser.AddTabWithUrl "https://example.com"
'   End If
'   m_browser.ResizeAll rc                        ' from UserForm_Resize
'   m_browser.NavigateActive "weather report"     ' no dot: a web search
'   m_browser.RequestSettingsTabAsync             ' from a tab-bar message
'   m_browser.Shutdown                            ' in UserForm_Terminate,
'   Set m_browser = Nothing                       ' then release
'
' Module Variables:
'   m_env - the Wv2Environment shared by all tabs
'   m_tabs - the tabs: Wv2Pane objects, 1-based
'   m_activeIndex - index of the visible tab; 0 = none
'   m_state - BrowserState: Bs_Created, Bs_EnvReady or Bs_Failed
'   m_hwndHost - window handle the tabs are parented to
'   m_lastContentRect, m_hasContentRect - last rectangle ResizeAll got;
'     new tabs start with it
'   m_searchTemplate - search URL prefix used by NavigateActive
'   m_newTabTimer, m_pendingUrls - one-shot timer and URL queue for
'     RequestNewTabAsync
'   m_settingsTimer, m_settingsPending - one-shot timer for the settings tab
'   m_syncTimer, m_syncPending - one-shot timer for the settings-page sync
'   m_settingsBridge - the bridge attached to the last settings tab opened
'   m_newWindowMode - 0 legacy, 1 popup, 2 prewarm (default)
'   m_setHandledWithNewWindow - also set put_Handled after put_NewWindow
'   m_prewarmPane, m_prewarmClaimed - the hidden spare pane; claimed =
'     handed to put_NewWindow, waiting to be adopted
'   m_prewarmTimer, m_prewarmPending - one-shot timer creating the spare
'   m_adoptTimer, m_adoptPending, m_adoptUrl - one-shot timer adopting it
'   m_creatingPane - nesting counter of CreatePaneCore (re-entry guard)
'   m_quietOnShutdown - send panes to about:blank before release
'   m_dbgTagMap - test only: ObjPtr -> tag, made by Debug_SeedDummyTabs
'
' Dependencies:
'   - Wv2Environment: Init, IsReady, IsFailed, state, LastError, EnvironmentPtr
'   - Wv2Pane: Init, SetBrowser, ClearBrowserRef, IsReady, IsFailed, state,
'     LastError, CtrlPtr, ViewPtr, Ctrl_PutBounds, Ctrl_PutIsVisible,
'     Ctrl_GetCoreWebView2, Ctrl_Close, View_Add* / View2_AddDOMContentLoaded
'     handlers, View_Navigate, View_NavigateToString, View_GoBack,
'     View_GoForward, View_Reload, View_Stop, View_GetSource,
'     View_GetCanGoBack, View_GetCanGoForward, View_AddHostObjectToScript,
'     View3_SetVirtualHostNameToFolderMapping, EvalSync, LastEvalOk,
'     LastEvalError, JsQuote, DocumentTitle, IsSettings
'   - Wv2SettingsBridge: LoadEngineTemplate, BindBrowser, GetEngine; the
'     settings page calls its GetEngine, EngineList, SetEngine,
'     PreviewUrlFor, PreviewUrlForTemplate, SetCustomEngine, GetCustomTemplate
'   - SafeTimer: StartTimer, TimerCall event
'   - Tools_Wv2Thunks: GetClientRect, WV2_RECT
'   - Tools_Wv2Url: IsAlphaOnly, UrlEncodeComponent
'   - Tools_Wv2Log: LogD, LogI, LogW, LogE
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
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
' Third-party license (MIT):
'   Copyright (c) 2026 tarboh (WebView2-For-Excel-VBA)
'
'   Permission is hereby granted, free of charge, to any person obtaining a copy
'   of this software and associated documentation files (the "Software"), to deal
'   in the Software without restriction, including without limitation the rights
'   to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
'   copies of the Software, and to permit persons to whom the Software is
'   furnished to do so, subject to the following conditions:
'
'   The above copyright notice and this permission notice shall be included in all
'   copies or substantial portions of the Software.
'
'   THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
'   IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
'   FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
'   AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
'   LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
'   OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
'   SOFTWARE.
'
' Change Log:
'   v1.6 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.5 - 26-12-26
'       * Dependencies: added Tools_Wv2Log's LogI. No code changed.
'   v1.4 - 26-12-22
'       * The waits for the environment and for a pane sleep 1 ms on every
'         pass; they kept a CPU core busy.
'   v1.3 - 26-12-17
'       * No spare (prewarm) pane unless NewWindowMode is 2: Init and AddTab
'         scheduled one whatever the mode, an extra WebView2 process a
'         window that takes new windows itself never used
'       * Shutdown closes the spare pane and every tab (Wv2Pane.Ctrl_Close,
'         new ClosePane) once their back references are cleared. They were
'         only released, so one leaked reference kept the pane's WebView2
'         processes until the host quit. Wv2Pane's "pane released" line
'         now counts 0 handlers removed: closing released them
'   v1.2 - 26-12-11
'       * Class_Terminate ends with one LogI line: the browser released and
'         how many tabs it had. Its step-by-step lines and Shutdown's stay
'         LogD (Tools_Wv2Log.Wv2LogLevel)
'   v1.1 - 26-12-03
'       * Logging audit row 29: 23 failure lines (environment or controller
'         creation failed or timed out, Navigate/Reload/GoBack/PutBounds
'         failed, spare tab creation failed) go to Tools_Wv2Log.LogE and 2
'         warnings (ViewPtr is 0, no spare tab to adopt) to LogW; they were
'         Debug.Print only
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2Browser), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * The five TimerCall handlers log an error (LogIt, Tools_Log)
'         instead of stopping in a run-time error box.
'       * Settings page: lang="en"; the Japanese font Meiryo dropped.
'       * Uses Tools_Wv2Thunks' Public names as renamed there (Wv2 prefix;
'         see its Change Log).
'   Full wording and older entries: ChangeLogs/Wv2Browser.txt (VBA-Utilities repo)
'=======================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Public Enum BrowserState
    Bs_Created = 0   ' after New, before Init
    Bs_EnvReady = 1   ' environment ready; tabs can be added
    Bs_Failed = 2   ' environment creation failed
End Enum

Private Const READY_TIMEOUT As Single = 10#   ' seconds

Private Const DEFAULT_SEARCH_TEMPLATE As String = "https://www.google.com/search?q="

Private Const MODULE_NAME As String = "Wv2Browser"

' Log level for LogIt (Tools_Log's LogLevel value). Private: it hides
' Tools_Wv2Log's LOG_ERROR (an engine level) inside this class only.
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private m_env      As Wv2Environment
Private m_tabs     As Collection
Private m_dbgTagMap As Collection
Private m_hwndHost As LongPtr
Private m_state    As BrowserState

Private m_searchTemplate As String

Private m_activeIndex As Long

Private m_lastContentRect As WV2_RECT
Private m_hasContentRect  As Boolean

Private WithEvents m_newTabTimer As SafeTimer
Attribute m_newTabTimer.VB_VarHelpID = -1
Private m_pendingUrls As Collection

Private m_quietOnShutdown As Boolean

Private WithEvents m_settingsTimer As SafeTimer
Attribute m_settingsTimer.VB_VarHelpID = -1

Private WithEvents m_syncTimer As SafeTimer
Attribute m_syncTimer.VB_VarHelpID = -1
Private m_syncPending As Boolean
Private m_settingsPending As Boolean
Private m_settingsBridge As Wv2SettingsBridge

Private m_newWindowMode As Long
Private m_setHandledWithNewWindow As Boolean

Private m_prewarmPane As Wv2Pane
Private m_prewarmClaimed As Boolean

Private WithEvents m_prewarmTimer As SafeTimer
Attribute m_prewarmTimer.VB_VarHelpID = -1
Private m_prewarmPending As Boolean

Private WithEvents m_adoptTimer As SafeTimer
Attribute m_adoptTimer.VB_VarHelpID = -1
Private m_adoptPending As Boolean
Private m_adoptUrl As String

Private m_creatingPane As Long

Private Const PREWARM_DELAY_MS As Long = 1500   ' ms from the request to the spare pane's creation

Public Event TabAdded(ByVal index As Long)
Public Event TabClosed(ByVal index As Long)
Public Event ActiveChanged(ByVal index As Long)
Public Event TabTitleChanged(ByVal index As Long, ByVal title As String)

Public Event TabUrlChanged(ByVal index As Long, ByVal url As String, _
                           ByVal canGoBack As Boolean, ByVal canGoForward As Boolean)

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the defaults and restore the saved search engine
'
' Description:
'   Empty tab collection, state Bs_Created, search template Google,
'   NewWindowMode 2 (prewarm), put_Handled with put_NewWindow on,
'   QuietOnShutdown on, all timers Nothing (each request makes its
'   own). Then a temporary Wv2SettingsBridge reads the saved engine
'   (LoadEngineTemplate only reads the saved setting, so no
'   BindBrowser is needed); a non-empty template replaces the default.
'
' Usage:
'   ' Runs on Set b = New Wv2Browser
'=======================================================
Private Sub Class_Initialize()
    m_quietOnShutdown = True
    Set m_tabs = New Collection
    Set m_env = Nothing
    m_hwndHost = 0
    m_state = Bs_Created
    m_activeIndex = 0
    Set m_pendingUrls = New Collection
    Set m_newTabTimer = Nothing
    m_hasContentRect = False
    m_searchTemplate = DEFAULT_SEARCH_TEMPLATE
    Set m_settingsTimer = Nothing
    m_settingsPending = False
    Set m_settingsBridge = Nothing

    m_newWindowMode = 2   ' default: prewarm delegation
    m_setHandledWithNewWindow = True
    Set m_prewarmPane = Nothing
    m_prewarmClaimed = False
    Set m_prewarmTimer = Nothing
    m_prewarmPending = False
    Set m_adoptTimer = Nothing
    m_adoptPending = False
    m_adoptUrl = ""
    m_creatingPane = 0

    Dim initBridge As Wv2SettingsBridge
    Set initBridge = New Wv2SettingsBridge
    Dim savedTemplate As String
    savedTemplate = initBridge.LoadEngineTemplate()
    If Len(savedTemplate) > 0 Then
        m_searchTemplate = savedTemplate
        Debug.Print "Wv2Browser.Class_Initialize: restored the saved engine = " & savedTemplate
    End If
    Set initBridge = Nothing
End Sub

'=======================================================
' Function: Init
' Purpose: Create the shared WebView2 environment and wait until it is ready
'
' Description:
'   Waits up to READY_TIMEOUT seconds (WaitEnvReady). On success the
'   state becomes Bs_EnvReady and the spare pane for NewWindowMode 2
'   is scheduled (RequestPrewarmAsync, PREWARM_DELAY_MS later, so it
'   is not created during the busy start-up). On failure the state
'   becomes Bs_Failed. A second call does nothing and returns whether
'   the environment is ready.
'
' Parameters:
'   hwndHost - window handle every tab is parented to. Required.
'   userDataPath - WebView2 user-data (profile) folder. Required.
'
' Returns:
'   Boolean - True when the environment is ready
'
' Usage:
'   If Not m_browser.Init(hWndFrame, "C:\Temp\VBA_WebView2") Then Exit Sub
'=======================================================
Public Function Init( _
    ByVal hwndHost As LongPtr, _
    ByVal userDataPath As String) As Boolean

    If m_state <> Bs_Created Then
        Debug.Print "Wv2Browser.Init: called twice (state=" & m_state & ")"
        Init = (m_state = Bs_EnvReady)
        Exit Function
    End If

    m_hwndHost = hwndHost

    Set m_env = New Wv2Environment
    m_env.Init userDataPath

    If Not WaitEnvReady() Then
        Tools_Wv2Log.LogE "Wv2Browser.Init: Environment creation failed (state=" & _
                    m_env.state & ", lastError=&H" & Hex(m_env.LastError) & ")"
        m_state = Bs_Failed
        Exit Function
    End If

    Debug.Print "Wv2Browser.Init: Environment created OK (pEnv=" & _
                m_env.EnvironmentPtr & ")"
    m_state = Bs_EnvReady

    RequestPrewarmAsync

    Init = True
End Function

'=======================================================
' Function: AddTab
' Purpose: Add an empty tab (no navigation) and make it the active tab
'
' Description:
'   CreatePaneCore makes the pane (controller, view, bounds, standard
'   handlers, back reference); AddTab adds it to m_tabs, raises
'   TabAdded, activates it (raising ActiveChanged) and then schedules
'   a spare pane if none exists (EnsurePrewarmScheduled). Waits for
'   the controller with DoEvents: never call it from inside a WebView2
'   event handler (use RequestNewTabAsync there).
'
' Returns:
'   Wv2Pane - the new tab; Nothing when it could not be created
'
' Usage:
'   Set pane = m_browser.AddTab()
'=======================================================
Public Function AddTab() As Wv2Pane
    Dim pane As Wv2Pane
    Set pane = CreatePaneCore()
    If pane Is Nothing Then Exit Function

    m_tabs.Add pane
    Debug.Print "Wv2Browser.AddTab: tab added OK (tab count now=" & m_tabs.Count & ")"

    RaiseEvent TabAdded(m_tabs.Count)

    ActivateTab m_tabs.Count

    EnsurePrewarmScheduled

    Set AddTab = pane
End Function

'=======================================================
' Function: CreatePaneCore
' Purpose: Create a ready-to-use pane, counting the nesting around it
'
' Description:
'   Wraps CreatePaneCoreBody between m_creatingPane + 1 and - 1, so
'   the counter comes down whichever Exit the body takes. The body
'   pumps DoEvents while it waits, so a timer can start another
'   creation inside it; a counter (not a flag) stays above 0 until the
'   outer call is done. The prewarm timer and EnsurePrewarmScheduled
'   check it and stand back.
'
' Returns:
'   Wv2Pane - the pane, not added to m_tabs; Nothing on failure
'
' Usage:
'   Set pane = CreatePaneCore()   ' from AddTab and CreatePrewarmPaneNow
'=======================================================
Private Function CreatePaneCore() As Wv2Pane
    m_creatingPane = m_creatingPane + 1   ' a counter, not a flag: nested creations keep it above 0
    Set CreatePaneCore = CreatePaneCoreBody()
    m_creatingPane = m_creatingPane - 1
    If m_creatingPane < 0 Then m_creatingPane = 0
End Function

'=======================================================
' Function: CreatePaneCoreBody
' Purpose: Create a pane's controller and view and register its handlers
'
' Description:
'   Needs state Bs_EnvReady. Steps: New Wv2Pane and Init on the shared
'   environment; wait for the controller (WaitPaneReady); set the
'   bounds to the last ResizeAll rectangle, or the whole host window
'   when ResizeAll has not run yet (a bounds failure is logged and
'   ignored); get the ICoreWebView2 (the ViewPtr, which navigation
'   and put_NewWindow need); register the standard handlers; give the
'   pane its back reference (SetBrowser). Does not add it to m_tabs,
'   raise TabAdded or activate it.
'
' Returns:
'   Wv2Pane - the pane; Nothing when any required step failed
'
' Usage:
'   Set CreatePaneCore = CreatePaneCoreBody()
'=======================================================
Private Function CreatePaneCoreBody() As Wv2Pane
    If m_state <> Bs_EnvReady Then
        Debug.Print "Wv2Browser.CreatePaneCore: Environment not Ready (state=" & m_state & ")"
        Exit Function
    End If

    Dim pane As Wv2Pane
    Set pane = New Wv2Pane
    pane.Init m_env, m_hwndHost

    If Not WaitPaneReady(pane) Then
        If pane.IsFailed Then
            Tools_Wv2Log.LogE "Wv2Browser.CreatePaneCore: Controller creation failed (state=" & _
                        pane.state & ", lastError=&H" & Hex(pane.LastError) & ")"
        Else
            Tools_Wv2Log.LogE "Wv2Browser.CreatePaneCore: Controller creation timed out (state=" & _
                        pane.state & ")"
        End If
        Exit Function
    End If
    Debug.Print "Wv2Browser.CreatePaneCore: Controller created OK (pCtrl=" & pane.CtrlPtr & ")"

    Dim rc As WV2_RECT
    If m_hasContentRect Then
        rc = m_lastContentRect
        Debug.Print "Wv2Browser.CreatePaneCore: initial Bounds = the cached content rectangle"
    Else
        GetClientRect m_hwndHost, rc
        Debug.Print "Wv2Browser.CreatePaneCore: initial Bounds = the whole frame (ResizeAll not run yet)"
    End If
    Dim hr As Long
    hr = pane.Ctrl_PutBounds(rc)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.CreatePaneCore: Ctrl_PutBounds failed hr=&H" & Hex(hr)
    End If

    hr = pane.Ctrl_GetCoreWebView2()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.CreatePaneCore: Ctrl_GetCoreWebView2 failed hr=&H" & Hex(hr)
        Exit Function
    End If
    If pane.ViewPtr = 0 Then
        Tools_Wv2Log.LogW "Wv2Browser.CreatePaneCore: ViewPtr is 0 (the call succeeded but returned nothing)"
        Exit Function
    End If
    Debug.Print "Wv2Browser.CreatePaneCore: View obtained OK (pView=" & pane.ViewPtr & ")"

    RegisterStandardHandlers pane

    pane.SetBrowser Me

    Set CreatePaneCoreBody = pane
End Function

'=======================================================
' Sub: RegisterStandardHandlers
' Purpose: Register the five standard event handlers on a pane
'
' Description:
'   NavigationStarting, NavigationCompleted, DocumentTitleChanged,
'   NewWindowRequested and HistoryChanged (back / forward state for
'   every tab, not only SPAs). A failed registration is logged and the
'   rest still run. Spare panes get them too, so title and URL are
'   tracked from the moment one is adopted.
'
' Parameters:
'   pane - the pane, its view already obtained. Required.
'
' Usage:
'   RegisterStandardHandlers pane
'=======================================================
Private Sub RegisterStandardHandlers(ByVal pane As Wv2Pane)
    Dim hr As Long

    hr = pane.View_AddNavigationStarting()
    If hr <> 0 Then Debug.Print "Wv2Browser.RegisterStandardHandlers: NavigationStarting failed hr=&H" & Hex(hr)

    hr = pane.View_AddNavigationCompleted()
    If hr <> 0 Then Debug.Print "Wv2Browser.RegisterStandardHandlers: NavigationCompleted failed hr=&H" & Hex(hr)

    hr = pane.View_AddDocumentTitleChanged()
    If hr <> 0 Then Debug.Print "Wv2Browser.RegisterStandardHandlers: DocumentTitleChanged failed hr=&H" & Hex(hr)

    hr = pane.View_AddNewWindowRequested()
    If hr <> 0 Then Debug.Print "Wv2Browser.RegisterStandardHandlers: NewWindowRequested failed hr=&H" & Hex(hr)

    hr = pane.View_AddHistoryChanged()
    If hr <> 0 Then Debug.Print "Wv2Browser.RegisterStandardHandlers: HistoryChanged failed hr=&H" & Hex(hr)

    Debug.Print "Wv2Browser.RegisterStandardHandlers: 5 standard handlers registered"
End Sub

'=======================================================
' Sub: EnableSpaHandlers
' Purpose: Register the single-page-app handler (DOMContentLoaded) on a pane
'
' Description:
'   DOMContentLoaded (ICoreWebView2_2) fires on the first load only,
'   not on pushState. HistoryChanged is a standard handler for every
'   tab, so it is not registered again here. Public so it can be added
'   to an existing tab.
'
' Parameters:
'   pane - the tab. Required; Nothing is logged and ignored.
'
' Usage:
'   m_browser.EnableSpaHandlers m_browser.ActivePane
'=======================================================
Public Sub EnableSpaHandlers(ByVal pane As Wv2Pane)
    If pane Is Nothing Then
        Debug.Print "Wv2Browser.EnableSpaHandlers: pane is Nothing"
        Exit Sub
    End If

    Dim hr As Long
    hr = pane.View2_AddDOMContentLoaded()
    If hr <> 0 Then Debug.Print "Wv2Browser.EnableSpaHandlers: DOMContentLoaded failed hr=&H" & Hex(hr)

    Debug.Print "Wv2Browser.EnableSpaHandlers: 1 SPA handler " & _
                "(DOMContentLoaded) registered; HistoryChanged is a standard handler"
End Sub

'=======================================================
' Function: AddTabWithUrl
' Purpose: Add a tab and navigate it to a URL
'
' Parameters:
'   url - the address, used as given. Required.
'
' Returns:
'   Wv2Pane - the new tab (also when the navigation call failed);
'             Nothing when the tab could not be created
'
' Usage:
'   Set p = m_browser.AddTabWithUrl("https://example.com")
'=======================================================
Public Function AddTabWithUrl(ByVal url As String) As Wv2Pane
    Dim pane As Wv2Pane
    Set pane = AddTab()
    If pane Is Nothing Then Exit Function

    Dim hr As Long
    hr = pane.View_Navigate(url)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.AddTabWithUrl: View_Navigate failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Browser.AddTabWithUrl: Navigate OK (" & url & ")"
    End If

    Set AddTabWithUrl = pane
End Function

'=======================================================
' Function: AddTabWithHtml
' Purpose: Add a tab and show an HTML string in it
'
' Description:
'   Uses NavigateToString. Such a page has the opaque "null" origin,
'   where history.pushState / replaceState throw a SecurityError; use
'   an http(s) page (AddTabWithUrl, AddTabWithUrlForSpa) for that.
'
' Parameters:
'   htmlContent - the whole HTML document. Required.
'
' Returns:
'   Wv2Pane - the new tab; Nothing when it could not be created
'
' Usage:
'   Set p = m_browser.AddTabWithHtml("<h1>Hello</h1>")
'=======================================================
Public Function AddTabWithHtml(ByVal htmlContent As String) As Wv2Pane
    Dim pane As Wv2Pane
    Set pane = AddTab()
    If pane Is Nothing Then Exit Function

    Dim hr As Long
    hr = pane.View_NavigateToString(htmlContent)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.AddTabWithHtml: View_NavigateToString failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Browser.AddTabWithHtml: NavigateToString OK (" & _
                    Len(htmlContent) & " characters)"
    End If

    Set AddTabWithHtml = pane
End Function

'=======================================================
' Function: AddTabWithUrlForSpa
' Purpose: Add a tab serving a local folder over https and open a file in it
'
' Description:
'   Order matters: AddTab (view obtained) -> map hostName to the
'   folder (SetVirtualHostNameToFolderMapping, access kind 1 = allow;
'   must come before the navigation) -> navigate to
'   https://<hostName>/<fileName> -> EnableSpaHandlers. The file name
'   must be given: the bare root "/" fails with ERR_ACCESS_DENIED.
'
' Parameters:
'   hostName - virtual host name, e.g. "appassets.example". Required.
'   folderPath - full path of the local folder. Required.
'   fileName - start file in the folder, e.g. "index.html". Required.
'
' Returns:
'   Wv2Pane - the tab, also when the mapping or navigation failed;
'             Nothing when the tab could not be created
'
' Usage:
'   Set p = m_browser.AddTabWithUrlForSpa("appassets.example", folder, "index.html")
'=======================================================
Public Function AddTabWithUrlForSpa( _
    ByVal hostName As String, _
    ByVal folderPath As String, _
    ByVal fileName As String) As Wv2Pane

    Dim pane As Wv2Pane
    Set pane = AddTab()
    If pane Is Nothing Then Exit Function

    Dim hr As Long
    hr = pane.View3_SetVirtualHostNameToFolderMapping(hostName, folderPath, 1)   ' 1 = allow
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.AddTabWithUrlForSpa: folder mapping failed hr=&H" & Hex(hr)
        Set AddTabWithUrlForSpa = pane
        Exit Function
    End If

    Dim url As String
    url = "https://" & hostName & "/" & fileName
    hr = pane.View_Navigate(url)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.AddTabWithUrlForSpa: Navigate failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Browser.AddTabWithUrlForSpa: Navigate OK (" & url & ")"
    End If

    EnableSpaHandlers pane

    Set AddTabWithUrlForSpa = pane
End Function

'=======================================================
' Property Get: TabCount
' Purpose: Number of tabs (the spare prewarm pane not counted)
'
' Returns:
'   Long - the tab count
'
' Usage:
'   For i = 1 To m_browser.TabCount
'=======================================================
Public Property Get TabCount() As Long
    TabCount = m_tabs.Count
End Property

'=======================================================
' Property Get: ActivePane
' Purpose: The active tab's Wv2Pane
'
' Returns:
'   Wv2Pane - the tab at ActiveIndex; Nothing (logged) when there is none
'
' Usage:
'   Set pane = m_browser.ActivePane
'=======================================================
Public Property Get ActivePane() As Wv2Pane
    If m_activeIndex < 1 Or m_activeIndex > m_tabs.Count Then
        Debug.Print "Wv2Browser.ActivePane: no active tab (activeIndex=" & _
                    m_activeIndex & ", tabCount=" & m_tabs.Count & ")"
        Set ActivePane = Nothing
        Exit Property
    End If
    Set ActivePane = m_tabs.Item(m_activeIndex)
End Property

'=======================================================
' Property Get: Environment
' Purpose: Lend the shared Wv2Environment, e.g. for the tab bar's own pane
'
' Returns:
'   Wv2Environment - the environment; Nothing before Init
'
' Usage:
'   pane.Init m_browser.Environment, hWndTabBar
'=======================================================
Public Property Get Environment() As Wv2Environment
    Set Environment = m_env
End Property

'=======================================================
' Property Get: ActiveIndex
' Purpose: Index of the active tab
'
' Returns:
'   Long - 1-based index; 0 when there is no tab
'
' Usage:
'   i = m_browser.ActiveIndex
'=======================================================
Public Property Get ActiveIndex() As Long
    ActiveIndex = m_activeIndex
End Property

'=======================================================
' Function: ActivateTab
' Purpose: Show one tab, hide all others, and raise ActiveChanged
'
' Description:
'   The only place that sets tab visibility: every tab gets
'   Ctrl_PutIsVisible, True for index and False for the rest (a
'   failure is logged and the loop goes on). Then ActiveIndex = index
'   and ActiveChanged is raised, also when the index did not change,
'   which the tab and nav bars use as a cue to resync. Does no
'   waiting, so it is safe inside an event handler.
'
' Parameters:
'   index - 1-based tab index. Required.
'
' Returns:
'   Boolean - True when done; False for an index out of range
'
' Usage:
'   m_browser.ActivateTab 2
'=======================================================
Public Function ActivateTab(ByVal index As Long) As Boolean
    If index < 1 Or index > m_tabs.Count Then
        Debug.Print "Wv2Browser.ActivateTab: index out of range (index=" & index & _
                    ", tabCount=" & m_tabs.Count & ")"
        Exit Function
    End If

    Dim i As Long
    Dim pane As Wv2Pane
    Dim hr As Long
    For i = 1 To m_tabs.Count
        Set pane = m_tabs.Item(i)
        hr = pane.Ctrl_PutIsVisible(i = index)
        If hr <> 0 Then
            Tools_Wv2Log.LogE "Wv2Browser.ActivateTab: tab " & i & " PutIsVisible failed hr=&H" & Hex(hr)
        End If
    Next i

    m_activeIndex = index
    Debug.Print "Wv2Browser.ActivateTab: tab " & index & " activated (visible)"

    RaiseEvent ActiveChanged(index)
    ActivateTab = True
End Function

'=======================================================
' Function: CloseTab
' Purpose: Close one tab and choose the next active tab
'
' Description:
'   Clears the pane's back reference, closes its controller
'   (Ctrl_Close; a failure is logged and ignored) and removes it from
'   m_tabs. Active tab afterwards: none when no tab is left; the same
'   tab when a tab before it closed; the right neighbour (or the new
'   last tab) when the active tab closed. ActivateTab runs unless no
'   tab is left, then TabClosed is raised. Zero tabs is allowed:
'   a minimum tab count is the caller's policy.
'
' Parameters:
'   index - 1-based tab index. Required.
'
' Returns:
'   Boolean - True when closed; False for an index out of range
'
' Usage:
'   m_browser.CloseTab m_browser.ActiveIndex
'=======================================================
Public Function CloseTab(ByVal index As Long) As Boolean
    If index < 1 Or index > m_tabs.Count Then
        Debug.Print "Wv2Browser.CloseTab: index out of range (index=" & index & _
                    ", tabCount=" & m_tabs.Count & ")"
        Exit Function
    End If

    Dim pane As Wv2Pane
    Set pane = m_tabs.Item(index)

    pane.ClearBrowserRef

    Dim hr As Long
    hr = pane.Ctrl_Close()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.CloseTab: Ctrl_Close failed hr=&H" & Hex(hr) & " (continuing)"
    End If

    Set pane = Nothing
    m_tabs.Remove index
    Debug.Print "Wv2Browser.CloseTab: tab " & index & " closed (tabs left=" & m_tabs.Count & ")"

    Dim newActive As Long
    If m_tabs.Count = 0 Then
        m_activeIndex = 0
        Debug.Print "Wv2Browser.CloseTab: all tabs closed (activeIndex=0)"
    ElseIf index < m_activeIndex Then
        newActive = m_activeIndex - 1
        ActivateTab newActive
    ElseIf index = m_activeIndex Then
        If index <= m_tabs.Count Then
            newActive = index
        Else
            newActive = m_tabs.Count
        End If
        ActivateTab newActive
    Else
        ActivateTab m_activeIndex
    End If

    RaiseEvent TabClosed(index)
    CloseTab = True
End Function

'=======================================================
' Function: MoveTab
' Purpose: Move a tab to another position (tab drag and drop)
'
' Description:
'   Removes the tab and re-adds it so that it ends at toIndex (a
'   Collection cannot move items), finds the active tab again by
'   object reference, then calls ActivateTab, whose ActiveChanged
'   makes the tab and nav bars resync the new order. No new event.
'   No waiting, so it is safe inside a web-message handler.
'
' Parameters:
'   fromIndex - current 1-based position. Required.
'   toIndex - new 1-based position. Required.
'
' Returns:
'   Boolean - True when moved or when fromIndex = toIndex; False for
'             an index out of range
'
' Usage:
'   m_browser.MoveTab 3, 1   ' from a tab-bar "reorder" message
'=======================================================
Public Function MoveTab(ByVal fromIndex As Long, ByVal toIndex As Long) As Boolean
    Dim n As Long
    n = m_tabs.Count

    If fromIndex < 1 Or fromIndex > n Then
        Debug.Print "Wv2Browser.MoveTab: from out of range (from=" & fromIndex & ", tabCount=" & n & ")"
        Exit Function
    End If
    If toIndex < 1 Or toIndex > n Then
        Debug.Print "Wv2Browser.MoveTab: to out of range (to=" & toIndex & ", tabCount=" & n & ")"
        Exit Function
    End If
    If fromIndex = toIndex Then
        MoveTab = True
        Exit Function
    End If

    Dim activePaneRef As Wv2Pane
    If m_activeIndex >= 1 And m_activeIndex <= n Then
        Set activePaneRef = m_tabs.Item(m_activeIndex)
    End If

    Dim moving As Wv2Pane
    Set moving = m_tabs.Item(fromIndex)
    m_tabs.Remove fromIndex

    If toIndex = 1 Then
        m_tabs.Add moving, , 1
    Else
        m_tabs.Add moving, , , toIndex - 1
    End If

    Debug.Print "Wv2Browser.MoveTab: moved tab " & fromIndex & " -> " & toIndex & " (tabCount=" & m_tabs.Count & ")"

    If Not activePaneRef Is Nothing Then
        Dim i As Long
        For i = 1 To m_tabs.Count
            If m_tabs.Item(i) Is activePaneRef Then
                m_activeIndex = i
                Exit For
            End If
        Next i
    End If

    If m_activeIndex >= 1 And m_activeIndex <= m_tabs.Count Then
        ActivateTab m_activeIndex
    End If

    MoveTab = True
End Function

'=======================================================
' Function: Debug_TabOrderTitles
' Purpose: Test hook: the tab order as one "|"-separated string
'
' Description:
'   Each tab gives its tag from Debug_SeedDummyTabs when there is one,
'   else its DocumentTitle, else "(t<index>)". With the tags, a test
'   can check MoveTab without starting WebView2.
'
' Returns:
'   String - e.g. "B|A|C"
'
' Usage:
'   Debug.Print b.Debug_TabOrderTitles()
'=======================================================
Public Function Debug_TabOrderTitles() As String
    Dim i As Long
    Dim parts As String
    Dim tag As String
    For i = 1 To m_tabs.Count
        tag = ""
        If Not m_dbgTagMap Is Nothing Then
            Dim key As String
            key = CStr(ObjPtr(m_tabs.Item(i)))
            On Error Resume Next
            tag = m_dbgTagMap.Item(key)
            On Error GoTo 0
        End If
        If Len(tag) = 0 Then
            On Error Resume Next
            tag = m_tabs.Item(i).DocumentTitle
            On Error GoTo 0
            If Len(tag) = 0 Then tag = "(t" & i & ")"
        End If
        If i > 1 Then parts = parts & "|"
        parts = parts & tag
    Next i
    Debug_TabOrderTitles = parts
End Function

'=======================================================
' Sub: Debug_SeedDummyTabs
' Purpose: Test hook: replace the tabs with n uninitialized tagged panes
'
' Description:
'   Replaces m_tabs (existing tabs are dropped, not shut down) with n
'   New Wv2Pane objects tagged "A", "B", ... and sets ActiveIndex 1
'   (0 when n is 0). For tests of MoveTab only: the panes have no
'   view, so ActivateTab logs visibility failures, which do no harm.
'
' Parameters:
'   n - number of dummy tabs. Required.
'
' Usage:
'   b.Debug_SeedDummyTabs 4: b.MoveTab 1, 3   ' "B|C|A|D"
'=======================================================
Public Sub Debug_SeedDummyTabs(ByVal n As Long)
    Set m_tabs = New Collection
    Set m_dbgTagMap = New Collection
    Dim i As Long
    Dim p As Wv2Pane
    Dim tag As String
    For i = 1 To n
        Set p = New Wv2Pane
        m_tabs.Add p
        tag = Chr$(64 + i)
        m_dbgTagMap.Add tag, CStr(ObjPtr(p))
    Next i
    If n >= 1 Then
        m_activeIndex = 1
    Else
        m_activeIndex = 0
    End If
End Sub

'=======================================================
' Function: Debug_ActiveIndex
' Purpose: Test hook: the active tab index
'
' Returns:
'   Long - same as ActiveIndex
'
' Usage:
'   Debug.Print b.Debug_ActiveIndex()
'=======================================================
Public Function Debug_ActiveIndex() As Long
    Debug_ActiveIndex = m_activeIndex
End Function

'=======================================================
' Sub: NotifyTitleChanged
' Purpose: Raise TabTitleChanged for the tab a pane belongs to
'
' Description:
'   Finds the pane in m_tabs by object reference. A pane not found
'   (the spare pane, or a late event from a closed tab) is logged and
'   ignored.
'
' Parameters:
'   senderPane - the pane whose title changed. Required.
'   title - the new document title. Required.
'
' Usage:
'   ' Called by Wv2Pane when DocumentTitleChanged fires
'=======================================================
Public Sub NotifyTitleChanged(ByVal senderPane As Wv2Pane, ByVal title As String)
    Dim i As Long
    For i = 1 To m_tabs.Count
        If m_tabs.Item(i) Is senderPane Then
            RaiseEvent TabTitleChanged(i, title)
            Exit Sub
        End If
    Next i
    Debug.Print "Wv2Browser.NotifyTitleChanged: senderPane not found in m_tabs (ignored)"
End Sub

'=======================================================
' Sub: NotifyUrlChanged
' Purpose: Raise TabUrlChanged for the tab a pane belongs to
'
' Description:
'   Finds the pane in m_tabs by object reference; a pane not found is
'   logged and ignored. Tab-bar and nav-bar panes never get here:
'   they are not in m_tabs and have no back reference.
'
' Parameters:
'   senderPane - the pane. Required.
'   url - its current URL. Required.
'   canGoBack - whether it can go back. Required.
'   canGoForward - whether it can go forward. Required.
'
' Usage:
'   ' Called by Wv2Pane on NavigationCompleted and HistoryChanged
'=======================================================
Public Sub NotifyUrlChanged(ByVal senderPane As Wv2Pane, ByVal url As String, _
                            ByVal canGoBack As Boolean, ByVal canGoForward As Boolean)
    Dim i As Long
    For i = 1 To m_tabs.Count
        If m_tabs.Item(i) Is senderPane Then
            RaiseEvent TabUrlChanged(i, url, canGoBack, canGoForward)
            Exit Sub
        End If
    Next i
    Debug.Print "Wv2Browser.NotifyUrlChanged: senderPane not found in m_tabs (ignored)"
End Sub

'=======================================================
' Function: NavigateActive
' Purpose: Navigate the active tab to what was typed in the address bar
'
' Description:
'   The input goes through NormalizeUrl first: a scheme is kept,
'   https:// is added to a dotted word without spaces, anything else
'   becomes a search URL. Does not wait for the navigation.
'
' Parameters:
'   url - the typed text. Required.
'
' Returns:
'   Boolean - True when the navigation was started; False with no
'             active tab, empty input or a failed call
'
' Usage:
'   m_browser.NavigateActive "example.com"   ' https://example.com
'=======================================================
Public Function NavigateActive(ByVal url As String) As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then
        Debug.Print "Wv2Browser.NavigateActive: no active tab (ignored)"
        Exit Function
    End If

    Dim target As String
    target = NormalizeUrl(url)
    If Len(target) = 0 Then
        Debug.Print "Wv2Browser.NavigateActive: URL is empty (ignored)"
        Exit Function
    End If

    Dim hr As Long
    hr = pane.View_Navigate(target)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.NavigateActive: Navigate failed hr=&H" & Hex(hr) & " (" & target & ")"
        Exit Function
    End If

    Debug.Print "Wv2Browser.NavigateActive: Navigate OK (" & target & ")"
    NavigateActive = True
End Function

'=======================================================
' Function: GoBackActive
' Purpose: Go back in the active tab
'
' Returns:
'   Boolean - True when started; False with no active tab, no history
'             or a failed call
'
' Usage:
'   m_browser.GoBackActive
'=======================================================
Public Function GoBackActive() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function

    If Not pane.View_GetCanGoBack() Then
        Debug.Print "Wv2Browser.GoBackActive: cannot go back (no history)"
        Exit Function
    End If

    Dim hr As Long
    hr = pane.View_GoBack()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.GoBackActive: GoBack failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2Browser.GoBackActive: GoBack OK"
    GoBackActive = True
End Function

'=======================================================
' Function: GoForwardActive
' Purpose: Go forward in the active tab
'
' Returns:
'   Boolean - True when started; False with no active tab, nothing to
'             go forward to, or a failed call
'
' Usage:
'   m_browser.GoForwardActive
'=======================================================
Public Function GoForwardActive() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function

    If Not pane.View_GetCanGoForward() Then
        Debug.Print "Wv2Browser.GoForwardActive: cannot go forward (no history)"
        Exit Function
    End If

    Dim hr As Long
    hr = pane.View_GoForward()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.GoForwardActive: GoForward failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2Browser.GoForwardActive: GoForward OK"
    GoForwardActive = True
End Function

'=======================================================
' Function: ReloadActive
' Purpose: Reload the active tab
'
' Returns:
'   Boolean - True when started; False with no active tab or a failed call
'
' Usage:
'   m_browser.ReloadActive
'=======================================================
Public Function ReloadActive() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function

    Dim hr As Long
    hr = pane.View_Reload()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.ReloadActive: Reload failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2Browser.ReloadActive: Reload OK"
    ReloadActive = True
End Function

'=======================================================
' Function: StopActive
' Purpose: Stop loading in the active tab
'
' Returns:
'   Boolean - True when done; False with no active tab or a failed call
'
' Usage:
'   m_browser.StopActive
'=======================================================
Public Function StopActive() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function

    Dim hr As Long
    hr = pane.View_Stop()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.StopActive: Stop failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2Browser.StopActive: Stop OK"
    StopActive = True
End Function

'=======================================================
' Function: GetActiveUrl
' Purpose: The active tab's current URL, e.g. for the nav bar after a tab switch
'
' Returns:
'   String - the URL; "" with no active tab or one not ready
'
' Usage:
'   txt = m_browser.GetActiveUrl()
'=======================================================
Public Function GetActiveUrl() As String
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function
    If Not pane.IsReady Then Exit Function
    GetActiveUrl = pane.View_GetSource()
End Function

'=======================================================
' Function: GetActiveCanGoBack
' Purpose: Whether the active tab can go back
'
' Returns:
'   Boolean - False with no active tab or one not ready
'
' Usage:
'   backEnabled = m_browser.GetActiveCanGoBack()
'=======================================================
Public Function GetActiveCanGoBack() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function
    If Not pane.IsReady Then Exit Function
    GetActiveCanGoBack = pane.View_GetCanGoBack()
End Function

'=======================================================
' Function: GetActiveCanGoForward
' Purpose: Whether the active tab can go forward
'
' Returns:
'   Boolean - False with no active tab or one not ready
'
' Usage:
'   fwdEnabled = m_browser.GetActiveCanGoForward()
'=======================================================
Public Function GetActiveCanGoForward() As Boolean
    Dim pane As Wv2Pane
    Set pane = ActivePane
    If pane Is Nothing Then Exit Function
    If Not pane.IsReady Then Exit Function
    GetActiveCanGoForward = pane.View_GetCanGoForward()
End Function

'=======================================================
' Function: NormalizeUrl
' Purpose: Turn address-bar input into a URL to navigate to
'
' Description:
'   After Trim: input with "://", or with a letters-only word before
'   the first colon ("about:blank", "data:..."), is returned as it
'   is. Input with a dot and no space gets https:// in front
'   ("example.com:8080" too: its head has digits and a dot). Anything
'   else is search words: BuildSearchUrl. A bare "localhost" is
'   searched for.
'
' Parameters:
'   s - the typed text. Required.
'
' Returns:
'   String - the URL; "" for blank input
'
' Usage:
'   target = NormalizeUrl(url)
'=======================================================
Private Function NormalizeUrl(ByVal s As String) As String
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then Exit Function

    If InStr(t, "://") > 0 Then
        NormalizeUrl = t
        Exit Function
    End If

    Dim colonPos As Long
    colonPos = InStr(t, ":")
    If colonPos > 1 Then
        Dim head As String
        head = Left$(t, colonPos - 1)
        If Tools_Wv2Url.IsAlphaOnly(head) Then
            NormalizeUrl = t
            Exit Function
        End If
    End If

    If InStr(t, ".") > 0 And InStr(t, " ") = 0 Then
        NormalizeUrl = "https://" & t
    Else
        NormalizeUrl = BuildSearchUrl(t)
    End If
End Function

'=======================================================
' Function: Debug_NormalizeUrl
' Purpose: Test hook: run the private NormalizeUrl
'
' Parameters:
'   s - the typed text. Required.
'
' Returns:
'   String - what NavigateActive would navigate to
'
' Usage:
'   Debug.Print b.Debug_NormalizeUrl("hello world")
'=======================================================
Public Function Debug_NormalizeUrl(ByVal s As String) As String
    Debug_NormalizeUrl = NormalizeUrl(s)
End Function

'=======================================================
' Function: BuildSearchUrl
' Purpose: Build the search URL for some search words
'
' Description:
'   The search template (SearchEngine) followed by the words
'   percent-encoded as UTF-8 (Tools_Wv2Url.UrlEncodeComponent).
'
' Parameters:
'   terms - the search words. Required.
'
' Returns:
'   String - e.g. "https://www.google.com/search?q=a%20b"
'
' Usage:
'   NormalizeUrl = BuildSearchUrl(t)
'=======================================================
Private Function BuildSearchUrl(ByVal terms As String) As String
    BuildSearchUrl = m_searchTemplate & Tools_Wv2Url.UrlEncodeComponent(terms)
End Function

'=======================================================
' Property Get: NewWindowMode
' Purpose: How a page's request for a new window is handled
'
' Returns:
'   Long - 0 legacy (new tab by URL, POST becomes GET), 1 runtime popup,
'          2 prewarm delegation (default)
'
' Usage:
'   ' Read by Wv2Pane on every NewWindowRequested
'=======================================================
Public Property Get NewWindowMode() As Long
    NewWindowMode = m_newWindowMode
End Property

'=======================================================
' Property Let: NewWindowMode
' Purpose: Choose how a page's request for a new window is handled
'
' Description:
'   Takes effect for every tab at once, from the next request. A value
'   outside 0-2 is logged and set to 0. Setting 2 logs the spare-pane
'   status and schedules a spare when none is available; until it is
'   ready, requests fall back to mode 0.
'
' Parameters:
'   value - 0 legacy, 1 popup, 2 prewarm. Required.
'
' Usage:
'   m_browser.NewWindowMode = 0   ' no spare WebView2 process
'=======================================================
Public Property Let NewWindowMode(ByVal value As Long)
    Dim v As Long
    v = value
    If v < 0 Or v > 2 Then
        Debug.Print "Wv2Browser.NewWindowMode: out-of-range value " & value & " set to 0"
        v = 0
    End If
    m_newWindowMode = v

    Select Case v
        Case 0
            Debug.Print "Wv2Browser.NewWindowMode = 0 (legacy: put_Handled + our own new tab; POST becomes GET)"
        Case 1
            Debug.Print "Wv2Browser.NewWindowMode = 1 (popup: left to the runtime; POST is kept but it is not a tab)"
        Case 2
            Debug.Print "Wv2Browser.NewWindowMode = 2 (prewarm: put_NewWindow loads it into the spare tab)"
            Debug.Print "    spare tab status: " & Debug_PrewarmStatus()
            If Not PrewarmAvailable Then
                Debug.Print "    * No spare tab yet: scheduling one (legacy behaviour until it is ready) *"
                RequestPrewarmAsync
            End If
    End Select
End Property

'=======================================================
' Property Get: SetHandledWithNewWindow
' Purpose: Whether Wv2Pane also sets put_Handled after put_NewWindow
'
' Returns:
'   Boolean - default True, as in Microsoft's sample
'
' Usage:
'   ' Read by Wv2Pane in NewWindowMode 2
'=======================================================
Public Property Get SetHandledWithNewWindow() As Boolean
    SetHandledWithNewWindow = m_setHandledWithNewWindow
End Property

'=======================================================
' Property Let: SetHandledWithNewWindow
' Purpose: Switch put_Handled on or off after put_NewWindow
'
' Description:
'   A diagnostic switch: if a delegated window stays blank or opens
'   twice, setting False tells without a code change whether
'   put_Handled is the cause.
'
' Parameters:
'   value - True to set put_Handled too. Required.
'
' Usage:
'   m_browser.SetHandledWithNewWindow = False
'=======================================================
Public Property Let SetHandledWithNewWindow(ByVal value As Boolean)
    m_setHandledWithNewWindow = value
    If value Then
        Debug.Print "Wv2Browser.SetHandledWithNewWindow = True (put_Handled is set after put_NewWindow too)"
    Else
        Debug.Print "Wv2Browser.SetHandledWithNewWindow = False (put_NewWindow only)"
    End If
End Property

'=======================================================
' Property Get: PopupDelegateMode
' Purpose: Older switch, kept for compatibility: whether NewWindowMode is 1
'
' Returns:
'   Boolean - True when NewWindowMode = 1 (runtime popup)
'
' Usage:
'   If m_browser.PopupDelegateMode Then ...
'=======================================================
Public Property Get PopupDelegateMode() As Boolean
    PopupDelegateMode = (m_newWindowMode = 1)
End Property

'=======================================================
' Property Let: PopupDelegateMode
' Purpose: Older switch, kept for compatibility: set NewWindowMode 1 or 0
'
' Description:
'   True sets NewWindowMode 1; False sets 0, which also turns prewarm
'   delegation (2) off. Set NewWindowMode = 2 to go back to it.
'
' Parameters:
'   value - True for the runtime popup. Required.
'
' Usage:
'   m_browser.PopupDelegateMode = True
'=======================================================
Public Property Let PopupDelegateMode(ByVal value As Boolean)
    If value Then
        NewWindowMode = 1
    Else
        NewWindowMode = 0
    End If
End Property

'=======================================================
' Property Get: SearchEngine
' Purpose: The search URL template typed search words are appended to
'
' Returns:
'   String - e.g. "https://www.google.com/search?q="
'
' Usage:
'   Debug.Print m_browser.SearchEngine
'=======================================================
Public Property Get SearchEngine() As String
    SearchEngine = m_searchTemplate
End Property

'=======================================================
' Property Let: SearchEngine
' Purpose: Set the search URL template and update open settings pages
'
' Description:
'   The value is trimmed; blank falls back to the Google template. It
'   is not validated otherwise. Then RequestSettingsSyncAsync updates
'   every tab showing the settings page. Does not save the choice:
'   Wv2SettingsBridge does that.
'
' Parameters:
'   template - URL prefix the encoded search words are appended to. Required.
'
' Usage:
'   m_browser.SearchEngine = "https://www.bing.com/search?q="
'=======================================================
Public Property Let SearchEngine(ByVal template As String)
    Dim t As String
    t = Trim$(template)
    If Len(t) = 0 Then
        m_searchTemplate = DEFAULT_SEARCH_TEMPLATE
        Debug.Print "Wv2Browser.SearchEngine: empty template, falling back to the default (Google)"
    Else
        m_searchTemplate = t
        Tools_Wv2Log.LogD "Wv2Browser.SearchEngine: search template set = " & t
    End If

    RequestSettingsSyncAsync
End Property

'=======================================================
' Function: Debug_SearchEngine
' Purpose: The current search template (used by Wv2SettingsBridge and tests)
'
' Returns:
'   String - same as SearchEngine
'
' Usage:
'   name = TemplateToName(m_browser.Debug_SearchEngine())
'=======================================================
Public Function Debug_SearchEngine() As String
    Debug_SearchEngine = m_searchTemplate
End Function

'=======================================================
' Sub: ResizeAll
' Purpose: Set the bounds of every tab to the content rectangle
'
' Description:
'   Hidden tabs are resized too, so they fit when activated. The
'   rectangle is also kept, and tabs created later start with it
'   (otherwise they would cover the tab bar until the next resize).
'   The caller works out the rectangle (the area under the tab and
'   nav bars); the browser does not know about them. Tabs not ready
'   are skipped; the spare pane is not resized.
'
' Parameters:
'   rc - the content rectangle in pixels, in the host window. Required.
'
' Usage:
'   m_browser.ResizeAll rc   ' from UserForm_Resize
'=======================================================
Public Sub ResizeAll(ByRef rc As WV2_RECT)
    m_lastContentRect = rc
    m_hasContentRect = True

    Dim i As Long
    Dim pane As Wv2Pane
    Dim hr As Long
    For i = 1 To m_tabs.Count
        Set pane = m_tabs.Item(i)
        If pane.IsReady Then
            hr = pane.Ctrl_PutBounds(rc)
            If hr <> 0 Then
                Tools_Wv2Log.LogE "Wv2Browser.ResizeAll: tab " & i & " PutBounds failed hr=&H" & Hex(hr)
            End If
        End If
    Next i
End Sub

'=======================================================
' Property Get: PaneAt
' Purpose: The tab at an index
'
' Parameters:
'   index - 1-based tab index. Required.
'
' Returns:
'   Wv2Pane - the tab; Nothing for an index out of range
'
' Usage:
'   Set pane = m_browser.PaneAt(i)
'=======================================================
Public Property Get PaneAt(ByVal index As Long) As Wv2Pane
    If index < 1 Or index > m_tabs.Count Then
        Set PaneAt = Nothing
        Exit Property
    End If
    Set PaneAt = m_tabs.Item(index)
End Property

'=======================================================
' Property Get: state
' Purpose: The browser state
'
' Returns:
'   BrowserState - Bs_Created, Bs_EnvReady or Bs_Failed
'
' Usage:
'   If m_browser.state = Bs_Failed Then ...
'=======================================================
Public Property Get state() As BrowserState
    state = m_state
End Property

'=======================================================
' Function: WaitEnvReady
' Purpose: Wait (DoEvents) until the environment is ready, failed, or timed out
'
' Returns:
'   Boolean - True when ready within READY_TIMEOUT seconds
'
' Usage:
'   If Not WaitEnvReady() Then ...
'=======================================================
Private Function WaitEnvReady() As Boolean
    Dim t As Single
    t = Timer
    Do While (Not m_env.IsReady) And (Not m_env.IsFailed) And ((Timer - t) < READY_TIMEOUT)
        DoEvents
        Sleep WAIT_PAUSE_MS
    Loop
    WaitEnvReady = m_env.IsReady
End Function

'=======================================================
' Function: WaitPaneReady
' Purpose: Wait (DoEvents) until a pane's controller is ready, failed, or timed out
'
' Description:
'   Pumps messages, so timers and other events can run inside it.
'
' Parameters:
'   pane - the pane being created. Required.
'
' Returns:
'   Boolean - True when ready within READY_TIMEOUT seconds
'
' Usage:
'   If Not WaitPaneReady(pane) Then ...
'=======================================================
Private Function WaitPaneReady(ByVal pane As Wv2Pane) As Boolean
    Dim t As Single
    t = Timer
    Do While (Not pane.IsReady) And (Not pane.IsFailed) And ((Timer - t) < READY_TIMEOUT)
        DoEvents
        Sleep WAIT_PAUSE_MS
    Loop
    WaitPaneReady = pane.IsReady
End Function

'=======================================================
' Sub: RequestNewTabAsync
' Purpose: Open a new tab with a URL once the current event handler has returned
'
' Description:
'   Queues the URL and starts a new one-shot SafeTimer (1 ms);
'   m_newTabTimer_TimerCall opens every queued URL. Use it instead
'   of AddTabWithUrl inside a WebView2 event handler, where waiting
'   for a new controller deadlocks. Several quick requests are all
'   kept: the queue holds them even when a newer timer replaces the
'   previous one.
'
' Parameters:
'   url - the address. Required.
'
' Usage:
'   m_browser.RequestNewTabAsync uri   ' from NewWindowRequested
'=======================================================
Public Sub RequestNewTabAsync(ByVal url As String)
    If m_pendingUrls Is Nothing Then Set m_pendingUrls = New Collection
    m_pendingUrls.Add url

    Set m_newTabTimer = New SafeTimer
    m_newTabTimer.StartTimer 1   ' 1 ms: fires after the current event handler has returned

    Debug.Print "Wv2Browser.RequestNewTabAsync: pending URL added (" & url & _
                "). Queue count=" & m_pendingUrls.Count & ", one-shot timer started"
End Sub

'=======================================================
' Sub: RequestSettingsTabAsync
' Purpose: Open the settings tab once the current event handler has returned
'
' Description:
'   Sets the pending flag and starts a new one-shot SafeTimer (1 ms);
'   m_settingsTimer_TimerCall calls OpenSettingsTab once, however
'   many requests came in. Opening the tab waits for a controller, so
'   it must not run inside the web-message handler that asked for it.
'
' Usage:
'   m_browser.RequestSettingsTabAsync   ' tab bar's gear button
'=======================================================
Public Sub RequestSettingsTabAsync()
    m_settingsPending = True

    Set m_settingsTimer = New SafeTimer
    m_settingsTimer.StartTimer 1

    Debug.Print "Wv2Browser.RequestSettingsTabAsync: settings tab scheduled (one-shot timer started)"
End Sub

'=======================================================
' Sub: m_settingsTimer_TimerCall
' Purpose: Open the settings tab requested by RequestSettingsTabAsync
'
' Description:
'   Stops the timer (one shot), clears the pending flag and calls OpenSettingsTab. An
'   error is logged (LogIt) and ends the call: left unhandled it would stop in a
'   run-time error box, since an error in a TimerCall handler never reaches SafeTimer
'   (measured).
'
' Parameters:
'   wTime - timer tick from SafeTimer, not used. Required.
'   varData - SafeTimer's data, not used. Required.
'
' Usage:
'   ' Called by SafeTimer (TimerCall event)
'=======================================================
Private Sub m_settingsTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    On Error GoTo Failed
    If Not m_settingsTimer Is Nothing Then m_settingsTimer.StartTimer 0

    If Not m_settingsPending Then Exit Sub
    m_settingsPending = False

    Debug.Print "Wv2Browser.TimerCall(settings): opening the settings tab"
    OpenSettingsTab
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_settingsTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: IsSettingsView
' Purpose: Whether a pane is showing the settings page right now
'
' Description:
'   Asks the page (EvalSync, 2 s) whether window.__wv2Settings is
'   true; this works however the tab got there (link, back, reload).
'   The answer is read from the returned JSON text. When it cannot
'   be told (loading, closed, eval failed) the answer is False: at
'   worst a second settings tab opens.
'
' Parameters:
'   pane - the tab. Required; Nothing gives False.
'
' Returns:
'   Boolean - True when the page says it is the settings page
'
' Usage:
'   If IsSettingsView(m_tabs.Item(j)) Then ...
'=======================================================
Private Function IsSettingsView(ByVal pane As Wv2Pane) As Boolean
    If pane Is Nothing Then Exit Function

    Dim js As String
    Dim res As String
    js = "(function(){try{return {s:(window.__wv2Settings===true)?'yes':'no'};}" & _
         "catch(e){return {s:'no'};}})()"

    res = pane.EvalSync(js, 2)

    If Not pane.LastEvalOk Then
        Tools_Wv2Log.LogD "Wv2Browser.IsSettingsView: cannot tell, treated as not the settings page (" & _
                    pane.LastEvalError & ")"
        Exit Function
    End If

    IsSettingsView = (InStr(1, res, """s"":""yes""") > 0)
End Function

'=======================================================
' Sub: RequestSettingsSyncAsync
' Purpose: Update the open settings pages once the current call has returned
'
' Description:
'   The engine is changed from the settings page through a host-object
'   call, during which that page's script is blocked; running EvalSync
'   then would hang until the timeout. So this only sets a flag and
'   starts a new one-shot SafeTimer (1 ms); m_syncTimer_TimerCall
'   runs SyncSettingsViewsNow.
'
' Usage:
'   RequestSettingsSyncAsync   ' from Property Let SearchEngine
'=======================================================
Public Sub RequestSettingsSyncAsync()
    m_syncPending = True

    Set m_syncTimer = New SafeTimer
    m_syncTimer.StartTimer 1
End Sub

'=======================================================
' Sub: m_syncTimer_TimerCall
' Purpose: Run the settings-page sync requested by RequestSettingsSyncAsync
'
' Description:
'   An error is logged (LogIt) and ends the call: left unhandled it would stop in a
'   run-time error box, since an error in a TimerCall handler never reaches SafeTimer
'   (measured).
'
' Parameters:
'   wTime - timer tick from SafeTimer, not used. Required.
'   varData - SafeTimer's data, not used. Required.
'
' Usage:
'   ' Called by SafeTimer (TimerCall event)
'=======================================================
Private Sub m_syncTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    On Error GoTo Failed
    If Not m_syncTimer Is Nothing Then m_syncTimer.StartTimer 0

    If Not m_syncPending Then Exit Sub
    m_syncPending = False

    SyncSettingsViewsNow
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_syncTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: SyncSettingsViewsNow
' Purpose: Show the current engine on every tab that shows the settings page
'
' Description:
'   Two settings pages can be open (going back does not pass through
'   OpenSettingsTab). The current engine name (from the bridge) is
'   sent whole to each one through its applyFromHost function, which
'   updates the selection and preview but leaves the custom URL box
'   alone, since the user may be typing in it. Does nothing when no
'   settings page was ever opened. Failures are logged as warnings.
'
' Usage:
'   SyncSettingsViewsNow   ' from m_syncTimer_TimerCall
'=======================================================
Private Sub SyncSettingsViewsNow()
    If m_tabs Is Nothing Then Exit Sub
    If m_tabs.Count = 0 Then Exit Sub

    If m_settingsBridge Is Nothing Then Exit Sub

    Dim syncName As String
    syncName = m_settingsBridge.GetEngine()
    If Len(syncName) = 0 Then Exit Sub

    Dim syncIdx As Long
    Dim syncPane As Wv2Pane
    Dim syncJs As String
    Dim res As String
    Dim hit As Long

    For syncIdx = 1 To m_tabs.Count
        Set syncPane = m_tabs.Item(syncIdx)
        If IsSettingsView(syncPane) Then
            syncJs = "(function(){try{return {r:applyFromHost(" & _
                     syncPane.JsQuote(syncName) & ")};}catch(e){return {r:'err'};}})()"
            res = syncPane.EvalSync(syncJs, 2)
            If syncPane.LastEvalOk Then
                If InStr(1, res, """r"":""ok""") > 0 Then
                    hit = hit + 1
                Else
                    Tools_Wv2Log.LogW "Wv2Browser.SyncSettingsViewsNow: index " & syncIdx & _
                                " could not apply the engine (" & res & ")"
                End If
            Else
                Tools_Wv2Log.LogW "Wv2Browser.SyncSettingsViewsNow: index " & syncIdx & _
                            " not reached (" & syncPane.LastEvalError & ")"
            End If
        End If
    Next syncIdx

    If hit > 0 Then
        Tools_Wv2Log.LogD "Wv2Browser.SyncSettingsViewsNow: " & hit & _
                    " settings view(s) now show " & syncName & "."
    End If
End Sub

'=======================================================
' Sub: OpenSettingsTab
' Purpose: Show the search-engine settings page, in an existing tab if one shows it
'
' Description:
'   A tab already showing the settings page (IsSettingsView) is
'   activated instead. Otherwise: AddTab, mark the pane IsSettings, make
'   a Wv2SettingsBridge bound to this browser, attach it as the host
'   object "Settings" before the page loads (so its script can use it
'   at once), navigate to BuildSettingsHtml and activate the tab. The
'   bridge is kept in m_settingsBridge so it lives while the page
'   uses it; a later settings tab replaces it there, but each page
'   keeps its own. Waits for a controller: call RequestSettingsTabAsync
'   from an event handler.
'
' Usage:
'   m_browser.OpenSettingsTab
'=======================================================
Public Sub OpenSettingsTab()
    Dim j As Long
    For j = 1 To m_tabs.Count
        If IsSettingsView(m_tabs.Item(j)) Then
            Tools_Wv2Log.LogD "Wv2Browser.OpenSettingsTab: found a tab showing the settings page (index " & j & _
                        "), activating it"
            ActivateTab j
            Exit Sub
        End If
    Next j

    Dim pane As Wv2Pane
    Set pane = AddTab()
    If pane Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Browser.OpenSettingsTab: AddTab failed"
        Exit Sub
    End If

    pane.IsSettings = True

    Set m_settingsBridge = New Wv2SettingsBridge
    m_settingsBridge.BindBrowser Me

    Dim hr As Long
    hr = pane.View_AddHostObjectToScript("Settings", m_settingsBridge)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.OpenSettingsTab: AddHostObjectToScript failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Browser.OpenSettingsTab: Settings bridge attached OK"
    End If

    hr = pane.View_NavigateToString(BuildSettingsHtml())
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.OpenSettingsTab: NavigateToString failed hr=&H" & Hex(hr)
    End If

    Dim i As Long
    For i = 1 To m_tabs.Count
        If m_tabs.Item(i) Is pane Then
            ActivateTab i
            Exit For
        End If
    Next i
End Sub

'=======================================================
' Function: BuildSettingsHtml
' Purpose: Build the HTML of the search-engine settings page
'
' Description:
'   A card for each preset engine and a custom-URL box. The page talks
'   to VBA through window.chrome.webview.hostObjects.sync.Settings
'   (Wv2SettingsBridge), synchronously: EngineList and GetEngine draw
'   the cards and the selection, a click calls SetEngine, hovering a
'   card shows its search URL for a sample query (PreviewUrlFor, and
'   the current engine's when not hovering), the custom box previews
'   live (PreviewUrlForTemplate) and applies with the button or Enter
'   (SetCustomEngine; no <form>, which would submit and navigate the
'   page away). The page sets window.__wv2Settings = true early, so
'   IsSettingsView finds it even if later script fails, and defines
'   applyFromHost for SyncSettingsViewsNow. Strings in the script use
'   single quotes so the VBA literals stay simple.
'
' Returns:
'   String - the whole HTML document
'
' Usage:
'   hr = pane.View_NavigateToString(BuildSettingsHtml())
'=======================================================
Private Function BuildSettingsHtml() As String
    Dim s As String
    s = "<!DOCTYPE html>" & vbLf
    s = s & "<html lang=""en""><head><meta charset=""UTF-8"">" & vbLf
    s = s & "<title>Settings</title>" & vbLf
    s = s & "<style>" & vbLf
    s = s & "  *{box-sizing:border-box;margin:0;padding:0;}" & vbLf
    s = s & "  html,body{height:100%;font-family:'Segoe UI',sans-serif;" & _
            "color:#e8eaed;background:radial-gradient(1200px 600px at 20% -10%,#2b3550 0%,#151a26 55%,#0e121b 100%);}" & vbLf
    s = s & "  .wrap{max-width:840px;margin:0 auto;padding:48px 28px 64px;}" & vbLf
    s = s & "  .eyebrow{letter-spacing:.22em;font-size:11px;color:#8ea2c8;text-transform:uppercase;}" & vbLf
    s = s & "  h1{font-size:26px;font-weight:650;margin:6px 0 4px;}" & vbLf
    s = s & "  .lead{color:#9aa7bd;font-size:13.5px;margin-bottom:28px;}" & vbLf
    s = s & "  .grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:16px;}" & vbLf
    s = s & "  .card{position:relative;border:1px solid rgba(255,255,255,.08);border-radius:14px;" & _
            "padding:18px 18px 16px;cursor:pointer;background:rgba(255,255,255,.03);" & _
            "transition:transform .12s ease,border-color .12s ease,background .12s ease;overflow:hidden;}" & vbLf
    s = s & "  .card:hover{transform:translateY(-2px);border-color:rgba(120,160,255,.5);background:rgba(255,255,255,.06);}" & vbLf
    s = s & "  .card.sel{border-color:#6ea8fe;background:linear-gradient(180deg,rgba(110,168,254,.16),rgba(110,168,254,.05));" & _
            "box-shadow:0 0 0 1px rgba(110,168,254,.35),0 10px 30px -12px rgba(110,168,254,.5);}" & vbLf
    s = s & "  .card .dot{position:absolute;top:16px;right:16px;width:16px;height:16px;border-radius:50%;" & _
            "border:2px solid rgba(255,255,255,.3);}" & vbLf
    s = s & "  .card.sel .dot{border-color:#6ea8fe;background:#6ea8fe;box-shadow:0 0 10px #6ea8fe;}" & vbLf
    s = s & "  .card .name{font-size:17px;font-weight:620;margin-bottom:2px;}" & vbLf
    s = s & "  .card .host{font-size:11.5px;color:#8ea2c8;word-break:break-all;}" & vbLf
    s = s & "  .badge{display:inline-block;margin-top:10px;font-size:10.5px;letter-spacing:.08em;" & _
            "color:#6ea8fe;border:1px solid rgba(110,168,254,.4);border-radius:999px;padding:2px 9px;opacity:0;" & _
            "transition:opacity .12s ease;}" & vbLf
    s = s & "  .card.sel .badge{opacity:1;}" & vbLf
    s = s & "  .preview{margin-top:26px;border-top:1px solid rgba(255,255,255,.08);padding-top:16px;}" & vbLf
    s = s & "  .preview .plabel{font-size:11px;letter-spacing:.14em;color:#8ea2c8;text-transform:uppercase;margin-bottom:6px;}" & vbLf
    s = s & "  .preview .purl{font-family:'Consolas','Courier New',monospace;font-size:12.5px;color:#cfe0ff;" & _
            "background:rgba(0,0,0,.25);border-radius:8px;padding:10px 12px;word-break:break-all;min-height:38px;}" & vbLf
    s = s & "  .sample{color:#7d8aa0;}" & vbLf
    s = s & "  .custom{margin-top:22px;border:1px solid rgba(255,255,255,.08);border-radius:14px;" & _
            "padding:16px 18px;background:rgba(255,255,255,.03);}" & vbLf
    s = s & "  .custom.sel{border-color:#6ea8fe;" & _
            "background:linear-gradient(180deg,rgba(110,168,254,.16),rgba(110,168,254,.05));" & _
            "box-shadow:0 0 0 1px rgba(110,168,254,.35);}" & vbLf
    s = s & "  .chead{display:flex;align-items:center;gap:10px;}" & vbLf
    s = s & "  .cname{font-size:15px;font-weight:620;}" & vbLf
    s = s & "  .cbadge{font-size:10.5px;letter-spacing:.08em;color:#6ea8fe;" & _
            "border:1px solid rgba(110,168,254,.4);border-radius:999px;padding:2px 9px;" & _
            "opacity:0;transition:opacity .12s ease;}" & vbLf
    s = s & "  .custom.sel .cbadge{opacity:1;}" & vbLf
    s = s & "  .chint{font-size:11.5px;color:#8ea2c8;margin:6px 0 12px;}" & vbLf
    s = s & "  .crow{display:flex;gap:10px;}" & vbLf
    s = s & "  .crow input{flex:1;min-width:0;font-family:'Consolas','Courier New',monospace;" & _
            "font-size:12.5px;color:#e8eaed;background:rgba(0,0,0,.25);" & _
            "border:1px solid rgba(255,255,255,.12);border-radius:8px;padding:9px 11px;outline:none;}" & vbLf
    s = s & "  .crow input:focus{border-color:#6ea8fe;}" & vbLf
    s = s & "  .crow button{font-size:13px;color:#0e121b;background:#6ea8fe;border:0;" & _
            "border-radius:8px;padding:9px 18px;cursor:pointer;font-weight:620;}" & vbLf
    s = s & "  .crow button:hover{background:#8fbcff;}" & vbLf
    s = s & "  .cmsg{margin-top:10px;font-family:'Consolas','Courier New',monospace;font-size:12px;" & _
            "color:#a9c6ff;word-break:break-all;min-height:16px;}" & vbLf
    s = s & "  .cmsg.err{color:#ff9d9d;}" & vbLf
    s = s & "</style></head><body>" & vbLf
    s = s & "<div class=""wrap"">" & vbLf
    s = s & "  <div class=""eyebrow"">Search Engine</div>" & vbLf
    s = s & "  <h1>Choose a search engine</h1>" & vbLf
    s = s & "  <div class=""lead"">Choose where words typed in the address bar go when they are not a URL. " & _
            "Hover over a card to see the search URL it would open.</div>" & vbLf
    s = s & "  <div class=""grid"" id=""grid""></div>" & vbLf
    s = s & "  <div class=""custom"" id=""custom"">" & vbLf
    s = s & "    <div class=""chead""><span class=""cname"">Custom (not a preset)</span>" & _
            "<span class=""cbadge"">In use</span></div>" & vbLf
    s = s & "    <div class=""chint"">Enter a URL that the search words are added to the end of. " & _
            "Example: https://example.com/search?q=</div>" & vbLf
    s = s & "    <div class=""crow"">" & vbLf
    s = s & "      <input id=""ctpl"" type=""text"" spellcheck=""false"" " & _
            "placeholder=""https://example.com/search?q="">" & vbLf
    s = s & "      <button id=""capply"">Apply</button>" & vbLf
    s = s & "    </div>" & vbLf
    s = s & "    <div class=""cmsg"" id=""cmsg""></div>" & vbLf
    s = s & "  </div>" & vbLf
    s = s & "  <div class=""preview"">" & vbLf
    s = s & "    <div class=""plabel"">Preview</div>" & vbLf
    s = s & "    <div class=""purl"" id=""purl""><span class=""sample"">A preview for the current engine appears here</span></div>" & vbLf
    s = s & "  </div>" & vbLf
    s = s & "</div>" & vbLf
    s = s & "<script>" & vbLf
    s = s & "  var S = (window.chrome && window.chrome.webview && window.chrome.webview.hostObjects" & _
            " && window.chrome.webview.hostObjects.sync) ? window.chrome.webview.hostObjects.sync.Settings : null;" & vbLf
    s = s & "  var SAMPLE = 'Japan weather';" & vbLf
    s = s & "  var current = '';" & vbLf
    s = s & "  var hoverId = null;" & vbLf
    s = s & "  window.__wv2Settings = true;" & vbLf   ' set early: a later script error must not hide it
    s = s & "  function loadState(){" & vbLf
    s = s & "    if(!S){ document.getElementById('grid').textContent='Host object not connected'; return null; }" & vbLf
    s = s & "    try{ current = S.GetEngine(); }catch(e){ current=''; }" & vbLf
    s = s & "    try{ return JSON.parse(S.EngineList()); }catch(e){ return []; }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function hostOf(tpl){ try{ return (tpl.split('/')[2]||tpl); }catch(e){ return tpl; } }" & vbLf
    s = s & "  function markSel(){" & vbLf
    s = s & "    var cs=document.querySelectorAll('.card');" & vbLf
    s = s & "    for(var i=0;i<cs.length;i++){ cs[i].classList.toggle('sel', cs[i].getAttribute('data-id')===current); }" & vbLf
    s = s & "    markCustom();" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function showPreview(id){" & vbLf
    s = s & "    var el=document.getElementById('purl'); if(!S){ return; }" & vbLf
    s = s & "    var u=''; try{ u=S.PreviewUrlFor(id, SAMPLE); }catch(e){ u=''; }" & vbLf
    s = s & "    el.innerHTML = '<span class=""sample"">' + SAMPLE + '</span> &nbsp;&rarr;&nbsp; ' + (u||'(not available)');" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function showCurrentPreview(){" & vbLf
    s = s & "    if(!S){ return; }" & vbLf
    s = s & "    if(current){ showPreview(current); }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function build(list){" & vbLf
    s = s & "    var g=document.getElementById('grid'); g.innerHTML='';" & vbLf
    s = s & "    for(var i=0;i<list.length;i++){ (function(item){" & vbLf
    s = s & "      var c=document.createElement('div'); c.className='card'; c.setAttribute('data-id',item.id);" & vbLf
    s = s & "      c.innerHTML='<span class=""dot""></span>' +" & vbLf
    s = s & "        '<div class=""name"">'+item.label+'</div>' +" & vbLf
    s = s & "        '<div class=""host"">'+hostOf(item.template)+'</div>' +" & vbLf
    s = s & "        '<div class=""badge"">Selected</div>';" & vbLf
    s = s & "      c.onmouseenter=function(){ hoverId=item.id; showPreview(item.id); };" & vbLf
    s = s & "      c.onmouseleave=function(){ hoverId=null; setTimeout(function(){ if(hoverId===null){ showCurrentPreview(); } },0); };" & vbLf
    s = s & "      c.onclick=function(){" & vbLf
    s = s & "        if(!S) return;" & vbLf
    s = s & "        var res=''; try{ res=S.SetEngine(item.id); }catch(e){ res=''; }" & vbLf
    s = s & "        if(res){ current=res; } else { current=item.id; }" & vbLf
    s = s & "        markSel(); showPreview(item.id);" & vbLf
    s = s & "      };" & vbLf
    s = s & "      g.appendChild(c);" & vbLf
    s = s & "    })(list[i]); }" & vbLf
    s = s & "    markSel();" & vbLf
    s = s & "    showCurrentPreview();" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function markCustom(){" & vbLf
    s = s & "    var box=document.getElementById('custom'); if(!box){ return; }" & vbLf
    s = s & "    box.classList.toggle('sel', current==='custom');" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function setMsg(text, isErr){" & vbLf
    s = s & "    var m=document.getElementById('cmsg'); if(!m){ return; }" & vbLf
    s = s & "    m.textContent = text || '';" & vbLf
    s = s & "    m.className = isErr ? 'cmsg err' : 'cmsg';" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function customPreview(){" & vbLf
    s = s & "    var ct=document.getElementById('ctpl'); if(!ct||!S){ return; }" & vbLf
    s = s & "    var v=ct.value;" & vbLf
    s = s & "    if(!v){ setMsg('', false); return; }" & vbLf
    s = s & "    var u=''; try{ u=S.PreviewUrlForTemplate(v, SAMPLE); }catch(e){ u=''; }" & vbLf
    s = s & "    if(u){ setMsg(SAMPLE + '  \u2192  ' + u, false); }" & vbLf
    s = s & "    else { setMsg('Enter a URL that starts with http:// or https://', true); }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function applyCustom(){" & vbLf
    s = s & "    var ct=document.getElementById('ctpl'); if(!ct||!S){ return; }" & vbLf
    s = s & "    var res=''; try{ res=S.SetCustomEngine(ct.value); }catch(e){ res=''; }" & vbLf
    s = s & "    if(!res){ setMsg('Could not apply it. Enter a URL that starts with " & _
            "http:// or https://', true); return; }" & vbLf
    s = s & "    current=res; markSel(); showCurrentPreview();" & vbLf
    s = s & "    if(res==='custom'){ setMsg('Applied (custom)', false); }" & vbLf
    s = s & "    else { setMsg('That URL is the same as a preset (' + res + '), " & _
            "so the preset was selected', false); }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function initCustom(){" & vbLf
    s = s & "    var ct=document.getElementById('ctpl'); if(!ct){ return; }" & vbLf
    s = s & "    if(S){ try{ ct.value = S.GetCustomTemplate(); }catch(e){ } }" & vbLf
    s = s & "    ct.oninput = function(){ customPreview(); };" & vbLf
    s = s & "    ct.onkeydown = function(e){ if(e.key==='Enter'){ applyCustom(); } };" & vbLf
    s = s & "    var btn=document.getElementById('capply');" & vbLf
    s = s & "    if(btn){ btn.onclick=function(){ applyCustom(); }; }" & vbLf
    s = s & "    markCustom();" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function applyFromHost(name){" & vbLf
    s = s & "    if(!name){ return 'ng'; }" & vbLf
    s = s & "    current = name;" & vbLf
    s = s & "    markSel();" & vbLf
    s = s & "    showCurrentPreview();" & vbLf
    s = s & "    return 'ok';" & vbLf
    s = s & "  }" & vbLf
    s = s & "  var list=loadState(); if(list){ build(list); }" & vbLf
    s = s & "  initCustom();" & vbLf
    s = s & "</script>" & vbLf
    s = s & "</body></html>"
    BuildSettingsHtml = s
End Function

'=======================================================
' Property Get: PrewarmAvailable
' Purpose: Whether the spare pane can be handed out now
'
' Returns:
'   Boolean - True when it exists, is not claimed, is ready and has a view
'
' Usage:
'   If m_browser.PrewarmAvailable Then ...
'=======================================================
Public Property Get PrewarmAvailable() As Boolean
    If m_prewarmPane Is Nothing Then Exit Property
    If m_prewarmClaimed Then Exit Property
    If Not m_prewarmPane.IsReady Then Exit Property
    PrewarmAvailable = (m_prewarmPane.ViewPtr <> 0)
End Property

'=======================================================
' Function: ClaimPrewarmViewPtr
' Purpose: Hand out the spare pane's view pointer, at most once
'
' Description:
'   Marks the spare as claimed, so a second new-window request before
'   adoption cannot load another navigation into the same WebView;
'   that request gets 0 and falls back to the legacy mode.
'
' Returns:
'   LongPtr - the ICoreWebView2 pointer for put_NewWindow; 0 when no
'             spare is available
'
' Usage:
'   ' Called by Wv2Pane in NewWindowRequested (NewWindowMode 2)
'=======================================================
Public Function ClaimPrewarmViewPtr() As LongPtr
    If Not PrewarmAvailable Then
        Debug.Print "Wv2Browser.ClaimPrewarmViewPtr: spare tab not available -> " & Debug_PrewarmStatus()
        Exit Function
    End If
    Dim pv As LongPtr
    pv = m_prewarmPane.ViewPtr
    m_prewarmClaimed = True
    ClaimPrewarmViewPtr = pv
    Debug.Print "Wv2Browser.ClaimPrewarmViewPtr: spare tab claimed (ViewPtr=" & pv & ")"
End Function

'=======================================================
' Sub: ReleasePrewarmClaim
' Purpose: Undo a claim, so the spare pane can be used again
'
' Usage:
'   ' Called by Wv2Pane when put_NewWindow fails
'=======================================================
Public Sub ReleasePrewarmClaim()
    If Not m_prewarmClaimed Then Exit Sub
    m_prewarmClaimed = False
    Debug.Print "Wv2Browser.ReleasePrewarmClaim: claim released (the spare tab can be used again)"
End Sub

'=======================================================
' Sub: RequestPrewarmAsync
' Purpose: Schedule the creation of the spare pane PREWARM_DELAY_MS from now
'
' Description:
'   Does nothing while a spare exists, claimed or not: a claimed one
'   is replaced right after adoption. Otherwise sets the pending flag
'   and starts a new one-shot SafeTimer; m_prewarmTimer_TimerCall
'   creates the pane.
'
' Usage:
'   RequestPrewarmAsync   ' from Init, NewWindowMode = 2, Wv2Pane
'
'   Does nothing unless NewWindowMode is 2.
'=======================================================
Public Sub RequestPrewarmAsync()
    ' Only mode 2 (prewarm) hands new windows to a spare pane
    If m_newWindowMode <> 2 Then Exit Sub

    If Not m_prewarmPane Is Nothing Then
        If m_prewarmClaimed Then
            Debug.Print "Wv2Browser.RequestPrewarmAsync: spare tab already claimed (waiting for adoption). " & _
                        "It is replaced right after adoption, so nothing is scheduled here"
        Else
            Debug.Print "Wv2Browser.RequestPrewarmAsync: a usable spare tab already exists, nothing to do"
        End If
        Exit Sub
    End If

    m_prewarmPending = True
    Set m_prewarmTimer = New SafeTimer
    m_prewarmTimer.StartTimer PREWARM_DELAY_MS

    Debug.Print "Wv2Browser.RequestPrewarmAsync: spare tab creation scheduled (in " & _
                PREWARM_DELAY_MS & " ms)"
End Sub

'=======================================================
' Sub: EnsurePrewarmScheduled
' Purpose: Schedule a spare pane if none exists or is scheduled
'
' Description:
'   Run at the end of every AddTab, so a spare skipped during start-up
'   is made in the end. Not while a pane is being created
'   (m_creatingPane > 0): this AddTab is then nested inside the
'   spare's own creation, which will leave one spare when it ends.
'   If that outer creation fails, the spare stays empty until the next
'   AddTab; there is no automatic retry, which would loop every 1.5 s
'   where creation always fails.
'
' Usage:
'   EnsurePrewarmScheduled   ' end of AddTab
'=======================================================
Private Sub EnsurePrewarmScheduled()
    If Not m_prewarmPane Is Nothing Then Exit Sub
    If m_prewarmPending Then Exit Sub

    If m_creatingPane > 0 Then
        Debug.Print "Wv2Browser.EnsurePrewarmScheduled: a spare tab is being created (nested), so " & _
                    "nothing is scheduled (the outer call will leave one)"
        Exit Sub
    End If

    RequestPrewarmAsync
End Sub

'=======================================================
' Sub: m_prewarmTimer_TimerCall
' Purpose: Create the spare pane scheduled by RequestPrewarmAsync
'
' Description:
'   Stops the timer (one shot). If a pane is being created (this ran inside its DoEvents
'   wait) it gives up this time without restarting a timer; the next AddTab schedules it
'   again. An error is logged (LogIt) and ends the call: left unhandled it would stop in
'   a run-time error box, since an error in a TimerCall handler never reaches SafeTimer
'   (measured).
'
' Parameters:
'   wTime - timer tick from SafeTimer, not used. Required.
'   varData - SafeTimer's data, not used. Required.
'
' Usage:
'   ' Called by SafeTimer (TimerCall event)
'=======================================================
Private Sub m_prewarmTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    On Error GoTo Failed
    If Not m_prewarmTimer Is Nothing Then m_prewarmTimer.StartTimer 0

    If Not m_prewarmPending Then Exit Sub

    If m_creatingPane > 0 Then
        m_prewarmPending = False
        Debug.Print "Wv2Browser.TimerCall(prewarm): a pane is being created, skipped this time " & _
                    "(scheduled again when AddTab finishes)"
        Exit Sub
    End If

    m_prewarmPending = False
    CreatePrewarmPaneNow
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_prewarmTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: CreatePrewarmPaneNow
' Purpose: Create the hidden spare pane now
'
' Description:
'   Skipped when a spare exists or the environment is not ready.
'   CreatePaneCore gives it the same bounds as the tabs; it is then
'   hidden and left on about:blank, outside m_tabs, so it is in no
'   tab list or event. On adoption ActivateTab shows it in place.
'
' Usage:
'   CreatePrewarmPaneNow   ' from the prewarm and adopt timers
'=======================================================
Private Sub CreatePrewarmPaneNow()
    If Not m_prewarmPane Is Nothing Then
        Debug.Print "Wv2Browser.Prewarm: a spare tab already exists (creation skipped)"
        Exit Sub
    End If
    If m_state <> Bs_EnvReady Then
        Debug.Print "Wv2Browser.Prewarm: Environment not Ready, not creating one (state=" & m_state & ")"
        Exit Sub
    End If
    ' The mode may have changed since the timer was started
    If m_newWindowMode <> 2 Then Exit Sub

    Debug.Print "Wv2Browser.Prewarm: creating the spare tab"
    Dim pane As Wv2Pane
    Set pane = CreatePaneCore()
    If pane Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Browser.Prewarm: * spare tab creation FAILED * (retried on the next AddTab or mode switch)"
        Exit Sub
    End If

    Dim hr As Long
    hr = pane.Ctrl_PutIsVisible(False)   ' hidden until adopted as a tab
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.Prewarm: Ctrl_PutIsVisible(False) failed hr=&H" & Hex(hr)
    End If

    Set m_prewarmPane = pane
    m_prewarmClaimed = False
    Debug.Print "Wv2Browser.Prewarm: spare tab ready (ViewPtr=" & pane.ViewPtr & _
                ", visible tab count=" & m_tabs.Count & " <- spare not included)"
End Sub

'=======================================================
' Sub: RequestAdoptPrewarmedAsync
' Purpose: Turn the claimed spare pane into a tab once the handler has returned
'
' Description:
'   Stores the URL (for the log) and starts a new one-shot SafeTimer
'   (1 ms); m_adoptTimer_TimerCall adopts the spare and then creates
'   the next one, where waiting is safe.
'
' Parameters:
'   url - the URL the page asked to open. Required.
'
' Usage:
'   ' Called by Wv2Pane right after put_NewWindow
'=======================================================
Public Sub RequestAdoptPrewarmedAsync(ByVal url As String)
    m_adoptPending = True
    m_adoptUrl = url

    Set m_adoptTimer = New SafeTimer
    m_adoptTimer.StartTimer 1

    Debug.Print "Wv2Browser.RequestAdoptPrewarmedAsync: adoption of the spare tab scheduled (" & url & ")"
End Sub

'=======================================================
' Sub: m_adoptTimer_TimerCall
' Purpose: Adopt the spare pane as a tab, then create the next spare
'
' Description:
'   Adoption comes first so the user sees the page at once; creating the next spare
'   waits for a controller and comes after. An error is logged (LogIt) and ends the
'   call: left unhandled it would stop in a run-time error box, since an error in a
'   TimerCall handler never reaches SafeTimer (measured).
'
' Parameters:
'   wTime - timer tick from SafeTimer, not used. Required.
'   varData - SafeTimer's data, not used. Required.
'
' Usage:
'   ' Called by SafeTimer (TimerCall event)
'=======================================================
Private Sub m_adoptTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    On Error GoTo Failed
    If Not m_adoptTimer Is Nothing Then m_adoptTimer.StartTimer 0

    If Not m_adoptPending Then Exit Sub
    m_adoptPending = False

    AdoptPrewarmedNow
    CreatePrewarmPaneNow
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_adoptTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: AdoptPrewarmedNow
' Purpose: Make the spare pane a normal tab
'
' Description:
'   Clears m_prewarmPane first, so the refill that follows does not
'   find a spare, then adds the pane to m_tabs, raises TabAdded and
'   activates it (ActivateTab makes it visible). With no spare it
'   only logs and clears the claim; the navigation already handed to
'   put_NewWindow then has nowhere to show.
'
' Usage:
'   AdoptPrewarmedNow   ' from m_adoptTimer_TimerCall
'=======================================================
Private Sub AdoptPrewarmedNow()
    If m_prewarmPane Is Nothing Then
        Tools_Wv2Log.LogW "Wv2Browser.Adopt: * NO SPARE TAB * (adoption skipped; put_NewWindow was " & _
                    "already called, so the navigation has nowhere to show)"
        m_prewarmClaimed = False
        Exit Sub
    End If

    Dim pane As Wv2Pane
    Set pane = m_prewarmPane
    Set m_prewarmPane = Nothing   ' before m_tabs.Add, so the refill that follows sees no spare
    m_prewarmClaimed = False

    m_tabs.Add pane
    Debug.Print "Wv2Browser.Adopt: spare tab adopted as a tab (tab count now=" & m_tabs.Count & _
                ", requested URL=" & m_adoptUrl & ")"

    RaiseEvent TabAdded(m_tabs.Count)
    ActivateTab m_tabs.Count
End Sub

'=======================================================
' Function: Debug_PrewarmStatus
' Purpose: The spare pane's state as one line, for logs and tests
'
' Returns:
'   String - "no spare (pending=...)" or "spare ViewPtr=... / IsReady=...
'            / Claimed=... / Available=..."
'
' Usage:
'   Debug.Print m_browser.Debug_PrewarmStatus()
'=======================================================
Public Function Debug_PrewarmStatus() As String
    If m_prewarmPane Is Nothing Then
        Debug_PrewarmStatus = "no spare (pending=" & CStr(m_prewarmPending) & ")"
        Exit Function
    End If
    Debug_PrewarmStatus = "spare ViewPtr=" & m_prewarmPane.ViewPtr & _
                          " / IsReady=" & CStr(m_prewarmPane.IsReady) & _
                          " / Claimed=" & CStr(m_prewarmClaimed) & _
                          " / Available=" & CStr(PrewarmAvailable)
End Function

'=======================================================
' Sub: m_newTabTimer_TimerCall
' Purpose: Open a tab for every URL queued by RequestNewTabAsync
'
' Description:
'   Stops the timer (one shot), then takes the queue in order through AddTabWithUrl. The
'   event handler that queued them has returned, so the controller creation completes
'   normally. An error is logged (LogIt) and ends the call: left unhandled it would stop
'   in a run-time error box, since an error in a TimerCall handler never reaches
'   SafeTimer (measured).
'
' Parameters:
'   wTime - timer tick from SafeTimer, not used. Required.
'   varData - SafeTimer's data, not used. Required.
'
' Usage:
'   ' Called by SafeTimer (TimerCall event)
'=======================================================
Private Sub m_newTabTimer_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
    On Error GoTo Failed
    If Not m_newTabTimer Is Nothing Then m_newTabTimer.StartTimer 0

    If m_pendingUrls Is Nothing Then Exit Sub
    Debug.Print "Wv2Browser.TimerCall: processing pending URLs (queue count=" & m_pendingUrls.Count & ")"

    Do While m_pendingUrls.Count > 0
        Dim url As String
        url = m_pendingUrls(1)
        m_pendingUrls.Remove 1

        Dim pane As Wv2Pane
        Set pane = AddTabWithUrl(url)
        If pane Is Nothing Then
            Tools_Wv2Log.LogE "Wv2Browser.m_newTabTimer_TimerCall: RequestNewTab: AddTabWithUrl failed (" & url & ")"
        Else
            Debug.Print "  RequestNewTab: new tab created OK (" & url & ", ViewPtr=" & _
                        pane.ViewPtr & ")"
        End If
    Loop
    Exit Sub
Failed:
    LogIt LOG_ERROR, "m_newTabTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Property Get: QuietOnShutdown
' Purpose: Whether Shutdown sends every pane to about:blank first
'
' Returns:
'   Boolean - default True
'
' Usage:
'   Debug.Print m_browser.QuietOnShutdown
'=======================================================
Public Property Get QuietOnShutdown() As Boolean
    QuietOnShutdown = m_quietOnShutdown
End Property

'=======================================================
' Property Let: QuietOnShutdown
' Purpose: Switch the about:blank step of Shutdown on or off
'
' Description:
'   False brings back the slow release; it is there for measuring.
'   There is no reason to turn it off in normal use.
'
' Parameters:
'   newValue - True to quiet the panes first. Required.
'
' Usage:
'   m_browser.QuietOnShutdown = False
'=======================================================
Public Property Let QuietOnShutdown(ByVal newValue As Boolean)
    m_quietOnShutdown = newValue
    Tools_Wv2Log.LogD "Wv2Browser.QuietOnShutdown = " & newValue
End Property

'=======================================================
' Sub: QuietAllPanes
' Purpose: Send the spare pane and every tab to about:blank before release
'
' Description:
'   Does not wait: the effect is there as soon as the navigation is
'   sent. Failures do not stop it (View_Navigate skips a pane with
'   no view). Logs the count and the time taken.
'
' Usage:
'   If m_quietOnShutdown Then QuietAllPanes   ' start of Shutdown
'=======================================================
Private Sub QuietAllPanes()
    Dim pane As Wv2Pane
    Dim n As Long
    Dim t0 As Single

    t0 = Timer

    If Not m_prewarmPane Is Nothing Then
        m_prewarmPane.View_Navigate "about:blank"
        n = n + 1
    End If

    If Not m_tabs Is Nothing Then
        For Each pane In m_tabs
            If Not pane Is Nothing Then
                pane.View_Navigate "about:blank"
                n = n + 1
            End If
        Next pane
    End If

    Tools_Wv2Log.LogD "Wv2Browser.QuietAllPanes: " & n & " pane(s) sent to about:blank (" & _
                Format$(Timer - t0, "0.00") & " s)"
End Sub

'=======================================================
' Sub: Shutdown
' Purpose: Break the browser <-> pane reference cycle so the browser can be released
'
' Description:
'   Each pane holds a reference back to the browser, so Set ... =
'   Nothing alone frees neither. In order: QuietAllPanes (when
'   QuietOnShutdown), stop and release the new-tab, settings, prewarm
'   and adopt timers, release the settings bridge, clear the spare
'   pane's back reference, close and release it, clear every tab's
'   back reference and close it (ClosePane). Class_Terminate releases
'   the tabs. Safe to call more than once.
'
' Usage:
'   m_browser.Shutdown: Set m_browser = Nothing   ' UserForm_Terminate
'=======================================================
Public Sub Shutdown()
    Tools_Wv2Log.LogD "Wv2Browser.Shutdown: start"

    If m_quietOnShutdown Then QuietAllPanes

    If Not m_newTabTimer Is Nothing Then
        m_newTabTimer.StartTimer 0
        Set m_newTabTimer = Nothing
    End If

    If Not m_settingsTimer Is Nothing Then
        m_settingsTimer.StartTimer 0
        Set m_settingsTimer = Nothing
    End If
    m_settingsPending = False
    Set m_settingsBridge = Nothing

    If Not m_prewarmTimer Is Nothing Then
        m_prewarmTimer.StartTimer 0
        Set m_prewarmTimer = Nothing
    End If
    If Not m_adoptTimer Is Nothing Then
        m_adoptTimer.StartTimer 0
        Set m_adoptTimer = Nothing
    End If
    m_prewarmPending = False
    m_adoptPending = False
    If Not m_prewarmPane Is Nothing Then
        m_prewarmPane.ClearBrowserRef
        ClosePane m_prewarmPane, "spare tab"
        Set m_prewarmPane = Nothing
        m_prewarmClaimed = False
        Tools_Wv2Log.LogD "Wv2Browser.Shutdown: spare (prewarm) tab closed and released"
    End If

    If m_tabs Is Nothing Then Exit Sub
    Dim pane As Wv2Pane
    For Each pane In m_tabs
        If Not pane Is Nothing Then
            pane.ClearBrowserRef
            ClosePane pane, "tab"
        End If
    Next pane
    Tools_Wv2Log.LogD "Wv2Browser.Shutdown: all " & m_tabs.Count & " tabs closed, back references cleared"
End Sub

'=======================================================
' Sub: ClosePane
' Purpose: Close a pane's WebView2 controller during Shutdown
'
' Description:
'   Wv2Pane.Ctrl_Close ends the pane's WebView2 at once and leaves the
'   pane inert, as CloseTab and the bars' Shutdown do. A pane with no
'   controller (never created, or closed already) is left alone, so a
'   second Shutdown changes nothing. A failing Close is logged and the
'   shutdown goes on: Class_Terminate still releases the pane.
'
' Parameters:
'   pane - the pane to close. Required.
'   What - what it is, for the log ("tab", "spare tab"). Required.
'
' Usage:
'   ClosePane pane, "tab"   ' in Shutdown, after ClearBrowserRef
'=======================================================
Private Sub ClosePane(ByVal pane As Wv2Pane, ByVal What As String)
    Dim hr As Long

    If pane.CtrlPtr = 0 Then Exit Sub
    hr = pane.Ctrl_Close()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Browser.Shutdown: Ctrl_Close of a " & What & " failed hr=&H" & Hex(hr) & " (continuing)"
    End If
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Release all panes, then the environment (children before parent)
'
' Description:
'   Releases the spare pane in case Shutdown was not called, removes
'   the tabs from last to first (each Wv2Pane releases its own COM
'   interfaces), then releases the environment, and logs one LogI line
'   with the tab count. A pane still referenced elsewhere (a form's
'   variable) is released, and logs its own line, later.
'
' Usage:
'   ' Runs on Set m_browser = Nothing, after Shutdown
'=======================================================
Private Sub Class_Terminate()
    Dim TabsAtStart As Long

    TabsAtStart = m_tabs.Count
    Tools_Wv2Log.LogD "Wv2Browser.Terminate start (tab count=" & m_tabs.Count & ")"

    If Not m_prewarmPane Is Nothing Then
        m_prewarmPane.ClearBrowserRef
        Set m_prewarmPane = Nothing
        Tools_Wv2Log.LogD "Wv2Browser.Terminate: spare (prewarm) tab released"
    End If

    Dim i As Long
    For i = m_tabs.Count To 1 Step -1
        m_tabs.Remove i
    Next i
    Set m_tabs = Nothing

    Set m_env = Nothing

    m_hwndHost = 0
    m_state = Bs_Created
    Tools_Wv2Log.LogD "Wv2Browser.Terminate done"
    Tools_Wv2Log.LogI "Wv2Browser.Terminate: browser released (" & TabsAtStart & " tab(s))"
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
'   Level    - LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "m_syncTimer_TimerCall", "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
