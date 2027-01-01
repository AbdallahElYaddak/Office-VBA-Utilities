VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2NavBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2NavBar
' Library: VBA-Utilities
' Purpose: Back / forward / reload buttons and address bar for Wv2Browser, in its own WebView2 pane
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.3
' Platforms: Windows (x64 only, through Wv2Pane; Microsoft Edge WebView2 Runtime)
'
' Description:
'   A navigation bar built as a WebView2 pane of its own, the same way as
'   Wv2TabBar: Init writes navbar.html (UTF-8 without a BOM) to a folder
'   the host passes in, maps that folder to the virtual host
'   appassets.navbar and navigates to https://appassets.navbar/navbar.html
'   (mapping before Navigate; the URL must name the file). The folder is
'   meant to be a different one from the tab bar's. The pane is a plain
'   Wv2Pane, not a browser tab, and shares the browser's Wv2Environment.
'   A typical form stacks the tab bar, this bar and the browser's tabs; the
'   form computes the layout and calls Resize.
'
'   Loose coupling: Wv2Browser does not know this class exists. The bar
'   follows the browser's events (WithEvents) and calls its public methods
'   (NavigateActive, GoBackActive, GoForwardActive, ReloadActive and the
'   GetActive* readers).
'
'   VBA -> JS, full sync: the state of the active tab is posted as
'   {"type":"navsync","url":"...","canBack":b,"canForward":b,"hasTab":b}
'   and the page overwrites the address bar and the buttons from it.
'   TabUrlChanged events of tabs other than the active one are ignored, or
'   the address bar would show a background tab's URL. ActiveChanged
'   carries no URL, so the bar then asks the browser. TabClosed is
'   followed too, because closing the last tab raises no ActiveChanged
'   (with no tab the URL is empty and every button disabled). The first
'   sync waits for the page's {"cmd":"ready"}: a message posted before
'   the page listens is lost.
'
'   JS -> VBA: back, forward, reload and navigate call this class through
'   the host object "NavBar" (chrome.webview.hostObjects.sync.NavBar.
'   HostBack() / HostForward() / HostReload() / HostNavigate(url)),
'   attached before Navigate; if it is missing or throws, the page posts
'   the same command as JSON and OnPaneWebMessage passes it to the same
'   Host method. All four only start a navigation and wait for nothing,
'   so a synchronous call is safe. tarboh measured that the sync proxy
'   does not run a zero-argument Public Function when the page merely
'   reads it as a property, only on the actual call, so HostBack etc. take
'   no dummy argument. The typed text is sent as is; Wv2Browser adds the
'   scheme or turns it into a search (NormalizeUrl).
'
'   Address bar editing: the page keeps an "editing" flag (set on input,
'   cleared on blur, Enter and Escape) and does not touch the box - neither
'   value nor disabled - while it is set, so a sync cannot wipe what the
'   user is typing (assigning disabled would blur the box). Escape restores
'   the last URL VBA sent. about:blank is shown as an empty box.
'
'   Shutdown logs its start and end through Tools_Wv2Log.LogD, so the time
'   the release takes can be read from the log.
'
' Usage:
'   Private m_browser As Wv2Browser                  ' in the host form
'   Private m_navBar As Wv2NavBar
'   Set m_navBar = New Wv2NavBar                     ' after m_browser.Init
'   If Not m_navBar.Init(m_browser, hwndHost, navBarFolder) Then ...
'   m_navBar.Resize barRect                          ' from UserForm_Resize
'   m_navBar.Shutdown                                ' from UserForm_Terminate
'
' Module Variables:
'   m_browser - the Wv2Browser whose active tab the bar shows (WithEvents)
'   m_barPane - the bar's own Wv2Pane (not one of the browser's tabs)
'   m_hwndHost - window handle of the host frame the pane sits in
'   m_folderPath - folder navbar.html is written to and served from
'   m_ready - True once Init has finished; SendNavSync sends nothing before
'
' Dependencies:
'   - Wv2Browser: Environment, TabCount, ActiveIndex, NavigateActive,
'     GoBackActive, GoForwardActive, ReloadActive, GetActiveUrl,
'     GetActiveCanGoBack, GetActiveCanGoForward; events TabUrlChanged,
'     ActiveChanged, TabClosed
'   - Wv2Pane: Init, IsReady, IsFailed, LastError, CtrlPtr, ViewPtr,
'     Ctrl_GetCoreWebView2, Ctrl_PutBounds, Ctrl_PutIsVisible, Ctrl_Close,
'     View3_SetVirtualHostNameToFolderMapping, View_AddHostObjectToScript,
'     View_Navigate, View_AddWebMessageReceived, View_PostWebMessageAsString,
'     SetWebMsgSink, ClearWebMsgSink
'   - Wv2Environment: the environment shared with the browser
'   - Tools_Wv2Json: JsonGetStr, JsonEscape, JsonBool
'   - Tools_Wv2Log: LogD, LogE
'   - Tools_Wv2Thunks: WV2_RECT
'   - Reference: none - ADODB.Stream is late-bound (CreateObject)
'   - Host: Any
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
'   v1.3 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.2 - 26-12-22
'       * The wait for the bar's pane sleeps 1 ms on every pass; it kept a
'         CPU core busy.
'   v1.1 - 26-12-03
'       * Logging audit row 29: 16 failure lines (Init steps failed or timed
'         out, Resize, a command that failed or could not be read, writing
'         the HTML) go to Tools_Wv2Log.LogE; they were Debug.Print only
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2NavBar), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * The bar's page: lang="en"; the Japanese font Meiryo dropped.
'       * Uses Tools_Wv2Thunks' Public names as renamed there (Wv2 prefix;
'         see its Change Log).
'   Full wording and older entries: ChangeLogs/Wv2NavBar.txt (VBA-Utilities repo)
'=======================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Private WithEvents m_browser As Wv2Browser
Attribute m_browser.VB_VarHelpID = -1
Private m_barPane    As Wv2Pane
Private m_hwndHost   As LongPtr
Private m_folderPath As String
Private m_ready      As Boolean

Private Const NAVBAR_HOST As String = "appassets.navbar"
Private Const NAVBAR_FILE As String = "navbar.html"

Private Const READY_TIMEOUT As Single = 10#

'=======================================================
' Sub: Class_Initialize
' Purpose: Start with no browser, no pane and the bar not ready
'
' Usage:
'   ' Called by VBA on Set x = New Wv2NavBar
'=======================================================
Private Sub Class_Initialize()
    Set m_browser = Nothing
    Set m_barPane = Nothing
    m_hwndHost = 0
    m_folderPath = ""
    m_ready = False
End Sub

'=======================================================
' Function: Init
' Purpose: Create the navigation bar's pane, load its page and start following the browser
'
' Description:
'   Takes the Environment from the browser (Nothing means the browser's own
'   Init has not run), starts the WithEvents subscription, writes
'   navbar.html to folderPath, creates a Wv2Pane in hwnd and waits up to
'   READY_TIMEOUT seconds for its Controller, gets the CoreWebView2, maps
'   folderPath to https://appassets.navbar/, attaches Me as the host object
'   "NavBar", navigates to navbar.html, then registers Me as the pane's
'   web-message sink and turns web messages on. A failed host-object
'   attach is logged and Init carries on (the page falls back to
'   postMessage); any other failure returns False. The first sync is sent
'   later, when the page reports ready.
'
' Parameters:
'   browser - the Wv2Browser whose active tab the bar shows; its Init must
'             have run. Required.
'   hwnd - window handle of the host frame the bar's pane is created in
'          (the same host as the browser). Required.
'   folderPath - folder to write navbar.html to and serve it from; the host
'                chooses it, a different folder from the tab bar's. Created
'                if missing (one level only: MkDir). Required.
'
' Returns:
'   Boolean - True when the pane is up and the page is loading
'
' Usage:
'   If Not m_navBar.Init(m_browser, hwndHost, navBarFolder) Then Exit Sub
'=======================================================
Public Function Init( _
    ByVal browser As Wv2Browser, _
    ByVal hwnd As LongPtr, _
    ByVal folderPath As String) As Boolean

    If browser Is Nothing Then
        Debug.Print "Wv2NavBar.Init: browser is Nothing"
        Exit Function
    End If

    Dim env As Wv2Environment
    Set env = browser.Environment
    If env Is Nothing Then
        Debug.Print "Wv2NavBar.Init: browser.Environment is Nothing (Browser.Init not done?)"
        Exit Function
    End If

    Set m_browser = browser   ' starts the WithEvents subscription
    m_hwndHost = hwnd
    m_folderPath = folderPath

    If Not WriteNavBarHtml() Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: writing the HTML failed"
        Exit Function
    End If

    Set m_barPane = New Wv2Pane
    m_barPane.Init env, m_hwndHost

    If Not WaitPaneReady(m_barPane) Then
        If m_barPane.IsFailed Then
            Tools_Wv2Log.LogE "Wv2NavBar.Init: Controller creation failed (lastError=&H" & _
                        Hex(m_barPane.LastError) & ")"
        Else
            Tools_Wv2Log.LogE "Wv2NavBar.Init: Controller creation timed out"
        End If
        Exit Function
    End If
    Debug.Print "Wv2NavBar.Init: Controller created OK (pCtrl=" & m_barPane.CtrlPtr & ")"

    Dim hr As Long
    hr = m_barPane.Ctrl_GetCoreWebView2()
    If hr <> 0 Or m_barPane.ViewPtr = 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: getting the View failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2NavBar.Init: View OK (pView=" & m_barPane.ViewPtr & ")"

    hr = m_barPane.View3_SetVirtualHostNameToFolderMapping(NAVBAR_HOST, m_folderPath, 1)   ' 1 = ALLOW
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: folder mapping failed hr=&H" & Hex(hr)
        Exit Function
    End If

    Dim hrHost As Long
    hrHost = m_barPane.View_AddHostObjectToScript("NavBar", Me)
    If hrHost <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: AddHostObjectToScript(NavBar) failed hr=&H" & Hex(hrHost) & " (JS falls back to postMessage)"
    Else
        Debug.Print "Wv2NavBar.Init: NavBar bridge attached OK (back/forward/reload/navigate go through hostObjects first)"
    End If

    Dim url As String
    url = "https://" & NAVBAR_HOST & "/" & NAVBAR_FILE
    hr = m_barPane.View_Navigate(url)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: Navigate failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2NavBar.Init: Navigate OK (" & url & ")"

    m_barPane.SetWebMsgSink Me
    hr = m_barPane.View_AddWebMessageReceived()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Init: View_AddWebMessageReceived failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2NavBar.Init: web messages enabled (waiting for ready)"

    m_ready = True
    Init = True
    Debug.Print "Wv2NavBar.Init: done (nav bar started; first sync after ready)"
End Function

'=======================================================
' Sub: Resize
' Purpose: Place the bar's pane in the given rectangle and keep it visible
'
' Description:
'   The bar never works out its own position: the host form owns the
'   layout and passes the band's rectangle. Does nothing before Init has
'   created the pane.
'
' Parameters:
'   barRect - the bar's rectangle in the host frame (Tools_Wv2Thunks
'             WV2_RECT). Required.
'
' Usage:
'   m_navBar.Resize barRect     ' from UserForm_Resize
'=======================================================
Public Sub Resize(ByRef barRect As WV2_RECT)
    If m_barPane Is Nothing Then Exit Sub
    Dim hr As Long
    hr = m_barPane.Ctrl_PutBounds(barRect)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.Resize: Ctrl_PutBounds failed hr=&H" & Hex(hr)
    End If
    m_barPane.Ctrl_PutIsVisible True
End Sub

'=======================================================
' Sub: Shutdown
' Purpose: Close the bar's pane and stop following the browser
'
' Description:
'   Clears the pane's web-message sink first (the pane holds a reference
'   to this object), closes the Controller, releases the pane, then drops
'   the WithEvents reference. Start and end are logged with LogD.
'
' Usage:
'   m_navBar.Shutdown     ' from UserForm_Terminate
'=======================================================
Public Sub Shutdown()
    Tools_Wv2Log.LogD "Wv2NavBar.Shutdown start"
    If Not m_barPane Is Nothing Then
        m_barPane.ClearWebMsgSink   ' clear the sink first: the pane holds a reference to Me
        m_barPane.Ctrl_Close
        Set m_barPane = Nothing
    End If
    Set m_browser = Nothing   ' ends the WithEvents subscription
    m_ready = False
    Tools_Wv2Log.LogD "Wv2NavBar.Shutdown done"
End Sub

'=======================================================
' Property Get: IsReady
' Purpose: Whether Init finished successfully
'
' Returns:
'   Boolean - True after a successful Init, False again after Shutdown
'
' Usage:
'   If m_navBar.IsReady Then m_navBar.Resize barRect
'=======================================================
Public Property Get IsReady() As Boolean
    IsReady = m_ready
End Property

'=======================================================
' Sub: m_browser_TabUrlChanged
' Purpose: Show the active tab's new URL and back / forward state
'
' Description:
'   Ignores the event unless index is the active tab, so a background tab
'   finishing a load cannot take over the address bar. Otherwise sends
'   the event's own values (no second query to the browser). The browser
'   raises it from both NavigationCompleted and HistoryChanged, so several
'   per navigation is normal and harmless.
'
' Parameters:
'   index - 1-based index of the tab whose URL changed. Required.
'   url - its URL. Required.
'   canGoBack - whether that tab can go back. Required.
'   canGoForward - whether that tab can go forward. Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_TabUrlChanged(ByVal index As Long, ByVal url As String, _
                                    ByVal canGoBack As Boolean, ByVal canGoForward As Boolean)
    If m_browser Is Nothing Then Exit Sub
    If index <> m_browser.ActiveIndex Then
        Debug.Print "Wv2NavBar[EVT] TabUrlChanged(index=" & index & ") -> background tab, ignored " & _
                    "(ActiveIndex=" & m_browser.ActiveIndex & ")"
        Exit Sub
    End If

    Debug.Print "Wv2NavBar[EVT] TabUrlChanged(index=" & index & ", url=" & url & _
                ", back=" & canGoBack & ", fwd=" & canGoForward & ") -> PushNavSyncToJs"

    SendNavSync url, canGoBack, canGoForward
End Sub

'=======================================================
' Sub: m_browser_ActiveChanged
' Purpose: Show the newly active tab's URL and button state
'
' Description:
'   Switching tabs raises no TabUrlChanged for the new tab, so the state
'   is read back from the browser (PushNavSyncToJs).
'
' Parameters:
'   index - 1-based index of the active tab (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_ActiveChanged(ByVal index As Long)
    Debug.Print "Wv2NavBar[EVT] ActiveChanged(index=" & index & ") -> PushNavSyncToJs"
    PushNavSyncToJs
End Sub

'=======================================================
' Sub: m_browser_TabClosed
' Purpose: Refresh the bar when a tab closes, including the last one
'
' Description:
'   Closing the last tab raises no ActiveChanged, so without this the
'   address bar would keep the closed tab's URL. With no tab left the bar
'   shows an empty URL and disables every button. When tabs remain the
'   bar is synced twice (here and in ActiveChanged), which is harmless.
'
' Parameters:
'   index - 1-based index the closed tab had (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_TabClosed(ByVal index As Long)
    Debug.Print "Wv2NavBar[EVT] TabClosed(index=" & index & ") -> PushNavSyncToJs"
    PushNavSyncToJs
End Sub

'=======================================================
' Sub: OnPaneWebMessage
' Purpose: Handle a JSON command the navigation bar page posted
'
' Description:
'   Reads "cmd" with JsonGetStr and acts on it:
'     ready    - the page is listening: send the first sync
'     back     - fallback path: HostBack
'     forward  - fallback path: HostForward
'     reload   - fallback path: HostReload
'     navigate - fallback path: HostNavigate with "url"
'   Anything else is logged and ignored, as is every message once the
'   browser is gone. The empty-URL check lives in HostNavigate, so both
'   paths get it.
'
' Parameters:
'   pane - the pane the message came from (always m_barPane). Required.
'   source - the URL of the page that sent it. Required.
'   msg - the message text, e.g. {"cmd":"navigate","url":"..."}. Required.
'
' Usage:
'   ' Called by Wv2Pane (sink set with SetWebMsgSink) for each web message
'=======================================================
Public Sub OnPaneWebMessage(ByVal pane As Wv2Pane, ByVal source As String, ByVal msg As String)
    Debug.Print "Wv2NavBar.OnPaneWebMessage: msg=" & msg

    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        Exit Sub
    End If

    Dim cmd As String
    cmd = JsonGetStr(msg, "cmd")

    Select Case cmd

        Case "ready"
            Debug.Print "  -> ready received; sending the first navsync."
            PushNavSyncToJs

        Case "back"
            Debug.Print "  -> back [postmsg fallback -> HostBack]"
            HostBack

        Case "forward"
            Debug.Print "  -> forward [postmsg fallback -> HostForward]"
            HostForward

        Case "reload"
            Debug.Print "  -> reload [postmsg fallback -> HostReload]"
            HostReload

        Case "navigate"
            Dim url As String
            url = JsonGetStr(msg, "url")
            Debug.Print "  -> navigate(url=" & url & ") [postmsg fallback -> HostNavigate]"
            HostNavigate url

        Case ""
            Tools_Wv2Log.LogE "Wv2NavBar.OnPaneWebMessage: could not read cmd (msg=" & msg & ")"

        Case Else
            Debug.Print "  -> unknown command: " & cmd

    End Select
End Sub

'=======================================================
' Function: HostBack
' Purpose: Go back in the active tab (called from the page's JS)
'
' Description:
'   Calls m_browser.GoBackActive, which only starts the navigation, so
'   it is safe inside a sync host call. The bar follows through
'   TabUrlChanged once the navigation runs. A False result is logged.
'
' Returns:
'   Boolean - True when the navigation was started; False without a
'             browser or when the tab cannot go back
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.NavBar.HostBack(),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostBack() As Boolean
    Debug.Print "Wv2NavBar.HostBack: (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostBack = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.GoBackActive()
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2NavBar.HostBack: GoBackActive failed / cannot go back"
    End If
    HostBack = ok
End Function

'=======================================================
' Function: HostForward
' Purpose: Go forward in the active tab (called from the page's JS)
'
' Description:
'   Calls m_browser.GoForwardActive, which only starts the navigation.
'   A False result is logged.
'
' Returns:
'   Boolean - True when the navigation was started; False without a
'             browser or when the tab cannot go forward
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.NavBar.HostForward(),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostForward() As Boolean
    Debug.Print "Wv2NavBar.HostForward: (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostForward = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.GoForwardActive()
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2NavBar.HostForward: GoForwardActive failed / cannot go forward"
    End If
    HostForward = ok
End Function

'=======================================================
' Function: HostReload
' Purpose: Reload the active tab (called from the page's JS)
'
' Description:
'   Calls m_browser.ReloadActive, which only starts the reload. A False
'   result is logged.
'
' Returns:
'   Boolean - True when the reload was started; False without a browser
'             or when ReloadActive fails
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.NavBar.HostReload(),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostReload() As Boolean
    Debug.Print "Wv2NavBar.HostReload: (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostReload = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.ReloadActive()
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2NavBar.HostReload: ReloadActive failed"
    End If
    HostReload = ok
End Function

'=======================================================
' Function: HostNavigate
' Purpose: Open what the user typed in the active tab (called from the page's JS)
'
' Description:
'   Ignores an empty or blank url, otherwise calls m_browser.NavigateActive,
'   which normalizes the text (adds a scheme or builds a search URL) and
'   starts the navigation without waiting. Through the host object the
'   string arrives as a BSTR, with no JSON escaping on the way; the url is
'   logged as received. A False result is logged.
'
' Parameters:
'   url - the text from the address bar, as typed. Required.
'
' Returns:
'   Boolean - True when the navigation was started; False without a
'             browser, for an empty url, or with no active tab
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.NavBar.HostNavigate(v),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostNavigate(ByVal url As String) As Boolean
    Debug.Print "Wv2NavBar.HostNavigate: url=" & url & " (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostNavigate = False
        Exit Function
    End If
    If Len(Trim$(url)) = 0 Then
        Debug.Print "    [warning] URL is empty (ignored)"
        HostNavigate = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.NavigateActive(url)
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2NavBar.HostNavigate: NavigateActive failed / ignored (no active tab?)"
    End If
    HostNavigate = ok
End Function

'=======================================================
' Sub: PushNavSyncToJs
' Purpose: Read the active tab's state from the browser and send it to the page
'
' Description:
'   With no tab (TabCount 0 or ActiveIndex < 1) sends an empty URL and
'   both buttons off; otherwise GetActiveUrl, GetActiveCanGoBack and
'   GetActiveCanGoForward. Used on ready, ActiveChanged and TabClosed.
'
' Usage:
'   PushNavSyncToJs
'=======================================================
Private Sub PushNavSyncToJs()
    If m_browser Is Nothing Then Exit Sub

    Dim url As String
    Dim canBack As Boolean
    Dim canFwd As Boolean

    If m_browser.TabCount = 0 Or m_browser.ActiveIndex < 1 Then
        url = ""
        canBack = False
        canFwd = False
    Else
        url = m_browser.GetActiveUrl()
        canBack = m_browser.GetActiveCanGoBack()
        canFwd = m_browser.GetActiveCanGoForward()
    End If

    SendNavSync url, canBack, canFwd
End Sub

'=======================================================
' Sub: SendNavSync
' Purpose: Build the navsync JSON and post it to the page
'
' Description:
'   Posts {"type":"navsync","url":...,"canBack":...,"canForward":...,
'   "hasTab":...}. hasTab (a tab is active) is worked out here; the page
'   uses it to disable Reload and the address bar, which canBack and
'   canForward do not cover. about:blank, which a new Controller shows
'   briefly, is sent as an empty URL. Does nothing before Init has
'   finished or after Shutdown.
'
' Parameters:
'   url - the URL to show. Required.
'   canBack - whether Back is enabled. Required.
'   canFwd - whether Forward is enabled. Required.
'
' Usage:
'   SendNavSync url, canGoBack, canGoForward
'=======================================================
Private Sub SendNavSync(ByVal url As String, ByVal canBack As Boolean, ByVal canFwd As Boolean)
    If m_barPane Is Nothing Then Exit Sub
    If Not m_ready Then Exit Sub

    Dim hasTab As Boolean
    If Not m_browser Is Nothing Then
        hasTab = (m_browser.TabCount > 0 And m_browser.ActiveIndex >= 1)
    End If

    Dim shown As String
    If url = "about:blank" Then
        shown = ""
    Else
        shown = url
    End If

    Dim json As String
    json = "{""type"":""navsync"",""url"":""" & JsonEscape(shown) & """" & _
           ",""canBack"":" & JsonBool(canBack) & _
           ",""canForward"":" & JsonBool(canFwd) & _
           ",""hasTab"":" & JsonBool(hasTab) & "}"

    Dim hr As Long
    hr = m_barPane.View_PostWebMessageAsString(json)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2NavBar.SendNavSync: PostWebMessageAsString failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2NavBar.SendNavSync: sent OK"
        Debug.Print "  json=" & json
    End If
End Sub

'=======================================================
' Function: WaitPaneReady
' Purpose: Wait for a pane's Controller to be created
'
' Description:
'   Loops on DoEvents until the pane is ready, has failed, or
'   READY_TIMEOUT seconds have passed (measured with Timer). Init runs
'   outside any event handler, so waiting is safe there; the same wait
'   inside a WebView2 event handler deadlocks.
'
' Parameters:
'   pane - the pane to wait for. Required.
'
' Returns:
'   Boolean - True when the Controller is ready
'
' Usage:
'   If Not WaitPaneReady(m_barPane) Then ...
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
' Function: WriteNavBarHtml
' Purpose: Write navbar.html to m_folderPath as UTF-8 without a BOM
'
' Description:
'   Creates m_folderPath if it does not exist (MkDir: one level only),
'   writes BuildNavBarHtml's text to an ADODB.Stream as UTF-8, reads it
'   back as binary from byte 3 (dropping the BOM) and saves that over any
'   existing file. Errors are logged and return False.
'
' Returns:
'   Boolean - True when the file was written
'
' Usage:
'   If Not WriteNavBarHtml() Then Exit Function
'=======================================================
Private Function WriteNavBarHtml() As Boolean
    On Error GoTo eh

    If Dir(m_folderPath, vbDirectory) = "" Then
        MkDir m_folderPath
        Debug.Print "Wv2NavBar.WriteNavBarHtml: folder created " & m_folderPath
    End If

    Dim fullPath As String
    fullPath = m_folderPath
    If Right$(fullPath, 1) <> "\" Then fullPath = fullPath & "\"
    fullPath = fullPath & NAVBAR_FILE

    Dim html As String
    html = BuildNavBarHtml()

    Dim bin As Object
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 2   ' adTypeText
    bin.Charset = "UTF-8"
    bin.Open
    bin.WriteText html
    bin.Position = 0
    bin.Type = 1   ' adTypeBinary
    bin.Position = 3   ' skip the UTF-8 BOM (EF BB BF)
    Dim bytes() As Byte
    bytes = bin.Read
    bin.Close

    Dim outStream As Object
    Set outStream = CreateObject("ADODB.Stream")
    outStream.Type = 1   ' adTypeBinary
    outStream.Open
    outStream.Write bytes
    outStream.SaveToFile fullPath, 2   ' 2 = adSaveCreateOverWrite
    outStream.Close

    Debug.Print "Wv2NavBar.WriteNavBarHtml: written OK " & fullPath & " (" & Len(html) & " chars, UTF-8)"
    WriteNavBarHtml = True
    Exit Function
eh:
    Tools_Wv2Log.LogE "Wv2NavBar.WriteNavBarHtml: error " & Err.Number & " " & Err.Description
    WriteNavBarHtml = False
End Function

'=======================================================
' Function: BuildNavBarHtml
' Purpose: Build the navigation bar page: HTML, CSS and JavaScript
'
' Description:
'   Back, Forward and Reload buttons (arrows as HTML entities) and the
'   address box, all disabled until the first navsync. Its script:
'     - navHost(msgObj, callHost) calls the "NavBar" host object and
'       falls back to posting msgObj when it is missing or throws
'     - the buttons call HostBack / HostForward / HostReload through it
'     - Enter sends the box's text to HostNavigate and clears "editing";
'       Escape clears it and puts back lastUrl
'     - applyNavSync sets the buttons always, but the box (value and
'       disabled) only while not editing, and disabled only when it
'       changes, because assigning it blurs the box
'     - "editing" is set on input and cleared on blur, not taken from
'       focus (in WebView2 the box can stay activeElement for good)
'     - after its message listener is registered it posts ready
'
' Returns:
'   String - the complete page
'
' Usage:
'   html = BuildNavBarHtml()
'=======================================================
Private Function BuildNavBarHtml() As String
    Dim s As String
    s = "<!DOCTYPE html>" & vbLf
    s = s & "<html lang=""en""><head><meta charset=""UTF-8"">" & vbLf
    s = s & "<style>" & vbLf
    s = s & "  html,body{margin:0;padding:0;height:100%;box-sizing:border-box;" & _
            "font-family:'Segoe UI',sans-serif;}" & vbLf
    s = s & "  *{box-sizing:border-box;}" & vbLf
    s = s & "  body{display:flex;align-items:center;gap:4px;padding:0 6px;" & _
            "overflow:hidden;background:#fafafa;border-bottom:1px solid #ccc;}" & vbLf
    s = s & "  button{width:30px;height:26px;border:1px solid transparent;" & _
            "border-radius:4px;background:transparent;cursor:pointer;" & _
            "font-size:15px;color:#333;line-height:1;padding:0;flex:none;}" & vbLf
    s = s & "  button:hover:not(:disabled){background:#e6e6e6;}" & vbLf
    s = s & "  button:disabled{color:#bbb;cursor:default;}" & vbLf
    s = s & "  #url{flex:1;height:26px;padding:0 10px;border:1px solid #ccc;" & _
            "border-radius:13px;background:#fff;font-size:13px;color:#222;" & _
            "outline:none;min-width:0;}" & vbLf
    s = s & "  #url:focus{border-color:#0078d4;box-shadow:0 0 0 1px #0078d4;}" & vbLf
    s = s & "  #url:disabled{background:#f0f0f0;color:#999;}" & vbLf
    s = s & "</style></head><body>" & vbLf
    s = s & "  <button id=""back""    title=""Back""    disabled>&#8592;</button>" & vbLf
    s = s & "  <button id=""forward"" title=""Forward"" disabled>&#8594;</button>" & vbLf
    s = s & "  <button id=""reload""  title=""Reload""  disabled>&#10227;</button>" & vbLf
    s = s & "  <input  id=""url"" type=""text"" placeholder=""Enter a URL"" spellcheck=""false"" disabled>" & vbLf
    s = s & "<script>" & vbLf
    s = s & "  var W = window.chrome && window.chrome.webview;" & vbLf
    s = s & "  function postCmd(obj){ if(W){ W.postMessage(JSON.stringify(obj)); } }" & vbLf
    s = s & "  function HO(){ return (W && W.hostObjects && W.hostObjects.sync) ? W.hostObjects.sync : null; }" & vbLf
    s = s & "  function navHost(msgObj, callHost){" & vbLf
    s = s & "    var ho = HO();" & vbLf
    s = s & "    if(ho && ho.NavBar){" & vbLf
    s = s & "      try{ callHost(ho.NavBar); console.log('[host] '+msgObj.cmd); return; }" & vbLf
    s = s & "      catch(e){ console.log('[host-fail->postmsg] '+e); postCmd(msgObj); return; }" & vbLf
    s = s & "    }" & vbLf
    s = s & "    console.log('[postmsg] '+msgObj.cmd); postCmd(msgObj);" & vbLf
    s = s & "  }" & vbLf
    s = s & "  var editing = false;" & vbLf
    s = s & "  var lastUrl = '';" & vbLf
    s = s & "  document.getElementById('back').onclick = function(){ navHost({cmd:'back'}, function(nb){ nb.HostBack(); }); };" & vbLf
    s = s & "  document.getElementById('forward').onclick = function(){ navHost({cmd:'forward'}, function(nb){ nb.HostForward(); }); };" & vbLf
    s = s & "  document.getElementById('reload').onclick = function(){ navHost({cmd:'reload'}, function(nb){ nb.HostReload(); }); };" & vbLf
    s = s & "  document.getElementById('url').onkeydown = function(ev){" & vbLf
    s = s & "    if(ev.key === 'Enter'){" & vbLf
    s = s & "      var v = this.value;" & vbLf
    s = s & "      editing = false;" & vbLf
    s = s & "      if(v && v.length){ navHost({cmd:'navigate', url:v}, function(nb){ nb.HostNavigate(v); }); }" & vbLf
    s = s & "    } else if(ev.key === 'Escape'){" & vbLf
    s = s & "      editing = false;" & vbLf
    s = s & "      this.value = lastUrl;   /* discard the edit -> back to the URL VBA last sent */" & vbLf
    s = s & "      this.blur();" & vbLf
    s = s & "    }" & vbLf
    s = s & "  };" & vbLf
    s = s & "  function applyNavSync(st){" & vbLf
    s = s & "    var u = document.getElementById('url');" & vbLf
    s = s & "    lastUrl = st.url || '';" & vbLf
    s = s & "    var b = document.getElementById('back');" & vbLf
    s = s & "    var f = document.getElementById('forward');" & vbLf
    s = s & "    var r = document.getElementById('reload');" & vbLf
    s = s & "    b.disabled = !st.canBack;" & vbLf
    s = s & "    f.disabled = !st.canForward;" & vbLf
    s = s & "    r.disabled = !st.hasTab;" & vbLf
    s = s & "    if(!editing){" & vbLf
    s = s & "      var want = !st.hasTab;" & vbLf
    s = s & "      if(u.disabled !== want){ u.disabled = want; }" & vbLf
    s = s & "      u.value = st.url || '';" & vbLf
    s = s & "    }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  (function(){" & vbLf
    s = s & "    var u = document.getElementById('url');" & vbLf
    s = s & "    u.addEventListener('input', function(){ editing = true; });" & vbLf
    s = s & "    u.addEventListener('blur',  function(){ editing = false; });" & vbLf
    s = s & "  })();" & vbLf
    s = s & "  if(W){" & vbLf
    s = s & "    W.addEventListener('message', function(ev){" & vbLf
    s = s & "      var data = ev.data;" & vbLf
    s = s & "      if(typeof data === 'string'){ try{ data = JSON.parse(data); }catch(e){ return; } }" & vbLf
    s = s & "      if(data && data.type === 'navsync'){ applyNavSync(data); }" & vbLf
    s = s & "    });" & vbLf
    s = s & "  }" & vbLf
    s = s & "  postCmd({cmd:'ready'});" & vbLf
    s = s & "</script>" & vbLf
    s = s & "</body></html>"
    BuildNavBarHtml = s
End Function
