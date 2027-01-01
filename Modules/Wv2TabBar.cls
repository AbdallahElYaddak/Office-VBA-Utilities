VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2TabBar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2TabBar
' Library: VBA-Utilities
' Purpose: Tab strip for Wv2Browser, drawn in its own WebView2 pane with generated HTML/JS
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.3
' Platforms: Windows (x64 only, through Wv2Pane; Microsoft Edge WebView2 Runtime)
'
' Description:
'   A browser tab strip built as a WebView2 pane of its own. Init writes the
'   strip's HTML/JS (tabbar.html, UTF-8 without a BOM) to a folder the host
'   passes in, maps that folder to the virtual host appassets.tabbar and
'   navigates the pane to https://appassets.tabbar/tabbar.html (the mapping
'   must come before Navigate, and the URL must name the file).
'
'   Loose coupling: Wv2Browser does not know this class exists. The bar
'   subscribes to the browser's events (WithEvents) and calls its public
'   methods; a host that wants no tab strip simply does not create one, and
'   another tab strip can be written the same way. The bar's pane is a plain
'   Wv2Pane created here, not a browser tab (it is never in the browser's tab
'   list), and it shares the browser's Wv2Environment.
'
'   VBA -> JS, full sync: on every TabAdded / TabClosed / ActiveChanged /
'   TabTitleChanged the whole state is posted as
'   {"type":"sync","tabs":[{"title":"..."},...],"active":N} and the page
'   redraws every tab from it. VBA is the source of truth; the page keeps no
'   tab state. Ready handshake: a message posted before the page has
'   registered its listener is lost, so the first sync is sent only when the
'   page posts {"cmd":"ready"}.
'
'   JS -> VBA: activate, close and reorder call this class directly through
'   the host object "TabBar" (chrome.webview.hostObjects.sync.TabBar.
'   HostActivate / HostClose / HostReorder); it is attached before Navigate
'   so the page can use it from its first run. If the host object is missing
'   or the call throws, the page posts the same command as JSON instead and
'   OnPaneWebMessage hands it to the same Host method. These three are safe
'   to run synchronously because the browser calls they make wait for
'   nothing. New tab and Settings always go by postMessage and are deferred
'   by the browser (RequestNewTabAsync / RequestSettingsTabAsync, through
'   SafeTimer): creating a pane waits for its Controller, and waiting for a
'   WebView2 operation inside a WebView2 event handler deadlocks.
'
'   A sync host call blocks the page's JS until VBA returns, so on a tab
'   click the page marks the tab active itself and waits two animation
'   frames before calling HostActivate: the click shows at once and the
'   next sync confirms or corrects it. Closing the last tab is allowed (the
'   page then shows "(no tabs)"). The mouse wheel scrolls the strip
'   sideways; the scroll position survives redraws and the active tab is
'   scrolled into view only when it changes.
'
'   Shutdown logs its start and end through Tools_Wv2Log.LogD, so the time
'   the release takes can be read from the log.
'
' Usage:
'   Private m_browser As Wv2Browser                  ' in the host form
'   Private m_tabBar As Wv2TabBar
'   Set m_tabBar = New Wv2TabBar                     ' after m_browser.Init
'   If Not m_tabBar.Init(m_browser, hwndHost, tabBarFolder) Then ...
'   m_tabBar.Resize barRect                          ' from UserForm_Resize
'   m_tabBar.Shutdown                                ' before m_browser.Shutdown
'
' Module Variables:
'   m_browser - the Wv2Browser whose events the bar follows (WithEvents)
'   m_barPane - the bar's own Wv2Pane (not one of the browser's tabs)
'   m_hwndHost - window handle of the host frame the pane sits in
'   m_folderPath - folder tabbar.html is written to and served from
'   m_ready - True once Init has finished; PushSyncToJs sends nothing before
'   HOME_URL - the page the + (new tab) button opens
'
' Dependencies:
'   - Wv2Browser: Environment, TabCount, PaneAt, ActiveIndex, ActivateTab,
'     CloseTab, MoveTab, RequestNewTabAsync, RequestSettingsTabAsync; events
'     TabAdded, TabClosed, ActiveChanged, TabTitleChanged
'   - Wv2Pane: Init, IsReady, IsFailed, LastError, CtrlPtr, ViewPtr,
'     Ctrl_GetCoreWebView2, Ctrl_PutBounds, Ctrl_PutIsVisible, Ctrl_Close,
'     View3_SetVirtualHostNameToFolderMapping, View_AddHostObjectToScript,
'     View_Navigate, View_AddWebMessageReceived, View_PostWebMessageAsString,
'     SetWebMsgSink, ClearWebMsgSink, DocumentTitle
'   - Wv2Environment: the environment shared with the browser
'   - Tools_Wv2Json: JsonGetStr, JsonGetNum, JsonEscape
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
'       * Logging audit row 29: 15 failure lines (Init steps failed or timed
'         out, Resize, a command that failed or could not be read, writing
'         the HTML) go to Tools_Wv2Log.LogE; they were Debug.Print only
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2TabBar), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * The bar's page: lang="en"; the Japanese font Meiryo dropped.
'       * Uses Tools_Wv2Thunks' Public names as renamed there (Wv2 prefix;
'         see its Change Log).
'   Full wording and older entries: ChangeLogs/Wv2TabBar.txt (VBA-Utilities repo)
'=======================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Private WithEvents m_browser As Wv2Browser
Attribute m_browser.VB_VarHelpID = -1
Private m_barPane   As Wv2Pane
Private m_hwndHost  As LongPtr
Private m_folderPath As String
Private m_ready     As Boolean

Private Const TABBAR_HOST As String = "appassets.tabbar"
Private Const TABBAR_FILE As String = "tabbar.html"

Private Const HOME_URL As String = "https://www.bing.com"   ' opened by the + (new tab) button

Private Const READY_TIMEOUT As Single = 10#

'=======================================================
' Sub: Class_Initialize
' Purpose: Start with no browser, no pane and the bar not ready
'
' Usage:
'   ' Called by VBA on Set x = New Wv2TabBar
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
' Purpose: Create the tab strip's pane, load its page and start following the browser
'
' Description:
'   Takes the Environment from the browser (Nothing means the browser's own
'   Init has not run), starts the WithEvents subscription, writes
'   tabbar.html to folderPath, creates a Wv2Pane in hwnd and waits up to
'   READY_TIMEOUT seconds for its Controller, gets the CoreWebView2, maps
'   folderPath to https://appassets.tabbar/, attaches Me as the host object
'   "TabBar", navigates to tabbar.html, then registers Me as the pane's
'   web-message sink and turns web messages on. A failed host-object
'   attach is logged and Init carries on (the page falls back to
'   postMessage); any other failure returns False. The first tab sync is
'   sent later, when the page reports ready.
'
' Parameters:
'   browser - the Wv2Browser whose tabs the bar shows; its Init must have
'             run. Required.
'   hwnd - window handle of the host frame the bar's pane is created in.
'          Required.
'   folderPath - folder to write tabbar.html to and serve it from; the host
'                chooses it. Created if missing (one level only: MkDir).
'                Required.
'
' Returns:
'   Boolean - True when the pane is up and the page is loading
'
' Usage:
'   If Not m_tabBar.Init(m_browser, hwndHost, tabBarFolder) Then Exit Sub
'=======================================================
Public Function Init( _
    ByVal browser As Wv2Browser, _
    ByVal hwnd As LongPtr, _
    ByVal folderPath As String) As Boolean

    If browser Is Nothing Then
        Debug.Print "Wv2TabBar.Init: browser is Nothing"
        Exit Function
    End If

    Dim env As Wv2Environment
    Set env = browser.Environment
    If env Is Nothing Then
        Debug.Print "Wv2TabBar.Init: browser.Environment is Nothing (Browser.Init not done?)"
        Exit Function
    End If

    Set m_browser = browser   ' starts the WithEvents subscription
    m_hwndHost = hwnd
    m_folderPath = folderPath

    If Not WriteTabBarHtml() Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: writing the HTML failed"
        Exit Function
    End If

    Set m_barPane = New Wv2Pane
    m_barPane.Init env, m_hwndHost

    If Not WaitPaneReady(m_barPane) Then
        If m_barPane.IsFailed Then
            Tools_Wv2Log.LogE "Wv2TabBar.Init: Controller creation failed (lastError=&H" & _
                        Hex(m_barPane.LastError) & ")"
        Else
            Tools_Wv2Log.LogE "Wv2TabBar.Init: Controller creation timed out"
        End If
        Exit Function
    End If
    Debug.Print "Wv2TabBar.Init: Controller created OK (pCtrl=" & m_barPane.CtrlPtr & ")"

    Dim hr As Long
    hr = m_barPane.Ctrl_GetCoreWebView2()
    If hr <> 0 Or m_barPane.ViewPtr = 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: getting the View failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2TabBar.Init: View OK (pView=" & m_barPane.ViewPtr & ")"

    hr = m_barPane.View3_SetVirtualHostNameToFolderMapping(TABBAR_HOST, m_folderPath, 1)   ' 1 = ALLOW
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: folder mapping failed hr=&H" & Hex(hr)
        Exit Function
    End If

    Dim hrHost As Long
    hrHost = m_barPane.View_AddHostObjectToScript("TabBar", Me)
    If hrHost <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: AddHostObjectToScript(TabBar) failed hr=&H" & Hex(hrHost) & " (JS falls back to postMessage)"
    Else
        Debug.Print "Wv2TabBar.Init: TabBar bridge attached OK (activate goes through hostObjects first)"
    End If

    Dim url As String
    url = "https://" & TABBAR_HOST & "/" & TABBAR_FILE
    hr = m_barPane.View_Navigate(url)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: Navigate failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2TabBar.Init: Navigate OK (" & url & ")"

    m_barPane.SetWebMsgSink Me
    hr = m_barPane.View_AddWebMessageReceived()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Init: View_AddWebMessageReceived failed hr=&H" & Hex(hr)
        Exit Function
    End If
    Debug.Print "Wv2TabBar.Init: web messages enabled (waiting for ready)"

    m_ready = True
    Init = True
    Debug.Print "Wv2TabBar.Init: done (tab bar started; first sync after ready)"
End Function

'=======================================================
' Sub: Resize
' Purpose: Place the bar's pane in the given rectangle and keep it visible
'
' Description:
'   The host form works out the layout; the bar only applies the
'   rectangle it is given. Does nothing before Init has created the pane.
'
' Parameters:
'   barRect - the strip's rectangle in the host frame (Tools_Wv2Thunks
'             WV2_RECT). Required.
'
' Usage:
'   m_tabBar.Resize barRect     ' from UserForm_Resize
'=======================================================
Public Sub Resize(ByRef barRect As WV2_RECT)
    If m_barPane Is Nothing Then Exit Sub
    Dim hr As Long
    hr = m_barPane.Ctrl_PutBounds(barRect)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.Resize: Ctrl_PutBounds failed hr=&H" & Hex(hr)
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
'   the WithEvents reference. The browser does not reference the bar, so
'   there is no cycle with it. Start and end are logged with LogD.
'
' Usage:
'   m_tabBar.Shutdown     ' from UserForm_Terminate, before m_browser.Shutdown
'=======================================================
Public Sub Shutdown()
    Tools_Wv2Log.LogD "Wv2TabBar.Shutdown start"
    If Not m_barPane Is Nothing Then
        m_barPane.ClearWebMsgSink   ' clear the sink first: the pane holds a reference to Me
        m_barPane.Ctrl_Close
        Set m_barPane = Nothing
    End If
    Set m_browser = Nothing   ' ends the WithEvents subscription
    m_ready = False
    Tools_Wv2Log.LogD "Wv2TabBar.Shutdown done"
End Sub

'=======================================================
' Property Get: IsReady
' Purpose: Whether Init finished successfully
'
' Returns:
'   Boolean - True after a successful Init, False again after Shutdown
'
' Usage:
'   If m_tabBar.IsReady Then m_tabBar.Resize barRect
'=======================================================
Public Property Get IsReady() As Boolean
    IsReady = m_ready
End Property

'=======================================================
' Sub: m_browser_TabAdded
' Purpose: Redraw the strip when a tab is added
'
' Parameters:
'   index - 1-based index of the new tab (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_TabAdded(ByVal index As Long)
    Debug.Print "Wv2TabBar[EVT] TabAdded(index=" & index & ") -> PushSyncToJs"
    PushSyncToJs
End Sub

'=======================================================
' Sub: m_browser_TabClosed
' Purpose: Redraw the strip when a tab is closed
'
' Parameters:
'   index - 1-based index the closed tab had (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_TabClosed(ByVal index As Long)
    Debug.Print "Wv2TabBar[EVT] TabClosed(index=" & index & ") -> PushSyncToJs"
    PushSyncToJs
End Sub

'=======================================================
' Sub: m_browser_ActiveChanged
' Purpose: Redraw the strip when another tab becomes active or tabs move
'
' Parameters:
'   index - 1-based index of the active tab (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_ActiveChanged(ByVal index As Long)
    Debug.Print "Wv2TabBar[EVT] ActiveChanged(index=" & index & ") -> PushSyncToJs"
    PushSyncToJs
End Sub

'=======================================================
' Sub: m_browser_TabTitleChanged
' Purpose: Redraw the strip when a tab's page title changes
'
' Description:
'   Sends the whole state, like the other handlers; the titles are read
'   back from the panes, not taken from the event.
'
' Parameters:
'   index - 1-based index of the tab (logged only). Required.
'   title - the new title (logged only). Required.
'
' Usage:
'   ' Raised by Wv2Browser (WithEvents)
'=======================================================
Private Sub m_browser_TabTitleChanged(ByVal index As Long, ByVal title As String)
    Debug.Print "Wv2TabBar[EVT] TabTitleChanged(index=" & index & ", title=" & title & ") -> PushSyncToJs"
    PushSyncToJs
End Sub

'=======================================================
' Sub: OnPaneWebMessage
' Purpose: Handle a JSON command the tab strip page posted
'
' Description:
'   Reads "cmd" with JsonGetStr and acts on it:
'     ready    - the page is listening: send the first full sync
'     activate - fallback path: HostActivate with "index"
'     close    - fallback path: HostClose with "index"
'     reorder  - fallback path: HostReorder with "from" and "to"
'     newtab   - m_browser.RequestNewTabAsync HOME_URL (deferred)
'     settings - m_browser.RequestSettingsTabAsync (deferred)
'   newtab and settings must not open the tab here: creating a pane waits
'   for its Controller, which deadlocks inside this WebView2 event; the
'   Async calls queue the work on a one-shot SafeTimer and return at once.
'   Anything else is logged and ignored, as is every message once the
'   browser is gone.
'
' Parameters:
'   pane - the pane the message came from (always m_barPane). Required.
'   source - the URL of the page that sent it. Required.
'   msg - the message text, e.g. {"cmd":"close","index":2}. Required.
'
' Usage:
'   ' Called by Wv2Pane (sink set with SetWebMsgSink) for each web message
'=======================================================
Public Sub OnPaneWebMessage(ByVal pane As Wv2Pane, ByVal source As String, ByVal msg As String)
    Debug.Print "Wv2TabBar.OnPaneWebMessage: msg=" & msg

    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        Exit Sub
    End If

    Dim cmd As String
    cmd = JsonGetStr(msg, "cmd")

    Dim idx As Long

    Select Case cmd

        Case "ready"
            Debug.Print "  -> ready received; sending the first sync."
            PushSyncToJs

        Case "activate"
            idx = JsonGetNum(msg, "index")
            Debug.Print "  -> activate(index=" & idx & ") [postmsg fallback -> HostActivate]"
            HostActivate idx

        Case "close"
            idx = JsonGetNum(msg, "index")
            Debug.Print "  -> close(index=" & idx & ") [postmsg fallback -> HostClose]"
            HostClose idx

        Case "newtab"
            Debug.Print "  -> newtab (through RequestNewTabAsync, " & HOME_URL & ")"
            m_browser.RequestNewTabAsync HOME_URL

        Case "settings"
            Debug.Print "  -> settings (through RequestSettingsTabAsync)"
            m_browser.RequestSettingsTabAsync

        Case "reorder"
            Dim fromIdx As Long, toIdx As Long
            fromIdx = JsonGetNum(msg, "from")
            toIdx = JsonGetNum(msg, "to")
            Debug.Print "  -> reorder(from=" & fromIdx & ", to=" & toIdx & ") [postmsg fallback -> HostReorder]"
            HostReorder fromIdx, toIdx

        Case ""
            Tools_Wv2Log.LogE "Wv2TabBar.OnPaneWebMessage: could not read cmd (msg=" & msg & ")"

        Case Else
            Debug.Print "  -> unknown command: " & cmd

    End Select
End Sub

'=======================================================
' Function: HostActivate
' Purpose: Make a tab the active one (called from the page's JS)
'
' Description:
'   Calls m_browser.ActivateTab synchronously; ActivateTab only changes
'   visibility and waits for nothing, so this is safe inside a sync host
'   call. On success the browser raises ActiveChanged and the strip is
'   redrawn. A failure is logged.
'
' Parameters:
'   index - 1-based tab index (the page's data-index). Required.
'
' Returns:
'   Boolean - True when the tab was activated; False without a browser or
'             when ActivateTab fails
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.TabBar.HostActivate(n),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostActivate(ByVal index As Long) As Boolean
    Debug.Print "Wv2TabBar.HostActivate: index=" & index & " (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostActivate = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.ActivateTab(index)
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2TabBar.HostActivate: ActivateTab failed (index=" & index & ")"
    End If
    HostActivate = ok
End Function

'=======================================================
' Function: HostClose
' Purpose: Close a tab (called from the page's JS)
'
' Description:
'   Calls m_browser.CloseTab synchronously; CloseTab waits for nothing.
'   The last tab may be closed too. The browser picks the new active tab
'   and raises TabClosed / ActiveChanged, which redraw the strip. A
'   failure is logged.
'
' Parameters:
'   index - 1-based tab index. Required.
'
' Returns:
'   Boolean - True when the tab was closed; False without a browser or
'             when CloseTab fails
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.TabBar.HostClose(n),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostClose(ByVal index As Long) As Boolean
    Debug.Print "Wv2TabBar.HostClose: index=" & index & " (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostClose = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.CloseTab(index)
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2TabBar.HostClose: CloseTab failed (index=" & index & ")"
    End If
    HostClose = ok
End Function

'=======================================================
' Function: HostReorder
' Purpose: Move a tab to another position (called from the page's JS after a drag)
'
' Description:
'   Calls m_browser.MoveTab synchronously; MoveTab only rearranges the
'   tab list and visibility and waits for nothing. On success the browser
'   raises ActiveChanged and the strip is redrawn in the new order. The
'   page computes toIdx as the tab's position after the move. The
'   parameters are not named From/To because "From" is reported to clash
'   in some VBA hosts; the page passes them by position.
'
' Parameters:
'   fromIdx - 1-based index of the tab being moved. Required.
'   toIdx - 1-based index it should have after the move. Required.
'
' Returns:
'   Boolean - True when the tab was moved; False without a browser or
'             when MoveTab fails
'
' Usage:
'   ' Called by the page: chrome.webview.hostObjects.sync.TabBar.HostReorder(f, t),
'   ' or by OnPaneWebMessage for the postMessage fallback
'=======================================================
Public Function HostReorder(ByVal fromIdx As Long, ByVal toIdx As Long) As Boolean
    Debug.Print "Wv2TabBar.HostReorder: from=" & fromIdx & " to=" & toIdx & " (via host)"
    If m_browser Is Nothing Then
        Debug.Print "  -> m_browser is Nothing; ignored"
        HostReorder = False
        Exit Function
    End If
    Dim ok As Boolean
    ok = m_browser.MoveTab(fromIdx, toIdx)
    If Not ok Then
        Tools_Wv2Log.LogE "Wv2TabBar.HostReorder: MoveTab failed (from=" & fromIdx & ", to=" & toIdx & ")"
    End If
    HostReorder = ok
End Function

'=======================================================
' Sub: PushSyncToJs
' Purpose: Post the whole tab state to the strip page
'
' Description:
'   Builds {"type":"sync","tabs":[{"title":"..."},...],"active":N} from
'   m_browser.TabCount, each PaneAt(i).DocumentTitle (escaped with
'   JsonEscape) and ActiveIndex (1-based, 0 = none), and posts it with
'   View_PostWebMessageAsString. An empty title is sent as "" and the
'   page shows "(loading)". Does nothing before Init has finished or
'   after Shutdown.
'
' Usage:
'   PushSyncToJs
'=======================================================
Private Sub PushSyncToJs()
    If m_barPane Is Nothing Then Exit Sub
    If m_browser Is Nothing Then Exit Sub
    If Not m_ready Then Exit Sub

    Dim n As Long
    n = m_browser.TabCount

    Dim json As String
    json = "{""type"":""sync"",""tabs"":["

    Dim i As Long
    Dim pane As Wv2Pane
    Dim title As String
    For i = 1 To n
        Set pane = m_browser.PaneAt(i)
        If pane Is Nothing Then
            title = ""
        Else
            title = pane.DocumentTitle
        End If
        If i > 1 Then json = json & ","
        json = json & "{""title"":""" & JsonEscape(title) & """}"
    Next i

    json = json & "],""active"":" & m_browser.ActiveIndex & "}"

    Dim hr As Long
    hr = m_barPane.View_PostWebMessageAsString(json)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2TabBar.PushSyncToJs: PostWebMessageAsString failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2TabBar.PushSyncToJs: sent OK (" & n & " tabs, active=" & _
                    m_browser.ActiveIndex & ")"
        Debug.Print "  json=" & json
    End If
End Sub

'=======================================================
' Function: WaitPaneReady
' Purpose: Wait for a pane's Controller to be created
'
' Description:
'   Loops on DoEvents until the pane is ready, has failed, or
'   READY_TIMEOUT seconds have passed (measured with Timer). Only safe
'   outside WebView2 event handlers; Init is.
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
' Function: WriteTabBarHtml
' Purpose: Write tabbar.html to m_folderPath as UTF-8 without a BOM
'
' Description:
'   Creates m_folderPath if it does not exist (MkDir: one level only),
'   writes BuildTabBarHtml's text to an ADODB.Stream as UTF-8, reads it
'   back as binary from byte 3 (dropping the BOM) and saves that over any
'   existing file. ADODB.Stream is used because Print # would write in
'   the system code page. Errors are logged and return False.
'
' Returns:
'   Boolean - True when the file was written
'
' Usage:
'   If Not WriteTabBarHtml() Then Exit Function
'=======================================================
Private Function WriteTabBarHtml() As Boolean
    On Error GoTo eh

    If Dir(m_folderPath, vbDirectory) = "" Then
        MkDir m_folderPath
        Debug.Print "Wv2TabBar.WriteTabBarHtml: folder created " & m_folderPath
    End If

    Dim fullPath As String
    fullPath = m_folderPath
    If Right$(fullPath, 1) <> "\" Then fullPath = fullPath & "\"
    fullPath = fullPath & TABBAR_FILE

    Dim html As String
    html = BuildTabBarHtml()

    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2   ' adTypeText
    st.Charset = "UTF-8"
    st.Open
    st.WriteText html

    Dim bin As Object
    Set bin = CreateObject("ADODB.Stream")
    bin.Type = 2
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

    st.Close

    Debug.Print "Wv2TabBar.WriteTabBarHtml: written OK " & fullPath & " (" & Len(html) & " chars, UTF-8)"
    WriteTabBarHtml = True
    Exit Function
eh:
    Tools_Wv2Log.LogE "Wv2TabBar.WriteTabBarHtml: error " & Err.Number & " " & Err.Description
    WriteTabBarHtml = False
End Function

'=======================================================
' Function: BuildTabBarHtml
' Purpose: Build the tab strip page: HTML, CSS and JavaScript
'
' Description:
'   The page has a scrolling #tabs row, a + (new tab) button and a
'   settings button pushed to the right. Its script:
'     - render(state) rebuilds every tab from a sync message, keeping the
'       scroll position and scrolling the active tab into view only when
'       it changed; no tabs shows "(no tabs)", an empty title "(loading)"
'     - a tab click marks the tab active at once, then after two animation
'       frames calls HostActivate (host object first, postMessage if that
'       is missing or throws); the x button does the same with HostClose
'     - drag and drop computes the new 1-based position and calls
'       HostReorder the same way; the DOM is not moved, the next sync
'       redraws it
'     - the mouse wheel scrolls the row sideways
'     - + and the settings button post newtab / settings
'     - after its message listener is registered it posts ready
'   The close button is hidden (visibility, so the tab width does not
'   change) except on the active or hovered tab. Text is plain ASCII: the
'   x glyph is a \u00d7 escape and the gear an HTML entity.
'
' Returns:
'   String - the complete page
'
' Usage:
'   html = BuildTabBarHtml()
'=======================================================
Private Function BuildTabBarHtml() As String
    Dim s As String
    s = "<!DOCTYPE html>" & vbLf
    s = s & "<html lang=""en""><head><meta charset=""UTF-8"">" & vbLf
    s = s & "<style>" & vbLf
    s = s & "  html,body{margin:0;padding:0;height:100%;box-sizing:border-box;" & _
            "font-family:'Segoe UI',sans-serif;}" & vbLf
    s = s & "  *{box-sizing:border-box;}" & vbLf
    s = s & "  body{display:flex;align-items:stretch;overflow:hidden;" & _
            "background:#f3f3f3;border-bottom:1px solid #ccc;}" & vbLf
    s = s & "  #tabs{display:flex;align-items:stretch;height:100%;overflow-x:auto;}" & vbLf
    s = s & "  #tabs::-webkit-scrollbar{display:none;}" & vbLf
    s = s & "  .tab{display:flex;align-items:center;max-width:200px;min-width:80px;" & _
            "height:100%;padding:0 6px 0 12px;border-right:1px solid #ccc;" & _
            "background:#e7e7e7;cursor:pointer;font-size:13px;color:#333;" & _
            "white-space:nowrap;transition:background-color .12s;}" & vbLf
    s = s & "  .tab.active{background:#fff;color:#000;font-weight:600;}" & vbLf
    s = s & "  .tab:not(.active):hover{background:#efefef;}" & vbLf
    s = s & "  .tab .title{overflow:hidden;text-overflow:ellipsis;flex:1;}" & vbLf
    s = s & "  .tab .close{margin-left:6px;width:18px;height:18px;line-height:18px;" & _
            "text-align:center;border-radius:3px;color:#888;visibility:hidden;}" & vbLf
    s = s & "  .tab.active .close,.tab:hover .close{visibility:visible;}" & vbLf
    s = s & "  .tab .close:hover{background:#ccc;color:#000;}" & vbLf
    s = s & "  .tab.dragging{opacity:0.45;}" & vbLf
    s = s & "  .tab.dragover{box-shadow:inset 3px 0 0 #4a90e2;}" & vbLf
    s = s & "  .tab.dragover-after{box-shadow:inset -3px 0 0 #4a90e2;}" & vbLf
    s = s & "  #newtab{display:flex;align-items:center;justify-content:center;" & _
            "width:32px;height:100%;cursor:pointer;font-size:18px;color:#555;}" & vbLf
    s = s & "  #newtab:hover{background:#e0e0e0;}" & vbLf
    s = s & "  #settings{display:flex;align-items:center;justify-content:center;" & _
            "width:34px;height:100%;cursor:pointer;font-size:16px;color:#666;margin-left:auto;}" & vbLf
    s = s & "  #settings:hover{background:#e0e0e0;color:#333;}" & vbLf
    s = s & "  #empty{padding:0 12px;display:flex;align-items:center;color:#999;font-size:13px;}" & vbLf
    s = s & "</style></head><body>" & vbLf
    s = s & "  <div id=""tabs""></div>" & vbLf
    s = s & "  <div id=""newtab"" title=""New tab"">+</div>" & vbLf
    s = s & "  <div id=""settings"" title=""Settings"">&#9881;</div>" & vbLf
    s = s & "<script>" & vbLf
    s = s & "  var W = window.chrome && window.chrome.webview;" & vbLf
    s = s & "  function postCmd(obj){ if(W){ W.postMessage(JSON.stringify(obj)); } }" & vbLf
    s = s & "  function HO(){ return (W && W.hostObjects && W.hostObjects.sync) ? W.hostObjects.sync : null; }" & vbLf
    s = s & "  function markActive(el){" & vbLf
    s = s & "    var xs = document.querySelectorAll('.tab.active');" & vbLf
    s = s & "    for(var k=0;k<xs.length;k++){ xs[k].classList.remove('active'); }" & vbLf
    s = s & "    if(el){ el.classList.add('active'); }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function afterPaint(fn){" & vbLf
    s = s & "    if(window.requestAnimationFrame){" & vbLf
    s = s & "      requestAnimationFrame(function(){ requestAnimationFrame(fn); });" & vbLf
    s = s & "    } else {" & vbLf
    s = s & "      setTimeout(fn, 0);" & vbLf
    s = s & "    }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function sendActivate(n){" & vbLf
    s = s & "    var ho = HO();" & vbLf
    s = s & "    if(ho && ho.TabBar){" & vbLf
    s = s & "      try{ ho.TabBar.HostActivate(n); console.log('[host] activate '+n); }" & vbLf
    s = s & "      catch(e){ console.log('[host-fail->postmsg] '+e); postCmd({cmd:'activate', index:n}); }" & vbLf
    s = s & "    } else {" & vbLf
    s = s & "      console.log('[postmsg] activate '+n); postCmd({cmd:'activate', index:n});" & vbLf
    s = s & "    }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  var lastActive = -1;" & vbLf
    s = s & "  var dragSrc = null;" & vbLf
    s = s & "  function clearMarks(){" & vbLf
    s = s & "    var xs = document.querySelectorAll('.dragover, .dragover-after');" & vbLf
    s = s & "    for(var k=0;k<xs.length;k++){ xs[k].classList.remove('dragover'); xs[k].classList.remove('dragover-after'); }" & vbLf
    s = s & "  }" & vbLf
    s = s & "  function render(state){" & vbLf
    s = s & "    var tabsEl = document.getElementById('tabs');" & vbLf
    s = s & "    var keepLeft = tabsEl.scrollLeft;" & vbLf
    s = s & "    tabsEl.innerHTML = '';" & vbLf
    s = s & "    var list = (state && state.tabs) ? state.tabs : [];" & vbLf
    s = s & "    var active = (state && state.active) ? state.active : 0;" & vbLf
    s = s & "    if(list.length === 0){" & vbLf
    s = s & "      var e = document.createElement('div');" & vbLf
    s = s & "      e.id = 'empty'; e.textContent = '(no tabs)';" & vbLf
    s = s & "      tabsEl.appendChild(e); return;" & vbLf
    s = s & "    }" & vbLf
    s = s & "    for(var i=0; i<list.length; i++){" & vbLf
    s = s & "      var idx = i + 1;" & vbLf   ' 1-based
    s = s & "      var t = list[i] || {};" & vbLf
    s = s & "      var title = (t.title && t.title.length) ? t.title : '(loading)';" & vbLf
    s = s & "      var tab = document.createElement('div');" & vbLf
    s = s & "      tab.className = 'tab' + (idx === active ? ' active' : '');" & vbLf
    s = s & "      tab.setAttribute('data-index', idx);" & vbLf
    s = s & "      tab.draggable = true;" & vbLf
    s = s & "      var ti = document.createElement('span');" & vbLf
    s = s & "      ti.className = 'title'; ti.textContent = title; ti.title = title;" & vbLf
    s = s & "      var cl = document.createElement('span');" & vbLf
    s = s & "      cl.className = 'close'; cl.textContent = '\u00d7';" & vbLf
    s = s & "      tab.onclick = function(ev){" & vbLf
    s = s & "        if(ev.target && ev.target.className === 'close') return;" & vbLf
    s = s & "        var n = parseInt(this.getAttribute('data-index'), 10);" & vbLf
    s = s & "        markActive(this);" & vbLf
    s = s & "        afterPaint(function(){ sendActivate(n); });" & vbLf
    s = s & "      };" & vbLf
    s = s & "      cl.onclick = function(ev){" & vbLf
    s = s & "        ev.stopPropagation();" & vbLf
    s = s & "        var n = parseInt(this.parentNode.getAttribute('data-index'), 10);" & vbLf
    s = s & "        var ho = HO();" & vbLf
    s = s & "        if(ho && ho.TabBar){" & vbLf
    s = s & "          try{ ho.TabBar.HostClose(n); console.log('[host] close '+n); }" & vbLf
    s = s & "          catch(e){ console.log('[host-fail->postmsg] '+e); postCmd({cmd:'close', index:n}); }" & vbLf
    s = s & "        } else {" & vbLf
    s = s & "          console.log('[postmsg] close '+n); postCmd({cmd:'close', index:n});" & vbLf
    s = s & "        }" & vbLf
    s = s & "      };" & vbLf
    s = s & "      tab.ondragstart = function(ev){" & vbLf
    s = s & "        dragSrc = parseInt(this.getAttribute('data-index'),10);" & vbLf
    s = s & "        this.classList.add('dragging');" & vbLf
    s = s & "        if(ev.dataTransfer){ ev.dataTransfer.effectAllowed='move'; try{ev.dataTransfer.setData('text/plain', String(dragSrc));}catch(e){} }" & vbLf
    s = s & "      };" & vbLf
    s = s & "      tab.ondragover = function(ev){" & vbLf
    s = s & "        ev.preventDefault();" & vbLf
    s = s & "        if(ev.dataTransfer){ ev.dataTransfer.dropEffect='move'; }" & vbLf
    s = s & "        clearMarks();" & vbLf
    s = s & "        var r = this.getBoundingClientRect();" & vbLf
    s = s & "        var after = (ev.clientX - r.left) > (r.width/2);" & vbLf
    s = s & "        this.classList.add(after ? 'dragover-after' : 'dragover');" & vbLf
    s = s & "      };" & vbLf
    s = s & "      tab.ondragleave = function(ev){ this.classList.remove('dragover'); this.classList.remove('dragover-after'); };" & vbLf
    s = s & "      tab.ondrop = function(ev){" & vbLf
    s = s & "        ev.preventDefault();" & vbLf
    s = s & "        var target = parseInt(this.getAttribute('data-index'),10);" & vbLf
    s = s & "        var r = this.getBoundingClientRect();" & vbLf
    s = s & "        var after = (ev.clientX - r.left) > (r.width/2);" & vbLf
    s = s & "        clearMarks();" & vbLf
    s = s & "        if(dragSrc == null) return;" & vbLf
    s = s & "        var dest = after ? target + 1 : target;" & vbLf
    s = s & "        if(dragSrc < dest){ dest = dest - 1; }" & vbLf
    s = s & "        if(dest < 1) dest = 1;" & vbLf
    s = s & "        if(dragSrc !== dest){" & vbLf
    s = s & "          var ho = HO();" & vbLf
    s = s & "          if(ho && ho.TabBar){" & vbLf
    s = s & "            try{ ho.TabBar.HostReorder(dragSrc, dest); console.log('[host] reorder '+dragSrc+'->'+dest); }" & vbLf
    s = s & "            catch(e){ console.log('[host-fail->postmsg] '+e); postCmd({cmd:'reorder', from:dragSrc, to:dest}); }" & vbLf
    s = s & "          } else {" & vbLf
    s = s & "            console.log('[postmsg] reorder '+dragSrc+'->'+dest); postCmd({cmd:'reorder', from:dragSrc, to:dest});" & vbLf
    s = s & "          }" & vbLf
    s = s & "        }" & vbLf
    s = s & "        dragSrc = null;" & vbLf
    s = s & "      };" & vbLf
    s = s & "      tab.ondragend = function(ev){ this.classList.remove('dragging'); clearMarks(); dragSrc = null; };" & vbLf
    s = s & "      tab.appendChild(ti); tab.appendChild(cl);" & vbLf
    s = s & "      tabsEl.appendChild(tab);" & vbLf
    s = s & "    }" & vbLf
    s = s & "    tabsEl.scrollLeft = keepLeft;" & vbLf
    s = s & "    if(active !== lastActive){" & vbLf
    s = s & "      var act = tabsEl.querySelector('.tab.active');" & vbLf
    s = s & "      if(act && act.scrollIntoView){" & vbLf
    s = s & "        try{ act.scrollIntoView({block:'nearest', inline:'nearest'}); }catch(e){}" & vbLf
    s = s & "      }" & vbLf
    s = s & "    }" & vbLf
    s = s & "    lastActive = active;" & vbLf
    s = s & "  }" & vbLf
    s = s & "  var tabsRoot = document.getElementById('tabs');" & vbLf
    s = s & "  if(tabsRoot){" & vbLf
    s = s & "    tabsRoot.addEventListener('wheel', function(ev){" & vbLf
    s = s & "      if(tabsRoot.scrollWidth <= tabsRoot.clientWidth) return;" & vbLf
    s = s & "      var d = ev.deltaY || 0;" & vbLf
    s = s & "      if(d === 0) return;" & vbLf
    s = s & "      tabsRoot.scrollLeft += d;" & vbLf
    s = s & "      ev.preventDefault();" & vbLf
    s = s & "    }, {passive:false});" & vbLf
    s = s & "  }" & vbLf
    s = s & "  document.getElementById('newtab').onclick = function(){" & vbLf
    s = s & "    postCmd({cmd:'newtab'});" & vbLf
    s = s & "  };" & vbLf
    s = s & "  document.getElementById('settings').onclick = function(){" & vbLf
    s = s & "    postCmd({cmd:'settings'});" & vbLf
    s = s & "  };" & vbLf
    s = s & "  if(W){" & vbLf
    s = s & "    W.addEventListener('message', function(ev){" & vbLf
    s = s & "      var data = ev.data;" & vbLf
    s = s & "      if(typeof data === 'string'){ try{ data = JSON.parse(data); }catch(e){ return; } }" & vbLf
    s = s & "      if(data && data.type === 'sync'){ render(data); }" & vbLf
    s = s & "    });" & vbLf
    s = s & "  }" & vbLf
    s = s & "  render({tabs:[], active:0});" & vbLf
    s = s & "  postCmd({cmd:'ready'});" & vbLf
    s = s & "</script>" & vbLf
    s = s & "</body></html>"
    BuildTabBarHtml = s
End Function
