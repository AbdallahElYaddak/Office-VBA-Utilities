VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2Pane"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2Pane
' Library: VBA-Utilities
' Purpose: One WebView2 view per tab: controller, events, script, DOM access, network log
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.13
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   The per-tab controller/view wrapper of the Wv2 engine, and its
'   biggest class. One Wv2Pane is one WebView2 display: it owns an
'   ICoreWebView2Controller (Ctrl_* members) and the ICoreWebView2 it
'   hosts (View_*), plus three interfaces it acquires on first use:
'   ICoreWebView2Settings (Settings_*), ICoreWebView2_2 (View2_*) and
'   ICoreWebView2_3 (View3_*). Every COM call is a raw vtable call
'   through Tools_Wv2Thunks.Wv2Dcf; each procedure names its vtable index.
'   Wv2Browser creates one pane per tab (Init, wait for IsReady,
'   Ctrl_PutBounds, Ctrl_GetCoreWebView2) and shows one at a time with
'   Ctrl_PutIsVisible.
'
'   Lifetime: Init starts CreateCoreWebView2Controller and returns at
'   once; OnControllerCompleted keeps the controller (AddRef) - the
'   loader may call it back before Init returns. Release order is
'   child first, in Class_Terminate and in Ctrl_Close: event handlers
'   removed (m_pView must still be alive), then Settings, View3, View2,
'   View, Controller. Ctrl_Close does not call remove_*: closing the
'   controller has already released the handlers, so the pane only
'   clears its tokens, and m_closed then makes later calls refuse. A
'   closed pane is not initialised again; create a new one.
'   SetBrowser, SetWebMsgSink and SetNavSink make reference cycles:
'   Wv2Browser's Shutdown must call ClearBrowserRef (Class_Terminate
'   never runs while the cycle holds).
'
'   Navigation sink (SetNavSink): every navigation the view starts is
'   offered to sink.OnPaneNavigationStarting(pane, uri), called
'   late-bound inside the NavigationStarting callback; True cancels it
'   (args.put_Cancel). frmWv2Browser uses it to catch app links. Needs
'   NavigationStarting registered (Wv2Browser does it for every tab).
'   A sink that also has OnPaneNewWindowRequested(pane, uri) As Boolean
'   is offered every new window the view asks for (target="_blank",
'   window.open), before NewWindowMode decides: True means the sink has
'   taken it, and no window or tab is opened (args.put_Handled). A sink
'   without that method changes nothing.
'
'   Favicon (SetFaviconSink, View15_AddFaviconChanged; ICoreWebView2_15,
'   WebView2 Runtime 1.0.1185 or later): each FaviconChanged starts
'   GetFavicon (PNG, one-shot handler), and its completion reads the
'   stream (FAVICON_MAX_BYTES at most) and passes the bytes to
'   sink.OnPaneFavicon(pane, bytes) late-bound, inside the callback.
'   A page with no favicon gives an empty stream: nothing is passed.
'   A runtime without ICoreWebView2_15 makes View15_AddFaviconChanged
'   return E_NOINTERFACE (logged once as a warning); nothing else changes.
'
'   Keys (SetKeySink, Ctrl_AddAcceleratorKeyPressed): a key pressed with
'   Ctrl or Alt, or one that types nothing (F5, Esc), goes to
'   sink.OnPaneKeyDown(pane, virtualKey, ctrlDown, shiftDown, altDown)
'   As Boolean late-bound, before the page and Edge see it; True takes it
'   from both (args.put_Handled). Only while the view has the keyboard.
'
'   Events: View_Add* / View_Remove* register persistent
'   ComCallbackHandler objects for NavigationStarting / Completed,
'   DocumentTitleChanged, WebMessageReceived, NewWindowRequested,
'   HistoryChanged, DOMContentLoaded, WebResourceRequested and
'   WebResourceResponseReceived. WebView2 is always given h.Slot +
'   VTABLE_OBJ_OFFSET; the bare slot address crashes Excel.
'   ComCallbackHandler calls the View_On* receivers late-bound, so they
'   must stay Public. Each receiver is a thin wrapper: it counts
'   m_inCallback up, runs the Private *_Core body, counts down on every
'   path and re-raises any error.
'
'   Re-entrancy: WebView2 delivers no further callbacks until an event
'   handler returns, so waiting for JavaScript (or a new controller)
'   inside a handler hangs until the timeout. EvalSync therefore fails
'   at once with "in-callback" while m_inCallback > 0; defer such work
'   with a SafeTimer (Wv2Browser's Request*Async calls do that). Do not
'   break or step in the debugger while EvalSync or a Wait* loop runs
'   DoEvents.
'
'   New windows (NewWindowRequested), by Wv2Browser.NewWindowMode:
'   legacy - put_Handled and a new tab opened later by a timer (always a
'   GET, so a POST link gets 405); popup - left to the runtime's own
'   window, which keeps the POST; prewarm - a spare tab's view is handed
'   over with put_NewWindow, keeping the POST in a tab of our own, with
'   the legacy path as the fallback.
'
'   Script and DOM: View_ExecuteScript is asynchronous (it returns a
'   callback id; the result arrives in OnExecuteScriptCompleted, which
'   raises the ExecuteScriptCompleted event).
'   EvalSync wraps an expression in JSON.stringify and the try-catch of
'   View_ExecuteScriptSafe, then runs DoEvents until the result comes
'   (5 s by default; a result that comes later is discarded).
'   LastEvalOk / LastEvalError tell an empty result from a failure.
'   GetElementById / QuerySelector / QuerySelectorAll return Wv2Element
'   handles into a page-side registry (window.__wv2) that every lookup
'   creates when it is missing. Its generation string is made by the
'   page, so a handle from a replaced registry is detected as stale.
'   Handles are never freed one by one; ClearElementRegistry resets
'   them all. WaitFor / WaitGone poll from VBA (ExecuteScript does not
'   wait for a Promise); ImplicitWaitSec (default 0) adds retries to the
'   lookups.
'
'   Settling: an in-page probe (window.__wv2p) counts fetch / XHR
'   requests in flight and DOM changes, and is rebuilt when a page
'   framework replaces its wrappers. WaitSettled waits until nothing is
'   in flight and the DOM has been quiet for stableMs, counted from the
'   call. Quiet does not prove the page finished its work: arm a signal
'   (ArmContentSignal / ArmNetworkSignal / ArmUrlSignal) before the
'   action. Requests in flight longer than StaleInFlightMs (long
'   polling) are not counted; AddIgnoreNetwork and IgnoreSelectors
'   leave out noise. Requests started before the probe exists are not
'   seen.
'
'   Network log: NetCaptureStart registers WebResourceRequested with one
'   filter per resource context (default DOCUMENT, XHR, FETCH; with no
'   filter no event comes) and records URL, method and context in a
'   ring buffer (500 entries by default). The handler only records,
'   because a slow handler stalls the request itself. Overflow is
'   counted, never silent (NetLogDropped). NetDetailOn (default off)
'   adds request headers and body (the body stream is moved to the
'   start with Seek(0) before and after reading; one that cannot seek
'   is left unread), with Cookie and Authorization redacted by
'   default. WebResourceResponseReceived adds the status and response
'   headers, matched to the oldest unanswered request with the same URI
'   and method (two requests to the same URL at once can be mixed up).
'   NetRespBodyOn adds response bodies through the asynchronous
'   GetContent, holding the ResponseView (AddRef) until it completes;
'   the content-encoding and the first 32 bytes in hex are always kept.
'   Requests served from a virtual host mapping
'   (View3_SetVirtualHostNameToFolderMapping) never raise
'   WebResourceRequested. Elapsed times come from GetTickCount
'   (kernel32), not Timer.
'
'   Init returns False and logs an ERROR (LogIt, Tools_Log) when it
'   cannot start: called twice, env Nothing or not ready, no
'   environment pointer, no handler, or an API error.
'
' Usage:
'   Set pane = New Wv2Pane
'   If Not pane.Init(env, hwndHost) Then ... ' async: wait for pane.IsReady
'   pane.Ctrl_PutBounds rc: pane.Ctrl_GetCoreWebView2
'   pane.View_AddNavigationCompleted         ' -> View_OnNavigationCompleted
'   pane.View_Navigate "https://example.com"
'   s = pane.EvalSync("document.title")      ' JSON text, quotes included
'   Set el = pane.WaitFor("#result", 10)     ' Nothing + LastEvalOk = timed out
'   If pane.WaitSettled(10, 500) Then ...    ' network and DOM quiet
'   pane.NetCaptureStart: ...: n = pane.NetLogDrain   ' requests to Tools_Wv2Log
'   pane.Ctrl_Close                          ' or Set pane = Nothing
'
' Module Variables:
'   m_pCtrl, m_pView - controller and core webview (AddRef'd, released here)
'   m_pSettings, m_pView2, m_pView3, m_pView15 - Settings,
'     ICoreWebView2_2, _3 and _15, acquired on first use
'   m_faviconSink - receives the favicon bytes (back reference, cut by
'     ClearBrowserRef or ClearFaviconSink)
'   m_keySink - is offered the shortcut keys (back reference, cut by
'     ClearBrowserRef or ClearKeySink)
'   m_handler - one-shot ControllerCompleted handler, dropped on completion
'   m_persistentHandlers(), m_persistentTokens() - event handlers and their
'     registration tokens, indexed by HandlerKind
'   m_state, m_lastError, m_closed - ControllerState, last HRESULT, closed flag
'   m_browser, m_webMsgSink, m_navSink - owning Wv2Browser, web-message
'     sink and navigation sink (back references, cut by ClearBrowserRef)
'   m_title, m_pageLoaded, m_isSettings - cached title, load flag, settings tab
'   m_navSucceeded, m_navErrorStatus - the last navigation's result
'   m_navId, m_startedNavId - NavigationId of the last completed and of
'     the last started navigation (NewerNavPending)
'   m_navStartUrl, m_navStartT - address and Timer of the last started
'     navigation, for the line logged when it completes
'   m_evalPending - pending ExecuteScript results, key "cb" & callbackId
'   m_inCallback, m_evalDepth - event-handler depth (EvalSync guard), nesting
'   m_domGen - last element-registry generation seen (fast stale test only)
'   m_sigDom, m_sigNet, m_sigUrl - signals armed for WaitSettled
'   m_net* - request ring buffer; m_det* - request / response detail ring
'   m_respPending - ResponseViews held until GetContent completes
'
' Dependencies:
'   - Tools_Wv2Thunks: Wv2Dcf, ComAddRef, ComRelease, AcquireHandlerFor,
'     Wv2GetStringProperty, Wv2GetBoolProperty, Wv2GetLongProperty,
'     GetLongLongProperty, Wv2PtrToString, CoTaskMemFree, FillGUID,
'     Utf8BytesToString, VTABLE_OBJ_OFFSET, WV2_RECT, WV2_GUID (HK_*)
'   - ComCallbackHandler: the COM handler objects (Slot, CallbackId)
'   - Wv2Environment: IsReady, State, EnvironmentPtr (Init)
'   - Wv2Browser: NotifyUrlChanged, NotifyTitleChanged, NewWindowMode,
'     SetHandledWithNewWindow, ClaimPrewarmViewPtr, ReleasePrewarmClaim,
'     RequestPrewarmAsync, RequestAdoptPrewarmedAsync, RequestNewTabAsync
'   - Wv2Element: the element handles (InitElement)
'   - Tools_Wv2Json: JsonEscape, JsonGetNum, JsonPickStr, JsonUnescape
'   - Tools_Wv2Log: LogD, LogI, LogW, LogE
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Optional: a web-message sink with OnPaneWebMessage (late-bound)
'   - Optional: a navigation sink with OnPaneNavigationStarting and,
'     1.7 or later, OnPaneNewWindowRequested (late-bound)
'   - Optional: a favicon sink with OnPaneFavicon (late-bound)
'   - Optional: a key sink with OnPaneKeyDown (late-bound)
'   - Reference: user32 API (GetKeyState), x64 only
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
'   v1.13 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.12 - 26-12-26
'       * NewerNavPending's description: False after a navigation the host
'         cancelled, which completes with 14 under its own id. No code
'         changed.
'   v1.11 - 26-12-26
'       * Dependencies: added Tools_Wv2Thunks' Utf8BytesToString. No code
'         changed.
'   v1.10 - 26-12-26
'       * Shortcut keys: new SetKeySink, ClearKeySink,
'         Ctrl_AddAcceleratorKeyPressed, Ctrl_RemoveAcceleratorKeyPressed
'         and the receiver Ctrl_OnAcceleratorKeyPressed. The sink's
'         OnPaneKeyDown can take a key before the page and Edge get it.
'       * New View_AddScriptToExecuteOnDocumentCreated.
'   v1.9 - 26-12-22
'       * EvalSync and PollPause (every Wait function) sleep 1 ms on every
'         pass; they kept a CPU core busy.
'   v1.8 - 26-12-11
'       * Every completed navigation is logged in one line (LogI): loaded
'         or failed with its WebErrorStatus, the time since it started and
'         the page shown. Until now only Debug.Print saw it, so a log
'         could not tell whether a page had loaded. about:blank (the
'         pane quietened at shutdown) is not logged.
'       * Class_Terminate ends with one LogI line: the pane released, how
'         many event handlers were removed and how long it took. The
'         step-by-step lines stay LogD (Tools_Wv2Log.Wv2LogLevel).
'   v1.7 - 26-12-11
'       * NewWindowRequested first asks the navigation sink's
'         OnPaneNewWindowRequested(pane, uri), when it has one; True
'         handles the request (no window, no tab). frmWv2Browser 1.7's
'         ExternalLinks uses it. A sink without the method changes nothing.
'   v1.6 - 26-12-07
'       * New NewerNavPending: True while a navigation that started after
'         the last completed one is still under way. NavigationStarting and
'         NavigationCompleted keep their NavigationId for it.
'       * LastNavErrorStatus's description: a committed page replaced by a
'         navigation its script starts completes with 9 (CONNECTION_ABORTED),
'         not 14; use NewerNavPending to tell a replaced page from a failure.
'   v1.5 - 26-12-06
'       * Favicon: new SetFaviconSink, ClearFaviconSink,
'         View15_AddFaviconChanged, View15_RemoveFaviconChanged,
'         View15_GetFavicon, View15_FaviconUri, and the receivers
'         View15_OnFaviconChanged and OnFaviconCompleted (ICoreWebView2_15,
'         vtable 109-112). The sink gets the page's favicon as PNG bytes.
'   v1.4 - 26-12-03
'       * Logging audit row 29: 52 failure lines (add/remove failed, could
'         not acquire a handler, Ensure* failed, error in Core before the
'         re-raise, script failed or timed out) go to Tools_Wv2Log.LogE and
'         18 warnings (pSender does not match, pArgs is 0, not found, no
'         spare tab) to LogW; they were Debug.Print only. Traces stay
'         Debug.Print
'   Full wording and older entries: ChangeLogs/Wv2Pane.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This module requires 64-bit VBA (x64)."
#End If

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long   ' ms since boot; wraps after ~49.7 days (NetElapsedMs)
Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer

Public Enum ControllerState
    Cs_Created = 0
    Cs_Waiting = 1
    Cs_Ready = 2
    Cs_Failed = 3
End Enum

Private m_handler As ComCallbackHandler
Private m_pCtrl   As LongPtr
Private m_pView   As LongPtr
Private m_pSettings As LongPtr
Private m_pView2 As LongPtr
Private m_pView3 As LongPtr
Private m_pView15 As LongPtr
Private m_faviconSink As Object
Private m_keySink As Object
Private m_browser As Wv2Browser
Private m_state   As ControllerState
Private m_lastError As Long

Private Const MODULE_NAME As String = "Wv2Pane"

' Log level for LogIt (Tools_Log's LogLevel value). Private: it hides
' Tools_Wv2Log's LOG_ERROR (an engine level) inside this class only.
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Raised by OnExecuteScriptCompleted for every ExecuteScript result
' (EvalSync's included). It runs inside a WebView2 callback: WebView2
' delivers nothing more until the handler returns, so the handler
' must not wait for script (EvalSync, WaitFor), and an error left
' unhandled in it stops in a run-time error box.
Public Event ExecuteScriptCompleted(ByVal callbackId As Long, ByVal errorCode As Long, ByVal resultJson As String)

Private m_persistentHandlers(HK_NavigationStarting To HK_AcceleratorKeyPressed) As ComCallbackHandler   ' index = HandlerKind; the one-shot kinds' slots stay unused
Private m_persistentTokens(HK_NavigationStarting To HK_AcceleratorKeyPressed) As LongLong

' Favicon: the largest image read from GetFavicon's stream (a favicon is a
' few KB; a bigger one is dropped), and COREWEBVIEW2_FAVICON_IMAGE_FORMAT_PNG
Private Const FAVICON_MAX_BYTES As Long = 1048576
Private Const FAVICON_FORMAT_PNG As Long = 0

Private m_pageLoaded As Boolean
Private m_navSucceeded As Boolean
Private m_navErrorStatus As Long
Private m_navId As LongLong
Private m_startedNavId As LongLong
Private m_navStartUrl As String
Private m_navStartT As Single

Private m_executeScriptCounter As Long
Private m_closed As Boolean

Private m_title As String
Private m_webMsgSink As Object
Private m_navSink As Object
Private m_isSettings As Boolean

' ICoreWebView2NavigationStartingEventArgs vtable: put_Cancel
Private Const NAV_START_ARGS_PUT_CANCEL As Long = 8
' get_NavigationId: NavigationStartingEventArgs vtable 9, NavigationCompletedEventArgs vtable 5
Private Const NAV_START_ARGS_GET_NAV_ID As Long = 9
Private Const NAV_DONE_ARGS_GET_NAV_ID As Long = 5

' ICoreWebView2AcceleratorKeyPressedEventArgs vtable, the two
' COREWEBVIEW2_KEY_EVENT_KIND values that are key presses, and the
' virtual keys of the modifiers
Private Const KEY_ARGS_GET_KIND As Long = 3
Private Const KEY_ARGS_GET_VIRTUAL_KEY As Long = 4
Private Const KEY_ARGS_PUT_HANDLED As Long = 8
Private Const KEY_KIND_DOWN As Long = 0
Private Const KEY_KIND_SYSTEM_DOWN As Long = 2
Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const VK_MENU As Long = &H12

Private Const NWM_LEGACY  As Long = 0   ' same values as Wv2Browser.NewWindowMode
Private Const NWM_POPUP   As Long = 1
Private Const NWM_PREWARM As Long = 2

Private m_evalPending   As Collection
Private m_lastEvalOk    As Boolean
Private m_lastEvalError As String
Private m_inCallback    As Long
Private m_evalDepth     As Long

Private Const EVAL_WAITING   As Long = 0
Private Const EVAL_DONE      As Long = 1
Private Const EVAL_DISCARDED As Long = 2

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Private Const EVAL_TIMEOUT_DEFAULT As Single = 5   ' seconds; one JS expression normally takes milliseconds

Private m_implicitWaitSec As Single
Private Const POLL_INTERVAL_SEC    As Single = 0.1   ' an EvalSync round trip adds ~38 ms (measured by tarboh)
Private Const WAIT_TIMEOUT_DEFAULT As Single = 10

Private Const SPA_PROBE_VER As Long = 3   ' raise it whenever the probe JS changes: an old page probe is rebuilt

Private Const ALL_MAX_DEFAULT    As Long = 200
Private Const ELEMENT_WARN_COUNT As Long = 5000   ' warn above this many registry entries (nothing is discarded)
Private m_allTruncated As Boolean

Private m_ignoreNet  As Collection
Private m_ignoreSel  As String
Private m_autoWait   As Boolean
Private m_lastSettle As String

Private Const SETTLE_STABLE_MS_DEFAULT As Long = 500

Private Const STALE_INFLIGHT_MS_DEFAULT As Long = 10000   ' requests in flight longer than this are not counted

Private m_sigDom As Boolean
Private m_sigNet As Boolean
Private m_sigUrl As Boolean

Private m_staleMs As Long

Private m_detOn         As Boolean
Private m_detCap        As Long
Private m_detHead       As Long
Private m_detCount      As Long
Private m_detDropped    As Long
Private m_detBodyMax    As Long
Private m_detRedact     As Boolean
Private m_detRedactList As String
Private m_detUriFilter  As String
Private m_detSeq()     As Long
Private m_detMethod()  As String
Private m_detUri()     As String
Private m_detHeaders() As String
Private m_detCType()   As String
Private m_detBytes()   As Long
Private m_detTrunc()   As Boolean
Private m_detIsText()  As Boolean
Private m_detBody()    As String
Private m_detHex()     As String
Private m_detRespHeaders() As String
Private m_detStatus()      As Long
Private m_detReason()      As String
Private m_detRespBody()    As String
Private m_detRespBytes()   As Long
Private m_detRespTrunc()   As Boolean
Private m_detRespIsText()  As Boolean
Private m_detRespEnc()     As String
Private m_detRespHex()     As String
Private m_detRespGot()     As Boolean

Private Const NET_DET_CAP_DEFAULT As Long = 50
Private Const NET_DET_CAP_MAX     As Long = 2000

Private Const NET_BODY_MAX_DEFAULT As Long = 65536
Private Const NET_BODY_MAX_LIMIT   As Long = 8388608
Private Const NET_BODY_CHUNK       As Long = 16384

Private Const NET_HDR_MAX As Long = 40   ' each header costs 3 COM calls

Private Const NET_HEX_HEAD As Long = 32

Private Const STREAM_SEEK_SET As Long = 0   ' objidl.h STREAM_SEEK_SET

Private m_netOn      As Boolean
Private m_netCap     As Long
Private m_netHead    As Long
Private m_netCount   As Long
Private m_netTotal   As Long
Private m_netDropped As Long
Private m_netT0      As Long
Private m_netRespOn    As Boolean
Private m_netUnmatched As Long

Private m_respBodyOn     As Boolean
Private m_respBodyMax    As Long
Private m_respPending    As Collection
Private m_respBodyOrphan As Long

Private Const NET_RESP_BODY_MAX_DEFAULT As Long = 65536

Private Const E_NO_DATA As Long = &H800700E8   ' HRESULT_FROM_WIN32(ERROR_NO_DATA): 204 No Content - no body, not a failure
Private m_netFilters As Collection
Private m_netStatus()  As Long
Private m_netReason()  As String
Private m_netSeq()    As Long
Private m_netMs()     As Long
Private m_netCtx()    As Long
Private m_netMethod() As String
Private m_netUri()    As String

Private Const NET_CAP_DEFAULT As Long = 500
Private Const NET_CAP_MAX     As Long = 50000

Private Const NET_CTX_DEFAULT As String = "DOCUMENT,XHR,FETCH"   ' 1 = DOCUMENT, 7 = XML_HTTP_REQUEST, 8 = FETCH

Private m_domGen As String

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the pane's starting state and the defaults of every feature
'
' Description:
'   State Cs_Created, no interface pointers, no back references.
'   Creates the EvalSync pending table, the network filter list and
'   the pending-ResponseView table, allocates the request ring
'   (500) and the detail ring (50), and sets the defaults: detail,
'   request body and response body capture off, header redaction on
'   (NetRedactDefaults), stale-request cut-off 10 000 ms.
'
' Usage:
'   ' Runs on Set pane = New Wv2Pane
'=======================================================
Private Sub Class_Initialize()
    m_staleMs = STALE_INFLIGHT_MS_DEFAULT
    m_state = Cs_Created
    m_pCtrl = 0
    m_pView = 0
    m_pView2 = 0
    m_pView3 = 0
    m_pView15 = 0
    Set m_faviconSink = Nothing
    Set m_browser = Nothing
    m_lastError = 0
    m_pageLoaded = False
    m_executeScriptCounter = 0
    m_closed = False
    m_title = ""
    Set m_webMsgSink = Nothing
    m_isSettings = False

    Set m_evalPending = New Collection
    m_lastEvalOk = False
    m_lastEvalError = ""
    m_inCallback = 0
    m_evalDepth = 0

    m_domGen = ""

    m_netOn = False
    m_netCap = NET_CAP_DEFAULT
    Set m_netFilters = New Collection
    NetRingAlloc

    m_detOn = False
    m_detCap = NET_DET_CAP_DEFAULT
    m_detBodyMax = NET_BODY_MAX_DEFAULT
    m_detRedact = True
    m_detRedactList = NetRedactDefaults()
    m_detUriFilter = ""
    NetDetailRingAlloc

    m_respBodyOn = False
    m_respBodyMax = NET_RESP_BODY_MAX_DEFAULT
    Set m_respPending = New Collection
    m_respBodyOrphan = 0
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Remove the event handlers and release the COM interfaces, child first
'
' Description:
'   1. CleanupAllPersistentHandlers - remove_* needs m_pView alive.
'   2. Release m_pSettings, m_pView15, m_pView3, m_pView2, m_pView,
'      m_pCtrl, in that order: Settings is a child of the view; View15,
'      View3 and View2
'      were obtained with QueryInterface and hold their own
'      reference counts; the view is a child of the controller.
'   3. Drop m_handler if Init never completed.
'   Each step is logged with Tools_Wv2Log at LogD, whose millisecond
'   time stamps show where a slow teardown spends its time; one LogI
'   line at the end says the pane was released, how many handlers were
'   removed and how long it took. After
'   Ctrl_Close every pointer is already 0 and every step is skipped.
'   m_browser is not touched: while that reference cycle exists this
'   procedure does not run (ClearBrowserRef breaks it).
'
' Usage:
'   ' Runs on Set pane = Nothing (last reference)
'=======================================================
Private Sub Class_Terminate()
    Dim T0 As Single
    Dim Removed As Long
    Dim Secs As Single

    T0 = Timer
    Tools_Wv2Log.LogD "Wv2Pane.Terminate: start (pCtrl=" & m_pCtrl & _
                " pView=" & m_pView & ")"

    Removed = CleanupAllPersistentHandlers()
    Tools_Wv2Log.LogD "Wv2Pane.Terminate: persistent handlers removed"

    If m_pSettings <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pSettings = " & m_pSettings
        ComRelease m_pSettings
        m_pSettings = 0
    End If

    If m_pView15 <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pView15 = " & m_pView15
        ComRelease m_pView15
        m_pView15 = 0
    End If

    If m_pView3 <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pView3 = " & m_pView3
        ComRelease m_pView3
        m_pView3 = 0
    End If

    If m_pView2 <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pView2 = " & m_pView2
        ComRelease m_pView2
        m_pView2 = 0
    End If

    If m_pView <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pView = " & m_pView
        ComRelease m_pView
        m_pView = 0
    End If

    If m_pCtrl <> 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: Releasing m_pCtrl = " & m_pCtrl
        ComRelease m_pCtrl
        m_pCtrl = 0
    End If

    If Not (m_handler Is Nothing) Then
        Tools_Wv2Log.LogD "Wv2Pane.Terminate: m_handler still set, dropping it (abnormal exit path)"
        Set m_handler = Nothing
    End If

    Tools_Wv2Log.LogD "Wv2Pane.Terminate: done"
    Secs = Timer - T0
    If Secs < 0 Then Secs = Secs + 86400
    Tools_Wv2Log.LogI "Wv2Pane.Terminate: pane released, " & Removed & _
        " event handler(s) removed (" & Format$(Secs, "0.00") & " s)"
End Sub

'=======================================================
' Function: CleanupAllPersistentHandlers
' Purpose: Unregister every persistent event handler from WebView2
'
' Description:
'   For each non-Nothing entry of m_persistentHandlers it calls the
'   matching remove_* method (RemoveVtableIndexFor) on the interface
'   that owns the event (RemoveInterfaceFor) with the saved token,
'   then drops the handler and zeroes the token. WebView2 then
'   releases the handler, which frees itself. When m_pView is 0, or
'   the owning interface (m_pView2) is gone, nothing can be removed:
'   only the references are dropped (a leak, accepted). The loop runs
'   over LBound..UBound, so new HandlerKinds need no change here.
'
' Returns:
'   Long - how many handlers remove_* was called for (0 when m_pView
'          is 0: references dropped only)
'
' Usage:
'   Removed = CleanupAllPersistentHandlers()    ' from Class_Terminate
'=======================================================
Private Function CleanupAllPersistentHandlers() As Long
    If m_pView = 0 Then
        Dim k1 As Long
        For k1 = LBound(m_persistentHandlers) To UBound(m_persistentHandlers)
            Set m_persistentHandlers(k1) = Nothing
            m_persistentTokens(k1) = 0^
        Next k1
        Exit Function
    End If

    Dim k As Long
    For k = LBound(m_persistentHandlers) To UBound(m_persistentHandlers)
        If Not (m_persistentHandlers(k) Is Nothing) Then
            Dim removeIndex As Long
            removeIndex = RemoveVtableIndexFor(CLng(k))
            If removeIndex > 0 Then
                Dim pIfRemove As LongPtr
                pIfRemove = RemoveInterfaceFor(CLng(k))
                If pIfRemove <> 0 Then
                    Tools_Wv2Log.LogD "Wv2Pane.Cleanup: removing persistent handler kind=" & k & _
                                " vtable=" & removeIndex & " token=" & m_persistentTokens(k) & _
                                " iface=" & pIfRemove
                    Wv2Dcf pIfRemove, removeIndex, "View.remove_Event", m_persistentTokens(k)
                    CleanupAllPersistentHandlers = CleanupAllPersistentHandlers + 1
                Else
                    Tools_Wv2Log.LogD "Wv2Pane.Cleanup: kind=" & k & " has no interface to remove from, " & _
                                "remove skipped (reference released only)"
                End If
            End If
            Set m_persistentHandlers(k) = Nothing
            m_persistentTokens(k) = 0^
        End If
    Next k
End Function

'=======================================================
' Function: RemoveInterfaceFor
' Purpose: The interface pointer on which an event's remove_* must be called
'
' Description:
'   DOMContentLoaded and WebResourceResponseReceived are
'   ICoreWebView2_2 events, removed through m_pView2; FaviconChanged is
'   an ICoreWebView2_15 event, removed through m_pView15;
'   AcceleratorKeyPressed is the controller's, removed through m_pCtrl; all others are
'   base ICoreWebView2 events, removed through m_pView. A derived
'   method is always called through the derived pointer, even though
'   m_pView2 was seen to equal m_pView.
'
' Parameters:
'   kind - the HandlerKind of the event. Required.
'
' Returns:
'   LongPtr - m_pView2, m_pView15, m_pCtrl or m_pView; 0 when that interface is not held
'             (the caller then skips the remove)
'
' Usage:
'   pIf = RemoveInterfaceFor(HK_DOMContentLoaded)
'=======================================================
Private Function RemoveInterfaceFor(ByVal kind As Long) As LongPtr
    Select Case kind
        Case HK_DOMContentLoaded, HK_WebResourceResponseReceived
            RemoveInterfaceFor = m_pView2
        Case HK_FaviconChanged
            RemoveInterfaceFor = m_pView15
        Case HK_AcceleratorKeyPressed
            RemoveInterfaceFor = m_pCtrl
        Case Else
            RemoveInterfaceFor = m_pView
    End Select
End Function

'=======================================================
' Function: RemoveVtableIndexFor
' Purpose: The vtable index of the remove_* method for an event kind
'
' Description:
'   NavigationStarting 8, HistoryChanged 14, NavigationCompleted 16,
'   WebMessageReceived 35, NewWindowRequested 45,
'   DocumentTitleChanged 47, WebResourceRequested 56 (ICoreWebView2);
'   WebResourceResponseReceived 62, DOMContentLoaded 65
'   (ICoreWebView2_2); FaviconChanged 110 (ICoreWebView2_15);
'   AcceleratorKeyPressed 20 (ICoreWebView2Controller). Each add_*
'   is the index before its remove_*.
'
' Parameters:
'   kind - the HandlerKind of the event. Required.
'
' Returns:
'   Long - the vtable index; 0 for a kind with no remove_* (not removable)
'
' Usage:
'   idx = RemoveVtableIndexFor(HK_NavigationStarting)   ' 8
'=======================================================
Private Function RemoveVtableIndexFor(ByVal kind As Long) As Long
    Select Case kind
        Case HK_NavigationStarting:   RemoveVtableIndexFor = 8
        Case HK_NavigationCompleted:  RemoveVtableIndexFor = 16
        Case HK_WebMessageReceived:   RemoveVtableIndexFor = 35
        Case HK_DocumentTitleChanged: RemoveVtableIndexFor = 47
        Case HK_NewWindowRequested:   RemoveVtableIndexFor = 45
        Case HK_HistoryChanged:       RemoveVtableIndexFor = 14
        Case HK_DOMContentLoaded:     RemoveVtableIndexFor = 65
        Case HK_WebResourceRequested: RemoveVtableIndexFor = 56
        Case HK_WebResourceResponseReceived: RemoveVtableIndexFor = 62
        Case HK_FaviconChanged:       RemoveVtableIndexFor = 110
        Case HK_AcceleratorKeyPressed: RemoveVtableIndexFor = 20
        Case Else:                    RemoveVtableIndexFor = 0
    End Select
End Function

'=======================================================
' Function: Init
' Purpose: Start creating the WebView2 controller in a host window
'
' Description:
'   Acquires a one-shot HK_ControllerCompleted handler, sets
'   m_state = Cs_Waiting before the call (the loader may call back
'   synchronously) and calls
'   ICoreWebView2Environment::CreateCoreWebView2Controller (vtable 3)
'   with hwnd and the handler's h.Slot + VTABLE_OBJ_OFFSET. Returns at
'   once; the result arrives in OnControllerCompleted. Each failure
'   logs an ERROR (LogIt) and returns False: a second call changes
'   nothing; an env that is Nothing or not ready, a zero
'   EnvironmentPtr or no free handler sets Cs_Failed; a failed
'   CreateCoreWebView2Controller sets Cs_Failed and LastError;
'   its handler slot is left to Tools_Wv2Thunks' shutdown cleanup.
'
' Parameters:
'   env - a ready Wv2Environment. Required.
'   hwnd - the window to host the WebView2 (a Frame's HWND). Required.
'
' Returns:
'   Boolean - True when creation was started (wait for IsReady or
'             IsFailed); False when it could not start (logged)
'
' Usage:
'   If Not pane.Init(env, hwndFrame) Then Exit Sub
'   Do While Not (pane.IsReady Or pane.IsFailed): DoEvents: Loop
'=======================================================
Public Function Init(ByVal env As Wv2Environment, ByVal hwnd As LongPtr) As Boolean

    If m_state <> Cs_Created Then
        LogIt LOG_ERROR, "Init", "Init cannot be called twice"
        Exit Function
    End If

    If env Is Nothing Then
        LogIt LOG_ERROR, "Init", "env is Nothing"
        m_state = Cs_Failed
        Exit Function
    End If

    If Not env.IsReady Then
        LogIt LOG_ERROR, "Init", "env is not Ready yet (state=" & env.state & ")"
        m_state = Cs_Failed
        Exit Function
    End If

    Dim pEnv As LongPtr
    pEnv = env.EnvironmentPtr
    If pEnv = 0 Then
        LogIt LOG_ERROR, "Init", "env.EnvironmentPtr is 0"
        m_state = Cs_Failed
        Exit Function
    End If

    Set m_handler = AcquireHandlerFor(HK_ControllerCompleted, Me)
    If m_handler Is Nothing Then
        LogIt LOG_ERROR, "Init", "Could not acquire a handler"
        m_state = Cs_Failed
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = m_handler.Slot + VTABLE_OBJ_OFFSET

    m_state = Cs_Waiting

    Debug.Print "Wv2Pane.Init: dcf(pEnv=" & pEnv & ", 3, ""Env.CreateController"", hwnd=" & _
                hwnd & ", handler=" & pVTableObj & ")"

    Dim hr As Long
    hr = Wv2Dcf(pEnv, 3, "Env.CreateCoreWebView2Controller", hwnd, pVTableObj)

    If hr <> 0 Then
        LogIt LOG_ERROR, "Init", "CreateCoreWebView2Controller failed, HRESULT &H" & Hex(hr)
        m_state = Cs_Failed
        m_lastError = hr
        Exit Function
    End If

    Init = True
End Function

'=======================================================
' Sub: OnControllerCompleted
' Purpose: Receive the controller created by Init
'
' Description:
'   On success (errorCode 0 and a pointer) keeps the controller with
'   an AddRef of its own and sets Cs_Ready; otherwise Cs_Failed.
'   LastError gets errorCode either way, and the one-shot handler is
'   dropped. Must stay Public: it is called late-bound (Friend is
'   not reachable through IDispatch).
'
' Parameters:
'   errorCode - the HRESULT of the creation (0 = S_OK). Required.
'   pController - the ICoreWebView2Controller pointer. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 completes
'   ' CreateCoreWebView2Controller
'=======================================================
Public Sub OnControllerCompleted( _
    ByVal errorCode As Long, _
    ByVal pController As LongPtr)

    Debug.Print "Wv2Pane.OnControllerCompleted: errorCode=" & errorCode & _
                ", pController=" & pController

    m_lastError = errorCode

    If errorCode = 0 And pController <> 0 Then
        m_pCtrl = pController
        ComAddRef m_pCtrl
        m_state = Cs_Ready
    Else
        m_pCtrl = 0
        m_state = Cs_Failed
    End If

    Set m_handler = Nothing
End Sub

'=======================================================
' Property Get: State
' Purpose: The pane's controller state
'
' Returns:
'   ControllerState - Cs_Created, Cs_Waiting, Cs_Ready or Cs_Failed
'                     (Cs_Failed also after Ctrl_Close)
'
' Usage:
'   If pane.State = Cs_Waiting Then DoEvents
'=======================================================
Public Property Get state() As ControllerState
    state = m_state
End Property

'=======================================================
' Property Get: IsReady
' Purpose: Whether the controller has been created
'
' Returns:
'   Boolean - True when State = Cs_Ready
'
' Usage:
'   If pane.IsReady Then pane.Ctrl_GetCoreWebView2
'=======================================================
Public Property Get IsReady() As Boolean
    IsReady = (m_state = Cs_Ready)
End Property

'=======================================================
' Property Get: IsFailed
' Purpose: Whether controller creation failed (or the pane was closed)
'
' Returns:
'   Boolean - True when State = Cs_Failed
'
' Usage:
'   If pane.IsFailed Then Debug.Print Hex(pane.LastError)
'=======================================================
Public Property Get IsFailed() As Boolean
    IsFailed = (m_state = Cs_Failed)
End Property

'=======================================================
' Property Get: LastError
' Purpose: The last HRESULT of controller creation
'
' Returns:
'   Long - the errorCode of OnControllerCompleted, or the failed
'          CreateCoreWebView2Controller HRESULT; 0 when none
'
' Usage:
'   Debug.Print "&H" & Hex(pane.LastError)
'=======================================================
Public Property Get LastError() As Long
    LastError = m_lastError
End Property

'=======================================================
' Property Get: CtrlPtr
' Purpose: The raw ICoreWebView2Controller pointer, for inspection
'
' Returns:
'   LongPtr - m_pCtrl; 0 before creation or after Ctrl_Close
'
' Usage:
'   Debug.Print pane.CtrlPtr
'=======================================================
Public Property Get CtrlPtr() As LongPtr
    CtrlPtr = m_pCtrl
End Property

'=======================================================
' Property Get: ViewPtr
' Purpose: The raw ICoreWebView2 pointer, for inspection or handing over
'
' Description:
'   Wv2Browser hands a spare tab's ViewPtr to put_NewWindow (prewarm).
'
' Returns:
'   LongPtr - m_pView; 0 before Ctrl_GetCoreWebView2 or after Ctrl_Close
'
' Usage:
'   p = pane.ViewPtr
'=======================================================
Public Property Get ViewPtr() As LongPtr
    ViewPtr = m_pView
End Property

'=======================================================
' Property Get: IsPageLoaded
' Purpose: Whether a NavigationCompleted has arrived since the last navigation
'
' Description:
'   Set by View_OnNavigationCompleted (success or not: see
'   LastNavSucceeded), cleared by
'   View_Navigate, View_NavigateToString and View_Reload. Only
'   meaningful when View_AddNavigationCompleted was called. SPA
'   updates (pushState, fetch) do not change it.
'
' Returns:
'   Boolean - True once the current navigation completed
'
' Usage:
'   Do Until pane.IsPageLoaded: DoEvents: Loop
'=======================================================
Public Property Get IsPageLoaded() As Boolean
    IsPageLoaded = m_pageLoaded
End Property

'=======================================================
' Property Get: LastNavSucceeded
' Purpose: Whether the last completed navigation succeeded
'
' Description:
'   args.get_IsSuccess (vtable 3) of the last NavigationCompleted; True
'   when the event came without args. Read it once IsPageLoaded is
'   True: it is not cleared when a new navigation starts.
'
' Returns:
'   Boolean - False when the page failed (no network, DNS, an HTTP
'             error, or cancelled by another navigation)
'
' Usage:
'   If pane.IsPageLoaded And Not pane.LastNavSucceeded Then ...
'=======================================================
Public Property Get LastNavSucceeded() As Boolean
    LastNavSucceeded = m_navSucceeded
End Property

'=======================================================
' Property Get: LastNavErrorStatus
' Purpose: The WebErrorStatus of the last completed navigation that failed
'
' Description:
'   args.get_WebErrorStatus (vtable 4), read only when the navigation failed; 0 after a
'   success. COREWEBVIEW2_WEB_ERROR_STATUS values include 8 (invalid server response), 9
'   (CONNECTION_ABORTED), 10 (connection reset) and 14 (OPERATION_CANCELED, documented
'   for a navigation the host cancelled). 9 is no proof of failure: a page that is
'   showing and is replaced by a navigation its script starts completes with 9, and so
'   do a download and a 204 response. NewerNavPending tells the two apart.
'
' Returns:
'   Long - the status, or 0
'
' Usage:
'   If pane.LastNavErrorStatus = 14 Then ...   ' cancelled
'=======================================================
Public Property Get LastNavErrorStatus() As Long
    LastNavErrorStatus = m_navErrorStatus
End Property

'=======================================================
' Property Get: NewerNavPending
' Purpose: Whether a navigation that started after the last completed one is still under way
'
' Description:
'   Compares the NavigationId of the last NavigationStarting with that of the last
'   NavigationCompleted. A server redirect keeps its id, so it does not count; a
'   same-document navigation raises no NavigationStarting. WebView2 raises the new
'   navigation's NavigationStarting before the replaced one's NavigationCompleted
'   (Microsoft Learn, "Navigation events for WebView2 apps"; 11 of 11 measured), so read
'   after a failed completion, True means the failure is a page being replaced, and the
'   newer navigation completes in its turn. A navigation the host cancels completes with
'   14 under its own NavigationId, so this is False then. False too when either id could
'   not be read. Needs View_AddNavigationStarting and View_AddNavigationCompleted
'   (Wv2Browser registers both on every tab).
'
' Returns:
'   Boolean - True while a newer navigation is pending
'
' Usage:
'   If pane.IsPageLoaded And Not pane.LastNavSucceeded And pane.NewerNavPending Then ...   ' keep waiting
'=======================================================
Public Property Get NewerNavPending() As Boolean
    If m_startedNavId = 0 Or m_navId = 0 Then Exit Property   ' an id not read: as before 1.6
    NewerNavPending = (m_startedNavId <> m_navId)
End Property

'=======================================================
' Property Get: DocumentTitle
' Purpose: The cached title of the page shown in this pane
'
' Description:
'   Updated by View_OnDocumentTitleChanged, so the title follows the
'   pane even when tab indexes move. Wv2TabBar reads it through
'   Wv2Browser.PaneAt(i).DocumentTitle.
'
' Returns:
'   String - the latest title; "" until the first DocumentTitleChanged
'
' Usage:
'   t = pane.DocumentTitle
'=======================================================
Public Property Get DocumentTitle() As String
    DocumentTitle = m_title
End Property

'=======================================================
' Property Get: IsSettings
' Purpose: Whether this pane is the browser's settings tab
'
' Description:
'   Wv2Browser.OpenSettingsTab sets it, and looks for it before it
'   opens another settings tab (a closed tab leaves the tab list, so
'   the search doubles as a liveness check).
'
' Returns:
'   Boolean - True for the settings tab; False by default
'
' Usage:
'   If pane.IsSettings Then ActivateTab i
'=======================================================
Public Property Get IsSettings() As Boolean
    IsSettings = m_isSettings
End Property

'=======================================================
' Property Let: IsSettings
' Purpose: Mark this pane as the settings tab (or not)
'
' Parameters:
'   value - True for the settings tab. Required.
'
' Usage:
'   pane.IsSettings = True     ' Wv2Browser.OpenSettingsTab
'=======================================================
Public Property Let IsSettings(ByVal Value As Boolean)
    m_isSettings = Value
End Property

'=======================================================
' Function: Ctrl_PutBounds
' Purpose: Set the WebView2's rectangle in the host window
'
' Description:
'   ICoreWebView2Controller::put_Bounds (vtable 6), passed as
'   VarPtr(bounds) (verified in practice by tarboh).
'
' Parameters:
'   bounds - the client rectangle of the host window, from (0, 0)
'            (GetClientRect). Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER (&H80004003) with no controller
'
' Usage:
'   hr = pane.Ctrl_PutBounds(rc)
'=======================================================
Public Function Ctrl_PutBounds(ByRef bounds As WV2_RECT) As Long
    If m_pCtrl = 0 Then
        Ctrl_PutBounds = &H80004003
        Exit Function
    End If
    Ctrl_PutBounds = Wv2Dcf(m_pCtrl, 6, "Ctrl.put_Bounds", VarPtr(bounds))
End Function

'=======================================================
' Function: Ctrl_PutIsVisible
' Purpose: Show or hide the WebView2
'
' Description:
'   ICoreWebView2Controller::put_IsVisible (vtable 4). The argument
'   is a Win32 BOOL, so VBA True (-1) is passed as 1. Wv2Browser's
'   ActivateTab keeps only the active tab visible.
'
' Parameters:
'   visible - True to show, False to hide. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no controller
'
' Usage:
'   hr = pane.Ctrl_PutIsVisible(False)
'=======================================================
Public Function Ctrl_PutIsVisible(ByVal visible As Boolean) As Long
    If m_pCtrl = 0 Then
        Ctrl_PutIsVisible = &H80004003
        Exit Function
    End If
    Dim b As Long
    If visible Then b = 1 Else b = 0
    Ctrl_PutIsVisible = Wv2Dcf(m_pCtrl, 4, "Ctrl.put_IsVisible", b)
End Function

'=======================================================
' Function: Ctrl_GetCoreWebView2
' Purpose: Fetch the controller's ICoreWebView2 into m_pView
'
' Description:
'   ICoreWebView2Controller::get_CoreWebView2 (vtable 25). The
'   pointer comes back already AddRef'd; Class_Terminate or
'   Ctrl_Close releases it. A previous m_pView is released first
'   (meant to be called once, after IsReady).
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no controller
'
' Usage:
'   hr = pane.Ctrl_GetCoreWebView2()
'=======================================================
Public Function Ctrl_GetCoreWebView2() As Long
    If m_pCtrl = 0 Then
        Ctrl_GetCoreWebView2 = &H80004003
        Exit Function
    End If

    If m_pView <> 0 Then
        ComRelease m_pView
        m_pView = 0
    End If

    Dim pv As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(m_pCtrl, 25, "Ctrl.get_CoreWebView2", VarPtr(pv))
    If hr = 0 Then
        m_pView = pv
    End If
    Ctrl_GetCoreWebView2 = hr
End Function

'=======================================================
' Function: View_Navigate
' Purpose: Navigate the view to a URL
'
' Description:
'   ICoreWebView2::Navigate (vtable 5); clears IsPageLoaded first.
'   The page has loaded when NavigationCompleted arrives. Navigate
'   always sends a GET.
'
' Parameters:
'   url - the absolute URL. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_Navigate("https://example.com")
'=======================================================
Public Function View_Navigate(ByVal url As String) As Long
    If m_pView = 0 Then
        View_Navigate = &H80004003
        Exit Function
    End If
    m_pageLoaded = False
    View_Navigate = Wv2Dcf(m_pView, 5, "View.Navigate", StrPtr(url))
End Function

'=======================================================
' Function: View_AddNavigationStarting
' Purpose: Register the NavigationStarting event handler
'
' Description:
'   The model for every handler registration: acquire a
'   ComCallbackHandler (HK_NavigationStarting, owner Me), call
'   ICoreWebView2::add_NavigationStarting (vtable 7) with h.Slot +
'   VTABLE_OBJ_OFFSET and the address of a token, and keep the token
'   and handler in the persistent arrays. Does nothing if already
'   registered. On failure the handler is dropped (its slot is left
'   to the sentinel mechanism of Tools_Wv2Thunks).
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED (&H8000FFFF) when no handler is free
'
' Usage:
'   hr = pane.View_AddNavigationStarting()  ' -> View_OnNavigationStarting
'=======================================================
Public Function View_AddNavigationStarting() As Long
    If m_pView = 0 Then
        View_AddNavigationStarting = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_NavigationStarting) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddNavigationStarting: already registered, skipped"
        View_AddNavigationStarting = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_NavigationStarting, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNavigationStarting: could not acquire a handler"
        View_AddNavigationStarting = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 7, "View.add_NavigationStarting", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNavigationStarting: add_NavigationStarting failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddNavigationStarting = hr
        Exit Function
    End If

    m_persistentTokens(HK_NavigationStarting) = token
    Set m_persistentHandlers(HK_NavigationStarting) = h
    Debug.Print "Wv2Pane.View_AddNavigationStarting OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddNavigationStarting = 0
End Function

'=======================================================
' Function: View_RemoveNavigationStarting
' Purpose: Unregister the NavigationStarting event handler
'
' Description:
'   remove_NavigationStarting (vtable 8) with the saved token; the
'   pane drops its handler and token whether or not that succeeds.
'   Not needed before teardown: Class_Terminate removes all handlers.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveNavigationStarting()
'=======================================================
Public Function View_RemoveNavigationStarting() As Long
    If m_pView = 0 Then
        View_RemoveNavigationStarting = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_NavigationStarting) Is Nothing Then
        View_RemoveNavigationStarting = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 8, "View.remove_NavigationStarting", _
             m_persistentTokens(HK_NavigationStarting))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveNavigationStarting: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveNavigationStarting OK"
    End If

    Set m_persistentHandlers(HK_NavigationStarting) = Nothing
    m_persistentTokens(HK_NavigationStarting) = 0^

    View_RemoveNavigationStarting = hr
End Function

'=======================================================
' Sub: View_OnNavigationStarting
' Purpose: Receive NavigationStarting, with the in-callback guard around it
'
' Description:
'   Raises m_inCallback, runs View_OnNavigationStarting_Core, and
'   lowers it again on every path. An error from Core is logged and
'   raised again (not swallowed), after the counter is restored.
'   Must stay Public (called late-bound).
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NavigationStartingEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises NavigationStarting
'=======================================================
Public Sub View_OnNavigationStarting(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnNavigationStarting_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnNavigationStarting: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnNavigationStarting_Core
' Purpose: Log the URL a navigation is starting to, and let the navigation sink cancel it
'
' Description:
'   Reads args.get_Uri (vtable 3) and prints it; warns when pSender
'   is not m_pView. Does not keep args (no AddRef needed). With a
'   navigation sink (SetNavSink), asks its OnPaneNavigationStarting
'   and, when that returns True, cancels the navigation
'   (args.put_Cancel, vtable 8). A sink that fails, or a put_Cancel
'   that fails, is logged and the navigation goes ahead.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NavigationStartingEventArgs; 0 is skipped.
'           Required.
'
' Usage:
'   View_OnNavigationStarting_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnNavigationStarting_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnNavigationStarting: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNavigationStarting_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    If pArgs = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNavigationStarting_Core: pArgs is 0, URL not read"
        Exit Sub
    End If

    Dim url As String
    Dim CancelNav As Boolean
    Dim HrCancel As Long
    url = Wv2GetStringProperty(pArgs, 3, "NavStartingArgs.get_Uri")
    Debug.Print "  -> target URL: " & url
    m_startedNavId = GetLongLongProperty(pArgs, NAV_START_ARGS_GET_NAV_ID, "NavStartingArgs.get_NavigationId")
    m_navStartUrl = url
    m_navStartT = Timer

    If m_navSink Is Nothing Then Exit Sub
    On Error GoTo SinkFailed
    CancelNav = m_navSink.OnPaneNavigationStarting(Me, url)
    On Error GoTo 0
    If Not CancelNav Then Exit Sub
    HrCancel = Wv2Dcf(pArgs, NAV_START_ARGS_PUT_CANCEL, "NavStartingArgs.put_Cancel", 1&)
    If HrCancel <> 0 Then
        LogIt LOG_ERROR, "View_OnNavigationStarting", "put_Cancel failed, HRESULT &H" & Hex(HrCancel) & _
            "; the navigation to " & url & " goes ahead"
    End If
    Exit Sub
SinkFailed:
    LogIt LOG_ERROR, "View_OnNavigationStarting", "The navigation sink failed - error " & Err.Number & _
        ": " & Err.Description & "; the navigation to " & url & " goes ahead"
End Sub

'=======================================================
' Function: View_AddNavigationCompleted
' Purpose: Register the NavigationCompleted event handler
'
' Description:
'   As View_AddNavigationStarting, with HK_NavigationCompleted and
'   add_NavigationCompleted (vtable 15). Needed for IsPageLoaded and
'   the URL notifications to Wv2Browser.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED when no handler is free
'
' Usage:
'   hr = pane.View_AddNavigationCompleted()
'=======================================================
Public Function View_AddNavigationCompleted() As Long
    If m_pView = 0 Then
        View_AddNavigationCompleted = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_NavigationCompleted) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddNavigationCompleted: already registered, skipped"
        View_AddNavigationCompleted = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_NavigationCompleted, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNavigationCompleted: could not acquire a handler"
        View_AddNavigationCompleted = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 15, "View.add_NavigationCompleted", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNavigationCompleted: add_NavigationCompleted failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddNavigationCompleted = hr
        Exit Function
    End If

    m_persistentTokens(HK_NavigationCompleted) = token
    Set m_persistentHandlers(HK_NavigationCompleted) = h
    Debug.Print "Wv2Pane.View_AddNavigationCompleted OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddNavigationCompleted = 0
End Function

'=======================================================
' Function: View_RemoveNavigationCompleted
' Purpose: Unregister the NavigationCompleted event handler
'
' Description:
'   remove_NavigationCompleted (vtable 16); the pane drops its handler
'   and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveNavigationCompleted()
'=======================================================
Public Function View_RemoveNavigationCompleted() As Long
    If m_pView = 0 Then
        View_RemoveNavigationCompleted = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_NavigationCompleted) Is Nothing Then
        View_RemoveNavigationCompleted = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 16, "View.remove_NavigationCompleted", _
             m_persistentTokens(HK_NavigationCompleted))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveNavigationCompleted: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveNavigationCompleted OK"
    End If

    Set m_persistentHandlers(HK_NavigationCompleted) = Nothing
    m_persistentTokens(HK_NavigationCompleted) = 0^

    View_RemoveNavigationCompleted = hr
End Function

'=======================================================
' Sub: View_OnNavigationCompleted
' Purpose: Receive NavigationCompleted, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View_OnNavigationCompleted_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NavigationCompletedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises NavigationCompleted
'=======================================================
Public Sub View_OnNavigationCompleted(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnNavigationCompleted_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnNavigationCompleted: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnNavigationCompleted_Core
' Purpose: Mark the page loaded and tell Wv2Browser the new URL state
'
' Description:
'   Logs args.get_IsSuccess (vtable 3) and keeps it (LastNavSucceeded),
'   with get_WebErrorStatus (vtable 4) when it failed
'   (LastNavErrorStatus); sets IsPageLoaded (whether the navigation
'   succeeded or not) and calls NotifyUrlState - also on the early
'   path when pArgs is 0, taken as a success.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NavigationCompletedEventArgs; may be 0.
'           Required.
'
' Usage:
'   View_OnNavigationCompleted_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnNavigationCompleted_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnNavigationCompleted: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNavigationCompleted_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    If pArgs = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNavigationCompleted_Core: pArgs is 0, IsSuccess not read"
        m_navSucceeded = True
        m_navErrorStatus = 0
        m_navId = m_startedNavId
        m_pageLoaded = True
        LogNavCompleted pSender
        NotifyUrlState pSender
        Exit Sub
    End If

    Dim isOk As Boolean
    isOk = Wv2GetBoolProperty(pArgs, 3, "NavCompletedArgs.get_IsSuccess")
    Debug.Print "  -> isSuccess: " & isOk

    m_navSucceeded = isOk
    m_navErrorStatus = 0
    If Not isOk Then m_navErrorStatus = Wv2GetLongProperty(pArgs, 4, "NavCompletedArgs.get_WebErrorStatus")
    m_navId = GetLongLongProperty(pArgs, NAV_DONE_ARGS_GET_NAV_ID, "NavCompletedArgs.get_NavigationId")
    m_pageLoaded = True

    LogNavCompleted pSender
    NotifyUrlState pSender
End Sub

'=======================================================
' Sub: LogNavCompleted
' Purpose: Log one line for a completed navigation
'
' Description:
'   Called by View_OnNavigationCompleted_Core once m_navSucceeded,
'   m_navErrorStatus and m_navId are set. Logs, at LogI, whether the
'   page loaded or failed (with its WebErrorStatus), the seconds since
'   its NavigationStarting (left out when none was seen) and the page
'   the view now shows (get_Source; the address asked for when that
'   cannot be read). about:blank is not logged: Wv2Browser sends every
'   pane there when it shuts down. Never raises.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised NavigationCompleted; 0 uses
'             the address asked for. Required.
'
' Usage:
'   LogNavCompleted pSender   ' from View_OnNavigationCompleted_Core
'=======================================================
Private Sub LogNavCompleted(ByVal pSender As LongPtr)
    Dim Shown As String
    Dim Secs As Single
    Dim Text As String

    On Error GoTo Failed
    If pSender <> 0 Then Shown = Wv2GetStringProperty(pSender, 4, "View.get_Source")
    If Len(Shown) = 0 Then Shown = m_navStartUrl
    If LCase$(Shown) = "about:blank" Then Exit Sub
    If m_navSucceeded Then
        Text = "page loaded"
    Else
        Text = "page failed, WebErrorStatus " & m_navErrorStatus
    End If
    If m_navStartT <> 0 Then
        Secs = Timer - m_navStartT
        If Secs < 0 Then Secs = Secs + 86400       ' Timer went back to 0 at midnight
        Text = Text & " in " & Format$(Secs, "0.00") & " s"
    End If
    Tools_Wv2Log.LogI "Wv2Pane.NavigationCompleted: " & Text & " (navigation " & m_navId & "): " & Shown
    Exit Sub
Failed:
    Tools_Wv2Log.LogW "Wv2Pane.NavigationCompleted: not logged - error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: NotifyUrlState
' Purpose: Send the view's URL and back / forward state to Wv2Browser
'
' Description:
'   Reads get_Source (vtable 4), get_CanGoBack (38) and
'   get_CanGoForward (39) from pSender and calls
'   m_browser.NotifyUrlChanged, which raises TabUrlChanged for the
'   navigation bar. The pane does not know whether anyone listens.
'   Sending the same state twice (NavigationCompleted and
'   HistoryChanged) is harmless: the bar redraws from the whole state.
'   Does nothing without a browser or with pSender 0.
'
' Parameters:
'   pSender - the ICoreWebView2 to read. Required.
'
' Usage:
'   NotifyUrlState pSender
'=======================================================
Private Sub NotifyUrlState(ByVal pSender As LongPtr)
    If m_browser Is Nothing Then Exit Sub
    If pSender = 0 Then Exit Sub

    Dim url As String
    url = Wv2GetStringProperty(pSender, 4, "View.get_Source")
    Dim canBack As Boolean
    canBack = Wv2GetBoolProperty(pSender, 38, "View.get_CanGoBack")
    Dim canFwd As Boolean
    canFwd = Wv2GetBoolProperty(pSender, 39, "View.get_CanGoForward")

    m_browser.NotifyUrlChanged Me, url, canBack, canFwd
End Sub

'=======================================================
' Function: View_AddDocumentTitleChanged
' Purpose: Register the DocumentTitleChanged event handler
'
' Description:
'   As View_AddNavigationStarting, with HK_DocumentTitleChanged and
'   add_DocumentTitleChanged (vtable 46). Keeps DocumentTitle current.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED when no handler is free
'
' Usage:
'   hr = pane.View_AddDocumentTitleChanged()
'=======================================================
Public Function View_AddDocumentTitleChanged() As Long
    If m_pView = 0 Then
        View_AddDocumentTitleChanged = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_DocumentTitleChanged) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddDocumentTitleChanged: already registered, skipped"
        View_AddDocumentTitleChanged = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_DocumentTitleChanged, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddDocumentTitleChanged: could not acquire a handler"
        View_AddDocumentTitleChanged = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 46, "View.add_DocumentTitleChanged", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddDocumentTitleChanged: add_DocumentTitleChanged failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddDocumentTitleChanged = hr
        Exit Function
    End If

    m_persistentTokens(HK_DocumentTitleChanged) = token
    Set m_persistentHandlers(HK_DocumentTitleChanged) = h
    Debug.Print "Wv2Pane.View_AddDocumentTitleChanged OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddDocumentTitleChanged = 0
End Function

'=======================================================
' Function: View_RemoveDocumentTitleChanged
' Purpose: Unregister the DocumentTitleChanged event handler
'
' Description:
'   remove_DocumentTitleChanged (vtable 47); the pane drops its
'   handler and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveDocumentTitleChanged()
'=======================================================
Public Function View_RemoveDocumentTitleChanged() As Long
    If m_pView = 0 Then
        View_RemoveDocumentTitleChanged = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_DocumentTitleChanged) Is Nothing Then
        View_RemoveDocumentTitleChanged = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 47, "View.remove_DocumentTitleChanged", _
             m_persistentTokens(HK_DocumentTitleChanged))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveDocumentTitleChanged: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveDocumentTitleChanged OK"
    End If

    Set m_persistentHandlers(HK_DocumentTitleChanged) = Nothing
    m_persistentTokens(HK_DocumentTitleChanged) = 0^

    View_RemoveDocumentTitleChanged = hr
End Function

'=======================================================
' Sub: View_OnDocumentTitleChanged
' Purpose: Receive DocumentTitleChanged, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View_OnDocumentTitleChanged_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - IUnknown, carries no data. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises DocumentTitleChanged
'=======================================================
Public Sub View_OnDocumentTitleChanged(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnDocumentTitleChanged_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnDocumentTitleChanged: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnDocumentTitleChanged_Core
' Purpose: Cache the new title and tell Wv2Browser
'
' Description:
'   The args carry nothing, so the title is read from the sender
'   (get_DocumentTitle, vtable 48), stored for DocumentTitle and
'   passed to m_browser.NotifyTitleChanged when a browser is set.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - not used. Required.
'
' Usage:
'   View_OnDocumentTitleChanged_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnDocumentTitleChanged_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnDocumentTitleChanged: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnDocumentTitleChanged_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    Dim title As String
    title = Wv2GetStringProperty(pSender, 48, "View.get_DocumentTitle")
    Debug.Print "  -> title: " & title

    m_title = title

    If Not m_browser Is Nothing Then
        m_browser.NotifyTitleChanged Me, title
    End If
End Sub

'=======================================================
' Function: View_AddWebMessageReceived
' Purpose: Register the WebMessageReceived event handler (page -> VBA)
'
' Description:
'   As View_AddNavigationStarting, with HK_WebMessageReceived and
'   add_WebMessageReceived (vtable 34). The page sends with
'   window.chrome.webview.postMessage(text); messages arrive in
'   View_OnWebMessageReceived and go on to the sink (SetWebMsgSink).
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED when no handler is free
'
' Usage:
'   hr = pane.View_AddWebMessageReceived()
'=======================================================
Public Function View_AddWebMessageReceived() As Long
    If m_pView = 0 Then
        View_AddWebMessageReceived = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_WebMessageReceived) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddWebMessageReceived: already registered, skipped"
        View_AddWebMessageReceived = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_WebMessageReceived, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddWebMessageReceived: could not acquire a handler"
        View_AddWebMessageReceived = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 34, "View.add_WebMessageReceived", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddWebMessageReceived: add_WebMessageReceived failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddWebMessageReceived = hr
        Exit Function
    End If

    m_persistentTokens(HK_WebMessageReceived) = token
    Set m_persistentHandlers(HK_WebMessageReceived) = h
    Debug.Print "Wv2Pane.View_AddWebMessageReceived OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddWebMessageReceived = 0
End Function

'=======================================================
' Function: View_RemoveWebMessageReceived
' Purpose: Unregister the WebMessageReceived event handler
'
' Description:
'   remove_WebMessageReceived (vtable 35); the pane drops its handler
'   and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveWebMessageReceived()
'=======================================================
Public Function View_RemoveWebMessageReceived() As Long
    If m_pView = 0 Then
        View_RemoveWebMessageReceived = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_WebMessageReceived) Is Nothing Then
        View_RemoveWebMessageReceived = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 35, "View.remove_WebMessageReceived", _
             m_persistentTokens(HK_WebMessageReceived))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveWebMessageReceived: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveWebMessageReceived OK"
    End If

    Set m_persistentHandlers(HK_WebMessageReceived) = Nothing
    m_persistentTokens(HK_WebMessageReceived) = 0^

    View_RemoveWebMessageReceived = hr
End Function

'=======================================================
' Sub: View_OnWebMessageReceived
' Purpose: Receive WebMessageReceived, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View_OnWebMessageReceived_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2WebMessageReceivedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises WebMessageReceived
'=======================================================
Public Sub View_OnWebMessageReceived(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnWebMessageReceived_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnWebMessageReceived: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnWebMessageReceived_Core
' Purpose: Read a message from the page and pass it to the sink
'
' Description:
'   Reads args.get_Source (vtable 3) and TryGetWebMessageAsString (5),
'   then calls m_webMsgSink.OnPaneWebMessage Me, source, msg when a
'   sink is set (late-bound: a sink without that method raises a
'   run-time error). A message posted as an object, not a string,
'   comes through as "" (get_WebMessageAsJson, 4, is not used).
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2WebMessageReceivedEventArgs; 0 is skipped.
'           Required.
'
' Usage:
'   View_OnWebMessageReceived_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnWebMessageReceived_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnWebMessageReceived: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnWebMessageReceived_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    If pArgs = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnWebMessageReceived_Core: pArgs is 0, message not read"
        Exit Sub
    End If

    Dim source As String
    source = Wv2GetStringProperty(pArgs, 3, "WebMsgArgs.get_Source")
    Debug.Print "  -> source: " & source

    Dim msg As String
    msg = Wv2GetStringProperty(pArgs, 5, "WebMsgArgs.TryGetWebMessageAsString")
    Debug.Print "  -> message: " & msg

    If Not m_webMsgSink Is Nothing Then
        m_webMsgSink.OnPaneWebMessage Me, source, msg
    End If
End Sub

'=======================================================
' Function: View_AddNewWindowRequested
' Purpose: Register the NewWindowRequested event handler
'
' Description:
'   As View_AddNavigationStarting, with HK_NewWindowRequested and
'   add_NewWindowRequested (vtable 44). Raised for target="_blank"
'   links, window.open and Ctrl+click; View_OnNewWindowRequested
'   decides where the new page opens.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED when no handler is free
'
' Usage:
'   hr = pane.View_AddNewWindowRequested()
'=======================================================
Public Function View_AddNewWindowRequested() As Long
    If m_pView = 0 Then
        View_AddNewWindowRequested = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_NewWindowRequested) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddNewWindowRequested: already registered, skipped"
        View_AddNewWindowRequested = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_NewWindowRequested, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNewWindowRequested: could not acquire a handler"
        View_AddNewWindowRequested = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 44, "View.add_NewWindowRequested", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddNewWindowRequested: add_NewWindowRequested failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddNewWindowRequested = hr
        Exit Function
    End If

    m_persistentTokens(HK_NewWindowRequested) = token
    Set m_persistentHandlers(HK_NewWindowRequested) = h
    Debug.Print "Wv2Pane.View_AddNewWindowRequested OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddNewWindowRequested = 0
End Function

'=======================================================
' Function: View_RemoveNewWindowRequested
' Purpose: Unregister the NewWindowRequested event handler
'
' Description:
'   remove_NewWindowRequested (vtable 45); the pane drops its handler
'   and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveNewWindowRequested()
'=======================================================
Public Function View_RemoveNewWindowRequested() As Long
    If m_pView = 0 Then
        View_RemoveNewWindowRequested = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_NewWindowRequested) Is Nothing Then
        View_RemoveNewWindowRequested = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 45, "View.remove_NewWindowRequested", _
             m_persistentTokens(HK_NewWindowRequested))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveNewWindowRequested: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveNewWindowRequested OK"
    End If

    Set m_persistentHandlers(HK_NewWindowRequested) = Nothing
    m_persistentTokens(HK_NewWindowRequested) = 0^

    View_RemoveNewWindowRequested = hr
End Function

'=======================================================
' Sub: View_OnNewWindowRequested
' Purpose: Receive NewWindowRequested, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View_OnNewWindowRequested_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NewWindowRequestedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises NewWindowRequested
'=======================================================
Public Sub View_OnNewWindowRequested(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnNewWindowRequested_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnNewWindowRequested: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnNewWindowRequested_Core
' Purpose: Decide where a requested new window opens
'
' Description:
'   Reads the URL (args.get_Uri, vtable 3) and offers it to the
'   navigation sink first (NewWindowTakenBySink): when the sink takes
'   it, put_Handled (6) = 1 and nothing more. Otherwise by
'   m_browser.NewWindowMode (legacy when no browser is set):
'   - popup (1): returns without put_Handled; the runtime opens its
'     own window and the original request (a POST too) goes on there.
'     That window is not managed here.
'   - prewarm (2): claims a spare tab's view from Wv2Browser and
'     passes it to args.put_NewWindow (4), so the runtime loads the
'     original request, POST body included, in a tab of our own;
'     put_Handled (6) as well when SetHandledWithNewWindow is True;
'     the tab is adopted later through RequestAdoptPrewarmedAsync.
'     No spare tab: asks for a refill and falls through to legacy;
'     put_NewWindow failing: releases the claim and falls through.
'   - legacy (0): put_Handled (6) = 1 to stop WebView2's own window,
'     then m_browser.RequestNewTabAsync url (always a GET: a POST
'     link gets 405). Without a browser: View_Navigate in this view.
'   Nothing waits here: opening a tab directly would wait for a
'   ControllerCompleted that WebView2 holds back until this handler
'   returns, so the work is handed to a timer. An empty URL ends the
'   legacy path before put_Handled.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2NewWindowRequestedEventArgs; 0 is skipped.
'           Required.
'
' Usage:
'   View_OnNewWindowRequested_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnNewWindowRequested_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnNewWindowRequested: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNewWindowRequested_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    If pArgs = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNewWindowRequested_Core: pArgs is 0, URL not read"
        Exit Sub
    End If

    Dim url As String
    Dim hrSink As Long
    url = Wv2GetStringProperty(pArgs, 3, "NewWindowReqArgs.get_Uri")
    Debug.Print "  -> new window requested, URL: " & url

    If NewWindowTakenBySink(url) Then
        hrSink = Wv2Dcf(pArgs, 6, "NewWindowReqArgs.put_Handled", 1&)
        If hrSink <> 0 Then
            LogIt LOG_ERROR, "View_OnNewWindowRequested", "put_Handled failed, HRESULT &H" & Hex(hrSink) & _
                "; WebView2 opens a window of its own for " & url
        End If
        Exit Sub
    End If

    Dim nwMode As Long
    nwMode = NWM_LEGACY
    If Not (m_browser Is Nothing) Then nwMode = m_browser.NewWindowMode

    If nwMode = NWM_POPUP Then
        Debug.Print "  [popup mode] put_Handled not set, the runtime handles the request"
        Debug.Print "    (if a popup opens, the original request went on = POST kept)"
        Debug.Print "    Note: no tab of our own is created. Close the popup by hand."
        Exit Sub

    ElseIf nwMode = NWM_PREWARM Then
        Dim pNew As LongPtr
        pNew = m_browser.ClaimPrewarmViewPtr()

        If pNew = 0 Then
            Tools_Wv2Log.LogW "Wv2Pane.View_OnNewWindowRequested_Core: [prewarm] no spare tab available, falling back to the legacy path"
            Debug.Print "    -> this navigation becomes a GET (a POST link gets 405). Refill requested."
            m_browser.RequestPrewarmAsync
        Else
            Dim hrNw As Long
            hrNw = Wv2Dcf(pArgs, 4, "NewWindowReqArgs.put_NewWindow", pNew)

            If hrNw <> 0 Then
                Tools_Wv2Log.LogE "Wv2Pane.View_OnNewWindowRequested_Core: [prewarm] put_NewWindow failed hr=&H" & Hex(hrNw) & _
                            " -> falling back to the legacy path*"
                m_browser.ReleasePrewarmClaim
            Else
                Debug.Print "  [prewarm] put_NewWindow OK (spare tab View=" & pNew & ")"

                If m_browser.SetHandledWithNewWindow Then
                    hrNw = Wv2Dcf(pArgs, 6, "NewWindowReqArgs.put_Handled", 1&)
                    If hrNw <> 0 Then
                        Tools_Wv2Log.LogE "Wv2Pane.View_OnNewWindowRequested_Core: put_Handled failed hr=&H" & Hex(hrNw)
                    Else
                        Debug.Print "    put_Handled OK (together with put_NewWindow)"
                    End If
                Else
                    Debug.Print "    put_Handled not set (SetHandledWithNewWindow = False)"
                End If

                m_browser.RequestAdoptPrewarmedAsync url
                Exit Sub
            End If
        End If
    End If

    If url = "" Then
        Debug.Print "  url is empty, put_Handled / View_Navigate skipped"
        Exit Sub
    End If

    Dim hr As Long
    hr = Wv2Dcf(pArgs, 6, "NewWindowReqArgs.put_Handled", 1&)
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnNewWindowRequested_Core: put_Handled failed hr=&H" & Hex(hr) & _
                    " (WebView2 will open a new window of its own)"
    Else
        Debug.Print "  put_Handled OK (new window suppressed)"
    End If

    If m_browser Is Nothing Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnNewWindowRequested_Core: m_browser not set (SetBrowser not called). Falling back to " & _
                    "Navigate in the same View."
        hr = View_Navigate(url)
        If hr <> 0 Then Debug.Print "  View_Navigate failed hr=&H" & Hex(hr)
        Exit Sub
    End If

    m_browser.RequestNewTabAsync url
    Debug.Print "  new tab handed to the timer (RequestNewTabAsync): " & url
End Sub

'=======================================================
' Function: NewWindowTakenBySink
' Purpose: Offer a requested new window to the navigation sink
'
' Description:
'   Calls m_navSink.OnPaneNewWindowRequested(Me, uri) late-bound, inside
'   the NewWindowRequested callback, so the sink must not wait. No sink,
'   or a sink without that method (error 438), gives False and the
'   request goes on as before. Any other error is logged and gives False.
'
' Parameters:
'   Uri - the address the new window asks for; may be "". Required.
'
' Returns:
'   Boolean - True when the sink has taken the request
'
' Usage:
'   If NewWindowTakenBySink(url) Then ...   ' View_OnNewWindowRequested_Core
'=======================================================
Private Function NewWindowTakenBySink(ByVal Uri As String) As Boolean
    Const ERR_NO_METHOD As Long = 438

    If m_navSink Is Nothing Then Exit Function
    On Error GoTo SinkFailed
    NewWindowTakenBySink = m_navSink.OnPaneNewWindowRequested(Me, Uri)
    Exit Function
SinkFailed:
    If Err.Number <> ERR_NO_METHOD Then
        LogIt LOG_ERROR, "NewWindowTakenBySink", "The navigation sink failed - error " & Err.Number & _
            ": " & Err.Description & "; the new window for " & Uri & " goes ahead"
    End If
    NewWindowTakenBySink = False
End Function

'=======================================================
' Sub: SetBrowser
' Purpose: Give the pane a back reference to the Wv2Browser that owns it
'
' Description:
'   Lets the event receivers call the browser (new tabs, title and URL
'   notifications, the NewWindowMode). This makes a reference cycle
'   (browser tab list <-> pane), which VBA never frees by itself:
'   Wv2Browser.Shutdown must call ClearBrowserRef.
'
' Parameters:
'   browser - the owning Wv2Browser. Required.
'
' Usage:
'   pane.SetBrowser Me      ' in Wv2Browser.AddTab
'=======================================================
Public Sub SetBrowser(ByVal browser As Wv2Browser)
    Set m_browser = browser
End Sub

'=======================================================
' Sub: ClearBrowserRef
' Purpose: Break the back references (browser, web-message sink, navigation sink)
'
' Description:
'   Sets m_browser, m_webMsgSink, m_navSink, m_faviconSink and m_keySink to Nothing
'   so the pane and the browser can be freed. Without it they leak.
'
' Usage:
'   pane.ClearBrowserRef    ' in Wv2Browser.Shutdown
'=======================================================
Public Sub ClearBrowserRef()
    Set m_browser = Nothing
    Set m_webMsgSink = Nothing
    Set m_navSink = Nothing
    Set m_faviconSink = Nothing
    Set m_keySink = Nothing
End Sub

'=======================================================
' Sub: SetFaviconSink
' Purpose: Set the object that receives this pane's favicon
'
' Description:
'   Each favicon GetFavicon delivers goes to
'   sink.OnPaneFavicon(pane, bytes), bytes a Byte array holding a PNG,
'   called late-bound inside the GetFavicon callback: the sink must not
'   wait there. Needs View15_AddFaviconChanged. A back reference, cut by
'   ClearBrowserRef or ClearFaviconSink.
'
' Parameters:
'   sink - an object with a Public OnPaneFavicon method. Required.
'
' Usage:
'   pane.SetFaviconSink Me   ' in frmWv2Browser
'=======================================================
Public Sub SetFaviconSink(ByVal sink As Object)
    Set m_faviconSink = sink
End Sub

'=======================================================
' Sub: ClearFaviconSink
' Purpose: Remove the favicon sink
'
' Usage:
'   pane.ClearFaviconSink
'=======================================================
Public Sub ClearFaviconSink()
    Set m_faviconSink = Nothing
End Sub

'=======================================================
' Sub: SetKeySink
' Purpose: Set the object that is offered this pane's shortcut keys
'
' Description:
'   Each key press WebView2 reports as an accelerator (a key with Ctrl or
'   Alt, or one that types nothing) goes to sink.OnPaneKeyDown(pane,
'   virtualKey, ctrlDown, shiftDown, altDown) As Boolean, called
'   late-bound inside the callback: True takes the key, so neither the
'   page nor Edge gets it. The sink must not wait there, nor close the
'   window: it starts a timer for that. Needs
'   Ctrl_AddAcceleratorKeyPressed. A back reference, cut by
'   ClearBrowserRef or ClearKeySink.
'
' Parameters:
'   sink - an object with a Public OnPaneKeyDown method. Required.
'
' Usage:
'   pane.SetKeySink Me   ' in frmWv2Browser, with CloseKeys
'=======================================================
Public Sub SetKeySink(ByVal sink As Object)
    Set m_keySink = sink
End Sub

'=======================================================
' Sub: ClearKeySink
' Purpose: Remove the key sink
'
' Usage:
'   pane.ClearKeySink
'=======================================================
Public Sub ClearKeySink()
    Set m_keySink = Nothing
End Sub

'=======================================================
' Function: Ctrl_AddAcceleratorKeyPressed
' Purpose: Register the AcceleratorKeyPressed event handler
'
' Description:
'   As View_AddNavigationStarting, with HK_AcceleratorKeyPressed and
'   ICoreWebView2Controller::add_AcceleratorKeyPressed (vtable 19). The
'   keys go to the key sink (SetKeySink).
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          controller; E_UNEXPECTED when no handler is free
'
' Usage:
'   pane.SetKeySink Me: hr = pane.Ctrl_AddAcceleratorKeyPressed()
'=======================================================
Public Function Ctrl_AddAcceleratorKeyPressed() As Long
    Dim h As ComCallbackHandler
    Dim token As LongLong
    Dim hr As Long

    If m_pCtrl = 0 Then
        Ctrl_AddAcceleratorKeyPressed = &H80004003
        Exit Function
    End If
    If Not (m_persistentHandlers(HK_AcceleratorKeyPressed) Is Nothing) Then Exit Function

    Set h = AcquireHandlerFor(HK_AcceleratorKeyPressed, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.Ctrl_AddAcceleratorKeyPressed: could not acquire a handler"
        Ctrl_AddAcceleratorKeyPressed = &H8000FFFF
        Exit Function
    End If
    hr = Wv2Dcf(m_pCtrl, 19, "Ctrl.add_AcceleratorKeyPressed", h.Slot + VTABLE_OBJ_OFFSET, VarPtr(token))
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.Ctrl_AddAcceleratorKeyPressed: add_AcceleratorKeyPressed failed hr=&H" & Hex(hr)
        Ctrl_AddAcceleratorKeyPressed = hr
        Exit Function
    End If
    m_persistentTokens(HK_AcceleratorKeyPressed) = token
    Set m_persistentHandlers(HK_AcceleratorKeyPressed) = h
End Function

'=======================================================
' Function: Ctrl_RemoveAcceleratorKeyPressed
' Purpose: Unregister the AcceleratorKeyPressed event handler
'
' Description:
'   ICoreWebView2Controller::remove_AcceleratorKeyPressed (vtable 20); the
'   pane drops its handler and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered)
'
' Usage:
'   hr = pane.Ctrl_RemoveAcceleratorKeyPressed()
'=======================================================
Public Function Ctrl_RemoveAcceleratorKeyPressed() As Long
    Dim hr As Long

    If m_persistentHandlers(HK_AcceleratorKeyPressed) Is Nothing Then Exit Function
    If m_pCtrl <> 0 Then
        hr = Wv2Dcf(m_pCtrl, 20, "Ctrl.remove_AcceleratorKeyPressed", m_persistentTokens(HK_AcceleratorKeyPressed))
        If hr <> 0 Then Tools_Wv2Log.LogE "Wv2Pane.Ctrl_RemoveAcceleratorKeyPressed: remove failed hr=&H" & Hex(hr)
    End If
    Set m_persistentHandlers(HK_AcceleratorKeyPressed) = Nothing
    m_persistentTokens(HK_AcceleratorKeyPressed) = 0^
    Ctrl_RemoveAcceleratorKeyPressed = hr
End Function

'=======================================================
' Sub: Ctrl_OnAcceleratorKeyPressed
' Purpose: Receive AcceleratorKeyPressed, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnDocumentTitleChanged, around
'   Ctrl_OnAcceleratorKeyPressed_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2Controller that raised the event. Required.
'   pArgs - ICoreWebView2AcceleratorKeyPressedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises AcceleratorKeyPressed
'=======================================================
Public Sub Ctrl_OnAcceleratorKeyPressed(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    Ctrl_OnAcceleratorKeyPressed_Core pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.Ctrl_OnAcceleratorKeyPressed: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: Ctrl_OnAcceleratorKeyPressed_Core
' Purpose: Offer a pressed key to the sink, and take it from the page when it says so
'
' Description:
'   Reads args.get_KeyEventKind (vtable 3); a key release is skipped.
'   get_VirtualKey (4) gives the key, GetKeyState the modifiers held with
'   it. When sink.OnPaneKeyDown returns True, args.put_Handled (8) keeps
'   the key from the page and from Edge.
'
' Parameters:
'   pArgs - the event's args; 0 is skipped. Required.
'
' Usage:
'   Ctrl_OnAcceleratorKeyPressed_Core pArgs   ' from the wrapper
'=======================================================
Private Sub Ctrl_OnAcceleratorKeyPressed_Core(ByVal pArgs As LongPtr)
    Dim KeyKind As Long
    Dim VirtualKey As Long
    Dim Taken As Boolean
    Dim hr As Long

    If m_closed Or pArgs = 0 Or m_keySink Is Nothing Then Exit Sub
    KeyKind = Wv2GetLongProperty(pArgs, KEY_ARGS_GET_KIND, "KeyArgs.get_KeyEventKind")
    If KeyKind <> KEY_KIND_DOWN And KeyKind <> KEY_KIND_SYSTEM_DOWN Then Exit Sub
    VirtualKey = Wv2GetLongProperty(pArgs, KEY_ARGS_GET_VIRTUAL_KEY, "KeyArgs.get_VirtualKey")
    Taken = m_keySink.OnPaneKeyDown(Me, VirtualKey, GetKeyState(VK_CONTROL) < 0, _
        GetKeyState(VK_SHIFT) < 0, GetKeyState(VK_MENU) < 0)
    If Not Taken Then Exit Sub
    hr = Wv2Dcf(pArgs, KEY_ARGS_PUT_HANDLED, "KeyArgs.put_Handled", 1&)
    If hr <> 0 Then Tools_Wv2Log.LogW "Wv2Pane.Ctrl_OnAcceleratorKeyPressed: put_Handled failed hr=&H" & Hex(hr)
End Sub

'=======================================================
' Sub: SetNavSink
' Purpose: Set the object that may cancel this pane's navigations
'
' Description:
'   Every navigation the view starts goes to
'   sink.OnPaneNavigationStarting(pane, uri) As Boolean, called
'   late-bound inside the NavigationStarting callback: True cancels it.
'   From 1.7 a sink with OnPaneNewWindowRequested(pane, uri) As Boolean
'   is also asked about each new window (NewWindowTakenBySink).
'   The sink must not wait there (no EvalSync, no new tab): WebView2
'   delivers nothing more until it returns. Needs NavigationStarting
'   registered (View_AddNavigationStarting; Wv2Browser does it for every
'   tab). A back reference, cut by ClearBrowserRef or ClearNavSink.
'
' Parameters:
'   sink - an object with a Public OnPaneNavigationStarting method. Required.
'
' Usage:
'   pane.SetNavSink Me   ' in frmWv2Browser, with AppLinks
'=======================================================
Public Sub SetNavSink(ByVal sink As Object)
    Set m_navSink = sink
End Sub

'=======================================================
' Sub: ClearNavSink
' Purpose: Remove the navigation sink
'
' Usage:
'   pane.ClearNavSink
'=======================================================
Public Sub ClearNavSink()
    Set m_navSink = Nothing
End Sub

'=======================================================
' Sub: SetWebMsgSink
' Purpose: Set the object that receives this pane's web messages
'
' Description:
'   Every string the page posts goes to
'   sink.OnPaneWebMessage(pane, source, msg), called late-bound.
'   Receiving also needs View_AddWebMessageReceived. Separate from
'   the browser reference; also a back reference to break.
'
' Parameters:
'   sink - an object with a Public OnPaneWebMessage method. Required.
'
' Usage:
'   pane.SetWebMsgSink Me   ' in Wv2TabBar
'=======================================================
Public Sub SetWebMsgSink(ByVal sink As Object)
    Set m_webMsgSink = sink
End Sub

'=======================================================
' Sub: ClearWebMsgSink
' Purpose: Remove the web-message sink
'
' Usage:
'   pane.ClearWebMsgSink
'=======================================================
Public Sub ClearWebMsgSink()
    Set m_webMsgSink = Nothing
End Sub

'=======================================================
' Function: View_AddHistoryChanged
' Purpose: Register the HistoryChanged event handler
'
' Description:
'   As View_AddNavigationStarting, with HK_HistoryChanged and
'   add_HistoryChanged (vtable 13, base ICoreWebView2). Raised when
'   history.pushState / replaceState / back / forward changes the
'   history, and by ordinary navigations: the way to follow SPA route
'   changes.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_UNEXPECTED when no handler is free
'
' Usage:
'   hr = pane.View_AddHistoryChanged()
'=======================================================
Public Function View_AddHistoryChanged() As Long
    If m_pView = 0 Then
        View_AddHistoryChanged = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_HistoryChanged) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddHistoryChanged: already registered, skipped"
        View_AddHistoryChanged = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_HistoryChanged, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddHistoryChanged: could not acquire a handler"
        View_AddHistoryChanged = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 13, "View.add_HistoryChanged", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddHistoryChanged: add_HistoryChanged failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddHistoryChanged = hr
        Exit Function
    End If

    m_persistentTokens(HK_HistoryChanged) = token
    Set m_persistentHandlers(HK_HistoryChanged) = h
    Debug.Print "Wv2Pane.View_AddHistoryChanged OK: token=" & token & ", handler.slot=" & h.Slot

    View_AddHistoryChanged = 0
End Function

'=======================================================
' Function: View_RemoveHistoryChanged
' Purpose: Unregister the HistoryChanged event handler
'
' Description:
'   remove_HistoryChanged (vtable 14); the pane drops its handler and
'   token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER with
'          no view
'
' Usage:
'   hr = pane.View_RemoveHistoryChanged()
'=======================================================
Public Function View_RemoveHistoryChanged() As Long
    If m_pView = 0 Then
        View_RemoveHistoryChanged = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_HistoryChanged) Is Nothing Then
        View_RemoveHistoryChanged = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 14, "View.remove_HistoryChanged", _
             m_persistentTokens(HK_HistoryChanged))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_RemoveHistoryChanged: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View_RemoveHistoryChanged OK"
    End If

    Set m_persistentHandlers(HK_HistoryChanged) = Nothing
    m_persistentTokens(HK_HistoryChanged) = 0^

    View_RemoveHistoryChanged = hr
End Function

'=======================================================
' Sub: View_OnHistoryChanged
' Purpose: Receive HistoryChanged, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View_OnHistoryChanged_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - IUnknown, carries no data (0 is normal). Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises HistoryChanged
'=======================================================
Public Sub View_OnHistoryChanged(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnHistoryChanged_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_OnHistoryChanged: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View_OnHistoryChanged_Core
' Purpose: Log the new URL and back / forward state and tell Wv2Browser
'
' Description:
'   Reads get_Source (vtable 4), get_CanGoBack (38) and
'   get_CanGoForward (39) from the sender, logs them (about:blank is
'   normal for a page shown with NavigateToString) and passes them
'   straight to m_browser.NotifyUrlChanged, without reading them
'   again through NotifyUrlState.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - not used. Required.
'
' Usage:
'   View_OnHistoryChanged_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View_OnHistoryChanged_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View_OnHistoryChanged: pSender=" & pSender & _
                ", pArgs=" & pArgs & " (args=0 is by design)"
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View_OnHistoryChanged_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    Dim url As String
    url = Wv2GetStringProperty(pSender, 4, "View.get_Source")
    Dim canBack As Boolean
    canBack = Wv2GetBoolProperty(pSender, 38, "View.get_CanGoBack")
    Dim canFwd As Boolean
    canFwd = Wv2GetBoolProperty(pSender, 39, "View.get_CanGoForward")

    If url = "about:blank" Then
        Debug.Print "  -> URL: about:blank (normal for a page shown with NavigateToString)"
    Else
        Debug.Print "  -> URL: " & url
    End If
    Debug.Print "  -> CanGoBack: " & canBack & ", CanGoForward: " & canFwd

    If Not m_browser Is Nothing Then
        m_browser.NotifyUrlChanged Me, url, canBack, canFwd
    End If
End Sub

'=======================================================
' Function: View2_AddDOMContentLoaded
' Purpose: Register the DOMContentLoaded event handler (ICoreWebView2_2)
'
' Description:
'   As View_AddNavigationStarting, but through m_pView2 (EnsureView2)
'   with HK_DOMContentLoaded and add_DOMContentLoaded (vtable 64 of
'   ICoreWebView2_2). Raised once the DOM of a loaded document is
'   built, before NavigationCompleted; not by pushState.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER when
'          ICoreWebView2_2 is not available; E_UNEXPECTED when no
'          handler is free
'
' Usage:
'   hr = pane.View2_AddDOMContentLoaded()
'=======================================================
Public Function View2_AddDOMContentLoaded() As Long
    If Not EnsureView2() Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddDOMContentLoaded: EnsureView2 failed (no m_pView2)"
        View2_AddDOMContentLoaded = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_DOMContentLoaded) Is Nothing) Then
        Debug.Print "Wv2Pane.View2_AddDOMContentLoaded: already registered, skipped"
        View2_AddDOMContentLoaded = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_DOMContentLoaded, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddDOMContentLoaded: could not acquire a handler"
        View2_AddDOMContentLoaded = &H8000FFFF
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView2, 64, "View2.add_DOMContentLoaded", pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddDOMContentLoaded: add_DOMContentLoaded failed hr=&H" & Hex(hr)
        Set h = Nothing
        View2_AddDOMContentLoaded = hr
        Exit Function
    End If

    m_persistentTokens(HK_DOMContentLoaded) = token
    Set m_persistentHandlers(HK_DOMContentLoaded) = h
    Debug.Print "Wv2Pane.View2_AddDOMContentLoaded OK: token=" & token & ", handler.slot=" & h.Slot

    View2_AddDOMContentLoaded = 0
End Function

'=======================================================
' Function: View2_RemoveDOMContentLoaded
' Purpose: Unregister the DOMContentLoaded event handler
'
' Description:
'   remove_DOMContentLoaded (vtable 65) on m_pView2; the pane drops
'   its handler and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered); E_POINTER when
'          ICoreWebView2_2 is not available
'
' Usage:
'   hr = pane.View2_RemoveDOMContentLoaded()
'=======================================================
Public Function View2_RemoveDOMContentLoaded() As Long
    If Not EnsureView2() Then
        Debug.Print "Wv2Pane.View2_RemoveDOMContentLoaded: no m_pView2"
        View2_RemoveDOMContentLoaded = &H80004003
        Exit Function
    End If

    If m_persistentHandlers(HK_DOMContentLoaded) Is Nothing Then
        View2_RemoveDOMContentLoaded = 0
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView2, 65, "View2.remove_DOMContentLoaded", _
             m_persistentTokens(HK_DOMContentLoaded))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_RemoveDOMContentLoaded: remove failed hr=&H" & Hex(hr)
    Else
        Debug.Print "Wv2Pane.View2_RemoveDOMContentLoaded OK"
    End If

    Set m_persistentHandlers(HK_DOMContentLoaded) = Nothing
    m_persistentTokens(HK_DOMContentLoaded) = 0^

    View2_RemoveDOMContentLoaded = hr
End Function

'=======================================================
' Sub: View2_OnDOMContentLoaded
' Purpose: Receive DOMContentLoaded, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnNavigationStarting, around
'   View2_OnDOMContentLoaded_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2DOMContentLoadedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises DOMContentLoaded
'=======================================================
Public Sub View2_OnDOMContentLoaded(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View2_OnDOMContentLoaded_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_OnDOMContentLoaded: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View2_OnDOMContentLoaded_Core
' Purpose: Log the NavigationId of the loaded document
'
' Description:
'   Reads args.get_NavigationId (vtable 3, a UINT64) with
'   GetLongLongProperty (64-bit only) and prints it.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - ICoreWebView2DOMContentLoadedEventArgs; 0 is skipped.
'           Required.
'
' Usage:
'   View2_OnDOMContentLoaded_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View2_OnDOMContentLoaded_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Debug.Print "Wv2Pane.View2_OnDOMContentLoaded: pSender=" & pSender & ", pArgs=" & pArgs
    If pSender <> m_pView Then
        Tools_Wv2Log.LogW "Wv2Pane.View2_OnDOMContentLoaded_Core: pSender does not match m_pView (pSender=" & pSender & _
                    ", m_pView=" & m_pView & ")"
    End If

    If pArgs = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.View2_OnDOMContentLoaded_Core: pArgs is 0, NavigationId not read"
        Exit Sub
    End If

    Dim navId As LongLong
    navId = GetLongLongProperty(pArgs, 3, "DOMContentLoadedArgs.get_NavigationId")
    Debug.Print "  -> navigationId: " & navId
End Sub

'=======================================================
' Function: View_PostWebMessageAsString
' Purpose: Send a string message to the page (VBA -> JS)
'
' Description:
'   ICoreWebView2::PostWebMessageAsString (vtable 33). The page
'   receives it with window.chrome.webview.addEventListener('message',
'   ...). Messages belong to one page: posted before the page has
'   loaded (and set its listener) they are lost, so wait for
'   NavigationCompleted first.
'
' Parameters:
'   webMessage - the text to send. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_PostWebMessageAsString("refresh")
'=======================================================
Public Function View_PostWebMessageAsString(ByVal webMessage As String) As Long
    If m_pView = 0 Then
        View_PostWebMessageAsString = &H80004003
        Exit Function
    End If
    View_PostWebMessageAsString = Wv2Dcf(m_pView, 33, _
                                     "View.PostWebMessageAsString", _
                                     StrPtr(webMessage))
End Function

'=======================================================
' Function: View_NavigateToString
' Purpose: Show an HTML string in the view
'
' Description:
'   ICoreWebView2::NavigateToString (vtable 6); clears IsPageLoaded
'   first. The page's URL then reads about:blank.
'
' Parameters:
'   htmlContent - the whole HTML document. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_NavigateToString("<h1>Hello</h1>")
'=======================================================
Public Function View_NavigateToString(ByVal htmlContent As String) As Long
    If m_pView = 0 Then
        View_NavigateToString = &H80004003
        Exit Function
    End If
    m_pageLoaded = False
    View_NavigateToString = Wv2Dcf(m_pView, 6, "View.NavigateToString", StrPtr(htmlContent))
End Function

'=======================================================
' Function: View_AddHostObjectToScript
' Purpose: Expose a VBA object to the page's JavaScript
'
' Description:
'   ICoreWebView2::AddHostObjectToScript (vtable 49), with the name
'   as LPCWSTR and the object in a Variant passed as VARIANT*. The
'   page reaches it as window.chrome.webview.hostObjects.<objName>
'   and can call its Public members directly. A class with
'   Instancing Private works. Wv2Browser registers its
'   Wv2SettingsBridge this way before it shows the settings page,
'   so the page's script finds the object from the start.
'
' Parameters:
'   objName - the name the page uses. Required.
'   instance - the VBA object to expose. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_AddHostObjectToScript("sync", bridge)
'=======================================================
Public Function View_AddHostObjectToScript(ByVal objName As String, ByVal instance As Object) As Long
    If m_pView = 0 Then
        View_AddHostObjectToScript = &H80004003
        Exit Function
    End If
    Dim vObj As Variant
    Set vObj = instance
    View_AddHostObjectToScript = Wv2Dcf(m_pView, 49, "View.AddHostObjectToScript", _
                                     StrPtr(objName), VarPtr(vObj))
End Function

'=======================================================
' Function: View_GoBack
' Purpose: Go one step back in the view's history
'
' Description:
'   ICoreWebView2::GoBack (vtable 40).
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   If pane.View_GetCanGoBack Then pane.View_GoBack
'=======================================================
Public Function View_GoBack() As Long
    If m_pView = 0 Then
        View_GoBack = &H80004003
        Exit Function
    End If
    View_GoBack = Wv2Dcf(m_pView, 40, "View.GoBack")
End Function

'=======================================================
' Function: View_GoForward
' Purpose: Go one step forward in the view's history
'
' Description:
'   ICoreWebView2::GoForward (vtable 41).
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   If pane.View_GetCanGoForward Then pane.View_GoForward
'=======================================================
Public Function View_GoForward() As Long
    If m_pView = 0 Then
        View_GoForward = &H80004003
        Exit Function
    End If
    View_GoForward = Wv2Dcf(m_pView, 41, "View.GoForward")
End Function

'=======================================================
' Function: View_GetSource
' Purpose: The URL of the page shown
'
' Description:
'   ICoreWebView2::get_Source (vtable 4).
'
' Returns:
'   String - the URL; "" with no view or on failure
'
' Usage:
'   url = pane.View_GetSource()
'=======================================================
Public Function View_GetSource() As String
    If m_pView = 0 Then Exit Function
    View_GetSource = Wv2GetStringProperty(m_pView, 4, "View.get_Source")
End Function

'=======================================================
' Function: View_GetDocumentTitle
' Purpose: The title of the page shown, read from WebView2 now
'
' Description:
'   ICoreWebView2::get_DocumentTitle (vtable 48). DocumentTitle
'   returns the cached value instead.
'
' Returns:
'   String - the title; "" with no view or on failure
'
' Usage:
'   t = pane.View_GetDocumentTitle()
'=======================================================
Public Function View_GetDocumentTitle() As String
    If m_pView = 0 Then Exit Function
    View_GetDocumentTitle = Wv2GetStringProperty(m_pView, 48, "View.get_DocumentTitle")
End Function

'=======================================================
' Function: View_Reload
' Purpose: Reload the page (F5)
'
' Description:
'   ICoreWebView2::Reload (vtable 31); clears IsPageLoaded first.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_Reload()
'=======================================================
Public Function View_Reload() As Long
    If m_pView = 0 Then
        View_Reload = &H80004003
        Exit Function
    End If
    m_pageLoaded = False
    View_Reload = Wv2Dcf(m_pView, 31, "View.Reload")
End Function

'=======================================================
' Function: View_Stop
' Purpose: Stop the navigation and loading in progress (Esc)
'
' Description:
'   ICoreWebView2::Stop (vtable 43).
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_Stop()
'=======================================================
Public Function View_Stop() As Long
    If m_pView = 0 Then
        View_Stop = &H80004003
        Exit Function
    End If
    View_Stop = Wv2Dcf(m_pView, 43, "View.Stop")
End Function

'=======================================================
' Function: View_GetCanGoBack
' Purpose: Whether the view can go back (to enable a Back button)
'
' Description:
'   ICoreWebView2::get_CanGoBack (vtable 38).
'
' Returns:
'   Boolean - True when View_GoBack can be called; False with no view
'             or on failure
'
' Usage:
'   cmdBack.Enabled = pane.View_GetCanGoBack()
'=======================================================
Public Function View_GetCanGoBack() As Boolean
    If m_pView = 0 Then Exit Function
    View_GetCanGoBack = Wv2GetBoolProperty(m_pView, 38, "View.get_CanGoBack")
End Function

'=======================================================
' Function: View_GetCanGoForward
' Purpose: Whether the view can go forward (to enable a Forward button)
'
' Description:
'   ICoreWebView2::get_CanGoForward (vtable 39).
'
' Returns:
'   Boolean - True when View_GoForward can be called; False with no
'             view or on failure
'
' Usage:
'   cmdForward.Enabled = pane.View_GetCanGoForward()
'=======================================================
Public Function View_GetCanGoForward() As Boolean
    If m_pView = 0 Then Exit Function
    View_GetCanGoForward = Wv2GetBoolProperty(m_pView, 39, "View.get_CanGoForward")
End Function

'=======================================================
' Function: View_GetBrowserProcessId
' Purpose: The process id of the WebView2 browser process (diagnostics)
'
' Description:
'   ICoreWebView2::get_BrowserProcessId (vtable 37); helps find the
'   process in Task Manager.
'
' Returns:
'   Long - the PID; 0 with no view or on failure
'
' Usage:
'   Debug.Print pane.View_GetBrowserProcessId()
'=======================================================
Public Function View_GetBrowserProcessId() As Long
    If m_pView = 0 Then Exit Function
    View_GetBrowserProcessId = Wv2GetLongProperty(m_pView, 37, "View.get_BrowserProcessId")
End Function

'=======================================================
' Function: EnsureSettings
' Purpose: Get ICoreWebView2Settings into m_pSettings on first use
'
' Description:
'   Calls ICoreWebView2::get_Settings (vtable 3) when m_pSettings is
'   0. The pointer comes back AddRef'd; Class_Terminate or Ctrl_Close
'   releases it.
'
' Returns:
'   Boolean - True when m_pSettings is valid; False with no view or on
'             failure
'
' Usage:
'   If Not EnsureSettings() Then Exit Function
'=======================================================
Private Function EnsureSettings() As Boolean
    If m_pSettings <> 0 Then
        EnsureSettings = True
        Exit Function
    End If
    If m_pView = 0 Then
        Debug.Print "Wv2Pane.EnsureSettings: no m_pView yet"
        Exit Function
    End If

    Dim pSettings As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 3, "View.get_Settings", VarPtr(pSettings))
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.EnsureSettings: get_Settings failed hr=&H" & Hex(hr)
        Exit Function
    End If
    If pSettings = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.EnsureSettings: pSettings is 0"
        Exit Function
    End If

    m_pSettings = pSettings
    Debug.Print "Wv2Pane.EnsureSettings: m_pSettings acquired = " & m_pSettings
    EnsureSettings = True
End Function

'=======================================================
' Function: Settings_PutIsScriptEnabled
' Purpose: Turn the page's JavaScript on or off
'
' Description:
'   ICoreWebView2Settings::put_IsScriptEnabled (vtable 4); default
'   True. Meant to be set before navigating; set later, it applies
'   from the next load.
'
' Parameters:
'   v - True to allow scripts. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER when the settings are not
'          available
'
' Usage:
'   hr = pane.Settings_PutIsScriptEnabled(False)
'=======================================================
Public Function Settings_PutIsScriptEnabled(ByVal v As Boolean) As Long
    If Not EnsureSettings() Then
        Settings_PutIsScriptEnabled = &H80004003
        Exit Function
    End If
    Dim bv As Long
    If v Then bv = 1 Else bv = 0
    Settings_PutIsScriptEnabled = Wv2Dcf(m_pSettings, 4, "Settings.put_IsScriptEnabled", bv)
End Function

'=======================================================
' Function: Settings_PutAreDefaultContextMenusEnabled
' Purpose: Turn the default right-click menus on or off
'
' Description:
'   ICoreWebView2Settings::put_AreDefaultContextMenusEnabled
'   (vtable 14); default True.
'
' Parameters:
'   v - True to show the menus. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER when the settings are not
'          available
'
' Usage:
'   hr = pane.Settings_PutAreDefaultContextMenusEnabled(False)
'=======================================================
Public Function Settings_PutAreDefaultContextMenusEnabled(ByVal v As Boolean) As Long
    If Not EnsureSettings() Then
        Settings_PutAreDefaultContextMenusEnabled = &H80004003
        Exit Function
    End If
    Dim bv As Long
    If v Then bv = 1 Else bv = 0
    Settings_PutAreDefaultContextMenusEnabled = Wv2Dcf(m_pSettings, 14, _
                                              "Settings.put_AreDefaultContextMenusEnabled", bv)
End Function

'=======================================================
' Function: Settings_PutAreDevToolsEnabled
' Purpose: Allow or block DevTools (F12)
'
' Description:
'   ICoreWebView2Settings::put_AreDevToolsEnabled (vtable 12);
'   default True.
'
' Parameters:
'   v - True to allow DevTools. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER when the settings are not
'          available
'
' Usage:
'   hr = pane.Settings_PutAreDevToolsEnabled(False)
'=======================================================
Public Function Settings_PutAreDevToolsEnabled(ByVal v As Boolean) As Long
    If Not EnsureSettings() Then
        Settings_PutAreDevToolsEnabled = &H80004003
        Exit Function
    End If
    Dim bv As Long
    If v Then bv = 1 Else bv = 0
    Settings_PutAreDevToolsEnabled = Wv2Dcf(m_pSettings, 12, "Settings.put_AreDevToolsEnabled", bv)
End Function

'=======================================================
' Function: EnsureView2
' Purpose: Get ICoreWebView2_2 into m_pView2 on first use
'
' Description:
'   QueryInterface (vtable 0) on m_pView with
'   IID_ICoreWebView2_2 {9E8F0CF8-E670-4B5E-B2BC-73E061E3184C}, built
'   locally with FillGUID. The result has its own reference count
'   (QueryInterface AddRefs it) and is released before m_pView.
'
' Returns:
'   Boolean - True when m_pView2 is valid; False with no view or on
'             failure
'
' Usage:
'   If Not EnsureView2() Then Exit Function
'=======================================================
Private Function EnsureView2() As Boolean
    If m_pView2 <> 0 Then
        EnsureView2 = True
        Exit Function
    End If
    If m_pView = 0 Then
        Debug.Print "Wv2Pane.EnsureView2: no m_pView yet"
        Exit Function
    End If

    Dim iidView2 As WV2_GUID
    FillGUID iidView2, "9E8F0CF8-E670-4B5E-B2BC-73E061E3184C"

    Dim pv As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 0, "View.QueryInterface(ICoreWebView2_2)", _
             VarPtr(iidView2), VarPtr(pv))
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.EnsureView2: QueryInterface failed hr=&H" & Hex(hr)
        Exit Function
    End If
    If pv = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.EnsureView2: QueryInterface succeeded but pv is 0"
        Exit Function
    End If

    m_pView2 = pv
    Debug.Print "Wv2Pane.EnsureView2: m_pView2 acquired = " & m_pView2
    EnsureView2 = True
End Function

'=======================================================
' Function: View2_Ensure
' Purpose: Public test wrapper around EnsureView2
'
' Returns:
'   Boolean - True when ICoreWebView2_2 is available
'
' Usage:
'   ?pane.View2_Ensure      ' from the Immediate window
'=======================================================
Public Function View2_Ensure() As Boolean
    View2_Ensure = EnsureView2()
End Function

'=======================================================
' Function: EnsureView3
' Purpose: Get ICoreWebView2_3 into m_pView3 on first use
'
' Description:
'   As EnsureView2, with IID_ICoreWebView2_3
'   {A0D6DF20-3B92-416D-AA0C-437A9C727857}. m_pView3 is released
'   first of the three views (most derived first).
'
' Returns:
'   Boolean - True when m_pView3 is valid; False with no view or on
'             failure
'
' Usage:
'   If Not EnsureView3() Then Exit Function
'=======================================================
Private Function EnsureView3() As Boolean
    If m_pView3 <> 0 Then
        EnsureView3 = True
        Exit Function
    End If
    If m_pView = 0 Then
        Debug.Print "Wv2Pane.EnsureView3: no m_pView yet"
        Exit Function
    End If

    Dim iidView3 As WV2_GUID
    FillGUID iidView3, "A0D6DF20-3B92-416D-AA0C-437A9C727857"

    Dim pv As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 0, "View.QueryInterface(ICoreWebView2_3)", _
             VarPtr(iidView3), VarPtr(pv))
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.EnsureView3: QueryInterface failed hr=&H" & Hex(hr)
        Exit Function
    End If
    If pv = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.EnsureView3: QueryInterface succeeded but pv is 0"
        Exit Function
    End If

    m_pView3 = pv
    Debug.Print "Wv2Pane.EnsureView3: m_pView3 acquired = " & m_pView3
    EnsureView3 = True
End Function

'=======================================================
' Function: View3_Ensure
' Purpose: Public test wrapper around EnsureView3
'
' Returns:
'   Boolean - True when ICoreWebView2_3 is available
'
' Usage:
'   ?pane.View3_Ensure      ' from the Immediate window
'=======================================================
Public Function View3_Ensure() As Boolean
    View3_Ensure = EnsureView3()
End Function

'=======================================================
' Function: View3_SetVirtualHostNameToFolderMapping
' Purpose: Serve a local folder as https://<hostName>/
'
' Description:
'   ICoreWebView2_3::SetVirtualHostNameToFolderMapping (vtable 71).
'   Gives local pages a secure https origin, where pushState /
'   replaceState work (they do not on about:blank). Set it before
'   navigating. Requests to the virtual host do not raise
'   WebResourceRequested, so the network log does not see them.
'
' Parameters:
'   hostName - the virtual host name, e.g. "appassets.example". Required.
'   folderPath - the absolute path of the local folder. Required.
'   accessKind - COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND: 0 deny,
'                1 allow (usual), 2 deny CORS. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER when ICoreWebView2_3 is not
'          available
'
' Usage:
'   hr = pane.View3_SetVirtualHostNameToFolderMapping("app.local", dir, 1)
'=======================================================
Public Function View3_SetVirtualHostNameToFolderMapping( _
    ByVal hostName As String, _
    ByVal folderPath As String, _
    ByVal accessKind As Long) As Long

    If Not EnsureView3() Then
        Tools_Wv2Log.LogE "Wv2Pane.View3_SetVirtualHostNameToFolderMapping: EnsureView3 failed"
        View3_SetVirtualHostNameToFolderMapping = &H80004003
        Exit Function
    End If

    Dim hr As Long
    hr = Wv2Dcf(m_pView3, 71, "View3.SetVirtualHostNameToFolderMapping", _
             StrPtr(hostName), StrPtr(folderPath), accessKind)

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View3_SetVirtualHostNameToFolderMapping: failed hr=&H" & _
                    Hex(hr) & " (host=" & hostName & ", folder=" & folderPath & ")"
    Else
        Debug.Print "Wv2Pane.View3_SetVirtualHostNameToFolderMapping OK: https://" & _
                    hostName & "/ -> " & folderPath & " (accessKind=" & accessKind & ")"
    End If

    View3_SetVirtualHostNameToFolderMapping = hr
End Function

'=======================================================
' Function: EnsureView15
' Purpose: Get ICoreWebView2_15 into m_pView15 on first use
'
' Description:
'   As EnsureView2, with IID_ICoreWebView2_15
'   {517B2D1D-7DAE-4A66-A4F4-10352FFB9518} (WebView2.h, SDK 1.0.4370.26).
'   A WebView2 Runtime older than 1.0.1185 has no such interface: the
'   QueryInterface fails, and that is logged as a warning, not an
'   error. m_pView15 is released first of the views (most derived).
'
' Returns:
'   Boolean - True when m_pView15 is valid; False with no view or when
'             the runtime does not have ICoreWebView2_15
'
' Usage:
'   If Not EnsureView15() Then Exit Function
'=======================================================
Private Function EnsureView15() As Boolean
    If m_pView15 <> 0 Then
        EnsureView15 = True
        Exit Function
    End If
    If m_pView = 0 Or m_closed Then Exit Function

    Dim iidView15 As WV2_GUID
    FillGUID iidView15, "517B2D1D-7DAE-4A66-A4F4-10352FFB9518"

    Dim pv As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 0, "View.QueryInterface(ICoreWebView2_15)", _
             VarPtr(iidView15), VarPtr(pv))
    If hr <> 0 Or pv = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.EnsureView15: ICoreWebView2_15 not available (hr=&H" & Hex(hr) & _
                    "): WebView2 Runtime older than 1.0.1185; no favicon"
        Exit Function
    End If

    m_pView15 = pv
    EnsureView15 = True
End Function

'=======================================================
' Function: View15_AddFaviconChanged
' Purpose: Register the FaviconChanged event handler (ICoreWebView2_15)
'
' Description:
'   As View_AddDocumentTitleChanged, with HK_FaviconChanged and
'   ICoreWebView2_15::add_FaviconChanged (vtable 109). Each event starts
'   View15_GetFavicon; the bytes go to the favicon sink (SetFaviconSink).
'   Also starts one View15_GetFavicon at once, for a favicon the page
'   had before the handler was there.
'
' Returns:
'   Long - HRESULT (0 = S_OK or already registered); E_POINTER with no
'          view; E_NOINTERFACE (&H80004002) when the runtime has no
'          ICoreWebView2_15; E_UNEXPECTED when no handler is free
'
' Usage:
'   pane.SetFaviconSink Me: hr = pane.View15_AddFaviconChanged()
'=======================================================
Public Function View15_AddFaviconChanged() As Long
    If m_pView = 0 Then
        View15_AddFaviconChanged = &H80004003
        Exit Function
    End If
    If Not EnsureView15() Then
        View15_AddFaviconChanged = &H80004002
        Exit Function
    End If
    If Not (m_persistentHandlers(HK_FaviconChanged) Is Nothing) Then
        View15_AddFaviconChanged = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_FaviconChanged, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View15_AddFaviconChanged: could not acquire a handler"
        View15_AddFaviconChanged = &H8000FFFF
        Exit Function
    End If

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView15, 109, "View15.add_FaviconChanged", h.Slot + VTABLE_OBJ_OFFSET, VarPtr(token))
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View15_AddFaviconChanged: add_FaviconChanged failed hr=&H" & Hex(hr)
        Set h = Nothing
        View15_AddFaviconChanged = hr
        Exit Function
    End If

    m_persistentTokens(HK_FaviconChanged) = token
    Set m_persistentHandlers(HK_FaviconChanged) = h
    View15_GetFavicon
    View15_AddFaviconChanged = 0
End Function

'=======================================================
' Function: View15_RemoveFaviconChanged
' Purpose: Unregister the FaviconChanged event handler
'
' Description:
'   ICoreWebView2_15::remove_FaviconChanged (vtable 110); the pane drops
'   its handler and token whether or not that succeeds.
'
' Returns:
'   Long - HRESULT (0 = S_OK; also when not registered)
'
' Usage:
'   hr = pane.View15_RemoveFaviconChanged()
'=======================================================
Public Function View15_RemoveFaviconChanged() As Long
    Dim hr As Long

    If m_persistentHandlers(HK_FaviconChanged) Is Nothing Then Exit Function
    If m_pView15 <> 0 Then
        hr = Wv2Dcf(m_pView15, 110, "View15.remove_FaviconChanged", m_persistentTokens(HK_FaviconChanged))
        If hr <> 0 Then Tools_Wv2Log.LogE "Wv2Pane.View15_RemoveFaviconChanged: remove failed hr=&H" & Hex(hr)
    End If
    Set m_persistentHandlers(HK_FaviconChanged) = Nothing
    m_persistentTokens(HK_FaviconChanged) = 0^
    View15_RemoveFaviconChanged = hr
End Function

'=======================================================
' Property Get: View15_FaviconUri
' Purpose: The address of the page's favicon
'
' Description:
'   ICoreWebView2_15::get_FaviconUri (vtable 111).
'
' Returns:
'   String - the favicon's URL; "" when there is none or no
'            ICoreWebView2_15
'
' Usage:
'   Debug.Print pane.View15_FaviconUri
'=======================================================
Public Property Get View15_FaviconUri() As String
    If Not EnsureView15() Then Exit Property
    View15_FaviconUri = Wv2GetStringProperty(m_pView15, 111, "View15.get_FaviconUri")
End Property

'=======================================================
' Function: View15_GetFavicon
' Purpose: Start reading the page's favicon as PNG
'
' Description:
'   ICoreWebView2_15::GetFavicon (vtable 112) with
'   COREWEBVIEW2_FAVICON_IMAGE_FORMAT_PNG and a one-shot
'   HK_GetFaviconCompleted handler. Returns at once; the image arrives
'   in OnFaviconCompleted.
'
' Returns:
'   Long - HRESULT of the call (0 = started); E_NOINTERFACE without
'          ICoreWebView2_15; E_UNEXPECTED when no handler is free
'
' Usage:
'   View15_GetFavicon   ' from View15_OnFaviconChanged_Core
'=======================================================
Public Function View15_GetFavicon() As Long
    Dim h As ComCallbackHandler
    Dim hr As Long

    If Not EnsureView15() Then
        View15_GetFavicon = &H80004002
        Exit Function
    End If
    Set h = AcquireHandlerFor(HK_GetFaviconCompleted, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View15_GetFavicon: could not acquire a handler"
        View15_GetFavicon = &H8000FFFF
        Exit Function
    End If
    hr = Wv2Dcf(m_pView15, 112, "View15.GetFavicon", FAVICON_FORMAT_PNG, h.Slot + VTABLE_OBJ_OFFSET)
    If hr <> 0 Then Tools_Wv2Log.LogE "Wv2Pane.View15_GetFavicon: GetFavicon failed hr=&H" & Hex(hr)
    View15_GetFavicon = hr
End Function

'=======================================================
' Sub: View15_OnFaviconChanged
' Purpose: Receive FaviconChanged, with the in-callback guard around it
'
' Description:
'   Same wrapper as View_OnDocumentTitleChanged, around
'   View15_OnFaviconChanged_Core. Must stay Public.
'
' Parameters:
'   pSender - the ICoreWebView2 that raised the event. Required.
'   pArgs - IUnknown, carries no data. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 raises FaviconChanged
'=======================================================
Public Sub View15_OnFaviconChanged(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errSrc As String
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View15_OnFaviconChanged_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errSrc = Err.source
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View15_OnFaviconChanged: error in Core " & errNum & " " & errDsc & _
                    " (in-callback guard released, error raised again)"
        Err.Raise errNum, errSrc, errDsc
    End If
End Sub

'=======================================================
' Sub: View15_OnFaviconChanged_Core
' Purpose: Start reading the new favicon
'
' Description:
'   The args carry nothing; GetFavicon returns at once, so nothing waits
'   inside the callback.
'
' Parameters:
'   pSender - not used. Required.
'   pArgs - not used. Required.
'
' Usage:
'   View15_OnFaviconChanged_Core pSender, pArgs   ' from the wrapper
'=======================================================
Private Sub View15_OnFaviconChanged_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    If m_closed Or m_faviconSink Is Nothing Then Exit Sub
    View15_GetFavicon
End Sub

'=======================================================
' Sub: OnFaviconCompleted
' Purpose: Receive the favicon image (GetFavicon completion)
'
' Description:
'   Public because ComCallbackHandler calls it late-bound. Raises the
'   in-callback guard around OnFaviconCompleted_Core and never re-raises
'   an error (logged): it runs inside WebView2's callback.
'
' Parameters:
'   errorCode - the HRESULT of GetFavicon. Required.
'   pStream - the IStream holding the PNG; valid only during this call.
'             Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 completes GetFavicon
'=======================================================
Public Sub OnFaviconCompleted(ByVal errorCode As Long, ByVal pStream As LongPtr)
    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    OnFaviconCompleted_Core errorCode, pStream

GuardExit:
    If Err.Number <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.OnFaviconCompleted: error " & Err.Number & " " & Err.Description
    End If
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
End Sub

'=======================================================
' Sub: OnFaviconCompleted_Core
' Purpose: Read the favicon's bytes and pass them to the sink
'
' Description:
'   A failed GetFavicon is logged as a warning; an empty stream (the
'   page has no favicon) and one over FAVICON_MAX_BYTES pass nothing.
'
' Parameters:
'   errorCode - the HRESULT of GetFavicon. Required.
'   pStream - the IStream holding the PNG. Required.
'
' Usage:
'   OnFaviconCompleted_Core errorCode, pStream   ' from the wrapper
'=======================================================
Private Sub OnFaviconCompleted_Core(ByVal errorCode As Long, ByVal pStream As LongPtr)
    Dim nBytes As Long
    Dim trunc As Boolean
    Dim buf() As Byte

    If m_closed Or m_faviconSink Is Nothing Then Exit Sub
    If errorCode <> 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.OnFaviconCompleted: GetFavicon failed hr=&H" & Hex(errorCode)
        Exit Sub
    End If
    If pStream = 0 Then Exit Sub
    If Not NetReadStream(pStream, FAVICON_MAX_BYTES, nBytes, trunc, buf) Then Exit Sub
    If nBytes <= 0 Then Exit Sub
    If trunc Then
        Tools_Wv2Log.LogW "Wv2Pane.OnFaviconCompleted: favicon over " & FAVICON_MAX_BYTES & " bytes; dropped"
        Exit Sub
    End If
    ReDim Preserve buf(0 To nBytes - 1)
    m_faviconSink.OnPaneFavicon Me, buf
End Sub

'=======================================================
' Function: Ctrl_Close
' Purpose: Close the WebView2 controller now and leave the pane inert
'
' Description:
'   Calls ICoreWebView2Controller::Close (vtable 24), then releases
'   m_pSettings, m_pView15, m_pView3, m_pView2, m_pView and m_pCtrl (child
'   first) and zeroes them. Closing has already released the event
'   handlers inside WebView2, so remove_* is not called (it would
'   touch freed handlers); the tokens and handler references are
'   just cleared. Then m_closed = True and State = Cs_Failed, so a
'   later Class_Terminate skips everything and later calls refuse. A
'   second call returns 0. The pane cannot be initialised again.
'
' Returns:
'   Long - the HRESULT of Close (0 = S_OK); E_POINTER with no controller
'
' Usage:
'   hr = pane.Ctrl_Close()
'=======================================================
Public Function Ctrl_Close() As Long
    If m_closed Then
        Debug.Print "Wv2Pane.Ctrl_Close: already closed, ignored"
        Ctrl_Close = 0
        Exit Function
    End If
    If m_pCtrl = 0 Then
        Ctrl_Close = &H80004003
        Exit Function
    End If

    Debug.Print "Wv2Pane.Ctrl_Close: m_pCtrl = " & m_pCtrl
    Dim hr As Long
    hr = Wv2Dcf(m_pCtrl, 24, "Ctrl.Close")

    If m_pSettings <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pSettings = " & m_pSettings
        ComRelease m_pSettings
        m_pSettings = 0
    End If
    If m_pView15 <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pView15 = " & m_pView15
        ComRelease m_pView15
        m_pView15 = 0
    End If
    If m_pView3 <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pView3 = " & m_pView3
        ComRelease m_pView3
        m_pView3 = 0
    End If
    If m_pView2 <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pView2 = " & m_pView2
        ComRelease m_pView2
        m_pView2 = 0
    End If
    If m_pView <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pView = " & m_pView
        ComRelease m_pView
        m_pView = 0
    End If
    If m_pCtrl <> 0 Then
        Debug.Print "Wv2Pane.Ctrl_Close: Releasing m_pCtrl = " & m_pCtrl
        ComRelease m_pCtrl
        m_pCtrl = 0
    End If

    Dim k As Long
    For k = LBound(m_persistentHandlers) To UBound(m_persistentHandlers)
        m_persistentTokens(k) = 0^
        Set m_persistentHandlers(k) = Nothing
    Next k

    m_closed = True
    m_state = Cs_Failed

    Ctrl_Close = hr
End Function

'=======================================================
' Function: View_ExecuteScript
' Purpose: Run JavaScript in the page; the result comes back asynchronously
'
' Description:
'   Numbers the call (m_executeScriptCounter), acquires an
'   HK_ExecuteScriptCompleted handler carrying that callback id and
'   calls ICoreWebView2::ExecuteScript (vtable 29) with h.Slot +
'   VTABLE_OBJ_OFFSET (the bare slot crashes Excel). The pane keeps
'   no reference: WebView2 holds the handler until it reports to
'   OnExecuteScriptCompleted, then releases it. Calls can overlap;
'   each has its own handler and id. A JavaScript exception comes back
'   as S_OK and "null" - use View_ExecuteScriptSafe or EvalSync.
'
' Parameters:
'   jsCode - the script to run. Required.
'
' Returns:
'   Long - the callback id (1 or more); -1 pane closed, -2 no view,
'          -3 no free handler, -4 ExecuteScript failed (HRESULT logged)
'
' Usage:
'   cbid = pane.View_ExecuteScript("document.title")
'=======================================================
Public Function View_ExecuteScript(ByVal jsCode As String) As Long
    If m_closed Then
        Debug.Print "Wv2Pane.View_ExecuteScript: refused, the pane is closed"
        View_ExecuteScript = -1
        Exit Function
    End If
    If m_pView = 0 Then
        Debug.Print "Wv2Pane.View_ExecuteScript: no m_pView yet"
        View_ExecuteScript = -2
        Exit Function
    End If

    m_executeScriptCounter = m_executeScriptCounter + 1
    Dim cbId As Long
    cbId = m_executeScriptCounter

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_ExecuteScriptCompleted, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_ExecuteScript: could not acquire a handler"
        View_ExecuteScript = -3
        Exit Function
    End If

    h.callbackId = cbId

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim hr As Long
    hr = Wv2Dcf(m_pView, 29, "View.ExecuteScript", StrPtr(jsCode), pVTableObj)

    Set h = Nothing

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_ExecuteScript: dcf failed hr=&H" & Hex(hr) & _
                    " (callbackId=" & cbId & " dropped; the handler should be freed at once)"
        View_ExecuteScript = -4
        Exit Function
    End If

    Debug.Print "Wv2Pane.View_ExecuteScript OK: callbackId=" & cbId & _
                ", jsLen=" & Len(jsCode)
    View_ExecuteScript = cbId
End Function

'=======================================================
' Function: View_AddScriptToExecuteOnDocumentCreated
' Purpose: Run a script in every page and frame the view opens from now on
'
' Description:
'   ICoreWebView2::AddScriptToExecuteOnDocumentCreated (vtable 27), with
'   no completion handler. The script runs before the page's own, in
'   frames too. The page already open does not get it: run it there with
'   View_ExecuteScript. It stays for the life of the view.
'
' Parameters:
'   jsCode - the script. Required.
'
' Returns:
'   Long - HRESULT (0 = S_OK); E_POINTER with no view
'
' Usage:
'   hr = pane.View_AddScriptToExecuteOnDocumentCreated("window.x = 1;")
'=======================================================
Public Function View_AddScriptToExecuteOnDocumentCreated(ByVal jsCode As String) As Long
    Dim hr As Long
    Dim NoHandler As LongPtr

    If m_pView = 0 Then
        View_AddScriptToExecuteOnDocumentCreated = &H80004003
        Exit Function
    End If
    hr = Wv2Dcf(m_pView, 27, "View.AddScriptToExecuteOnDocumentCreated", StrPtr(jsCode), NoHandler)
    If hr <> 0 Then Tools_Wv2Log.LogE "Wv2Pane.View_AddScriptToExecuteOnDocumentCreated: failed hr=&H" & Hex(hr)
    View_AddScriptToExecuteOnDocumentCreated = hr
End Function

'=======================================================
' Function: View_ExecuteScriptSafe
' Purpose: Run a JavaScript expression inside try-catch, for a structured result
'
' Description:
'   Wraps the code as (function(){try{var __r=(<code>);
'   return {ok:true,value:__r};}catch(e){return {ok:false,
'   errorName,errorMessage,stack};}})() and passes it to
'   View_ExecuteScript, so the result JSON says whether the page threw.
'   The code must be an expression: put statements in an immediately
'   called function, e.g. "(()=>{ throw new Error('x') })()". A
'   syntax error still comes back as "null" (the wrapper never runs).
'   Quotes inside the code are the caller's to escape (JS \").
'
' Parameters:
'   userCode - a JavaScript expression. Required.
'
' Returns:
'   Long - as View_ExecuteScript: the callback id, or -1 to -4
'
' Usage:
'   cbid = pane.View_ExecuteScriptSafe("1 + 2")   ' {"ok":true,"value":3}
'=======================================================
Public Function View_ExecuteScriptSafe(ByVal userCode As String) As Long
    Dim wrappedJs As String
    wrappedJs = "(function(){try{var __r=(" & userCode & ");" & _
                "return {ok:true,value:__r};}" & _
                "catch(e){return {ok:false,errorName:e.name," & _
                "errorMessage:e.message,stack:e.stack};}})()"

    Debug.Print "Wv2Pane.View_ExecuteScriptSafe: wrappedJsLen=" & Len(wrappedJs)
    View_ExecuteScriptSafe = View_ExecuteScript(wrappedJs)
End Function

'=======================================================
' Sub: OnExecuteScriptCompleted
' Purpose: Receive the result of an ExecuteScript call
'
' Description:
'   Logs the result. If EvalSync is waiting for this callback id,
'   its pending entry becomes done with the result; an entry already
'   discarded by an EvalSync timeout is removed and the late result
'   dropped; results of direct View_ExecuteScript calls pass by.
'   Finally raises ExecuteScriptCompleted (see the event). Must stay
'   Public: it is called late-bound.
'
' Parameters:
'   callbackId - the id View_ExecuteScript returned. Required.
'   errorCode - HRESULT (0 = S_OK). Required.
'   resultJson - the script's value as JSON, e.g. "3" or
'                "\"text\""; "null" for undefined. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 completes ExecuteScript
'=======================================================
Public Sub OnExecuteScriptCompleted( _
    ByVal callbackId As Long, _
    ByVal errorCode As Long, _
    ByVal resultJson As String)

    Debug.Print "Wv2Pane.OnExecuteScriptCompleted: callbackId=" & callbackId & _
                ", errorCode=" & errorCode & _
                ", resultJson=" & resultJson

    Dim k As String
    Dim ent As Variant
    Dim found As Boolean

    k = "cb" & callbackId
    If Not m_evalPending Is Nothing Then
        found = False
        On Error Resume Next
        ent = m_evalPending(k)
        found = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0

        If found Then
            If ent(0) = EVAL_DISCARDED Then
                Debug.Print "Wv2Pane.OnExecuteScriptCompleted: *discarded* " & k & _
                            " arrived late and is dropped (completed after a timeout)"
                m_evalPending.Remove k
            Else
                m_evalPending.Remove k
                m_evalPending.Add Array(EVAL_DONE, errorCode, resultJson), k
            End If
        End If
    End If

    RaiseEvent ExecuteScriptCompleted(callbackId, errorCode, resultJson)
End Sub

'=======================================================
' Function: EvalSync
' Purpose: Run one JavaScript expression in the page and wait for its result
'
' Description:
'   The synchronous primitive every DOM helper of this class is built on.
'   1. Refuses at once when the pane is closed ("closed"), has no view yet
'      ("no-view") or is inside a WebView2 event handler ("in-callback"):
'      WebView2 delivers no completion until the handler returns, so waiting
'      there would only hang until the timeout. Defer such calls with SafeTimer.
'   2. Sends "JSON.stringify(<jsExpr>)" through View_ExecuteScriptSafe, so the
'      value always arrives as a string and one parser reads every type.
'   3. Registers the callbackId in a pending table ("cb<id>") and pumps
'      DoEvents until OnExecuteScriptCompleted marks it done.
'   4. On timeout the entry is left marked discarded, so a late completion is
'      dropped instead of being taken for a later call's result.
'   Parallel and nested calls are allowed (each has its own callbackId); the
'   nesting depth is only logged. Do not break or step in the debugger while
'   it waits: the whole wait is a DoEvents loop.
'
' Parameters:
'   jsExpr - a JavaScript expression, not a statement; wrap several statements
'            in an immediately invoked function. Required.
'   timeoutSec - how long to wait, in seconds; 0 or less means 5. Optional,
'                default 5.
'
' Returns:
'   String - the JSON text of the value: 1+2 gives 3, a string comes back
'            with its quotes, undefined gives "undefined". "" on failure, with
'            LastEvalOk = False and the reason in LastEvalError (closed, no-view,
'            in-callback, execute-failed(n), timeout(n s), hresult(&H...),
'            "<ErrorName>: <message>" for a JS exception, syntax-error-or-null)
'
' Usage:
'   t = p.EvalSync("document.title")
'   If Not p.LastEvalOk Then Debug.Print p.LastEvalError
'=======================================================
Public Function EvalSync(ByVal jsExpr As String, _
                         Optional ByVal timeoutSec As Single = 5) As String
    Dim res As String
    Dim cbId As Long
    Dim k As String
    Dim t As Single
    Dim ent As Variant
    Dim timedOut As Boolean
    Dim errCode As Long
    Dim resultJson As String
    Dim v As String
    Dim eName As String
    Dim eMsg As String

    res = ""
    m_lastEvalOk = False
    m_lastEvalError = ""

    If m_closed Then
        m_lastEvalError = "closed"
        Tools_Wv2Log.LogW "Wv2Pane.EvalSync: refused, the pane is closed"
        EvalSync = ""
        Exit Function
    End If

    If m_pView = 0 Then
        m_lastEvalError = "no-view"
        Tools_Wv2Log.LogW "Wv2Pane.EvalSync: refused, m_pView not obtained yet"
        EvalSync = ""
        Exit Function
    End If

    If m_inCallback > 0 Then
        m_lastEvalError = "in-callback"
        Tools_Wv2Log.LogW "Wv2Pane.EvalSync: refused - called from inside an event handler " & _
                    "(depth=" & m_inCallback & "). If a handler needs a JS result, " & _
                    "defer the call with SafeTimer (WebView2 waits for the handler to return). " & _
                    "If this appears outside any handler, the counter may be stuck: " & _
                    "run ResetCallbackGuard."
        EvalSync = ""
        Exit Function
    End If

    If timeoutSec <= 0 Then timeoutSec = EVAL_TIMEOUT_DEFAULT
    If m_evalPending Is Nothing Then Set m_evalPending = New Collection

    cbId = View_ExecuteScriptSafe("JSON.stringify(" & jsExpr & ")")
    If cbId <= 0 Then
        m_lastEvalError = "execute-failed(" & cbId & ")"
        Tools_Wv2Log.LogE "Wv2Pane.EvalSync: ExecuteScript could not be issued rc=" & cbId
        EvalSync = ""
        Exit Function
    End If

    k = "cb" & cbId
    m_evalPending.Add Array(EVAL_WAITING, 0&, ""), k

    m_evalDepth = m_evalDepth + 1
    If m_evalDepth > 1 Then
        Tools_Wv2Log.LogD "Wv2Pane.EvalSync: nested call depth=" & m_evalDepth & " (" & k & ")"
    End If

    timedOut = False
    t = Timer
    Do
        DoEvents
        ent = m_evalPending(k)
        If ent(0) = EVAL_DONE Then Exit Do
        If (Timer - t) > timeoutSec Then
            timedOut = True
            m_evalPending.Remove k
            m_evalPending.Add Array(EVAL_DISCARDED, 0&, ""), k
            Exit Do
        End If
        Sleep WAIT_PAUSE_MS
    Loop

    m_evalDepth = m_evalDepth - 1

    If timedOut Then
        m_lastEvalError = "timeout(" & timeoutSec & "s)"
        Tools_Wv2Log.LogE "Wv2Pane.EvalSync: TIMEOUT - " & k & " marked as discarded " & _
                    "(a late completion will be dropped)"
        EvalSync = ""
        Exit Function
    End If

    errCode = ent(1)
    resultJson = ent(2)
    m_evalPending.Remove k

    If errCode <> 0 Then
        m_lastEvalError = "hresult(&H" & Hex$(errCode) & ")"
        Tools_Wv2Log.LogE "Wv2Pane.EvalSync: ExecuteScript failed " & m_lastEvalError
        EvalSync = ""
        Exit Function
    End If

    If InStr(1, resultJson, """ok"":true") > 0 Then
        If Tools_Wv2Json.JsonPickStr(resultJson, "value", v) Then
            m_lastEvalOk = True
            res = v
        Else
            m_lastEvalOk = True
            res = "undefined"
        End If

    ElseIf InStr(1, resultJson, """ok"":false") > 0 Then
        Tools_Wv2Json.JsonPickStr resultJson, "errorName", eName
        Tools_Wv2Json.JsonPickStr resultJson, "errorMessage", eMsg
        m_lastEvalError = eName & ": " & eMsg
        Tools_Wv2Log.LogW "Wv2Pane.EvalSync: JS exception " & m_lastEvalError

    Else
        m_lastEvalError = "syntax-error-or-null (resultJson=" & Left$(resultJson, 60) & ")"
        Tools_Wv2Log.LogE "Wv2Pane.EvalSync: " & m_lastEvalError
    End If

    EvalSync = res
End Function

'=======================================================
' Property Get: LastEvalOk
' Purpose: Whether the last EvalSync (or helper built on it) succeeded
'
' Description:
'   Tells an empty result that JavaScript returned apart from a failure, and
'   "not found" (True) apart from "could not look" (False) for QuerySelector,
'   WaitFor and the other helpers.
'
' Returns:
'   Boolean - True when the JavaScript ran to the end
'
' Usage:
'   If el Is Nothing And p.LastEvalOk Then Debug.Print "really not there"
'=======================================================
Public Property Get LastEvalOk() As Boolean
    LastEvalOk = m_lastEvalOk
End Property

'=======================================================
' Property Get: LastEvalError
' Purpose: Why the last EvalSync (or helper built on it) failed
'
' Returns:
'   String - the reason (see EvalSync); "" after a success
'
' Usage:
'   If Not p.LastEvalOk Then Debug.Print p.LastEvalError
'=======================================================
Public Property Get LastEvalError() As String
    LastEvalError = m_lastEvalError
End Property

'=======================================================
' Property Get: InCallbackDepth
' Purpose: The in-callback guard counter, for tests and diagnosis
'
' Description:
'   Every View_On* event wrapper adds 1 on entry and takes 1 on exit; while it
'   is above 0, EvalSync refuses with "in-callback".
'
' Returns:
'   Long - the current depth; 0 outside any event handler
'
' Usage:
'   Debug.Print p.InCallbackDepth
'=======================================================
Public Property Get InCallbackDepth() As Long
    InCallbackDepth = m_inCallback
End Property

'=======================================================
' Sub: ResetCallbackGuard
' Purpose: Emergency reset of the in-callback guard counter to 0
'
' Description:
'   The event wrappers always restore the counter, so this is normally not
'   needed. Use it when EvalSync keeps refusing with "in-callback" although
'   no event handler is running.
'
' Usage:
'   p.ResetCallbackGuard
'=======================================================
Public Sub ResetCallbackGuard()
    Debug.Print "Wv2Pane.ResetCallbackGuard: m_inCallback = " & m_inCallback & " -> 0"
    m_inCallback = 0
End Sub

'=======================================================
' Sub: Debug_SetInCallback
' Purpose: Set the in-callback guard counter, to test the guard (testing only)
'
' Description:
'   Lets a test make EvalSync refuse as if it ran inside an event handler.
'   Not for production code (the Debug_ prefix, as in Wv2Browser).
'
' Parameters:
'   n - the new counter value. Required.
'
' Usage:
'   p.Debug_SetInCallback 1: Debug.Print p.EvalSync("1"): p.ResetCallbackGuard
'=======================================================
Public Sub Debug_SetInCallback(ByVal n As Long)
    Debug.Print "Wv2Pane.Debug_SetInCallback: " & m_inCallback & " -> " & n & " (testing only)"
    m_inCallback = n
End Sub

'=======================================================
' Function: JsQuote
' Purpose: Turn a VBA string into a JavaScript string literal
'
' Description:
'   Escapes the text with Tools_Wv2Json.JsonEscape and wraps it in Chr$(34).
'   The escape sequences are built at run time, so the VBA source never has to
'   hold a backslash-quote pair; selectors such as input[name='q'] or
'   a[title=""x""] pass safely. Friend: Wv2Element uses it to quote
'   attribute names.
'
' Parameters:
'   s - the text. Required.
'
' Returns:
'   String - the quoted, escaped literal
'
' Usage:
'   js = "document.querySelector(" & JsQuote(selector) & ")"
'=======================================================
Friend Function JsQuote(ByVal s As String) As String
    JsQuote = Chr$(34) & Tools_Wv2Json.JsonEscape(s) & Chr$(34)
End Function

'=======================================================
' Function: JsRegistryPrologue
' Purpose: The JavaScript that creates the element registry if missing
'
' Description:
'   Every element expression starts with this. It creates
'   window.__wv2 = {gen:'g<time>-<random>', els:[]} when absent and binds it
'   to R. Nothing is injected in advance: a navigation, an SPA rewrite or
'   about:blank that wipes the registry gets a new one on the next access,
'   with a new generation, so every handle taken before becomes stale.
'
' Returns:
'   String - JavaScript statements (single-quoted JS string literals)
'
' Usage:
'   js = "(function(){" & JsRegistryPrologue() & "return R.els.length;})()"
'=======================================================
Private Function JsRegistryPrologue() As String
    JsRegistryPrologue = _
        "if(typeof window.__wv2==='undefined'||!window.__wv2){" & _
        "window.__wv2={gen:'g'+Date.now()+'-'+Math.random(),els:[]};}" & _
        "var R=window.__wv2;"
End Function

'=======================================================
' Function: GetElementById
' Purpose: Find one element by its id
'
' Description:
'   Runs document.getElementById in the page and registers the element in
'   the page registry. When ImplicitWaitSec > 0 it retries until the element
'   appears or that time runs out; by default it answers in one round trip.
'
' Parameters:
'   elementId - the id. Required.
'
' Returns:
'   Wv2Element - the element; Nothing when not found (LastEvalOk = True)
'                or on failure (LastEvalOk = False, reason in LastEvalError)
'
' Usage:
'   Set el = p.GetElementById("search")
'=======================================================
Public Function GetElementById(ByVal elementId As String) As Wv2Element
    Set GetElementById = FindWithWait("document.getElementById(" & JsQuote(elementId) & ")", _
                                      "GetElementById", elementId, m_implicitWaitSec)
End Function

'=======================================================
' Function: QuerySelector
' Purpose: Find the first element that matches a CSS selector
'
' Description:
'   As GetElementById, with document.querySelector; honours ImplicitWaitSec.
'
' Parameters:
'   selector - the CSS selector. Required.
'
' Returns:
'   Wv2Element - the element; Nothing when not found (LastEvalOk = True)
'                or on failure (LastEvalOk = False, reason in LastEvalError)
'
' Usage:
'   Set el = p.QuerySelector("input[name='q']")
'   If el Is Nothing Then Debug.Print p.LastEvalOk, p.LastEvalError
'=======================================================
Public Function QuerySelector(ByVal selector As String) As Wv2Element
    Set QuerySelector = FindWithWait("document.querySelector(" & JsQuote(selector) & ")", _
                                     "QuerySelector", selector, m_implicitWaitSec)
End Function

'=======================================================
' Function: FindOne
' Purpose: Shared lookup: run a finder expression, register the element
'
' Description:
'   The page returns {g:<generation>, found:<bool>, h:<index>}; on a hit the
'   element is pushed onto R.els and h is its index (never negative, as
'   Tools_Wv2Json.JsonGetNum reads no negative numbers). Updates the
'   generation cache m_domGen and wraps the handle in a new Wv2Element.
'
' Parameters:
'   finderExpr - a JS expression that returns one element or null. Required.
'   apiName - the calling API, for the log. Required.
'   arg - the selector or id, for the log. Required.
'   quiet - True leaves out the "not found" line (used while polling).
'           Optional, default False.
'
' Returns:
'   Wv2Element - the element, or Nothing (see LastEvalOk)
'
' Usage:
'   Set el = FindOne("document.querySelector(" & JsQuote(sel) & ")", "QuerySelector", sel)
'=======================================================
Private Function FindOne(ByVal finderExpr As String, _
                         ByVal apiName As String, _
                         ByVal arg As String, _
                         Optional ByVal quiet As Boolean = False) As Wv2Element
    Dim js As String
    Dim res As String
    Dim gen As String
    Dim h As Long
    Dim el As Wv2Element

    Set FindOne = Nothing

    js = "(function(){" & JsRegistryPrologue() & _
         "var e=" & finderExpr & ";" & _
         "if(!e){return {g:R.gen,found:false,h:0};}" & _
         "R.els.push(e);" & _
         "return {g:R.gen,found:true,h:R.els.length-1};})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogE "Wv2Pane." & apiName & ": failed (" & arg & ") err=" & m_lastEvalError
        Exit Function
    End If

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    If InStr(1, res, """found"":true") = 0 Then
        If Not quiet Then
            Tools_Wv2Log.LogW "Wv2Pane." & apiName & ": not found (" & arg & ")"
        End If
        Exit Function
    End If

    h = Tools_Wv2Json.JsonGetNum(res, "h")

    Set el = New Wv2Element
    el.InitElement Me, h, gen
    Set FindOne = el

    Debug.Print "Wv2Pane." & apiName & ": found (" & arg & ") handle=" & h & " gen=" & gen
End Function

'=======================================================
' Property Get: CurrentDomGen
' Purpose: The registry generation last heard from the page
'
' Description:
'   A cache, not the authority: the page decides. Used for the stale fast path
'   (a handle from another generation is stale without a round trip) and for
'   diagnosis.
'
' Returns:
'   String - the generation; "" before any element lookup
'
' Usage:
'   Debug.Print p.CurrentDomGen
'=======================================================
Public Property Get CurrentDomGen() As String
    CurrentDomGen = m_domGen
End Property

'=======================================================
' Function: ClearElementRegistry
' Purpose: Rebuild the page's element registry under a new generation
'
' Description:
'   Elements once found are never released, so a long session on one page
'   can pile them up; this empties the registry. Every Wv2Element held
'   becomes stale. Normally not needed: a navigation drops the registry.
'
' Returns:
'   Boolean - True on success; False on failure (reason in LastEvalError)
'
' Usage:
'   If p.ElementCount > 1000 Then p.ClearElementRegistry
'=======================================================
Public Function ClearElementRegistry() As Boolean
    Dim js As String
    Dim res As String
    Dim gen As String

    js = "(function(){" & _
         "window.__wv2={gen:'g'+Date.now()+'-'+Math.random(),els:[]};" & _
         "return window.__wv2.gen;})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogE "Wv2Pane.ClearElementRegistry: failed err=" & m_lastEvalError
        ClearElementRegistry = False
        Exit Function
    End If

    gen = Tools_Wv2Json.JsonUnescape(res)
    m_domGen = gen
    Tools_Wv2Log.LogD "Wv2Pane.ClearElementRegistry: registry rebuilt (new generation=" & gen & ")"
    ClearElementRegistry = True
End Function

'=======================================================
' Function: Elem_Read
' Purpose: Read one value of a registered element (for Wv2Element)
'
' Description:
'   Friend. Fast path: a handle whose generation differs from m_domGen is
'   stale without a round trip (a stale cache only ever leads to asking).
'   Otherwise the page checks the generation and the slot, evaluates
'   valueExpr with the element bound to e, and returns the value as
'   String(x), so every type reads the same way.
'
' Parameters:
'   elemHandle - the index in the page registry R.els. Required.
'   elemGen - the generation the handle was taken under. Required.
'   valueExpr - a JS expression using e, e.g. "e.innerText". Required.
'   outVal - receives the value (unescaped); "" for null/undefined. Required.
'   outStatus - receives "stale" or the EvalSync error; "" on success.
'               Required.
'
' Returns:
'   Boolean - True when read (also for null/undefined); False when stale or
'             failed
'
' Usage:
'   ok = m_pane.Elem_Read(m_handle, m_gen, "e.value", v, st)   ' in Wv2Element
'=======================================================
Friend Function Elem_Read(ByVal elemHandle As Long, _
                          ByVal elemGen As String, _
                          ByVal valueExpr As String, _
                          ByRef outVal As String, _
                          ByRef outStatus As String) As Boolean
    Dim js As String
    Dim res As String
    Dim gen As String

    outVal = ""
    outStatus = ""
    Elem_Read = False

    If Len(m_domGen) > 0 Then
        If elemGen <> m_domGen Then
            outStatus = "stale"
            Exit Function
        End If
    End If

    js = "(function(){" & JsRegistryPrologue() & _
         "if(R.gen!==" & JsQuote(elemGen) & "){return {s:'gen',g:R.gen};}" & _
         "var e=R.els[" & CStr(elemHandle) & "];" & _
         "if(!e){return {s:'nil',g:R.gen};}" & _
         "var x=" & valueExpr & ";" & _
         "if(x===null||x===undefined){return {s:'ok',g:R.gen,has:false,v:''};}" & _
         "return {s:'ok',g:R.gen,has:true,v:String(x)};})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        outStatus = m_lastEvalError
        Exit Function
    End If

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    If InStr(1, res, """s"":""ok""") = 0 Then
        outStatus = "stale"
        Exit Function
    End If

    If InStr(1, res, """has"":true") = 0 Then
        outVal = ""
        Elem_Read = True
        Exit Function
    End If

    Tools_Wv2Json.JsonPickStr res, "v", outVal
    Elem_Read = True
End Function

'=======================================================
' Function: Elem_CheckStale
' Purpose: Whether an element handle is no longer valid (for Wv2Element)
'
' Description:
'   Friend. Same fast path as Elem_Read, then asks the page whether the
'   generation matches and the slot still holds an element. When it cannot
'   tell, it answers True (stale), the safe side; outStatus says why.
'
' Parameters:
'   elemHandle - the index in R.els. Required.
'   elemGen - the generation the handle was taken under. Required.
'   outStatus - receives the EvalSync error when the check failed. Required.
'
' Returns:
'   Boolean - True when stale or not checkable; False when still valid
'
' Usage:
'   stale = m_pane.Elem_CheckStale(m_handle, m_gen, st)   ' in Wv2Element
'=======================================================
Friend Function Elem_CheckStale(ByVal elemHandle As Long, _
                                ByVal elemGen As String, _
                                ByRef outStatus As String) As Boolean
    Dim js As String
    Dim res As String
    Dim gen As String

    outStatus = ""
    Elem_CheckStale = True

    If Len(m_domGen) > 0 Then
        If elemGen <> m_domGen Then Exit Function
    End If

    js = "(function(){" & JsRegistryPrologue() & _
         "var ok=(R.gen===" & JsQuote(elemGen) & ")&&(!!R.els[" & CStr(elemHandle) & "]);" & _
         "return {s:ok?'ok':'stale',g:R.gen};})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        outStatus = m_lastEvalError
        Exit Function
    End If

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    Elem_CheckStale = (InStr(1, res, """s"":""ok""") = 0)
End Function

'=======================================================
' Function: Elem_Exec
' Purpose: Run one write or action on a registered element (for Wv2Element)
'
' Description:
'   Friend; the write-side twin of Elem_Read (Value =, Click, SetAttribute).
'   actionStmts runs with the element in e and may put a route name in rv
'   (for example "setter" or "direct" for a value write), returned in outVal.
'   Exceptions are not caught here: View_ExecuteScriptSafe already wraps the
'   code, so they arrive as LastEvalError ("TypeError: ...").
'   Success means the JavaScript ran without an exception, not that the page
'   reacted: a click on a disabled button succeeds and does nothing.
'
' Parameters:
'   elemHandle - the index in R.els. Required.
'   elemGen - the generation the handle was taken under. Required.
'   actionStmts - JS statements using e, ending with a semicolon. Required.
'   outVal - receives rv; "" when the action sets none. Required.
'   outStatus - receives "stale" or the EvalSync error. Required.
'
' Returns:
'   Boolean - True when the statements ran to the end
'
' Usage:
'   ok = m_pane.Elem_Exec(m_handle, m_gen, "e.click();", rv, st)   ' in Wv2Element
'=======================================================
Friend Function Elem_Exec(ByVal elemHandle As Long, _
                          ByVal elemGen As String, _
                          ByVal actionStmts As String, _
                          ByRef outVal As String, _
                          ByRef outStatus As String) As Boolean
    Dim js As String
    Dim res As String
    Dim gen As String

    outVal = ""
    outStatus = ""
    Elem_Exec = False

    If Len(m_domGen) > 0 Then
        If elemGen <> m_domGen Then
            outStatus = "stale"
            Exit Function
        End If
    End If

    js = "(function(){" & JsRegistryPrologue() & _
         "if(R.gen!==" & JsQuote(elemGen) & "){return {s:'gen',g:R.gen};}" & _
         "var e=R.els[" & CStr(elemHandle) & "];" & _
         "if(!e){return {s:'nil',g:R.gen};}" & _
         "var rv='';" & actionStmts & _
         "return {s:'ok',g:R.gen,v:String(rv)};})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        outStatus = m_lastEvalError
        Exit Function
    End If

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    If InStr(1, res, """s"":""ok""") = 0 Then
        outStatus = "stale"
        Exit Function
    End If

    Tools_Wv2Json.JsonPickStr res, "v", outVal
    Elem_Exec = True
End Function

'=======================================================
' Property Get: ImplicitWaitSec
' Purpose: How long QuerySelector and GetElementById keep retrying
'
' Description:
'   0 (the default) is off: one round trip, and Nothing with LastEvalOk = True
'   keeps meaning "really not there". WaitFor and WaitGone ignore it.
'
' Returns:
'   Single - seconds
'
' Usage:
'   Debug.Print p.ImplicitWaitSec
'=======================================================
Public Property Get ImplicitWaitSec() As Single
    ImplicitWaitSec = m_implicitWaitSec
End Property

'=======================================================
' Property Let: ImplicitWaitSec
' Purpose: Set the implicit wait of QuerySelector and GetElementById
'
' Parameters:
'   waitSec - seconds to keep retrying; a negative value is taken as 0.
'             Required.
'
' Usage:
'   p.ImplicitWaitSec = 5      ' later lookups retry for up to 5 s
'   p.ImplicitWaitSec = 0      ' back to one round trip
'=======================================================
Public Property Let ImplicitWaitSec(ByVal waitSec As Single)
    If waitSec < 0 Then waitSec = 0
    m_implicitWaitSec = waitSec
    Tools_Wv2Log.LogD "Wv2Pane.ImplicitWaitSec = " & waitSec & " s"
End Property

'=======================================================
' Function: WaitFor
' Purpose: Wait until an element that matches a selector exists
'
' Description:
'   Polls from VBA (ExecuteScript does not wait for a Promise), about every
'   140 ms: a 100 ms pause plus the round trip. Presence only: an element
'   with display:none counts as there. A failure (bad selector, in-callback,
'   no view yet) returns at once instead of waiting it out, so do not call it
'   right after opening a tab, before EvalSync works. Do not break or step in
'   the debugger while it waits.
'
' Parameters:
'   selector - the CSS selector. Required.
'   timeoutSec - the limit in seconds; 0 or less means 10. Optional,
'                default 10.
'
' Returns:
'   Wv2Element - the element; Nothing when it did not appear in time
'                (LastEvalOk = True) or on failure (LastEvalOk = False)
'
' Usage:
'   Set el = p.WaitFor("#result", 5)
'   If el Is Nothing Then Debug.Print IIf(p.LastEvalOk, "not yet", p.LastEvalError)
'=======================================================
Public Function WaitFor(ByVal selector As String, _
                        Optional ByVal timeoutSec As Single = WAIT_TIMEOUT_DEFAULT) As Wv2Element
    If timeoutSec <= 0 Then timeoutSec = WAIT_TIMEOUT_DEFAULT

    Set WaitFor = FindWithWait("document.querySelector(" & JsQuote(selector) & ")", _
                               "WaitFor", selector, timeoutSec)
End Function

'=======================================================
' Function: WaitGone
' Purpose: Wait until no element matches a selector
'
' Description:
'   Polls with ExistsNow, which does not register anything: polling with
'   FindOne would push the still-present element onto the registry on every
'   round. A failure returns at once.
'
' Parameters:
'   selector - the CSS selector. Required.
'   timeoutSec - the limit in seconds; 0 or less means 10. Optional,
'                default 10.
'
' Returns:
'   Boolean - True when gone (or never there); False when still there at the
'             limit (LastEvalOk = True) or on failure (LastEvalOk = False)
'
' Usage:
'   If Not p.WaitGone(".spinner", 10) Then Debug.Print "still spinning"
'=======================================================
Public Function WaitGone(ByVal selector As String, _
                         Optional ByVal timeoutSec As Single = WAIT_TIMEOUT_DEFAULT) As Boolean
    Dim t0 As Single
    Dim found As Boolean
    Dim ok As Boolean

    WaitGone = False
    If timeoutSec <= 0 Then timeoutSec = WAIT_TIMEOUT_DEFAULT

    t0 = Timer
    Do
        found = ExistsNow(selector, ok)

        If Not ok Then
            Tools_Wv2Log.LogE "Wv2Pane.WaitGone: failed (" & selector & ") err=" & m_lastEvalError
            Exit Function
        End If

        If Not found Then
            WaitGone = True
            Exit Function
        End If

        If ElapsedSec(t0) >= timeoutSec Then
            Tools_Wv2Log.LogE "Wv2Pane.WaitGone: timed out (" & selector & ") " & _
                        timeoutSec & " s and still there"
            Exit Function
        End If

        PollPause
    Loop
End Function

'=======================================================
' Function: FindWithWait
' Purpose: Repeat FindOne until the element is found or time runs out
'
' Description:
'   Retries only on "not found" (Nothing with LastEvalOk = True); a failure
'   ends it at once. With waitSec <= 0 it tries exactly once. While retrying
'   FindOne runs quiet, so the Immediate window is not flooded.
'
' Parameters:
'   finderExpr - a JS expression returning one element or null. Required.
'   apiName - the calling API, for the log. Required.
'   arg - the selector or id, for the log. Required.
'   waitSec - how long to keep trying, in seconds. Required.
'
' Returns:
'   Wv2Element - the element, or Nothing (see LastEvalOk)
'
' Usage:
'   Set el = FindWithWait(expr, "WaitFor", selector, timeoutSec)
'=======================================================
Private Function FindWithWait(ByVal finderExpr As String, _
                              ByVal apiName As String, _
                              ByVal arg As String, _
                              ByVal waitSec As Single) As Wv2Element
    Dim el As Wv2Element
    Dim t0 As Single

    t0 = Timer
    Do
        Set el = FindOne(finderExpr, apiName, arg, (waitSec > 0))

        If Not el Is Nothing Then
            Set FindWithWait = el
            Exit Function
        End If

        If Not m_lastEvalOk Then Exit Function
        If waitSec <= 0 Then Exit Function
        If ElapsedSec(t0) >= waitSec Then
            Tools_Wv2Log.LogE "Wv2Pane." & apiName & ": timed out (" & arg & ") " & _
                        waitSec & " s and still not found"
            Exit Function
        End If

        PollPause
    Loop
End Function

'=======================================================
' Function: ExistsNow
' Purpose: Whether an element matches a selector now, in one round trip
'
' Description:
'   Does not register the element (WaitGone polls with it). Updates the
'   generation cache.
'
' Parameters:
'   selector - the CSS selector. Required.
'   outOk - receives True when the JavaScript ran; when False the result
'           means nothing. Required.
'
' Returns:
'   Boolean - True when at least one element matches
'
' Usage:
'   found = ExistsNow(selector, ok)
'=======================================================
Private Function ExistsNow(ByVal selector As String, ByRef outOk As Boolean) As Boolean
    Dim js As String
    Dim res As String
    Dim gen As String

    ExistsNow = False
    outOk = False

    js = "(function(){" & JsRegistryPrologue() & _
         "var e=document.querySelector(" & JsQuote(selector) & ");" & _
         "return {g:R.gen,found:!!e};})()"

    res = EvalSync(js)
    If Not m_lastEvalOk Then Exit Function

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    outOk = True
    ExistsNow = (InStr(1, res, """found"":true") > 0)
End Function

'=======================================================
' Sub: PollPause
' Purpose: Pause one polling interval (100 ms) while pumping messages
'
' Description:
'   Loops on DoEvents with 1 ms sleeps, never one long Sleep: the WebView2
'   completions must keep being delivered while the wait loops pause.
'
' Usage:
'   PollPause
'=======================================================
Private Sub PollPause()
    Dim t0 As Single

    t0 = Timer
    Do
        DoEvents
        If ElapsedSec(t0) >= POLL_INTERVAL_SEC Then Exit Do
        Sleep WAIT_PAUSE_MS
    Loop
End Sub

'=======================================================
' Function: ElapsedSec
' Purpose: Seconds since a Timer value, safe across midnight
'
' Description:
'   Timer restarts at 0 at midnight; a plain subtraction would turn negative
'   and a wait loop would never end. A negative difference gets 86400 added.
'
' Parameters:
'   sinceTimer - the earlier Timer value. Required.
'
' Returns:
'   Single - elapsed seconds
'
' Usage:
'   If ElapsedSec(t0) >= timeoutSec Then Exit Function
'=======================================================
Private Function ElapsedSec(ByVal sinceTimer As Single) As Single
    Dim d As Single

    d = Timer - sinceTimer
    If d < 0 Then d = d + 86400
    ElapsedSec = d
End Function

'=======================================================
' Function: SpaProbeState
' Purpose: Repair the in-page SPA probe if needed and read its state
'
' Description:
'   One round trip: SpaProbeJs (create or rebuild the probe, health check
'   included), SpaProbeApplyJs (send the ignore lists), then read the state.
'   JSON keys: v version, h healthy, g probe generation, rp rebuilds,
'   f / x fetch / XHR in flight, q ms since the last counted DOM change,
'   qn ms since the last request ended, m / sm DOM changes counted / ignored,
'   n / sn requests counted / ignored, up ms since the probe was set, ob
'   MutationObserver alive, sda / sdh DOM signal armed / hits, sna / snh
'   network signal armed / hits, sua / suh URL signal armed / matches now,
'   lgN / lgOn diagnostic log size / on, il up to 5 requests in flight
'   ("xhr 1234ms <url>"), ifn / ifo requests in flight shorter / longer than
'   StaleInflightMs.
'
' Returns:
'   String - the state JSON; "" on failure (LastEvalOk = False)
'
' Usage:
'   Debug.Print p.SpaProbeState
'=======================================================
Public Function SpaProbeState() As String
    Dim js As String

    js = "(function(){" & SpaProbeJs() & SpaProbeApplyJs() & _
         "return {v:P.v,h:HP(P),g:P.gen,rp:P.repairs," & _
         "f:P.fetchN,x:P.xhrN," & _
         "q:Math.round(N()-P.lastMut),qn:Math.round(N()-P.lastNet)," & _
         "m:P.mutN,sm:P.skipMut,n:P.netN,sn:P.skipNet," & _
         "up:Math.round(N()-P.since),ob:!!P.ob," & _
         "sda:!!P.sdArmed,sdh:P.sdHits,sna:!!P.snArmed,snh:P.snHits," & _
         "sua:!!P.suArmed," & _
         "suh:(P.suArmed&&String(location.href).indexOf(P.suPat)>=0)?1:0," & _
         "lgN:P.log.length,lgOn:!!P.logOn," & _
         "il:P.ifl.map(function(o){" & _
         "return o.w+' '+Math.round(N()-o.t)+'ms '+o.u;}).slice(0,5).join(' # ')," & _
         "ifn:P.ifl.filter(function(o){return (N()-o.t)<" & StaleMsJs() & ";}).length," & _
         "ifo:P.ifl.filter(function(o){return (N()-o.t)>=" & StaleMsJs() & ";}).length};})()"

    SpaProbeState = EvalSync(js)

    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.SpaProbeState: failed err=" & m_lastEvalError
        SpaProbeState = ""
    End If
End Function

'=======================================================
' Function: SpaProbeHealthy
' Purpose: Whether the in-page SPA probe is healthy
'
' Description:
'   Reads h from SpaProbeState. When the state cannot be read it answers
'   False; check LastEvalOk to tell the two apart.
'
' Returns:
'   Boolean - True when the probe is intact
'
' Usage:
'   Debug.Print p.SpaProbeHealthy
'=======================================================
Public Function SpaProbeHealthy() As Boolean
    Dim st As String

    st = SpaProbeState()
    If Not m_lastEvalOk Then Exit Function

    SpaProbeHealthy = (InStr(1, st, """h"":true") > 0)
End Function

'=======================================================
' Function: SpaProbeReset
' Purpose: Make the page rebuild the SPA probe
'
' Description:
'   Normally not needed: the health check rebuilds a broken probe by itself.
'   Use it to zero the counters or to test the health check. It spoils the
'   version number so the probe is rebuilt; window.__wv2p is not set to null,
'   so the generation and rebuild count keep rising and the ignore lists carry
'   over. The original fetch / XHR are not restored: the current
'   window.fetch is wrapped again, since a framework may hold the old wrapper.
'
' Returns:
'   Boolean - True on success (LastEvalOk)
'
' Usage:
'   p.SpaProbeReset
'=======================================================
Public Function SpaProbeReset() As Boolean
    Dim js As String

    js = "(function(){var o=window.__wv2p;if(o){o.v=-1;}" & SpaProbeJs() & _
         "return {g:P.gen,h:HP(P)};})()"

    EvalSync js
    SpaProbeReset = m_lastEvalOk

    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.SpaProbeReset: failed err=" & m_lastEvalError
    Else
        Tools_Wv2Log.LogD "Wv2Pane.SpaProbeReset: probe rebuilt"
    End If
End Function

'=======================================================
' Function: SpaProbeJs
' Purpose: The JavaScript that creates, checks and repairs the SPA probe
'
' Description:
'   Leaves the probe bound to P and the health check as HP(P). The probe
'   (window.__wv2p) counts fetch calls (+1 on call, -1 when settled), XHR
'   (+1 on send, -1 on loadend, once) and DOM changes through a
'   MutationObserver, keeps a list of requests in flight and an optional
'   200-entry diagnostic log, and holds the arm / disarm functions of the
'   explicit signals. The health check wants the right version, window.fetch
'   and XHR open/send still being the probe's wrappers, and a live observer;
'   page frameworks do replace them. A rebuild wraps the CURRENT fetch / XHR
'   (keeping a framework's own wrapper working), never wraps its own wrapper
'   twice, and carries over the ignore lists and the log switch. Requests
'   started before the probe exists are not counted. An ignored request is
'   still checked against an armed network signal. Bump SPA_PROBE_VER when
'   the probe code changes, so pages holding an old probe rebuild it.
'
' Returns:
'   String - JavaScript statements (single-quoted JS string literals)
'
' Usage:
'   js = "(function(){" & SpaProbeJs() & "return {h:HP(P)};})()"
'=======================================================
Private Function SpaProbeJs() As String
    Dim js As String

    js = "var V=" & CStr(SPA_PROBE_VER) & ",N=function(){return performance.now();};"
    js = js & "var XP=(window.XMLHttpRequest?XMLHttpRequest.prototype:null);"
    js = js & "var HP=function(p){return !!p&&p.v===V" & _
                      "&&(typeof window.fetch!=='function'||window.fetch===p.fw)" & _
                      "&&(!XP||(XP.open===p.xo&&XP.send===p.xs))&&!!p.ob;};"
    js = js & "var P=window.__wv2p;"
    js = js & "if(!HP(P)){var prev=P;"

    js = js & "var q={v:V,gen:(prev?((prev.gen||0)+1):1)," & _
                      "repairs:(prev?((prev.repairs||0)+1):0)," & _
                      "since:N(),lastMut:N(),lastNet:N()," & _
                      "fetchN:0,xhrN:0,mutN:0,netN:0,skipMut:0,skipNet:0," & _
                      "sdArmed:false,sdSel:'',sdHits:0,sdObs:null," & _
                      "snArmed:false,snPat:'',snHits:0," & _
                      "suArmed:false,suPat:''," & _
                      "ifl:[],log:[],logOn:(prev&&prev.logOn?true:false)," & _
                      "ignoreNet:(prev&&prev.ignoreNet?prev.ignoreNet:[])," & _
                      "ignoreSel:(prev&&prev.ignoreSel?prev.ignoreSel:'')};"

    js = js & "var ig=function(u){var a=q.ignoreNet,i;" & _
                      "for(i=0;i<a.length;i++){if(u.indexOf(a[i])>=0){return true;}}return false;};"
    js = js & "var sk=function(t){if(!q.ignoreSel){return false;}" & _
                      "try{var e=(t&&t.nodeType===1)?t:(t?t.parentElement:null);" & _
                      "return !!(e&&e.closest(q.ignoreSel));}catch(x){return false;}};"

    js = js & "var lg=function(k,d){if(!q.logOn){return;}" & _
                      "q.log.push(Math.round(N())+' '+k+' '+String(d).slice(0,120));" & _
                      "if(q.log.length>200){q.log.shift();}};q.lg=lg;"
    js = js & "var ifA=function(u,w){var o={u:String(u).slice(0,150),t:N(),w:w};" & _
                      "q.ifl.push(o);lg('NET+',w+' '+o.u);return o;};"
    js = js & "var ifD=function(o){var i=q.ifl.indexOf(o);" & _
                      "if(i>=0){q.ifl.splice(i,1);}" & _
                      "lg('NET-',Math.round(N()-o.t)+'ms '+o.u);};"

    js = js & "var sn=function(u){if(q.snArmed&&q.snPat&&" & _
                      "String(u).indexOf(q.snPat)>=0){q.snHits++;q.lastMut=N();" & _
                      "lg('SIG','net hit '+String(u).slice(0,80));}};q.sn=sn;"
    js = js & "q.armUrl=function(pat){q.suPat=pat;q.suArmed=true;return 0;};"
    js = js & "q.armDom=function(sel){var n;" & _
                      "try{n=document.querySelector(sel);}catch(e){return -2;}" & _
                      "if(!n){return -1;}" & _
                      "if(q.sdObs){try{q.sdObs.disconnect();}catch(e){}}" & _
                      "q.sdSel=sel;q.sdHits=0;q.sdArmed=true;" & _
                      "q.sdObs=new MutationObserver(function(ms){" & _
                      "q.sdHits+=ms.length;q.lastMut=N();" & _
                      "lg('SIG','dom hit x'+ms.length);});" & _
                      "q.sdObs.observe(n," & _
                      "{childList:true,characterData:true,subtree:true,attributes:true});" & _
                      "return 0;};"
    js = js & "q.armNet=function(pat){q.snPat=pat;q.snHits=0;q.snArmed=true;return 0;};"
    js = js & "q.disarm=function(){if(q.sdObs){try{q.sdObs.disconnect();}catch(e){}}" & _
                      "q.sdObs=null;q.sdArmed=false;q.snArmed=false;q.suArmed=false;" & _
                      "return 0;};"

    js = js & "if(typeof window.fetch==='function'){"
    js = js & "var of=(prev&&prev.of&&prev.fw===window.fetch)?prev.of:window.fetch;q.of=of;"
    js = js & "q.fw=function(u,o){" & _
                      "var r=(typeof u==='string')?u:((u&&u.url)?u.url:'');" & _
                      "var sp=ig(r);if(sp){q.skipNet++;}else{q.netN++;q.fetchN++;}" & _
                      "var en=sp?null:ifA(r,'fetch');" & _
                      "var d=function(){if(!sp){q.fetchN--;q.lastNet=N();ifD(en);}sn(r);};" & _
                      "return of.apply(this,arguments).then(" & _
                      "function(v){d();return v;},function(e){d();throw e;});};"
    js = js & "window.fetch=q.fw;}"

    js = js & "if(XP){"
    js = js & "var oo=(prev&&prev.oo&&prev.xo===XP.open)?prev.oo:XP.open;"
    js = js & "var os=(prev&&prev.os&&prev.xs===XP.send)?prev.os:XP.send;q.oo=oo;q.os=os;"
    js = js & "q.xo=function(m,u){try{this.__wv2u=String(u);}catch(e){}" & _
                      "return oo.apply(this,arguments);};"
    js = js & "q.xs=function(){var s=this;try{var u=s.__wv2u||'';" & _
                      "var sp=ig(u);if(sp){q.skipNet++;}else{q.netN++;q.xhrN++;}" & _
                      "var en=sp?null:ifA(u,'xhr');" & _
                      "s.addEventListener('loadend',function(){" & _
                      "if(!s.__wv2d){s.__wv2d=true;" & _
                      "if(!sp){q.xhrN--;q.lastNet=N();ifD(en);}sn(u);}});}catch(e){}" & _
                      "return os.apply(this,arguments);};"
    js = js & "XP.open=q.xo;XP.send=q.xs;}"

    js = js & "try{q.ob=new MutationObserver(function(ms){" & _
                      "var i,c=0,t;for(i=0;i<ms.length;i++){t=ms[i].target;" & _
                      "if(ms[i].type==='characterData'){t=(t&&t.parentElement)?t.parentElement:t;}" & _
                      "if(sk(t)){q.skipMut++;}else{c++;}}" & _
                      "if(c>0){q.mutN+=c;q.lastMut=N();lg('DOM','x'+c);}});"
    js = js & "q.ob.observe(document," & _
                      "{childList:true,characterData:true,subtree:true,attributes:true});" & _
                      "}catch(e){q.ob=null;}"

    js = js & "window.__wv2p=q;P=q;}"

    SpaProbeJs = js
End Function

'=======================================================
' Function: WaitSettled
' Purpose: Wait until network requests and DOM changes have calmed down
'
' Description:
'   Polls SpaProbeState. Settled = no request in flight (requests older than
'   StaleInflightMs do not count), no DOM change for stableMs, and every armed
'   signal hit. The quiet window is measured from the call, so it always waits
'   at least stableMs: an effect that starts a little after the action is
'   still caught. One that starts later than stableMs is missed; arm a signal
'   for that. True does NOT prove the application finished: a page that
'   ignored the action is quiet too. Use the Arm* signals for important
'   steps. If an armed signal vanished from the page (a navigation), it fails
'   with "signal-lost" instead of waiting without the condition. Armed signals
'   are used up by this call, success or not. LastSettleInfo holds the
'   breakdown. Do not break or step in the debugger while it waits.
'
' Parameters:
'   timeoutSec - the limit in seconds; 0 or less means 10. Optional,
'                default 10.
'   stableMs - the quiet window in ms; negative means 500. Optional,
'              default 500.
'
' Returns:
'   Boolean - True when settled; False when not settled in time
'             (LastEvalOk = True) or on failure (LastEvalOk = False)
'
' Usage:
'   el.Click
'   If Not p.WaitSettled(10) Then Debug.Print p.LastSettleInfo
'=======================================================
Public Function WaitSettled(Optional ByVal timeoutSec As Single = WAIT_TIMEOUT_DEFAULT, _
                            Optional ByVal stableMs As Long = SETTLE_STABLE_MS_DEFAULT) As Boolean
    Dim t0 As Single
    Dim st As String
    Dim inflight As Long
    Dim quietMs As Long
    Dim quietEff As Long
    Dim elapsedMs As Long
    Dim polls As Long
    Dim sigOk As Boolean
    Dim inflightList As String
    Dim stale As Long

    WaitSettled = False
    m_lastSettle = ""
    If timeoutSec <= 0 Then timeoutSec = WAIT_TIMEOUT_DEFAULT
    If stableMs < 0 Then stableMs = SETTLE_STABLE_MS_DEFAULT

    t0 = Timer
    Do
        polls = polls + 1
        st = SpaProbeState()

        If Not m_lastEvalOk Then
            m_lastSettle = "error " & m_lastEvalError
            Tools_Wv2Log.LogW "Wv2Pane.WaitSettled: failed err=" & m_lastEvalError
            m_sigDom = False
            m_sigNet = False
            m_sigUrl = False
            Exit Function
        End If

        inflight = Tools_Wv2Json.JsonGetNum(st, "ifn")
        stale = Tools_Wv2Json.JsonGetNum(st, "ifo")
        quietMs = Tools_Wv2Json.JsonGetNum(st, "q")

        If m_sigDom Or m_sigNet Or m_sigUrl Then
            If (m_sigDom And InStr(1, st, """sda"":true") = 0) Or _
               (m_sigNet And InStr(1, st, """sna"":true") = 0) Or _
               (m_sigUrl And InStr(1, st, """sua"":true") = 0) Then
                m_lastSettle = "signal-lost (the arm disappeared, e.g. by a navigation)"
                Tools_Wv2Log.LogW "Wv2Pane.WaitSettled: SIGNAL LOST - " & _
                            "the armed signal is gone from the page. " & _
                            "The page has probably navigated (arm it again)"
                DisarmSignals
                Exit Function
            End If
        End If

        sigOk = True
        If m_sigDom Then
            If Tools_Wv2Json.JsonGetNum(st, "sdh") = 0 Then sigOk = False
        End If
        If m_sigNet Then
            If Tools_Wv2Json.JsonGetNum(st, "snh") = 0 Then sigOk = False
        End If
        If m_sigUrl Then
            If Tools_Wv2Json.JsonGetNum(st, "suh") = 0 Then sigOk = False
        End If

        elapsedMs = CLng(ElapsedSec(t0) * 1000)
        quietEff = quietMs
        If quietEff > elapsedMs Then quietEff = elapsedMs

        If inflight = 0 And quietEff >= stableMs And sigOk Then
            m_lastSettle = "stable q=" & quietMs & "ms(eff=" & quietEff & ") slack=" & _
                           (quietEff - stableMs) & "ms polls=" & polls & _
                           " elapsed=" & Format$(ElapsedSec(t0), "0.00") & "s" & _
                           IIf(stale > 0, " (" & stale & " lingering requests ignored)", "") & _
                           SigInfoOf(st)
            WaitSettled = True
            DisarmSignals
            Exit Function
        End If

        If ElapsedSec(t0) >= timeoutSec Then
            Tools_Wv2Json.JsonPickStr st, "il", inflightList

            m_lastSettle = "timeout inflight=" & inflight & _
                           IIf(stale > 0, "(" & stale & " lingering requests ignored)", "") & _
                           " q=" & quietMs & _
                           "ms (stableMs=" & stableMs & ") polls=" & polls & _
                           SigInfoOf(st)
            If Len(inflightList) > 0 Then
                m_lastSettle = m_lastSettle & " | in flight: " & inflightList
            End If
            Tools_Wv2Log.LogD "Wv2Pane.WaitSettled: timed out " & m_lastSettle
            DisarmSignals
            Exit Function
        End If

        PollPause
    Loop
End Function

'=======================================================
' Property Get: LastSettleInfo
' Purpose: The breakdown of the last WaitSettled
'
' Description:
'   "stable q=<ms>(eff=<ms>) slack=<ms> polls=<n> elapsed=<s>", or
'   "timeout inflight=<n> q=<ms> ... | in flight: <requests>", or
'   "signal-lost ..." / "error <reason>", plus "signal=dom:hit ..." when
'   signals were armed. A slack under about 100 ms is a close call: raise
'   stableMs or arm a signal.
'
' Returns:
'   String - the breakdown; "" before the first wait
'
' Usage:
'   Debug.Print p.LastSettleInfo
'=======================================================
Public Property Get LastSettleInfo() As String
    LastSettleInfo = m_lastSettle
End Property

'=======================================================
' Property Get: AutoWaitAfterAction
' Purpose: Whether Wv2Element actions call WaitSettled by themselves
'
' Description:
'   When True, a successful .Value =, .Click or .SetAttribute of a Wv2Element
'   is followed by WaitSettled. The action's own result is unchanged; read
'   LastSettleInfo for the wait. Default False.
'
' Returns:
'   Boolean - the setting
'
' Usage:
'   Debug.Print p.AutoWaitAfterAction
'=======================================================
Public Property Get AutoWaitAfterAction() As Boolean
    AutoWaitAfterAction = m_autoWait
End Property

'=======================================================
' Property Let: AutoWaitAfterAction
' Purpose: Switch the automatic WaitSettled after Wv2Element actions
'
' Parameters:
'   onOff - True to wait after every successful action. Required.
'
' Usage:
'   p.AutoWaitAfterAction = True
'=======================================================
Public Property Let AutoWaitAfterAction(ByVal onOff As Boolean)
    m_autoWait = onOff
    Tools_Wv2Log.LogD "Wv2Pane.AutoWaitAfterAction = " & onOff
End Property

'=======================================================
' Function: AddIgnoreNetwork
' Purpose: Leave requests whose URL contains a pattern out of WaitSettled
'
' Description:
'   For background traffic such as analytics; the requests still run (this
'   blocks nothing). The list lives in VBA and is sent to the page on every
'   state read, so it survives navigations. Too broad a pattern makes
'   WaitSettled report settled too early: ignore only what the log shows to
'   be unrelated. A pattern already in the list is not added twice.
'
' Parameters:
'   urlPattern - a substring of the URL. Required.
'
' Returns:
'   Boolean - True when the pattern is in the list; False for ""
'
' Usage:
'   p.AddIgnoreNetwork "google-analytics"
'=======================================================
Public Function AddIgnoreNetwork(ByVal urlPattern As String) As Boolean
    Dim v As Variant

    If Len(urlPattern) = 0 Then Exit Function
    If m_ignoreNet Is Nothing Then Set m_ignoreNet = New Collection

    For Each v In m_ignoreNet
        If CStr(v) = urlPattern Then
            AddIgnoreNetwork = True
            Exit Function
        End If
    Next v

    m_ignoreNet.Add urlPattern
    Tools_Wv2Log.LogD "Wv2Pane.AddIgnoreNetwork: " & urlPattern & _
                " (" & m_ignoreNet.Count & " in the list)"
    AddIgnoreNetwork = True
End Function

'=======================================================
' Sub: ClearIgnoreNetwork
' Purpose: Empty the AddIgnoreNetwork list
'
' Usage:
'   p.ClearIgnoreNetwork
'=======================================================
Public Sub ClearIgnoreNetwork()
    Set m_ignoreNet = New Collection
    Tools_Wv2Log.LogD "Wv2Pane.ClearIgnoreNetwork: ignore list emptied"
End Sub

'=======================================================
' Property Get: IgnoreSelectors
' Purpose: The CSS selectors whose DOM changes WaitSettled ignores
'
' Returns:
'   String - comma-separated selectors; "" for none
'
' Usage:
'   Debug.Print p.IgnoreSelectors
'=======================================================
Public Property Get IgnoreSelectors() As String
    IgnoreSelectors = m_ignoreSel
End Property

'=======================================================
' Property Let: IgnoreSelectors
' Purpose: Set the CSS selectors whose DOM changes WaitSettled ignores
'
' Description:
'   Matched with closest(), so changes inside those elements are ignored
'   too. Kept in VBA and sent with every state read, like AddIgnoreNetwork.
'
' Parameters:
'   cssSelectors - comma-separated selectors; "" for none. Required.
'
' Usage:
'   p.IgnoreSelectors = ".clock, .ticker, #ads"
'=======================================================
Public Property Let IgnoreSelectors(ByVal cssSelectors As String)
    m_ignoreSel = cssSelectors
    Tools_Wv2Log.LogD "Wv2Pane.IgnoreSelectors = " & cssSelectors
End Property

'=======================================================
' Function: SpaProbeApplyJs
' Purpose: The JavaScript that sends the ignore lists to the probe
'
' Description:
'   Assumes P is bound (put after SpaProbeJs). Always sent, even when both
'   lists are empty: skipping it would leave the page's old lists in force,
'   so ClearIgnoreNetwork or IgnoreSelectors = "" would never take effect.
'
' Returns:
'   String - "P.ignoreNet=[...];P.ignoreSel=...;"
'
' Usage:
'   js = "(function(){" & SpaProbeJs() & SpaProbeApplyJs() & "return 1;})()"
'=======================================================
Private Function SpaProbeApplyJs() As String
    Dim js As String
    Dim arr As String
    Dim v As Variant

    If Not m_ignoreNet Is Nothing Then
        For Each v In m_ignoreNet
            If Len(arr) > 0 Then arr = arr & ","
            arr = arr & JsQuote(CStr(v))
        Next v
    End If

    js = "P.ignoreNet=[" & arr & "];P.ignoreSel=" & _
         JsQuote(m_ignoreSel) & ";"

    SpaProbeApplyJs = js
End Function

'=======================================================
' Function: ArmContentSignal
' Purpose: Arm a signal that fires when an existing element's subtree changes
'
' Description:
'   Arm, then act, then WaitSettled: the wait also requires a DOM change
'   under the element, and measures a full quiet window again after it. The
'   element must exist when armed (name a container that is already there,
'   not one the action will create); a missing element fails at once.
'   One-shot: the next WaitSettled uses it up.
'
' Parameters:
'   selector - CSS selector of the element to watch. Required.
'
' Returns:
'   Boolean - True when armed; False with LastEvalError "not-found",
'             "bad-selector" or the EvalSync error
'
' Usage:
'   p.ArmContentSignal "#result-table"
'   el.Click
'   If Not p.WaitSettled(10) Then Debug.Print p.LastSettleInfo
'=======================================================
Public Function ArmContentSignal(ByVal selector As String) As Boolean
    Dim js As String
    Dim res As String

    js = "(function(){" & SpaProbeJs() & SpaProbeApplyJs() & _
         "return {r:P.armDom(" & JsQuote(selector) & ")};})()"

    res = EvalSync(js)
    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.ArmContentSignal: failed err=" & m_lastEvalError
        Exit Function
    End If

    If InStr(1, res, """r"":0") = 0 Then
        If InStr(1, res, "-2") > 0 Then
            m_lastEvalError = "bad-selector"
        Else
            m_lastEvalError = "not-found"
        End If
        m_lastEvalOk = False
        Tools_Wv2Log.LogW "Wv2Pane.ArmContentSignal: cannot arm (" & selector & _
                    ") reason=" & m_lastEvalError
        Exit Function
    End If

    m_sigDom = True
    Tools_Wv2Log.LogD "Wv2Pane.ArmContentSignal: armed (" & selector & ")"
    ArmContentSignal = True
End Function

'=======================================================
' Function: ArmNetworkSignal
' Purpose: Arm a signal that fires when a request with a URL pattern completes
'
' Description:
'   The pattern is a substring of the URL; the signal fires when the response
'   returns. It cannot be checked in advance (the request has not run yet): a
'   misspelt pattern only shows as "net:miss" in LastSettleInfo after the
'   timeout; the diagnostic log (SpaProbeLogging) shows the real URLs.
'   One-shot.
'
' Parameters:
'   urlPattern - a substring of the URL. Required.
'
' Returns:
'   Boolean - True when armed; False for "" or on failure
'
' Usage:
'   p.ArmNetworkSignal "/api/search"
'=======================================================
Public Function ArmNetworkSignal(ByVal urlPattern As String) As Boolean
    Dim js As String

    If Len(urlPattern) = 0 Then Exit Function

    js = "(function(){" & SpaProbeJs() & SpaProbeApplyJs() & _
         "return {r:P.armNet(" & JsQuote(urlPattern) & ")};})()"

    EvalSync js
    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.ArmNetworkSignal: failed err=" & m_lastEvalError
        Exit Function
    End If

    m_sigNet = True
    Tools_Wv2Log.LogD "Wv2Pane.ArmNetworkSignal: armed (" & urlPattern & ")"
    ArmNetworkSignal = True
End Function

'=======================================================
' Function: DisarmSignals
' Purpose: Clear every armed signal, in VBA and in the page
'
' Description:
'   WaitSettled calls it when it ends. Call it yourself after arming when the
'   action is then not performed.
'
' Returns:
'   Boolean - True when the page side was cleared too (LastEvalOk)
'
' Usage:
'   p.DisarmSignals
'=======================================================
Public Function DisarmSignals() As Boolean
    m_sigDom = False
    m_sigNet = False
    m_sigUrl = False

    EvalSync "(function(){var p=window.__wv2p;" & _
             "if(p&&p.disarm){p.disarm();}return 1;})()"

    DisarmSignals = m_lastEvalOk
End Function

'=======================================================
' Function: SigInfoOf
' Purpose: Describe the armed signals' hits for LastSettleInfo
'
' Parameters:
'   st - the state JSON from SpaProbeState. Required.
'
' Returns:
'   String - e.g. " signal=dom:hit net:miss"; "" when nothing is armed
'
' Usage:
'   m_lastSettle = m_lastSettle & SigInfoOf(st)
'=======================================================
Private Function SigInfoOf(ByVal st As String) As String
    Dim r As String

    If m_sigDom Then
        r = r & " dom:"
        If Tools_Wv2Json.JsonGetNum(st, "sdh") > 0 Then r = r & "hit" Else r = r & "miss"
    End If

    If m_sigNet Then
        r = r & " net:"
        If Tools_Wv2Json.JsonGetNum(st, "snh") > 0 Then r = r & "hit" Else r = r & "miss"
    End If

    If m_sigUrl Then
        r = r & " url:"
        If Tools_Wv2Json.JsonGetNum(st, "suh") > 0 Then r = r & "hit" Else r = r & "miss"
    End If

    If Len(r) > 0 Then r = " signal=" & Trim$(r)
    SigInfoOf = r
End Function

'=======================================================
' Function: ArmUrlSignal
' Purpose: Arm a signal that fires when the page URL contains a string
'
' Description:
'   Some SPAs show completion only in the URL (a map search changes it to
'   /place/... and /@lat,lng,zoom), which no DOM change reveals; the probe
'   reads location.href on every state read. A URL that already matches
'   counts as a hit, so use a string the current URL does not contain.
'   One-shot.
'
' Parameters:
'   urlFragment - the text to wait for in the URL. Required.
'
' Returns:
'   Boolean - True when armed; False for "" or on failure
'
' Usage:
'   p.ArmUrlSignal "/place/"
'   el.Click
'   If p.WaitSettled(15) Then Debug.Print p.View_GetSource()
'=======================================================
Public Function ArmUrlSignal(ByVal urlFragment As String) As Boolean
    Dim js As String

    If Len(urlFragment) = 0 Then Exit Function

    js = "(function(){" & SpaProbeJs() & SpaProbeApplyJs() & _
         "return {r:P.armUrl(" & JsQuote(urlFragment) & ")};})()"

    EvalSync js
    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.ArmUrlSignal: failed err=" & m_lastEvalError
        Exit Function
    End If

    m_sigUrl = True
    Tools_Wv2Log.LogD "Wv2Pane.ArmUrlSignal: armed (" & urlFragment & ")"
    ArmUrlSignal = True
End Function

'=======================================================
' Property Get: SpaProbeLogging
' Purpose: Whether the probe's diagnostic log is on
'
' Returns:
'   Boolean - True when on; False when off or not readable (see LastEvalOk)
'
' Usage:
'   Debug.Print p.SpaProbeLogging
'=======================================================
Public Property Get SpaProbeLogging() As Boolean
    Dim st As String

    st = SpaProbeState()
    If Not m_lastEvalOk Then Exit Property

    SpaProbeLogging = (InStr(1, st, """lgOn"":true") > 0)
End Property

'=======================================================
' Property Let: SpaProbeLogging
' Purpose: Switch the probe's diagnostic log on or off
'
' Description:
'   When on, the page keeps its last 200 events: "NET+ <fetch|xhr> <url>"
'   (request started), "NET- <ms> <url>" (ended), "DOM x<n>" (a burst of
'   changes), "SIG ... hit" (an armed signal fired). Run once without
'   signals and read it (SpaProbeDrainLog) to decide what to arm or ignore.
'   Switching off empties the log. Do not leave it on: it costs the page.
'
' Parameters:
'   onOff - True to record. Required.
'
' Usage:
'   p.SpaProbeLogging = True
'=======================================================
Public Property Let SpaProbeLogging(ByVal onOff As Boolean)
    Dim js As String

    js = "(function(){" & SpaProbeJs() & _
         "P.logOn=" & IIf(onOff, "true", "false") & ";" & _
         "if(!P.logOn){P.log=[];}return {r:1};})()"

    EvalSync js
    Tools_Wv2Log.LogD "Wv2Pane.SpaProbeLogging = " & onOff & _
                IIf(m_lastEvalOk, "", " (failed: " & m_lastEvalError & ")")
End Property

'=======================================================
' Function: SpaProbeDrainLog
' Purpose: Move the probe's diagnostic log to Tools_Wv2Log
'
' Description:
'   Takes up to 60 entries per call out of the page (they are removed there)
'   and writes them with LogI. A result of 60 means more may be waiting.
'
' Returns:
'   Long - the number of entries written; 0 when none or on failure
'
' Usage:
'   Do While p.SpaProbeDrainLog = 60: Loop
'=======================================================
Public Function SpaProbeDrainLog() As Long
    Dim js As String
    Dim res As String
    Dim txt As String
    Dim lines As Variant
    Dim i As Long

    js = "(function(){" & SpaProbeJs() & _
         "var a=P.log.splice(0,60);" & _
         "return {n:a.length,s:a.join(String.fromCharCode(1))};})()"

    res = EvalSync(js, 10)
    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogW "Wv2Pane.SpaProbeDrainLog: failed err=" & m_lastEvalError
        Exit Function
    End If

    SpaProbeDrainLog = Tools_Wv2Json.JsonGetNum(res, "n")
    If SpaProbeDrainLog = 0 Then Exit Function

    Tools_Wv2Json.JsonPickStr res, "s", txt
    lines = Split(txt, ChrW$(1))

    Tools_Wv2Log.LogI "  --- diagnostic log (" & SpaProbeDrainLog & " entries) ---"
    For i = LBound(lines) To UBound(lines)
        Tools_Wv2Log.LogI "    " & lines(i)
    Next i
End Function

'=======================================================
' Property Get: StaleInflightMs
' Purpose: Age after which a request in flight no longer blocks WaitSettled
'
' Description:
'   Long polling and streaming requests never end (a map search keeps one
'   open), so WaitSettled would never settle. Requests older than this are
'   left out. A genuinely slow request is left out too, but by then the DOM
'   has been quiet as well. 0 counts every request. Default 10000.
'
' Returns:
'   Long - milliseconds
'
' Usage:
'   Debug.Print p.StaleInflightMs
'=======================================================
Public Property Get StaleInflightMs() As Long
    StaleInflightMs = m_staleMs
End Property

'=======================================================
' Property Let: StaleInflightMs
' Purpose: Set the age after which a request no longer blocks WaitSettled
'
' Parameters:
'   ms - milliseconds; 0 (or negative) counts every request. Required.
'
' Usage:
'   p.StaleInflightMs = 0      ' count every request
'=======================================================
Public Property Let StaleInflightMs(ByVal ms As Long)
    If ms < 0 Then ms = 0
    m_staleMs = ms
    Tools_Wv2Log.LogD "Wv2Pane.StaleInflightMs = " & ms & _
                IIf(ms = 0, " (off: every request counts)", "")
End Property

'=======================================================
' Function: StaleMsJs
' Purpose: StaleInflightMs as a JavaScript number literal
'
' Returns:
'   String - the value; "1e15" when it is 0, so every request counts as new
'
' Usage:
'   js = js & "return (N()-o.t)<" & StaleMsJs() & ";"
'=======================================================
Private Function StaleMsJs() As String
    If m_staleMs <= 0 Then
        StaleMsJs = "1e15"
    Else
        StaleMsJs = CStr(m_staleMs)
    End If
End Function

'=======================================================
' Function: QuerySelectorAll
' Purpose: Find every element that matches a CSS selector
'
' Description:
'   Registers up to maxCount matches, in document order, and returns them
'   as Wv2Element objects. When the page has more, LastAllTruncated is True
'   and a warning is logged. Each property read later is one round trip
'   (200 elements x one attribute is about 8 s); to collect many values at
'   once, write one EvalSync expression instead. Warns when the registry
'   holds 5000 elements or more.
'
' Parameters:
'   selector - the CSS selector. Required.
'   maxCount - the most elements to return; 0 or less means 200. Optional,
'              default 200.
'
' Returns:
'   Collection - of Wv2Element; empty (never Nothing) when nothing matches
'                or on failure (LastEvalOk tells which)
'
' Usage:
'   For Each el In p.QuerySelectorAll("a[href]")
'       Debug.Print el.GetAttribute("href")
'   Next el
'=======================================================
Public Function QuerySelectorAll(ByVal selector As String, _
                                 Optional ByVal maxCount As Long = ALL_MAX_DEFAULT) As Collection
    Dim js As String
    Dim res As String
    Dim gen As String
    Dim handles As String
    Dim parts As Variant
    Dim i As Long
    Dim el As Wv2Element
    Dim outCol As Collection

    Set outCol = New Collection
    Set QuerySelectorAll = outCol
    m_allTruncated = False

    If maxCount <= 0 Then maxCount = ALL_MAX_DEFAULT

    js = "(function(){" & JsRegistryPrologue() & _
         "var q=document.querySelectorAll(" & JsQuote(selector) & ");" & _
         "var mx=" & CStr(maxCount) & ",h=[],i;" & _
         "for(i=0;i<q.length&&i<mx;i++){R.els.push(q[i]);h.push(R.els.length-1);}" & _
         "return {g:R.gen,n:q.length,k:h.length,cut:(q.length>mx)," & _
         "h:h.join(','),tot:R.els.length};})()"

    res = EvalSync(js)

    If Not m_lastEvalOk Then
        Tools_Wv2Log.LogE "Wv2Pane.QuerySelectorAll: failed (" & selector & ") err=" & m_lastEvalError
        Exit Function
    End If

    If Tools_Wv2Json.JsonPickStr(res, "g", gen) Then
        m_domGen = gen
    End If

    m_allTruncated = (InStr(1, res, """cut"":true") > 0)
    If m_allTruncated Then
        Tools_Wv2Log.LogW "Wv2Pane.QuerySelectorAll: TRUNCATED (" & selector & _
                    ") the page has " & Tools_Wv2Json.JsonGetNum(res, "n") & _
                    " matches, stopped at " & maxCount & " (raise maxCount for more)"
    End If

    Tools_Wv2Json.JsonPickStr res, "h", handles
    If Len(handles) = 0 Then
        Debug.Print "Wv2Pane.QuerySelectorAll: 0 matches (" & selector & ")"
        WarnIfElementsPiled Tools_Wv2Json.JsonGetNum(res, "tot")
        Exit Function
    End If

    parts = Split(handles, ",")
    For i = LBound(parts) To UBound(parts)
        Set el = New Wv2Element
        el.InitElement Me, CLng(parts(i)), gen
        outCol.Add el
    Next i

    WarnIfElementsPiled Tools_Wv2Json.JsonGetNum(res, "tot")

    Debug.Print "Wv2Pane.QuerySelectorAll: " & outCol.Count & " matches (" & _
                selector & ") gen=" & gen
End Function

'=======================================================
' Property Get: LastAllTruncated
' Purpose: Whether the last QuerySelectorAll stopped at maxCount
'
' Returns:
'   Boolean - True when the page had more matches than were returned
'
' Usage:
'   If p.LastAllTruncated Then Debug.Print "raise maxCount or narrow the selector"
'=======================================================
Public Property Get LastAllTruncated() As Boolean
    LastAllTruncated = m_allTruncated
End Property

'=======================================================
' Property Get: ElementCount
' Purpose: How many elements the page's element registry holds
'
' Description:
'   Elements once found are never released (dropping them would silently
'   make Wv2Element objects stale); a navigation clears the registry. Check
'   it, and call ClearElementRegistry when it grows too large.
'
' Returns:
'   Long - the count; -1 on failure (reason in LastEvalError)
'
' Usage:
'   Debug.Print p.ElementCount
'=======================================================
Public Property Get ElementCount() As Long
    Dim res As String

    res = EvalSync("(function(){" & JsRegistryPrologue() & _
                  "return {n:R.els.length};})()")

    If Not m_lastEvalOk Then
        ElementCount = -1
        Exit Property
    End If

    ElementCount = Tools_Wv2Json.JsonGetNum(res, "n")
End Property

'=======================================================
' Sub: WarnIfElementsPiled
' Purpose: Log a warning when the element registry has grown large
'
' Description:
'   Warns from ELEMENT_WARN_COUNT (5000) elements on. Only warns: dropping
'   elements is left to the caller (ClearElementRegistry).
'
' Parameters:
'   total - the number of elements in the registry. Required.
'
' Usage:
'   WarnIfElementsPiled Tools_Wv2Json.JsonGetNum(res, "tot")
'=======================================================
Private Sub WarnIfElementsPiled(ByVal total As Long)
    If total < ELEMENT_WARN_COUNT Then Exit Sub

    Tools_Wv2Log.LogW "Wv2Pane: the element registry holds " & total & " elements " & _
                "(elements found are never released). If they are not needed, ClearElementRegistry " & _
                "rebuilds it, but every Wv2Element you hold becomes stale."
End Sub

'=======================================================
' Function: NetCaptureStart
' Purpose: Start recording the page's network requests (WebResourceRequested)
'
' Description:
'   A first step towards the F12 Network tab, from VBA alone. Registers the
'   WebResourceRequested handler, adds one filter per resource context (with
'   no filter at all WebView2 sends no event), hooks WebResourceResponseReceived
'   for the status column, clears the ring (NetLogClear) and starts counting.
'   Each request becomes one line in an in-memory ring (500 by default); read
'   it with NetLogDrain or NetLogLine. Already capturing: stops first, so no
'   old filter stays active. If no filter can be added, the handler is
'   removed and it returns False, rather than capturing nothing silently.
'   Requests served from a virtual host mapping
'   (View3_SetVirtualHostNameToFolderMapping) never raise the event. Call it
'   before Navigate to catch the first DOCUMENT request too.
'
' Parameters:
'   contexts - comma-separated resource contexts, by name or number:
'              DOCUMENT, STYLESHEET, IMAGE, MEDIA, FONT, SCRIPT, XHR
'              (XMLHTTPREQUEST), FETCH, TEXTTRACK, EVENTSOURCE, WEBSOCKET,
'              MANIFEST, SIGNEDEXCHANGE, PING, CSPVIOLATIONREPORT, OTHER, ALL;
'              "" means DOCUMENT,XHR,FETCH. Optional, default "".
'   uriFilter - URL pattern, * and ? allowed. Optional, default "*".
'
' Returns:
'   Boolean - True when capturing
'
' Usage:
'   p.NetCaptureStart                      ' documents, XHR and fetch
'   p.NetCaptureStart "ALL", "*example.com*"
'=======================================================
Public Function NetCaptureStart(Optional ByVal contexts As String = "", _
                                Optional ByVal uriFilter As String = "*") As Boolean
    Dim parts As Variant
    Dim i     As Long
    Dim ctx   As Long
    Dim added As Long
    Dim hr    As Long
    Dim spec  As String

    If m_closed Then
        Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStart: this pane is already closed"
        Exit Function
    End If
    If m_pView = 0 Then
        Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStart: m_pView not obtained yet (create the tab first)"
        Exit Function
    End If

    If m_netOn Then NetCaptureStop

    spec = Trim$(contexts)
    If LenB(spec) = 0 Then spec = NET_CTX_DEFAULT
    If LenB(Trim$(uriFilter)) = 0 Then uriFilter = "*"

    hr = View_AddWebResourceRequested()
    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.NetCaptureStart: add_WebResourceRequested failed hr=&H" & Hex(hr)
        Exit Function
    End If

    parts = Split(spec, ",")
    For i = LBound(parts) To UBound(parts)
        ctx = NetCtxFromName(CStr(parts(i)))
        If ctx < 0 Then
            Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStart: unknown context [" & Trim$(CStr(parts(i))) & _
                        "], skipped"
        Else
            hr = View_AddWebResourceRequestedFilter(uriFilter, ctx)
            If hr <> 0 Then
                Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStart: adding the filter failed " & _
                            NetCtxName(ctx) & " hr=&H" & Hex(hr)
            Else
                m_netFilters.Add uriFilter & vbTab & ctx
                added = added + 1
            End If
        End If
    Next i

    If added = 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.NetCaptureStart: NO FILTER COULD BE ADDED. " & _
                    "No event would ever arrive, so the handler is removed and the capture abandoned."
        View_RemoveWebResourceRequested
        Exit Function
    End If

    m_netRespOn = False
    hr = View2_AddWebResourceResponseReceived()
    If hr = 0 Then
        m_netRespOn = True
    Else
        Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStart: could not hook the response event hr=&H" & _
                    Hex(hr) & " - the status column of the list will stay blank."
    End If

    NetLogClear
    m_netOn = True
    NetCaptureStart = True

    Tools_Wv2Log.LogI "Wv2Pane.NetCaptureStart: capture started uri=" & uriFilter & _
                " contexts=" & spec & " (" & added & " filters)"
End Function

'=======================================================
' Function: NetCaptureStop
' Purpose: Stop recording network requests
'
' Description:
'   Removes every filter NetCaptureStart added (a filter left behind would
'   widen the next capture unnoticed), then both event handlers, and
'   releases any ResponseView still waiting for its body. When the pane is
'   closed or has no view, the filters are just forgotten. The ring and its
'   counters are kept for reading.
'
' Returns:
'   Boolean - True when every step succeeded (or nothing was capturing)
'
' Usage:
'   p.NetCaptureStop
'=======================================================
Public Function NetCaptureStop() As Boolean
    Dim v     As Variant
    Dim parts As Variant
    Dim hr    As Long
    Dim allOk As Boolean

    If Not m_netOn Then
        NetCaptureStop = True
        Exit Function
    End If

    allOk = True

    If m_closed Or m_pView = 0 Then
        Tools_Wv2Log.LogD "Wv2Pane.NetCaptureStop: no View, filter removal skipped"
    Else
        For Each v In m_netFilters
            parts = Split(CStr(v), vbTab)
            hr = View_RemoveWebResourceRequestedFilter(CStr(parts(0)), CLng(parts(1)))
            If hr <> 0 Then
                Tools_Wv2Log.LogW "Wv2Pane.NetCaptureStop: removing the filter failed " & _
                            CStr(parts(0)) & " / " & NetCtxName(CLng(parts(1))) & _
                            " hr=&H" & Hex(hr)
                allOk = False
            End If
        Next v
    End If
    Set m_netFilters = New Collection

    hr = View_RemoveWebResourceRequested()
    If hr <> 0 Then allOk = False

    hr = View2_RemoveWebResourceResponseReceived()
    If hr <> 0 Then allOk = False
    m_netRespOn = False

    NetRespPendingClear

    m_netOn = False
    NetCaptureStop = allOk

    Tools_Wv2Log.LogI "Wv2Pane.NetCaptureStop: capture stopped (fired " & m_netTotal & " / " & _
                "held " & m_netCount & " / overflowed " & m_netDropped & ")"
End Function

'=======================================================
' Property Get: NetCaptureOn
' Purpose: Whether network capture is running
'
' Returns:
'   Boolean - True between NetCaptureStart and NetCaptureStop
'
' Usage:
'   If Not p.NetCaptureOn Then p.NetCaptureStart
'=======================================================
Public Property Get NetCaptureOn() As Boolean
    NetCaptureOn = m_netOn
End Property

'=======================================================
' Property Get: NetLogCount
' Purpose: How many requests the ring holds now
'
' Description:
'   NetLogDrain sets it back to 0. If it is smaller than NetLogTotal, requests
'   were drained or dropped (NetLogDropped).
'
' Returns:
'   Long - the number of lines readable with NetLogLine
'
' Usage:
'   For i = 1 To p.NetLogCount: Debug.Print p.NetLogLine(i): Next i
'=======================================================
Public Property Get NetLogCount() As Long
    NetLogCount = m_netCount
End Property

'=======================================================
' Property Get: NetLogTotal
' Purpose: How many requests fired since the capture started
'
' Description:
'   Counts dropped ones too. NetLogDrain does not reset it; NetLogClear and
'   NetCaptureStart do.
'
' Returns:
'   Long - the running total
'
' Usage:
'   Debug.Print p.NetLogTotal
'=======================================================
Public Property Get NetLogTotal() As Long
    NetLogTotal = m_netTotal
End Property

'=======================================================
' Property Get: NetLogDropped
' Purpose: How many requests overflowed the ring and were lost
'
' Description:
'   A running total since the capture started, like NetLogTotal: NetLogDrain
'   does not reset it; NetLogClear does.
'
' Returns:
'   Long - the number of overwritten lines
'
' Usage:
'   If p.NetLogDropped > 0 Then p.NetLogCapacity = 5000
'=======================================================
Public Property Get NetLogDropped() As Long
    NetLogDropped = m_netDropped
End Property

'=======================================================
' Property Get: NetLogCapacity
' Purpose: The size of the request ring, in lines
'
' Returns:
'   Long - the capacity (default 500)
'
' Usage:
'   Debug.Print p.NetLogCapacity
'=======================================================
Public Property Get NetLogCapacity() As Long
    NetLogCapacity = m_netCap
End Property

'=======================================================
' Property Let: NetLogCapacity
' Purpose: Resize the request ring
'
' Description:
'   Rebuilds the ring, so its contents and counters are lost: set it before
'   capturing.
'
' Parameters:
'   n - lines, 1 to 50000 (values outside are clamped). Required.
'
' Usage:
'   p.NetLogCapacity = 2000
'=======================================================
Public Property Let NetLogCapacity(ByVal n As Long)
    If n < 1 Then n = 1
    If n > NET_CAP_MAX Then
        Tools_Wv2Log.LogW "Wv2Pane.NetLogCapacity: " & n & " exceeds the maximum " & NET_CAP_MAX & ", clamped"
        n = NET_CAP_MAX
    End If
    m_netCap = n
    NetRingAlloc
    Tools_Wv2Log.LogD "Wv2Pane.NetLogCapacity = " & m_netCap & " (ring rebuilt, now empty)"
End Property

'=======================================================
' Sub: NetLogClear
' Purpose: Empty the request ring and reset its counters
'
' Description:
'   Also resets NetLogTotal, NetLogDropped and the unmatched-response count,
'   and restarts the elapsed-ms clock (the next request shows +0 ms). To
'   empty the ring but keep the totals, use NetLogDrain.
'
' Usage:
'   p.NetLogClear
'=======================================================
Public Sub NetLogClear()
    NetRingAlloc
End Sub

'=======================================================
' Property Get: NetLogLine
' Purpose: Read one captured request without draining it
'
' Description:
'   Tab-separated: sequence no / elapsed ms / method / context / URL /
'   HTTP status / reason phrase. Status and reason are blank until the
'   response arrives (a 0 would look like a real code); "(unreadable)" when
'   the response came but could not be read.
'
' Parameters:
'   idx - 1 for the oldest line held, up to NetLogCount. Required.
'
' Returns:
'   String - the line; "" when idx is out of range
'
' Usage:
'   f = Split(p.NetLogLine(1), vbTab)   ' f(4) = URL, f(5) = status
'=======================================================
Public Property Get NetLogLine(ByVal idx As Long) As String
    Dim k As Long
    k = NetRingIndex(idx)
    If k < 0 Then Exit Property

    NetLogLine = m_netSeq(k) & vbTab & m_netMs(k) & vbTab & _
                 m_netMethod(k) & vbTab & NetCtxName(m_netCtx(k)) & vbTab & m_netUri(k) & _
                 vbTab & NetStatusText(m_netStatus(k)) & vbTab & m_netReason(k)
End Property

'=======================================================
' Function: NetLogDrain
' Purpose: Write the captured requests to Tools_Wv2Log and empty the ring
'
' Description:
'   One aligned line per request, plus a warning while NetLogDropped > 0
'   and a note of the unmatched responses (mostly images and CSS outside
'   the capture: normal). The running totals are kept. A request drained
'   before its response arrived loses that response (it is then counted as
'   unmatched). Read the result in the log file, not the Immediate window.
'
' Returns:
'   Long - the number of lines written; 0 when the ring was empty
'
' Usage:
'   p.NetLogDrain
'=======================================================
Public Function NetLogDrain() As Long
    Dim i As Long
    Dim n As Long

    n = m_netCount
    If n = 0 Then
        Tools_Wv2Log.LogI "  --- network requests: none held (fired in total " & m_netTotal & ") ---"
        Exit Function
    End If

    Tools_Wv2Log.LogI "  --- network requests: " & n & " (fired in total " & m_netTotal & ") ---"
    Tools_Wv2Log.LogI "          #       ms  method   context     HTTP URL"
    For i = 1 To n
        Tools_Wv2Log.LogI "      " & NetLogFormat(i)
    Next i

    If m_netDropped > 0 Then
        Tools_Wv2Log.LogW "  Since the capture started, " & m_netDropped & " requests overflowed and were dropped. " & _
                    "Raise NetLogCapacity or call NetLogDrain more often."
    End If

    If m_netUnmatched > 0 Then
        Tools_Wv2Log.LogI "  (responses with no request in the list: " & m_netUnmatched & " - " & _
                    "mostly images, CSS and other types not captured; this is normal)"
    End If

    NetLogDrain = n
    NetRingEmpty
End Function

'=======================================================
' Function: View_AddWebResourceRequested
' Purpose: Register the WebResourceRequested handler (ICoreWebView2 slot 55)
'
' Description:
'   Follows View2_AddDOMContentLoaded: a persistent ComCallbackHandler, passed
'   as Slot + VTABLE_OBJ_OFFSET (passing Slot alone crashes Excel), token kept
'   for the remove. Slot 55 is taken from WebView2.h. Does nothing when
'   already registered. NetCaptureStart calls it.
'
' Returns:
'   Long - HRESULT; 0 (S_OK) on success, E_POINTER when closed or no view
'
' Usage:
'   hr = p.View_AddWebResourceRequested()
'=======================================================
Public Function View_AddWebResourceRequested() As Long
    If m_closed Then
        View_AddWebResourceRequested = &H80004003   ' E_POINTER
        Exit Function
    End If
    If m_pView = 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddWebResourceRequested: m_pView not obtained yet"
        View_AddWebResourceRequested = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_WebResourceRequested) Is Nothing) Then
        Debug.Print "Wv2Pane.View_AddWebResourceRequested: already registered, skipped"
        View_AddWebResourceRequested = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_WebResourceRequested, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddWebResourceRequested: could not acquire a handler"
        View_AddWebResourceRequested = &H8000FFFF   ' E_UNEXPECTED
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView, 55, "View.add_WebResourceRequested", pVTableObj, VarPtr(token))   ' ICoreWebView2::add_WebResourceRequested

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View_AddWebResourceRequested: failed hr=&H" & Hex(hr)
        Set h = Nothing
        View_AddWebResourceRequested = hr
        Exit Function
    End If

    m_persistentTokens(HK_WebResourceRequested) = token
    Set m_persistentHandlers(HK_WebResourceRequested) = h
    Debug.Print "Wv2Pane.View_AddWebResourceRequested OK: token=" & token & _
                ", handler.slot=" & h.Slot

    View_AddWebResourceRequested = 0
End Function

'=======================================================
' Function: View_RemoveWebResourceRequested
' Purpose: Remove the WebResourceRequested handler (ICoreWebView2 slot 56)
'
' Description:
'   Without a view it only drops the handler reference. Not registered:
'   does nothing and returns 0.
'
' Returns:
'   Long - HRESULT of the remove; 0 when there was nothing to remove
'
' Usage:
'   hr = p.View_RemoveWebResourceRequested()
'=======================================================
Public Function View_RemoveWebResourceRequested() As Long
    If m_persistentHandlers(HK_WebResourceRequested) Is Nothing Then
        View_RemoveWebResourceRequested = 0   ' not registered: no-op
        Exit Function
    End If

    Dim hr As Long
    If m_pView <> 0 Then
        hr = Wv2Dcf(m_pView, 56, "View.remove_WebResourceRequested", _
                 m_persistentTokens(HK_WebResourceRequested))
        If hr <> 0 Then
            Tools_Wv2Log.LogE "Wv2Pane.View_RemoveWebResourceRequested: remove failed hr=&H" & Hex(hr)
        Else
            Debug.Print "Wv2Pane.View_RemoveWebResourceRequested OK"
        End If
    Else
        Debug.Print "Wv2Pane.View_RemoveWebResourceRequested: m_pView is 0, only the reference is released"
    End If

    Set m_persistentHandlers(HK_WebResourceRequested) = Nothing
    m_persistentTokens(HK_WebResourceRequested) = 0^

    View_RemoveWebResourceRequested = hr
End Function

'=======================================================
' Function: View_AddWebResourceRequestedFilter
' Purpose: Add a WebResourceRequested filter (ICoreWebView2 slot 57)
'
' Description:
'   Without any filter no WebResourceRequested event arrives. One call per
'   resource context.
'
' Parameters:
'   uriFilter - URL pattern, * and ? allowed ("*" for all). Required.
'   resourceContext - a COREWEBVIEW2_WEB_RESOURCE_CONTEXT value (0 = ALL,
'                     1 = DOCUMENT, 7 = XHR, 8 = FETCH, ...). Required.
'
' Returns:
'   Long - HRESULT; E_POINTER without a view
'
' Usage:
'   hr = p.View_AddWebResourceRequestedFilter("*", 8)
'=======================================================
Public Function View_AddWebResourceRequestedFilter( _
    ByVal uriFilter As String, _
    ByVal resourceContext As Long) As Long

    If m_pView = 0 Then
        View_AddWebResourceRequestedFilter = &H80004003
        Exit Function
    End If
    View_AddWebResourceRequestedFilter = Wv2Dcf(m_pView, 57, _
                                             "View.AddWebResourceRequestedFilter", _
                                             StrPtr(uriFilter), resourceContext)
End Function

'=======================================================
' Function: View_RemoveWebResourceRequestedFilter
' Purpose: Remove a WebResourceRequested filter (ICoreWebView2 slot 58)
'
' Description:
'   Only removes a filter added with exactly the same pattern and context.
'
' Parameters:
'   uriFilter - the pattern it was added with. Required.
'   resourceContext - the context it was added with. Required.
'
' Returns:
'   Long - HRESULT; E_POINTER without a view
'
' Usage:
'   hr = p.View_RemoveWebResourceRequestedFilter("*", 8)
'=======================================================
Public Function View_RemoveWebResourceRequestedFilter( _
    ByVal uriFilter As String, _
    ByVal resourceContext As Long) As Long

    If m_pView = 0 Then
        View_RemoveWebResourceRequestedFilter = &H80004003
        Exit Function
    End If
    View_RemoveWebResourceRequestedFilter = Wv2Dcf(m_pView, 58, _
                                                "View.RemoveWebResourceRequestedFilter", _
                                                StrPtr(uriFilter), resourceContext)
End Function

'=======================================================
' Sub: View_OnWebResourceRequested
' Purpose: Receive a WebResourceRequested event
'
' Description:
'   Public because ComCallbackHandler calls it late-bound. Raises the
'   in-callback guard around View_OnWebResourceRequested_Core. Unlike the
'   other event wrappers it does not re-raise an error: the event fires
'   synchronously, dozens of times per page, and a dialog in the middle of
'   the traffic would block the page. The error is written to the ring as
'   an "(err)" line instead, so NetLogDrain shows it.
'
' Parameters:
'   pSender - the ICoreWebView2. Required.
'   pArgs - the ICoreWebView2WebResourceRequestedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 invokes the handler
'=======================================================
Public Sub View_OnWebResourceRequested(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View_OnWebResourceRequested_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        On Error Resume Next
        NetPush "(err)", -1, "*error in the handler " & errNum & " " & errDsc & "*"
    End If
End Sub

'=======================================================
' Sub: View_OnWebResourceRequested_Core
' Purpose: Record one request in the ring and return at once
'
' Description:
'   A slow handler stalls the network traffic itself, so this writes no log,
'   no Debug.Print and never calls EvalSync; the COM helpers get an empty
'   function name so they print nothing either. Reads the resource context
'   (args slot 7; 0 = ALL in the log means that read failed), the request
'   (args slot 3, returned AddRef'd and always released), its URI (slot 3)
'   and method (slot 5); then NetReadDetail when NetDetailOn. args and the
'   request are only valid during this call.
'
' Parameters:
'   pSender - the ICoreWebView2. Required.
'   pArgs - the event args. Required.
'
' Usage:
'   View_OnWebResourceRequested_Core pSender, pArgs
'=======================================================
Private Sub View_OnWebResourceRequested_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim pReq As LongPtr
    Dim hr   As Long
    Dim uri  As String
    Dim mth  As String
    Dim ctx  As Long

    If pArgs = 0 Then
        NetPush "(err)", -1, "*args is 0*"
        Exit Sub
    End If

    ctx = Wv2GetLongProperty(pArgs, 7, "")   ' args.get_ResourceContext; 0 (ALL) here means the read failed

    hr = Wv2Dcf(pArgs, 3, "", VarPtr(pReq))   ' args.get_Request: AddRef'd, released below
    If hr <> 0 Or pReq = 0 Then
        NetPush "(err)", ctx, "*get_Request failed hr=&H" & Hex(hr) & "*"
        Exit Sub
    End If

    uri = Wv2GetStringProperty(pReq, 3, "")   ' request.get_Uri
    mth = Wv2GetStringProperty(pReq, 5, "")   ' request.get_Method

    NetPush mth, ctx, uri

    If m_detOn Then NetReadDetail pReq, mth, uri

    ComRelease pReq
End Sub

'=======================================================
' Sub: NetReadDetail
' Purpose: Read one request's headers and body into the detail ring
'
' Description:
'   Runs inside the event handler (the request is valid only there), so
'   everything is capped. Skips requests whose URL does not contain
'   NetDetailUriFilter. Reads the headers; reads the body only for methods
'   other than GET, keeping text bodies as text (UTF-8) and binary ones as
'   a hex head.
'
' Parameters:
'   pReq - the ICoreWebView2WebResourceRequest. Required.
'   mth - the HTTP method. Required.
'   uri - the request URL. Required.
'
' Usage:
'   If m_detOn Then NetReadDetail pReq, mth, uri
'=======================================================
Private Sub NetReadDetail(ByVal pReq As LongPtr, _
                          ByVal mth As String, _
                          ByVal uri As String)
    Dim headers  As String
    Dim cType    As String
    Dim nBytes   As Long
    Dim trunc    As Boolean
    Dim isText   As Boolean
    Dim bodyText As String
    Dim hexHead  As String
    Dim buf()    As Byte

    If LenB(m_detUriFilter) > 0 Then
        If InStr(1, uri, m_detUriFilter, vbTextCompare) = 0 Then Exit Sub
    End If

    headers = NetReadHeaders(pReq)
    cType = NetHeaderValue(headers, "content-type")

    If UCase$(mth) <> "GET" Then
        If NetReadBody(pReq, nBytes, trunc, buf) Then
            If nBytes > 0 Then
                isText = NetIsTextType(cType)
                If isText Then
                    bodyText = Utf8BytesToString(buf, nBytes)
                Else
                    hexHead = NetHexHead(buf, nBytes)
                End If
            End If
        End If
    End If

    NetDetailPush m_netTotal, mth, uri, headers, cType, _
                  nBytes, trunc, isText, bodyText, hexHead
End Sub

'=======================================================
' Sub: NetRingAlloc
' Purpose: Rebuild the request ring empty and reset its counters
'
' Description:
'   Sizes the arrays to NetLogCapacity, zeroes the totals and restarts the
'   elapsed-ms clock. Used when the capacity changes and by NetLogClear.
'
' Usage:
'   NetRingAlloc
'=======================================================
Private Sub NetRingAlloc()
    If m_netCap < 1 Then m_netCap = NET_CAP_DEFAULT

    ReDim m_netSeq(0 To m_netCap - 1)
    ReDim m_netMs(0 To m_netCap - 1)
    ReDim m_netCtx(0 To m_netCap - 1)
    ReDim m_netMethod(0 To m_netCap - 1)
    ReDim m_netUri(0 To m_netCap - 1)
    ReDim m_netStatus(0 To m_netCap - 1)
    ReDim m_netReason(0 To m_netCap - 1)

    m_netHead = 0
    m_netCount = 0
    m_netTotal = 0
    m_netDropped = 0
    m_netUnmatched = 0
    m_netT0 = GetTickCount()
End Sub

'=======================================================
' Sub: NetRingEmpty
' Purpose: Empty the request ring but keep its totals and clock
'
' Usage:
'   NetRingEmpty      ' after NetLogDrain has written the lines
'=======================================================
Private Sub NetRingEmpty()
    m_netHead = 0
    m_netCount = 0
End Sub

'=======================================================
' Sub: NetPush
' Purpose: Put one request into the ring
'
' Description:
'   When the ring is full the oldest line is overwritten and counted in
'   NetLogDropped. The status and reason of the reused slot are cleared, so
'   an old response is never shown against a new request.
'
' Parameters:
'   mth - the method, or "(err)" for a handler failure. Required.
'   ctx - the resource context; -1 when unknown. Required.
'   uri - the URL, or the error text. Required.
'
' Usage:
'   NetPush mth, ctx, uri
'=======================================================
Private Sub NetPush(ByVal mth As String, ByVal ctx As Long, ByVal uri As String)
    m_netTotal = m_netTotal + 1

    m_netSeq(m_netHead) = m_netTotal
    m_netMs(m_netHead) = NetElapsedMs()
    m_netCtx(m_netHead) = ctx
    m_netMethod(m_netHead) = mth
    m_netUri(m_netHead) = uri
    m_netStatus(m_netHead) = 0
    m_netReason(m_netHead) = ""

    m_netHead = m_netHead + 1
    If m_netHead >= m_netCap Then m_netHead = 0

    If m_netCount < m_netCap Then
        m_netCount = m_netCount + 1
    Else
        m_netDropped = m_netDropped + 1
    End If
End Sub

'=======================================================
' Function: NetElapsedMs
' Purpose: Milliseconds since the capture clock started
'
' Description:
'   Uses GetTickCount, not Timer (Timer is a Single that loses millisecond
'   resolution late in the day and restarts at midnight). The difference is
'   taken in Double; a negative one (the 49.7-day wrap) gets 2^32 added.
'
' Returns:
'   Long - elapsed ms, capped at 2147483647
'
' Usage:
'   m_netMs(m_netHead) = NetElapsedMs()
'=======================================================
Private Function NetElapsedMs() As Long
    Dim d As Double
    d = CDbl(GetTickCount()) - CDbl(m_netT0)
    If d < 0 Then d = d + 4294967296#
    If d > 2147483647# Then d = 2147483647#
    NetElapsedMs = CLng(d)
End Function

'=======================================================
' Function: NetRingIndex
' Purpose: Map a 1-based oldest-first index to a slot of the request ring
'
' Parameters:
'   idx - 1 for the oldest line held. Required.
'
' Returns:
'   Long - the array slot; -1 when idx is out of range
'
' Usage:
'   k = NetRingIndex(idx): If k < 0 Then Exit Property
'=======================================================
Private Function NetRingIndex(ByVal idx As Long) As Long
    Dim k As Long

    If idx < 1 Or idx > m_netCount Then
        NetRingIndex = -1
        Exit Function
    End If

    k = m_netHead - m_netCount + (idx - 1)
    Do While k < 0
        k = k + m_netCap
    Loop
    NetRingIndex = k Mod m_netCap
End Function

'=======================================================
' Function: NetLogFormat
' Purpose: Format one request as an aligned log line
'
' Parameters:
'   idx - 1-based oldest-first index. Required.
'
' Returns:
'   String - seq, ms, method, context, status and URL in fixed columns;
'            "" when idx is out of range
'
' Usage:
'   Tools_Wv2Log.LogI "      " & NetLogFormat(i)
'=======================================================
Private Function NetLogFormat(ByVal idx As Long) As String
    Dim k As Long
    k = NetRingIndex(idx)
    If k < 0 Then Exit Function

    NetLogFormat = Right$("     " & m_netSeq(k), 5) & "  " & _
                   Right$("       " & m_netMs(k), 7) & "  " & _
                   Left$(m_netMethod(k) & "        ", 8) & " " & _
                   Left$(NetCtxName(m_netCtx(k)) & "          ", 10) & " " & _
                   Right$("     " & NetStatusText(m_netStatus(k)), 5) & " " & _
                   m_netUri(k)
End Function

'=======================================================
' Function: NetStatusText
' Purpose: Show an HTTP status for the log
'
' Parameters:
'   st - the status; 0 = no response yet, negative = unreadable. Required.
'
' Returns:
'   String - "" for 0, "(unreadable)" for a negative value, else the number
'
' Usage:
'   s = NetStatusText(m_netStatus(k))
'=======================================================
Private Function NetStatusText(ByVal st As Long) As String
    If st = 0 Then Exit Function
    If st < 0 Then NetStatusText = "(unreadable)": Exit Function
    NetStatusText = CStr(st)
End Function

'=======================================================
' Function: NetCtxName
' Purpose: Name of a COREWEBVIEW2_WEB_RESOURCE_CONTEXT value
'
' Parameters:
'   ctx - the value (0 to 16 per WebView2.h). Required.
'
' Returns:
'   String - e.g. "DOCUMENT", "XHR"; "CTX<n>" for an unknown value
'
' Usage:
'   Debug.Print NetCtxName(8)    ' FETCH
'=======================================================
Private Function NetCtxName(ByVal ctx As Long) As String
    Select Case ctx
        Case 0:  NetCtxName = "ALL"
        Case 1:  NetCtxName = "DOCUMENT"
        Case 2:  NetCtxName = "STYLESHEET"
        Case 3:  NetCtxName = "IMAGE"
        Case 4:  NetCtxName = "MEDIA"
        Case 5:  NetCtxName = "FONT"
        Case 6:  NetCtxName = "SCRIPT"
        Case 7:  NetCtxName = "XHR"
        Case 8:  NetCtxName = "FETCH"
        Case 9:  NetCtxName = "TEXTTRACK"
        Case 10: NetCtxName = "EVENTSRC"
        Case 11: NetCtxName = "WEBSOCKET"
        Case 12: NetCtxName = "MANIFEST"
        Case 13: NetCtxName = "SIGNEDEX"
        Case 14: NetCtxName = "PING"
        Case 15: NetCtxName = "CSPREPORT"
        Case 16: NetCtxName = "OTHER"
        Case Else: NetCtxName = "CTX" & ctx
    End Select
End Function

'=======================================================
' Function: NetCtxFromName
' Purpose: Resource context value from a name or a number
'
' Description:
'   Case, spaces and underscores are ignored; short forms DOC, CSS, IMG, JS,
'   WS and the like are accepted. A number passes through, so contexts added
'   to the SDK later work without a change here.
'
' Parameters:
'   ctxToken - e.g. "fetch", "XML_HTTP_REQUEST", "8". Required.
'
' Returns:
'   Long - the value; -1 when unknown or empty
'
' Usage:
'   ctx = NetCtxFromName(CStr(parts(i)))
'=======================================================
Private Function NetCtxFromName(ByVal ctxToken As String) As Long
    Dim t As String

    t = UCase$(Trim$(ctxToken))
    t = Replace$(t, "_", "")
    t = Replace$(t, " ", "")

    If LenB(t) = 0 Then
        NetCtxFromName = -1
        Exit Function
    End If

    If IsNumeric(t) Then
        NetCtxFromName = CLng(t)
        Exit Function
    End If

    Select Case t
        Case "ALL":                             NetCtxFromName = 0
        Case "DOCUMENT", "DOC":                 NetCtxFromName = 1
        Case "STYLESHEET", "CSS":               NetCtxFromName = 2
        Case "IMAGE", "IMG":                    NetCtxFromName = 3
        Case "MEDIA":                           NetCtxFromName = 4
        Case "FONT":                            NetCtxFromName = 5
        Case "SCRIPT", "JS":                    NetCtxFromName = 6
        Case "XHR", "XMLHTTPREQUEST":           NetCtxFromName = 7
        Case "FETCH":                           NetCtxFromName = 8
        Case "TEXTTRACK":                       NetCtxFromName = 9
        Case "EVENTSOURCE", "EVENTSRC":         NetCtxFromName = 10
        Case "WEBSOCKET", "WS":                 NetCtxFromName = 11
        Case "MANIFEST":                        NetCtxFromName = 12
        Case "SIGNEDEXCHANGE", "SIGNEDEX":      NetCtxFromName = 13
        Case "PING":                            NetCtxFromName = 14
        Case "CSPVIOLATIONREPORT", "CSPREPORT": NetCtxFromName = 15
        Case "OTHER":                           NetCtxFromName = 16
        Case Else:                              NetCtxFromName = -1
    End Select
End Function

'=======================================================
' Property Get: NetDetailOn
' Purpose: Whether request headers and bodies are captured
'
' Description:
'   Default False: the header iterator alone costs about 60 COM calls per
'   request, so the plain list stays light unless this is switched on.
'
' Returns:
'   Boolean - the setting
'
' Usage:
'   Debug.Print p.NetDetailOn
'=======================================================
Public Property Get NetDetailOn() As Boolean
    NetDetailOn = m_detOn
End Property

'=======================================================
' Property Let: NetDetailOn
' Purpose: Switch the capture of request headers and bodies
'
' Description:
'   Details go into their own ring (NetDetailCapacity), read with
'   NetDetail, NetDetailAll and the NetDetail* properties. Response headers
'   and bodies also need it.
'
' Parameters:
'   onOff - True to capture details. Required.
'
' Usage:
'   p.NetDetailOn = True
'=======================================================
Public Property Let NetDetailOn(ByVal onOff As Boolean)
    m_detOn = onOff
    Tools_Wv2Log.LogD "Wv2Pane.NetDetailOn = " & onOff & _
                IIf(onOff, " (headers and bodies too)", " (list only)")
End Property

'=======================================================
' Property Get: NetDetailCapacity
' Purpose: The size of the detail ring, in requests
'
' Returns:
'   Long - the capacity (default 50)
'
' Usage:
'   Debug.Print p.NetDetailCapacity
'=======================================================
Public Property Get NetDetailCapacity() As Long
    NetDetailCapacity = m_detCap
End Property

'=======================================================
' Property Let: NetDetailCapacity
' Purpose: Resize the detail ring
'
' Description:
'   Separate from the request list, which keeps its own size. Rebuilds the
'   ring, so its contents are lost.
'
' Parameters:
'   n - requests, 1 to 2000 (values outside are clamped). Required.
'
' Usage:
'   p.NetDetailCapacity = 200
'=======================================================
Public Property Let NetDetailCapacity(ByVal n As Long)
    If n < 1 Then n = 1
    If n > NET_DET_CAP_MAX Then
        Tools_Wv2Log.LogW "Wv2Pane.NetDetailCapacity: " & n & " exceeds the maximum " & _
                    NET_DET_CAP_MAX & ", clamped"
        n = NET_DET_CAP_MAX
    End If
    m_detCap = n
    NetDetailRingAlloc
    Tools_Wv2Log.LogD "Wv2Pane.NetDetailCapacity = " & m_detCap & " (ring rebuilt, now empty)"
End Property

'=======================================================
' Property Get: NetBodyMaxBytes
' Purpose: How many bytes of a request body are read
'
' Returns:
'   Long - bytes (default 65536)
'
' Usage:
'   Debug.Print p.NetBodyMaxBytes
'=======================================================
Public Property Get NetBodyMaxBytes() As Long
    NetBodyMaxBytes = m_detBodyMax
End Property

'=======================================================
' Property Let: NetBodyMaxBytes
' Purpose: Set how many bytes of a request body are read
'
' Description:
'   Bodies are read synchronously inside the event handler, so keep it
'   modest. A cut body is flagged in NetDetailLine. 0 reads no body.
'
' Parameters:
'   n - bytes, 0 to 8388608 (values outside are clamped). Required.
'
' Usage:
'   p.NetBodyMaxBytes = 262144
'=======================================================
Public Property Let NetBodyMaxBytes(ByVal n As Long)
    If n < 0 Then n = 0
    If n > NET_BODY_MAX_LIMIT Then n = NET_BODY_MAX_LIMIT
    m_detBodyMax = n
    Tools_Wv2Log.LogD "Wv2Pane.NetBodyMaxBytes = " & m_detBodyMax
End Property

'=======================================================
' Property Get: NetRedact
' Purpose: Whether secret headers are masked in output
'
' Returns:
'   Boolean - the setting (default True)
'
' Usage:
'   Debug.Print p.NetRedact
'=======================================================
Public Property Get NetRedact() As Boolean
    NetRedact = m_detRedact
End Property

'=======================================================
' Property Let: NetRedact
' Purpose: Switch the masking of secret headers
'
' Description:
'   The rings keep headers unmasked; masking is applied on output
'   (NetDetail, NetDetailHeaders, NetDetailRespHeaders), so switching it off
'   shows them at once. False logs a warning: cookies and tokens then reach
'   the log file in plain text.
'
' Parameters:
'   onOff - True to mask. Required.
'
' Usage:
'   p.NetRedact = False   ' check the log before sharing it
'=======================================================
Public Property Let NetRedact(ByVal onOff As Boolean)
    m_detRedact = onOff
    If Not onOff Then
        Tools_Wv2Log.LogW "Wv2Pane.NetRedact = False - cookies and other secrets reach the log in plain text. " & _
                    "Check the log before you give it to anyone."
    Else
        Tools_Wv2Log.LogD "Wv2Pane.NetRedact = True (secret headers are masked)"
    End If
End Property

'=======================================================
' Sub: AddRedactHeader
' Purpose: Add a header name to the masked list
'
' Description:
'   Case-insensitive; a name already listed is ignored. The default list is
'   cookie, set-cookie, authorization, proxy-authorization, x-api-key,
'   x-auth-token, x-csrf-token, api-key.
'
' Parameters:
'   headerName - the header name. Required.
'
' Usage:
'   p.AddRedactHeader "X-Session-Id"
'=======================================================
Public Sub AddRedactHeader(ByVal headerName As String)
    Dim t As String
    t = LCase$(Trim$(headerName))
    If LenB(t) = 0 Then Exit Sub
    If InStr(1, m_detRedactList, "|" & t & "|") > 0 Then Exit Sub
    m_detRedactList = m_detRedactList & t & "|"
    Tools_Wv2Log.LogD "Wv2Pane.AddRedactHeader: " & t
End Sub

'=======================================================
' Sub: ClearRedactHeaders
' Purpose: Empty the masked list, defaults included
'
' Description:
'   Logs a warning: from then on cookies appear in plain text.
'
' Usage:
'   p.ClearRedactHeaders
'=======================================================
Public Sub ClearRedactHeaders()
    m_detRedactList = "|"
    Tools_Wv2Log.LogW "Wv2Pane.ClearRedactHeaders: NOTHING IS MASKED ANY MORE - " & _
                "cookies appear in plain text."
End Sub

'=======================================================
' Property Get: NetDetailUriFilter
' Purpose: The URL substring a request needs for its details to be captured
'
' Returns:
'   String - the substring; "" for every request
'
' Usage:
'   Debug.Print p.NetDetailUriFilter
'=======================================================
Public Property Get NetDetailUriFilter() As String
    NetDetailUriFilter = m_detUriFilter
End Property

'=======================================================
' Property Let: NetDetailUriFilter
' Purpose: Capture details only for requests whose URL contains a substring
'
' Description:
'   Case-insensitive. Reading headers is not cheap, so narrowing to the
'   requests of interest keeps the handler fast.
'
' Parameters:
'   pattern - the substring; "" for every request. Required.
'
' Usage:
'   p.NetDetailUriFilter = "/api/"
'=======================================================
Public Property Let NetDetailUriFilter(ByVal pattern As String)
    m_detUriFilter = pattern
    Tools_Wv2Log.LogD "Wv2Pane.NetDetailUriFilter = [" & pattern & "]" & _
                IIf(LenB(pattern) = 0, " (no filter)", "")
End Property

'=======================================================
' Property Get: NetDetailCount
' Purpose: How many requests the detail ring holds
'
' Returns:
'   Long - the count
'
' Usage:
'   For i = 1 To p.NetDetailCount: Debug.Print p.NetDetailLine(i): Next i
'=======================================================
Public Property Get NetDetailCount() As Long
    NetDetailCount = m_detCount
End Property

'=======================================================
' Property Get: NetDetailDropped
' Purpose: How many details overflowed the detail ring and were lost
'
' Description:
'   Reset by NetDetailClear and by a NetDetailCapacity change.
'
' Returns:
'   Long - the count
'
' Usage:
'   Debug.Print p.NetDetailDropped
'=======================================================
Public Property Get NetDetailDropped() As Long
    NetDetailDropped = m_detDropped
End Property

'=======================================================
' Property Get: NetDetailLine
' Purpose: Summary of one captured request detail
'
' Description:
'   Tab-separated: sequence no (as in the request list) / method / URL /
'   body bytes / truncated (True/False) / Content-Type. Headers and body
'   come from NetDetailHeaders and NetDetailBody.
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - the line; "" when out of range
'
' Usage:
'   Debug.Print p.NetDetailLine(1)
'=======================================================
Public Property Get NetDetailLine(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property

    NetDetailLine = m_detSeq(k) & vbTab & m_detMethod(k) & vbTab & m_detUri(k) & _
                    vbTab & m_detBytes(k) & vbTab & CStr(m_detTrunc(k)) & _
                    vbTab & m_detCType(k)
End Property

'=======================================================
' Property Get: NetDetailHeaders
' Purpose: The request headers of one captured detail
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - "name: value" lines joined by vbLf, masked when NetRedact;
'            a "(diagnostic: ...)" text when they could not be read
'
' Usage:
'   Debug.Print p.NetDetailHeaders(1)
'=======================================================
Public Property Get NetDetailHeaders(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property

    NetDetailHeaders = NetRedactApply(m_detHeaders(k))
End Property

'=======================================================
' Property Get: NetDetailBody
' Purpose: The request body of one captured detail, when it is text
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - the body decoded as UTF-8; "" for a binary or absent body
'            (the byte count is field 4 of NetDetailLine)
'
' Usage:
'   Debug.Print p.NetDetailBody(1)
'=======================================================
Public Property Get NetDetailBody(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property

    NetDetailBody = m_detBody(k)
End Property

'=======================================================
' Function: NetDetail
' Purpose: Write one captured request detail to Tools_Wv2Log
'
' Description:
'   Method and URL, request headers (masked), body (text lines, or the hex
'   head of a binary body), then the response: status, headers and, when
'   NetRespBodyOn, the body's size, encoding, hex head and up to 2000
'   characters of text. Kept apart from NetLogDrain: one detail is dozens
'   of lines.
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   Boolean - True when written; False when idx is out of range
'
' Usage:
'   p.NetDetail p.NetDetailCount   ' the newest
'=======================================================
Public Function NetDetail(ByVal idx As Long) As Boolean
    Dim k As Long
    Dim i As Long
    Dim lines As Variant

    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Function

    Tools_Wv2Log.LogI "  --- detail #" & m_detSeq(k) & " ---"
    Tools_Wv2Log.LogI "      " & m_detMethod(k) & " " & m_detUri(k)

    If LenB(m_detHeaders(k)) > 0 Then
        lines = Split(NetRedactApply(m_detHeaders(k)), vbLf)
        Tools_Wv2Log.LogI "      [headers: " & (UBound(lines) - LBound(lines) + 1) & "]"
        For i = LBound(lines) To UBound(lines)
            Tools_Wv2Log.LogI "        " & lines(i)
        Next i
    Else
        Tools_Wv2Log.LogI "      [headers] not captured"
    End If

    If m_detBytes(k) = 0 Then
        Tools_Wv2Log.LogI "      [body] none"
    ElseIf m_detIsText(k) Then
        Tools_Wv2Log.LogI "      [body] " & m_detBytes(k) & " bytes (text" & _
                    IIf(m_detTrunc(k), ", cut at the limit", "") & ")"
        lines = Split(Replace$(m_detBody(k), vbCrLf, vbLf), vbLf)
        For i = LBound(lines) To UBound(lines)
            Tools_Wv2Log.LogI "        " & lines(i)
        Next i
    Else
        Tools_Wv2Log.LogI "      [body] " & m_detBytes(k) & " bytes (binary" & _
                    IIf(m_detTrunc(k), ", cut at the limit", "") & _
                    ") head: " & m_detHex(k)
    End If

    If m_detStatus(k) = 0 Then
        Tools_Wv2Log.LogI "      [response] not received yet"
    Else
        Tools_Wv2Log.LogI "      [response] " & NetStatusText(m_detStatus(k)) & " " & m_detReason(k)
        If LenB(m_detRespHeaders(k)) > 0 Then
            lines = Split(NetRedactApply(m_detRespHeaders(k)), vbLf)
            Tools_Wv2Log.LogI "      [response headers: " & (UBound(lines) - LBound(lines) + 1) & "]"
            For i = LBound(lines) To UBound(lines)
                Tools_Wv2Log.LogI "        " & lines(i)
            Next i
        End If

        If m_detRespBytes(k) > 0 Or LenB(m_detRespEnc(k)) > 0 Then
            Tools_Wv2Log.LogI "      [response body] " & m_detRespBytes(k) & " bytes" & _
                        IIf(m_detRespTrunc(k), ", cut at the limit", "") & _
                        IIf(LenB(m_detRespEnc(k)) > 0, " encoding=" & m_detRespEnc(k), "") & _
                        IIf(m_detRespIsText(k), " (text)", " (binary)")
            Tools_Wv2Log.LogI "        head: " & m_detRespHex(k)
            If LenB(m_detRespBody(k)) > 0 Then
                lines = Split(Replace$(Left$(m_detRespBody(k), 2000), vbCrLf, vbLf), vbLf)
                For i = LBound(lines) To UBound(lines)
                    Tools_Wv2Log.LogI "        " & lines(i)
                Next i
            End If
        End If
    End If

    NetDetail = True
End Function

'=======================================================
' Function: NetDetailAll
' Purpose: Write every captured detail to Tools_Wv2Log
'
' Description:
'   Warns first when details were dropped. The ring is not emptied (unlike
'   NetLogDrain), so the details stay readable.
'
' Returns:
'   Long - the number of details written
'
' Usage:
'   p.NetDetailAll
'=======================================================
Public Function NetDetailAll() As Long
    Dim i As Long

    If m_detCount = 0 Then
        Tools_Wv2Log.LogI "  --- details: none held ---"
        Exit Function
    End If

    Tools_Wv2Log.LogI "  --- details: " & m_detCount & " ---"
    If m_detDropped > 0 Then
        Tools_Wv2Log.LogW "  The detail ring overflowed: " & m_detDropped & " details were dropped. " & _
                    "Raise NetDetailCapacity or narrow with NetDetailUriFilter."
    End If
    For i = 1 To m_detCount
        NetDetail i
    Next i
    NetDetailAll = m_detCount
End Function

'=======================================================
' Sub: NetDetailClear
' Purpose: Empty the detail ring and reset NetDetailDropped
'
' Usage:
'   p.NetDetailClear
'=======================================================
Public Sub NetDetailClear()
    NetDetailRingAlloc
End Sub

'=======================================================
' Function: NetReadHeaders
' Purpose: Read a request's headers into one string
'
' Description:
'   request.get_Headers (slot 9), then NetReadHeadersIter with GetIterator
'   at slot 8 (the request headers interface; the response one has it at 7).
'
' Parameters:
'   pReq - the ICoreWebView2WebResourceRequest. Required.
'
' Returns:
'   String - "name: value" lines joined by vbLf; "" when not readable
'
' Usage:
'   headers = NetReadHeaders(pReq)
'=======================================================
Private Function NetReadHeaders(ByVal pReq As LongPtr) As String
    Dim pHeaders As LongPtr
    Dim hr       As Long

    If pReq = 0 Then Exit Function

    hr = Wv2Dcf(pReq, 9, "", VarPtr(pHeaders))   ' request.get_Headers
    If hr <> 0 Or pHeaders = 0 Then Exit Function

    NetReadHeaders = NetReadHeadersIter(pHeaders, 8)   ' request headers: GetIterator is slot 8 (responses: 7)
    ComRelease pHeaders
End Function

'=======================================================
' Function: NetReadHeadersIter
' Purpose: Walk a header collection into "name: value" lines
'
' Description:
'   Shared by request and response headers; only the GetIterator slot
'   differs (requests 8, responses 7). The iterator is
'   ICoreWebView2HttpHeadersCollectionIterator: GetCurrentHeader (3),
'   get_HasCurrentHeader (4), MoveNext (5). Both strings GetCurrentHeader
'   returns are freed with CoTaskMemFree. Stops at NET_HDR_MAX (40) headers.
'   Runs inside an event handler where nothing may be logged, so a failure
'   returns a "(diagnostic: ...)" text saying where it stopped instead of "".
'
' Parameters:
'   pHeaders - the header collection. Required.
'   iterIndex - the vtable slot of GetIterator: 8 or 7. Required.
'
' Returns:
'   String - the header lines joined by vbLf, or a diagnostic text
'
' Usage:
'   s = NetReadHeadersIter(pHeaders, 8)
'=======================================================
Private Function NetReadHeadersIter(ByVal pHeaders As LongPtr, _
                                    ByVal iterIndex As Long) As String
    Dim pIter    As LongPtr
    Dim hr       As Long
    Dim n        As Long
    Dim pName    As LongPtr
    Dim pValue   As LongPtr
    Dim moreFlag As Long
    Dim sb       As String

    If pHeaders = 0 Then
        NetReadHeadersIter = "(diagnostic: the header collection is 0)"
        Exit Function
    End If

    hr = Wv2Dcf(pHeaders, iterIndex, "", VarPtr(pIter))   ' GetIterator
    If hr <> 0 Then
        NetReadHeadersIter = "(diagnostic: GetIterator failed hr=&H" & Hex(hr) & _
                             " index=" & iterIndex & ")"
        Exit Function
    End If
    If pIter = 0 Then
        NetReadHeadersIter = "(diagnostic: GetIterator returned S_OK but no iterator index=" & _
                             iterIndex & ")"
        Exit Function
    End If

    Do While n < NET_HDR_MAX
        If Not Wv2GetBoolProperty(pIter, 4, "") Then Exit Do   ' get_HasCurrentHeader

        pName = 0
        pValue = 0
        hr = Wv2Dcf(pIter, 3, "", VarPtr(pName), VarPtr(pValue))   ' GetCurrentHeader: two strings, both freed below
        If hr = 0 Then
            If LenB(sb) > 0 Then sb = sb & vbLf
            sb = sb & Wv2PtrToString(pName) & ": " & Wv2PtrToString(pValue)
            n = n + 1
        End If
        If pName <> 0 Then CoTaskMemFree pName
        If pValue <> 0 Then CoTaskMemFree pValue
        If hr <> 0 Then Exit Do

        moreFlag = 0
        hr = Wv2Dcf(pIter, 5, "", VarPtr(moreFlag))   ' MoveNext(BOOL*)
        If hr <> 0 Or moreFlag = 0 Then Exit Do
    Loop

    If n >= NET_HDR_MAX Then
        sb = sb & vbLf & "(cut at " & NET_HDR_MAX & " headers)"
    End If
    If n = 0 Then
        sb = "(diagnostic: 0 headers, HasCurrentHeader was False from the start" & _
             " index=" & iterIndex & ")"
    End If

    ComRelease pIter
    NetReadHeadersIter = sb
End Function

'=======================================================
' Function: NetReadBody
' Purpose: Read a request's body and rewind the stream
'
' Description:
'   request.get_Content (slot 7) gives an IStream, the same one on every call (its
'   position is shared). Seek(0, STREAM_SEEK_SET) first moves it to the start, so the
'   read gets the whole body wherever another reader left it, and a stream that cannot
'   seek is not read at all. NetReadStream then reads up to NetBodyMaxBytes and a second
'   Seek(0) moves the stream back to the start for the next reader. tarboh found
'   WebView2 sent an empty body when the stream was left at the end; on runtime 157 it
'   sent the whole body either way (fetch POSTs), so both Seeks stay as a precaution.
'   When either Seek fails, outTrunc is set True as the only mark (no logging inside the
'   handler); when the first one fails, nothing was read (outBytes 0).
'
' Parameters:
'   pReq - the ICoreWebView2WebResourceRequest. Required.
'   outBytes - receives the bytes read. Required.
'   outTrunc - receives True when cut at the limit, or when a Seek
'              failed (see Description). Required.
'   outBuf - receives the bytes, 0-based; outBytes of them are valid.
'            Required.
'
' Returns:
'   Boolean - True when a stream was there (0 bytes included); False when
'             there is no body (GET and the like) or it could not be read
'
' Usage:
'   If NetReadBody(pReq, nBytes, trunc, buf) Then ...
'=======================================================
Private Function NetReadBody(ByVal pReq As LongPtr, _
                             ByRef outBytes As Long, _
                             ByRef outTrunc As Boolean, _
                             ByRef outBuf() As Byte) As Boolean
    Dim pStream As LongPtr
    Dim hr      As Long
    Dim cap     As Long
    Dim got     As Long

    outBytes = 0
    outTrunc = False

    If pReq = 0 Then Exit Function

    hr = Wv2Dcf(pReq, 7, "", VarPtr(pStream))   ' request.get_Content (IStream)
    If hr <> 0 Or pStream = 0 Then Exit Function   ' no body (GET and the like)

    cap = m_detBodyMax
    If cap < 1 Then
        ComRelease pStream
        NetReadBody = True
        Exit Function
    End If

    hr = Wv2Dcf(pStream, 5, "", 0^, STREAM_SEEK_SET, 0^)   ' IStream::Seek(0, SET) before reading: from the start, and only if the stream can seek
    If hr <> 0 Then
        outTrunc = True
        ComRelease pStream
        NetReadBody = True
        Exit Function
    End If

    If Not NetReadStream(pStream, cap, got, outTrunc, outBuf) Then
        ComRelease pStream
        Exit Function
    End If

    hr = Wv2Dcf(pStream, 5, "", 0^, STREAM_SEEK_SET, 0^)   ' IStream::Seek(0, SET) after reading: back to the start for the next reader
    If hr <> 0 Then
        outTrunc = True
        outBytes = got
        ComRelease pStream
        NetReadBody = True
        Exit Function
    End If

    ComRelease pStream
    outBytes = got
    NetReadBody = True
End Function

'=======================================================
' Function: NetReadStream
' Purpose: Read an IStream up to a byte limit
'
' Description:
'   Reads in 16 KB chunks (IStream::Read, slot 3) and leaves the position
'   where it ended: a request body must be rewound by the caller, a response
'   body (a copy) need not be. On reaching the limit it reads one more byte
'   to tell "exactly the limit" from "cut".
'
' Parameters:
'   pStream - the IStream. Required.
'   cap - the most bytes to read. Required.
'   outBytes - receives the bytes read. Required.
'   outTrunc - receives True when more data was left. Required.
'   outBuf - receives the bytes, 0-based. Required.
'
' Returns:
'   Boolean - True when read (0 bytes included); False for no stream or
'             cap < 1
'
' Usage:
'   ok = NetReadStream(pStream, m_respBodyMax, nBytes, trunc, buf)
'=======================================================
Private Function NetReadStream(ByVal pStream As LongPtr, _
                               ByVal cap As Long, _
                               ByRef outBytes As Long, _
                               ByRef outTrunc As Boolean, _
                               ByRef outBuf() As Byte) As Boolean
    Dim hr     As Long
    Dim got    As Long
    Dim chunk  As Long
    Dim cbRead As Long

    outBytes = 0
    outTrunc = False
    If pStream = 0 Or cap < 1 Then Exit Function

    ReDim outBuf(0 To cap - 1)

    Do While got < cap
        chunk = cap - got
        If chunk > NET_BODY_CHUNK Then chunk = NET_BODY_CHUNK
        cbRead = 0
        hr = Wv2Dcf(pStream, 3, "", VarPtr(outBuf(got)), chunk, VarPtr(cbRead))   ' IStream::Read
        If hr <> 0 Then Exit Do
        If cbRead <= 0 Then Exit Do
        got = got + cbRead
    Loop

    If got >= cap Then
        Dim probe(0 To 0) As Byte
        cbRead = 0
        hr = Wv2Dcf(pStream, 3, "", VarPtr(probe(0)), 1&, VarPtr(cbRead))   ' one more byte: is anything left beyond the limit?
        If hr = 0 And cbRead > 0 Then outTrunc = True
    End If

    outBytes = got
    NetReadStream = True
End Function

'=======================================================
' Sub: NetDetailPush
' Purpose: Put one request detail into the detail ring
'
' Description:
'   Overwrites the oldest entry when full (counted in NetDetailDropped) and
'   clears the response fields of the reused slot.
'
' Parameters:
'   seqNo - the request's sequence number in the request list. Required.
'   mth - the method. Required.
'   uri - the URL. Required.
'   headers - the header lines. Required.
'   cType - the Content-Type. Required.
'   nBytes - the body bytes read. Required.
'   trunc - True when the body was cut. Required.
'   isText - True when the body is kept as text. Required.
'   bodyText - the body as text, or "". Required.
'   hexHead - the hex head of a binary body, or "". Required.
'
' Usage:
'   NetDetailPush m_netTotal, mth, uri, headers, cType, n, cut, txt, body, hx
'=======================================================
Private Sub NetDetailPush(ByVal seqNo As Long, _
                          ByVal mth As String, _
                          ByVal uri As String, _
                          ByVal headers As String, _
                          ByVal cType As String, _
                          ByVal nBytes As Long, _
                          ByVal trunc As Boolean, _
                          ByVal isText As Boolean, _
                          ByVal bodyText As String, _
                          ByVal hexHead As String)
    m_detSeq(m_detHead) = seqNo
    m_detMethod(m_detHead) = mth
    m_detUri(m_detHead) = uri
    m_detHeaders(m_detHead) = headers
    m_detCType(m_detHead) = cType
    m_detBytes(m_detHead) = nBytes
    m_detTrunc(m_detHead) = trunc
    m_detIsText(m_detHead) = isText
    m_detBody(m_detHead) = bodyText
    m_detHex(m_detHead) = hexHead
    m_detStatus(m_detHead) = 0
    m_detReason(m_detHead) = ""
    m_detRespHeaders(m_detHead) = ""
    m_detRespBody(m_detHead) = ""
    m_detRespBytes(m_detHead) = 0
    m_detRespTrunc(m_detHead) = False
    m_detRespIsText(m_detHead) = False
    m_detRespEnc(m_detHead) = ""
    m_detRespHex(m_detHead) = ""
    m_detRespGot(m_detHead) = False

    m_detHead = m_detHead + 1
    If m_detHead >= m_detCap Then m_detHead = 0
    If m_detCount < m_detCap Then
        m_detCount = m_detCount + 1
    Else
        m_detDropped = m_detDropped + 1
    End If
End Sub

'=======================================================
' Sub: NetDetailRingAlloc
' Purpose: Rebuild the detail ring empty
'
' Description:
'   Sizes every detail array to NetDetailCapacity and zeroes the count and
'   NetDetailDropped.
'
' Usage:
'   NetDetailRingAlloc
'=======================================================
Private Sub NetDetailRingAlloc()
    If m_detCap < 1 Then m_detCap = NET_DET_CAP_DEFAULT

    ReDim m_detSeq(0 To m_detCap - 1)
    ReDim m_detMethod(0 To m_detCap - 1)
    ReDim m_detUri(0 To m_detCap - 1)
    ReDim m_detHeaders(0 To m_detCap - 1)
    ReDim m_detCType(0 To m_detCap - 1)
    ReDim m_detBytes(0 To m_detCap - 1)
    ReDim m_detTrunc(0 To m_detCap - 1)
    ReDim m_detIsText(0 To m_detCap - 1)
    ReDim m_detBody(0 To m_detCap - 1)
    ReDim m_detHex(0 To m_detCap - 1)
    ReDim m_detRespHeaders(0 To m_detCap - 1)
    ReDim m_detStatus(0 To m_detCap - 1)
    ReDim m_detReason(0 To m_detCap - 1)
    ReDim m_detRespBody(0 To m_detCap - 1)
    ReDim m_detRespBytes(0 To m_detCap - 1)
    ReDim m_detRespTrunc(0 To m_detCap - 1)
    ReDim m_detRespIsText(0 To m_detCap - 1)
    ReDim m_detRespEnc(0 To m_detCap - 1)
    ReDim m_detRespHex(0 To m_detCap - 1)
    ReDim m_detRespGot(0 To m_detCap - 1)

    m_detHead = 0
    m_detCount = 0
    m_detDropped = 0
End Sub

'=======================================================
' Function: NetDetailRingIndex
' Purpose: Map a 1-based oldest-first index to a slot of the detail ring
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   Long - the array slot; -1 when out of range
'
' Usage:
'   k = NetDetailRingIndex(idx)
'=======================================================
Private Function NetDetailRingIndex(ByVal idx As Long) As Long
    Dim k As Long

    If idx < 1 Or idx > m_detCount Then
        NetDetailRingIndex = -1
        Exit Function
    End If

    k = m_detHead - m_detCount + (idx - 1)
    Do While k < 0
        k = k + m_detCap
    Loop
    NetDetailRingIndex = k Mod m_detCap
End Function

'=======================================================
' Function: NetRedactApply
' Purpose: Mask the values of secret headers for output
'
' Description:
'   Replaces the value of each listed header with "<masked n chars>". Does
'   nothing when NetRedact is False.
'
' Parameters:
'   headers - "name: value" lines joined by vbLf. Required.
'
' Returns:
'   String - the lines, masked
'
' Usage:
'   s = NetRedactApply(m_detHeaders(k))
'=======================================================
Private Function NetRedactApply(ByVal headers As String) As String
    Dim lines As Variant
    Dim i     As Long
    Dim p     As Long
    Dim nm    As String
    Dim out   As String

    If LenB(headers) = 0 Then Exit Function
    If Not m_detRedact Then
        NetRedactApply = headers
        Exit Function
    End If

    lines = Split(headers, vbLf)
    For i = LBound(lines) To UBound(lines)
        p = InStr(1, CStr(lines(i)), ":")
        If p > 1 Then
            nm = LCase$(Trim$(Left$(CStr(lines(i)), p - 1)))
            If InStr(1, m_detRedactList, "|" & nm & "|") > 0 Then
                lines(i) = Left$(CStr(lines(i)), p) & " <masked " & _
                           (Len(CStr(lines(i))) - p - 1) & " chars>"
            End If
        End If
        If LenB(out) > 0 Then out = out & vbLf
        out = out & CStr(lines(i))
    Next i

    NetRedactApply = out
End Function

'=======================================================
' Function: NetIsTextType
' Purpose: Whether a Content-Type is text-like
'
' Description:
'   True for text/*, json, xml, x-www-form-urlencoded, javascript or any
'   charset=. An empty Content-Type is False (binary), the safe side; it is
'   not assumed to be form data.
'
' Parameters:
'   cType - the Content-Type value. Required.
'
' Returns:
'   Boolean - True when the body can be shown as text
'
' Usage:
'   isText = NetIsTextType(cType)
'=======================================================
Private Function NetIsTextType(ByVal cType As String) As Boolean
    Dim t As String
    t = LCase$(cType)
    If LenB(t) = 0 Then Exit Function

    If InStr(1, t, "text/") > 0 Then NetIsTextType = True: Exit Function
    If InStr(1, t, "json") > 0 Then NetIsTextType = True: Exit Function
    If InStr(1, t, "xml") > 0 Then NetIsTextType = True: Exit Function
    If InStr(1, t, "x-www-form-urlencoded") > 0 Then NetIsTextType = True: Exit Function
    If InStr(1, t, "javascript") > 0 Then NetIsTextType = True: Exit Function
    If InStr(1, t, "charset=") > 0 Then NetIsTextType = True: Exit Function
End Function

'=======================================================
' Function: NetHexHead
' Purpose: Show the first bytes of a buffer in hex
'
' Parameters:
'   b - the bytes, 0-based. Required.
'   cb - how many are valid. Required.
'
' Returns:
'   String - up to 32 bytes as "1F 8B 08 ...", with "..." when there are more
'
' Usage:
'   hexHead = NetHexHead(buf, nBytes)
'=======================================================
Private Function NetHexHead(ByRef b() As Byte, ByVal cb As Long) As String
    Dim i As Long
    Dim n As Long
    Dim s As String

    n = cb
    If n > NET_HEX_HEAD Then n = NET_HEX_HEAD
    For i = 0 To n - 1
        s = s & Right$("0" & Hex$(b(i)), 2) & " "
    Next i
    If cb > n Then s = s & "..."
    NetHexHead = RTrim$(s)
End Function

'=======================================================
' Function: NetHeaderValue
' Purpose: Get one header's value from "name: value" lines
'
' Parameters:
'   headers - the lines, joined by vbLf. Required.
'   headerName - the name, any case. Required.
'
' Returns:
'   String - the trimmed value of the first match; "" when absent
'
' Usage:
'   cType = NetHeaderValue(headers, "content-type")
'=======================================================
Private Function NetHeaderValue(ByVal headers As String, ByVal headerName As String) As String
    Dim lines As Variant
    Dim i     As Long
    Dim p     As Long
    Dim nm    As String

    If LenB(headers) = 0 Then Exit Function

    lines = Split(headers, vbLf)
    For i = LBound(lines) To UBound(lines)
        p = InStr(1, CStr(lines(i)), ":")
        If p > 1 Then
            nm = LCase$(Trim$(Left$(CStr(lines(i)), p - 1)))
            If nm = LCase$(headerName) Then
                NetHeaderValue = Trim$(Mid$(CStr(lines(i)), p + 1))
                Exit Function
            End If
        End If
    Next i
End Function

'=======================================================
' Function: NetRedactDefaults
' Purpose: The default list of masked headers
'
' Description:
'   Anything not listed is written in plain text; add names with
'   AddRedactHeader.
'
' Returns:
'   String - lower-case names, each between | characters
'
' Usage:
'   m_detRedactList = NetRedactDefaults()
'=======================================================
Private Function NetRedactDefaults() As String
    NetRedactDefaults = "|cookie|set-cookie|authorization|proxy-authorization|" & _
                        "x-api-key|x-auth-token|x-csrf-token|api-key|"
End Function

'=======================================================
' Property Get: NetLogStatus
' Purpose: The HTTP status of one captured request
'
' Description:
'   Responses are attached by URI and method to the OLDEST request that has
'   none yet (first in, first out). Parallel requests to the same URL can be
'   swapped, and that cannot be detected: the event carries no request id.
'
' Parameters:
'   idx - 1 for the oldest line held. Required.
'
' Returns:
'   Long - the status; 0 = no response yet (or out of range), -1 = a
'          response came but could not be read
'
' Usage:
'   If p.NetLogStatus(i) >= 400 Then Debug.Print p.NetLogLine(i)
'=======================================================
Public Property Get NetLogStatus(ByVal idx As Long) As Long
    Dim k As Long
    k = NetRingIndex(idx)
    If k < 0 Then Exit Property
    NetLogStatus = m_netStatus(k)
End Property

'=======================================================
' Property Get: NetRespOn
' Purpose: Whether the response event is hooked
'
' Description:
'   False when ICoreWebView2_2 was not available; the status column then
'   stays blank for good.
'
' Returns:
'   Boolean - True when responses are being recorded
'
' Usage:
'   If Not p.NetRespOn Then Debug.Print "no status codes"
'=======================================================
Public Property Get NetRespOn() As Boolean
    NetRespOn = m_netRespOn
End Property

'=======================================================
' Property Get: NetRespUnmatched
' Purpose: How many responses matched no request in the list
'
' Description:
'   The response event has no filter, so every image, stylesheet and font
'   response arrives; with the list limited to DOCUMENT, XHR and FETCH a
'   large number is normal. It also counts responses to requests already
'   drained or dropped, indistinguishably: check NetLogDropped for losses.
'
' Returns:
'   Long - the count
'
' Usage:
'   Debug.Print p.NetRespUnmatched
'=======================================================
Public Property Get NetRespUnmatched() As Long
    NetRespUnmatched = m_netUnmatched
End Property

'=======================================================
' Property Get: NetDetailRespHeaders
' Purpose: The response headers of one captured detail
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - "name: value" lines joined by vbLf, masked when NetRedact
'            (set-cookie is on the default list); "" before the response
'
' Usage:
'   Debug.Print p.NetDetailRespHeaders(1)
'=======================================================
Public Property Get NetDetailRespHeaders(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property

    NetDetailRespHeaders = NetRedactApply(m_detRespHeaders(k))
End Property

'=======================================================
' Function: View2_AddWebResourceResponseReceived
' Purpose: Register the WebResourceResponseReceived handler (ICoreWebView2_2 slot 61)
'
' Description:
'   The event belongs to ICoreWebView2_2, so it goes through m_pView2
'   (EnsureView2). Same pattern as View2_AddDOMContentLoaded. Does nothing
'   when already registered. NetCaptureStart calls it.
'
' Returns:
'   Long - HRESULT; 0 on success, E_POINTER when closed or no ICoreWebView2_2
'
' Usage:
'   hr = p.View2_AddWebResourceResponseReceived()
'=======================================================
Public Function View2_AddWebResourceResponseReceived() As Long
    If m_closed Then
        View2_AddWebResourceResponseReceived = &H80004003   ' E_POINTER
        Exit Function
    End If
    If Not EnsureView2() Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddWebResourceResponseReceived: EnsureView2 failed"
        View2_AddWebResourceResponseReceived = &H80004003
        Exit Function
    End If

    If Not (m_persistentHandlers(HK_WebResourceResponseReceived) Is Nothing) Then
        Debug.Print "Wv2Pane.View2_AddWebResourceResponseReceived: already registered"
        View2_AddWebResourceResponseReceived = 0
        Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = AcquireHandlerFor(HK_WebResourceResponseReceived, Me)
    If h Is Nothing Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddWebResourceResponseReceived: could not acquire a handler"
        View2_AddWebResourceResponseReceived = &H8000FFFF   ' E_UNEXPECTED
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = h.Slot + VTABLE_OBJ_OFFSET

    Dim token As LongLong
    Dim hr As Long
    hr = Wv2Dcf(m_pView2, 61, "View2.add_WebResourceResponseReceived", _
             pVTableObj, VarPtr(token))

    If hr <> 0 Then
        Tools_Wv2Log.LogE "Wv2Pane.View2_AddWebResourceResponseReceived: failed hr=&H" & Hex(hr)
        Set h = Nothing
        View2_AddWebResourceResponseReceived = hr
        Exit Function
    End If

    m_persistentTokens(HK_WebResourceResponseReceived) = token
    Set m_persistentHandlers(HK_WebResourceResponseReceived) = h
    Debug.Print "Wv2Pane.View2_AddWebResourceResponseReceived OK: token=" & token

    View2_AddWebResourceResponseReceived = 0
End Function

'=======================================================
' Function: View2_RemoveWebResourceResponseReceived
' Purpose: Remove the WebResourceResponseReceived handler (ICoreWebView2_2 slot 62)
'
' Description:
'   Without m_pView2 it only drops the handler reference. Not registered:
'   does nothing and returns 0.
'
' Returns:
'   Long - HRESULT of the remove; 0 when there was nothing to remove
'
' Usage:
'   hr = p.View2_RemoveWebResourceResponseReceived()
'=======================================================
Public Function View2_RemoveWebResourceResponseReceived() As Long
    If m_persistentHandlers(HK_WebResourceResponseReceived) Is Nothing Then
        View2_RemoveWebResourceResponseReceived = 0
        Exit Function
    End If

    Dim hr As Long
    If m_pView2 <> 0 Then
        hr = Wv2Dcf(m_pView2, 62, "View2.remove_WebResourceResponseReceived", _
                 m_persistentTokens(HK_WebResourceResponseReceived))
        If hr <> 0 Then
            Tools_Wv2Log.LogE "Wv2Pane.View2_RemoveWebResourceResponseReceived: remove failed hr=&H" & Hex(hr)
        End If
    Else
        Debug.Print "Wv2Pane.View2_RemoveWebResourceResponseReceived: m_pView2 is 0, only the reference is released"
    End If

    Set m_persistentHandlers(HK_WebResourceResponseReceived) = Nothing
    m_persistentTokens(HK_WebResourceResponseReceived) = 0^

    View2_RemoveWebResourceResponseReceived = hr
End Function

'=======================================================
' Sub: View2_OnWebResourceResponseReceived
' Purpose: Receive a WebResourceResponseReceived event
'
' Description:
'   Public because ComCallbackHandler calls it late-bound. Raises the
'   in-callback guard around View2_OnWebResourceResponseReceived_Core and,
'   like View_OnWebResourceRequested, never re-raises an error; an error
'   is counted in NetRespUnmatched.
'
' Parameters:
'   pSender - the ICoreWebView2. Required.
'   pArgs - the ICoreWebView2WebResourceResponseReceivedEventArgs. Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 invokes the handler
'=======================================================
Public Sub View2_OnWebResourceResponseReceived(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim errNum As Long
    Dim errDsc As String

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    View2_OnWebResourceResponseReceived_Core pSender, pArgs

GuardExit:
    errNum = Err.Number
    errDsc = Err.Description
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        On Error Resume Next
        m_netUnmatched = m_netUnmatched + 1
    End If
End Sub

'=======================================================
' Sub: View2_OnWebResourceResponseReceived_Core
' Purpose: Attach a response's status (and details) to its request
'
' Description:
'   Records and returns at once, with no logging. Reads the request's URI
'   and method (args slot 3) to find the request in the list
'   (NetMatchRequest); no match is counted as unmatched and ends here. Then
'   reads the response (args slot 4): status (slot 4) and reason phrase
'   (slot 5). With NetDetailOn it also stores the response headers, and with
'   NetRespBodyOn too it starts the asynchronous body read here, the only
'   place it can be started (the response object lives as long as the args).
'
' Parameters:
'   pSender - the ICoreWebView2. Required.
'   pArgs - the event args. Required.
'
' Usage:
'   View2_OnWebResourceResponseReceived_Core pSender, pArgs
'=======================================================
Private Sub View2_OnWebResourceResponseReceived_Core(ByVal pSender As LongPtr, ByVal pArgs As LongPtr)
    Dim pReq  As LongPtr
    Dim pResp As LongPtr
    Dim hr    As Long
    Dim uri   As String
    Dim mth   As String
    Dim st    As Long
    Dim reason As String
    Dim k     As Long

    If pArgs = 0 Then Exit Sub

    hr = Wv2Dcf(pArgs, 3, "", VarPtr(pReq))   ' args.get_Request
    If hr <> 0 Or pReq = 0 Then Exit Sub
    uri = Wv2GetStringProperty(pReq, 3, "")   ' request.get_Uri
    mth = Wv2GetStringProperty(pReq, 5, "")   ' request.get_Method
    ComRelease pReq

    k = NetMatchRequest(uri, mth)
    If k < 0 Then
        m_netUnmatched = m_netUnmatched + 1
        Exit Sub
    End If

    hr = Wv2Dcf(pArgs, 4, "", VarPtr(pResp))   ' args.get_Response
    If hr <> 0 Or pResp = 0 Then
        m_netStatus(k) = -1   ' a response came but could not be read
        m_netReason(k) = "(response could not be read)"
        Exit Sub
    End If

    st = Wv2GetLongProperty(pResp, 4, "")   ' get_StatusCode
    reason = Wv2GetStringProperty(pResp, 5, "")   ' get_ReasonPhrase

    m_netStatus(k) = st
    m_netReason(k) = reason

    If m_detOn Then NetAttachRespHeaders m_netSeq(k), pResp, st, reason

    If m_respBodyOn And m_detOn Then NetStartRespContent m_netSeq(k), pResp

    ComRelease pResp
End Sub

'=======================================================
' Function: NetMatchRequest
' Purpose: Find the request a response belongs to
'
' Description:
'   Scans the list oldest first for a request with the same URI and method
'   (any method when mth is "") and no response yet. Oldest first keeps
'   order when two requests to one URL are in flight (Req1, Req2, Resp1,
'   Resp2); newest first would swap their statuses. Truly parallel requests
'   to one URL can still be swapped, undetectably.
'
' Parameters:
'   uri - the response's request URL. Required.
'   mth - its method. Required.
'
' Returns:
'   Long - the ring slot; -1 when no request matches
'
' Usage:
'   k = NetMatchRequest(uri, mth)
'=======================================================
Private Function NetMatchRequest(ByVal uri As String, ByVal mth As String) As Long
    Dim i As Long
    Dim k As Long

    NetMatchRequest = -1
    If m_netCount = 0 Then Exit Function

    For i = 1 To m_netCount
        k = NetRingIndex(i)
        If k >= 0 Then
            If m_netStatus(k) = 0 Then   ' no response attached yet
                If m_netUri(k) = uri Then
                    If LenB(mth) = 0 Or m_netMethod(k) = mth Then
                        NetMatchRequest = k
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
End Function

'=======================================================
' Sub: NetAttachRespHeaders
' Purpose: Store a response's status and headers in its detail entry
'
' Description:
'   Finds the detail with the same sequence number (none: the request had
'   no detail captured, which is normal) and reads the headers through
'   ResponseView.get_Headers (slot 3) with GetIterator at slot 7. A failed
'   read leaves a "(diagnostic: ...)" text.
'
' Parameters:
'   seqNo - the request's sequence number. Required.
'   pResp - the ICoreWebView2WebResourceResponseView. Required.
'   st - the HTTP status. Required.
'   reason - the reason phrase. Required.
'
' Usage:
'   If m_detOn Then NetAttachRespHeaders m_netSeq(k), pResp, st, reason
'=======================================================
Private Sub NetAttachRespHeaders(ByVal seqNo As Long, _
                                 ByVal pResp As LongPtr, _
                                 ByVal st As Long, _
                                 ByVal reason As String)
    Dim i As Long
    Dim k As Long
    Dim pHeaders As LongPtr
    Dim hr As Long

    For i = m_detCount To 1 Step -1
        k = NetDetailRingIndex(i)
        If k >= 0 Then
            If m_detSeq(k) = seqNo Then
                m_detStatus(k) = st
                m_detReason(k) = reason

                hr = Wv2Dcf(pResp, 3, "", VarPtr(pHeaders))   ' ResponseView.get_Headers
                If hr <> 0 Then
                    m_detRespHeaders(k) = "(diagnostic: get_Headers failed hr=&H" & Hex(hr) & ")"
                ElseIf pHeaders = 0 Then
                    m_detRespHeaders(k) = "(diagnostic: get_Headers returned S_OK but no headers)"
                Else
                    m_detRespHeaders(k) = NetReadHeadersIter(pHeaders, 7)   ' response headers: GetIterator is slot 7 (requests: 8)
                    ComRelease pHeaders
                End If
                Exit Sub
            End If
        End If
    Next i
End Sub

'=======================================================
' Property Get: NetRespBodyOn
' Purpose: Whether response bodies are captured
'
' Returns:
'   Boolean - the setting (default False)
'
' Usage:
'   Debug.Print p.NetRespBodyOn
'=======================================================
Public Property Get NetRespBodyOn() As Boolean
    NetRespBodyOn = m_respBodyOn
End Property

'=======================================================
' Property Let: NetRespBodyOn
' Purpose: Switch the capture of response bodies
'
' Description:
'   A switch of its own, since bodies are far larger than headers. Bodies
'   are stored in the detail entry, so NetDetailOn must be True as well;
'   a warning is logged when it is not. The read is asynchronous: the body
'   arrives later, through OnResponseContentCompleted.
'
' Parameters:
'   onOff - True to capture response bodies. Required.
'
' Usage:
'   p.NetDetailOn = True: p.NetRespBodyOn = True
'=======================================================
Public Property Let NetRespBodyOn(ByVal onOff As Boolean)
    m_respBodyOn = onOff
    If onOff And Not m_detOn Then
        Tools_Wv2Log.LogW "Wv2Pane.NetRespBodyOn = True but NetDetailOn is False, so " & _
                    "bodies have nowhere to go and none will be captured. Set NetDetailOn = True too."
    Else
        Tools_Wv2Log.LogD "Wv2Pane.NetRespBodyOn = " & onOff
    End If
End Property

'=======================================================
' Property Get: NetRespBodyMaxBytes
' Purpose: How many bytes of a response body are kept
'
' Returns:
'   Long - bytes (default 65536)
'
' Usage:
'   Debug.Print p.NetRespBodyMaxBytes
'=======================================================
Public Property Get NetRespBodyMaxBytes() As Long
    NetRespBodyMaxBytes = m_respBodyMax
End Property

'=======================================================
' Property Let: NetRespBodyMaxBytes
' Purpose: Set how many bytes of a response body are kept
'
' Description:
'   Separate from NetBodyMaxBytes (request bodies): sensible sizes differ.
'
' Parameters:
'   n - bytes, 0 to 8388608 (values outside are clamped). Required.
'
' Usage:
'   p.NetRespBodyMaxBytes = 1048576
'=======================================================
Public Property Let NetRespBodyMaxBytes(ByVal n As Long)
    If n < 0 Then n = 0
    If n > NET_BODY_MAX_LIMIT Then n = NET_BODY_MAX_LIMIT
    m_respBodyMax = n
    Tools_Wv2Log.LogD "Wv2Pane.NetRespBodyMaxBytes = " & m_respBodyMax
End Property

'=======================================================
' Property Get: NetRespBodyOrphan
' Purpose: How many response bodies arrived with nowhere to go
'
' Description:
'   Counts bodies whose detail entry was gone when they arrived (it
'   overflowed the ring, or NetDetailClear ran), and errors in the body
'   handler.
'
' Returns:
'   Long - the count
'
' Usage:
'   Debug.Print p.NetRespBodyOrphan
'=======================================================
Public Property Get NetRespBodyOrphan() As Long
    NetRespBodyOrphan = m_respBodyOrphan
End Property

'=======================================================
' Property Get: NetDetailRespBody
' Purpose: The response body of one captured detail, when it is text
'
' Description:
'   Decoded as UTF-8 when the Content-Type looks like text. Whether WebView2
'   hands over the body decompressed is not documented; if it is still
'   compressed the text is garbage, so check the encoding and hex head in
'   NetDetailRespLine (gzip starts 1F 8B).
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - the body text; "" for binary, absent or not yet arrived
'
' Usage:
'   Debug.Print p.NetDetailRespBody(1)
'=======================================================
Public Property Get NetDetailRespBody(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property
    NetDetailRespBody = m_detRespBody(k)
End Property

'=======================================================
' Property Get: NetDetailRespLine
' Purpose: What is known about one detail's response body
'
' Description:
'   Tab-separated: bytes / truncated / is text / content-encoding / hex of
'   the first 32 bytes / arrived. "Arrived" tells a 0-byte body apart from
'   one that has not come yet. The encoding field holds "(read failed
'   hr=...)" when the read failed.
'
' Parameters:
'   idx - 1 for the oldest detail held. Required.
'
' Returns:
'   String - the line; "" when out of range
'
' Usage:
'   Debug.Print p.NetDetailRespLine(1)
'=======================================================
Public Property Get NetDetailRespLine(ByVal idx As Long) As String
    Dim k As Long
    k = NetDetailRingIndex(idx)
    If k < 0 Then Exit Property

    NetDetailRespLine = m_detRespBytes(k) & vbTab & CStr(m_detRespTrunc(k)) & _
                        vbTab & CStr(m_detRespIsText(k)) & vbTab & m_detRespEnc(k) & _
                        vbTab & m_detRespHex(k) & vbTab & CStr(m_detRespGot(k))
End Property

'=======================================================
' Sub: NetStartRespContent
' Purpose: Start the asynchronous read of a response body
'
' Description:
'   Called inside the response handler. Skips responses with no detail entry
'   to store into, and a sequence number already pending. Acquires a
'   one-shot ComCallbackHandler (HK_ResponseGetContent, callbackId = seqNo),
'   AddRefs the ResponseView and keeps it in m_respPending until the body
'   arrives: whether it may be released earlier is not documented, and
'   getting it wrong would be a crash. Then calls GetContent (slot 6), which
'   returns at once; the body comes to OnResponseContentCompleted. If
'   GetContent fails, the hold is released.
'
' Parameters:
'   seqNo - the request's sequence number. Required.
'   pResp - the ICoreWebView2WebResourceResponseView. Required.
'
' Usage:
'   If m_respBodyOn And m_detOn Then NetStartRespContent m_netSeq(k), pResp
'=======================================================
Private Sub NetStartRespContent(ByVal seqNo As Long, ByVal pResp As LongPtr)
    Dim h  As ComCallbackHandler
    Dim hr As Long
    Dim ky As String

    If pResp = 0 Then Exit Sub

    If NetFindDetailBySeq(seqNo) < 0 Then Exit Sub

    ky = "r" & seqNo
    On Error Resume Next
    Dim dummy As Variant
    dummy = m_respPending(ky)
    If Err.Number = 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If
    Err.Clear
    On Error GoTo 0

    Set h = AcquireHandlerFor(HK_ResponseGetContent, Me)
    If h Is Nothing Then Exit Sub
    h.callbackId = seqNo

    ComAddRef pResp
    m_respPending.Add pResp, ky

    hr = Wv2Dcf(pResp, 6, "", h.Slot + VTABLE_OBJ_OFFSET)   ' ResponseView.GetContent: completes in OnResponseContentCompleted
    If hr <> 0 Then
        ComRelease pResp
        m_respPending.Remove ky
        Set h = Nothing
    End If
End Sub

'=======================================================
' Sub: OnResponseContentCompleted
' Purpose: Receive a response body (GetContent completion)
'
' Description:
'   Public because ComCallbackHandler calls it late-bound. Raises the
'   in-callback guard around OnResponseContentCompleted_Core and never
'   re-raises an error; an error is counted in NetRespBodyOrphan.
'
' Parameters:
'   cbId - the request's sequence number (the handler's callbackId).
'          Required.
'   errorCode - the HRESULT of GetContent. Required.
'   pStream - the IStream with the body; valid only during this call.
'             Required.
'
' Usage:
'   ' Called by ComCallbackHandler when WebView2 completes GetContent
'=======================================================
Public Sub OnResponseContentCompleted(ByVal cbId As Long, _
                                      ByVal errorCode As Long, _
                                      ByVal pStream As LongPtr)
    Dim errNum As Long

    m_inCallback = m_inCallback + 1
    On Error GoTo GuardExit
    OnResponseContentCompleted_Core cbId, errorCode, pStream

GuardExit:
    errNum = Err.Number
    If m_inCallback > 0 Then m_inCallback = m_inCallback - 1
    If errNum <> 0 Then
        On Error Resume Next
        m_respBodyOrphan = m_respBodyOrphan + 1
    End If
End Sub

'=======================================================
' Sub: OnResponseContentCompleted_Core
' Purpose: Store a response body in its detail entry
'
' Description:
'   Releases the ResponseView kept since NetStartRespContent, then finds the
'   detail (gone: counted as orphan) and marks the body arrived.
'   E_NO_DATA (&H800700E8, what a 204 No Content gives) and a null stream
'   are a 0-byte body, not a failure; another error is written to the
'   encoding field. Otherwise reads the stream up to NetRespBodyMaxBytes (no
'   rewind needed: it is a copy), and records the content-encoding, the hex
'   head (always) and, for a text type, the UTF-8 text.
'
' Parameters:
'   cbId - the request's sequence number. Required.
'   errorCode - the HRESULT of GetContent. Required.
'   pStream - the IStream with the body. Required.
'
' Usage:
'   OnResponseContentCompleted_Core cbId, errorCode, pStream
'=======================================================
Private Sub OnResponseContentCompleted_Core(ByVal cbId As Long, _
                                            ByVal errorCode As Long, _
                                            ByVal pStream As LongPtr)
    Dim k       As Long
    Dim nBytes  As Long
    Dim trunc   As Boolean
    Dim buf()   As Byte
    Dim enc     As String
    Dim cType   As String
    Dim ky      As String

    ky = "r" & cbId
    On Error Resume Next
    Dim pKept As LongPtr
    pKept = CLngPtr(m_respPending(ky))
    If pKept <> 0 Then
        ComRelease pKept
        m_respPending.Remove ky
    End If
    Err.Clear
    On Error GoTo 0

    k = NetFindDetailBySeq(cbId)
    If k < 0 Then
        m_respBodyOrphan = m_respBodyOrphan + 1
        Exit Sub
    End If

    m_detRespGot(k) = True

    If errorCode = E_NO_DATA Then   ' no body (204 and the like): not a failure
        m_detRespBody(k) = ""
        m_detRespBytes(k) = 0
        Exit Sub
    ElseIf errorCode <> 0 Then
        m_detRespBody(k) = ""
        m_detRespEnc(k) = "(read failed hr=&H" & Hex(errorCode) & ")"
        Exit Sub
    End If

    If pStream = 0 Then
        m_detRespBytes(k) = 0
        Exit Sub
    End If

    If Not NetReadStream(pStream, m_respBodyMax, nBytes, trunc, buf) Then Exit Sub

    m_detRespBytes(k) = nBytes
    m_detRespTrunc(k) = trunc
    If nBytes <= 0 Then Exit Sub

    enc = NetHeaderValue(m_detRespHeaders(k), "content-encoding")
    cType = NetHeaderValue(m_detRespHeaders(k), "content-type")
    m_detRespEnc(k) = enc
    m_detRespHex(k) = NetHexHead(buf, nBytes)   ' always kept
    m_detRespIsText(k) = NetIsTextType(cType)
    If m_detRespIsText(k) Then
        m_detRespBody(k) = Utf8BytesToString(buf, nBytes)
    End If
End Sub

'=======================================================
' Function: NetFindDetailBySeq
' Purpose: Find the detail entry of a request sequence number
'
' Parameters:
'   seqNo - the sequence number. Required.
'
' Returns:
'   Long - the detail ring slot (newest searched first); -1 when not held
'
' Usage:
'   k = NetFindDetailBySeq(cbId)
'=======================================================
Private Function NetFindDetailBySeq(ByVal seqNo As Long) As Long
    Dim i As Long
    Dim k As Long

    NetFindDetailBySeq = -1
    For i = m_detCount To 1 Step -1
        k = NetDetailRingIndex(i)
        If k >= 0 Then
            If m_detSeq(k) = seqNo Then
                NetFindDetailBySeq = k
                Exit Function
            End If
        End If
    Next i
End Function

'=======================================================
' Sub: NetRespPendingClear
' Purpose: Release every ResponseView still waiting for its body
'
' Description:
'   A completion may never come once the capture stops, so NetCaptureStop
'   releases them all here rather than leak them.
'
' Usage:
'   NetRespPendingClear
'=======================================================
Private Sub NetRespPendingClear()
    Dim v As Variant

    If m_respPending Is Nothing Then Exit Sub

    On Error Resume Next
    For Each v In m_respPending
        If CLngPtr(v) <> 0 Then ComRelease CLngPtr(v)
    Next v
    Err.Clear
    On Error GoTo 0

    Set m_respPending = New Collection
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
'   LogIt LOG_ERROR, "Init", "Could not acquire a handler"
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
