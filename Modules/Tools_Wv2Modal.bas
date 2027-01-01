Attribute VB_Name = "Tools_Wv2Modal"
Option Explicit

'=======================================================
' Module: Tools_Wv2Modal
' Library: VBA-Utilities
' Purpose: Show a web page in a Wv2 browser window (frmWv2Browser), modal or modeless
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   Entry point for the Wv2 engine's window, as Tools_WebView2_Modal is
'   for the WebView2 class. ShowWv2Browser loads WebView2Loader.dll
'   (Tools_Wv2Loader), creates a new frmWv2Browser, configures it and
'   shows it. Each call makes a new window, so several modeless ones can
'   be open at once; the Edge profile and the bars' pages live in the
'   project's own folder (Wv2DataFolder), not a shared one.
'
'   Modal (the default) blocks the host until the window closes, and
'   returns Nothing. Modeless returns the form once its first page has
'   loaded - it waits for the form's verdict, running DoEvents, up to
'   MODELESS_WAIT_SECS - or Nothing when the page did not load or the
'   window was closed first (frmWv2Browser 1.2); the
'   form's Browser property gives the Wv2Browser for WithEvents.
'   The tab bar and the nav bar are off unless asked for.
'
'   App links (AppLinks:=True): a link the page follows to an
'   application, such as ms-word:, would otherwise end in Edge's
'   "open this application?" prompt inside the window. With AppLinks the
'   window cancels it and the project's Wv2_OnAppLink gets it (see
'   Dependencies). A modal window closes first: Show returns, the
'   browser is shut down, the hook runs, the form is unloaded. A modeless
'   window stays open and runs the hook itself (frmWv2Browser 1.3).
'
'   Owner (Owned:=False): the window normally stays above the host's
'   window, which owns it. With Owned False it has no owner and its own
'   taskbar button, so the host's window comes in front of it when
'   clicked (frmWv2Browser 1.4), and minimize and maximize buttons; show
'   it again with the form's BringToFront, which also restores it when
'   minimized (frmWv2Browser 1.5). The page's favicon is the window's
'   icon, owned or not (frmWv2Browser 1.5).
'
'   External links (ExternalLinks:=True): a web page on another host
'   than URL's opens in the default browser instead of the window, and a
'   new window the page asks for (target="_blank") opens in the window's
'   tab when it is on the site, never in a hidden tab (frmWv2Browser 1.7).
'
'   Closing (CloseKeys:=True): Ctrl+W, Ctrl+Shift+W and Ctrl+F4 pressed in
'   the page close the window. AskUnsaved:=True: closing it with a key,
'   from the page (below), with X or Alt+F4 asks "Close without
'   saving?" when text was typed in the page (frmWv2Browser 1.11, whose
'   header says what counts). CloseMessage:="<text>": the page closes the
'   window by posting that text with window.chrome.webview.postMessage;
'   without it no message does (frmWv2Browser 2.0).
'
'   On 32-bit Office, or when WebView2Loader.dll cannot be found, it
'   shows a message, logs a warning and returns Nothing.
'
' Usage:
'   ShowWv2Browser "https://example.com"                         ' modal
'   ShowWv2Browser URL, "Docs", TabBar:=True, NavBar:=True       ' browser-style
'   Set Frm = ShowWv2Browser(URL, "Docs", Modal:=False)          ' modeless
'   ShowWv2Browser URL, "Tasks", Anchor:=GetCustomControlLocation("Tasks"), Borderless:=True
'   ShowWv2Browser URL, CloseOnFail:=False                       ' show Edge's error page
'   ShowWv2Browser URL, DataName:="My App"   ' profile in %LOCALAPPDATA%\My App\WebView2
'   ShowWv2Browser URL, WidthShare:=0.75, HeightShare:=0.75   ' 75% of the host's monitor
'   ShowWv2Browser URL, AppLinks:=True       ' app links go to Wv2_OnAppLink
'   Set Frm = ShowWv2Browser(URL, "Docs", Modal:=False, Owned:=False)   ' host can come in front
'   Frm.BringToFront                         ' show it again, restored if minimized
'   ShowWv2Browser URL, ExternalLinks:=True  ' other sites open in the default browser
'   ShowWv2Browser URL, CloseKeys:=True, AskUnsaved:=True   ' Ctrl+W closes, typed text asks first
'   ShowWv2Browser URL, CloseMessage:="my-close"   ' the page's own close button posts it
'
' Dependencies:
'   - frmWv2Browser: Configure, Show; ShutdownBrowser, RunAppLinkHook
'     (1.4 or later: Configure's Owned; 1.7 or later: its ExternalLinks;
'     1.11 or later: its CloseKeys and AskUnsaved; 2.0 or later: its
'     CloseMessage)
'   - Tools_Wv2Loader: EnsureWebView2Loader, SetWv2DataName
'   - Indirectly: Wv2Browser (through frmWv2Browser)
'   - Indirectly: Wv2TabBar (through frmWv2Browser)
'   - Indirectly: Wv2NavBar (through frmWv2Browser)
'   - Indirectly: Tools_Wv2Thunks (through frmWv2Browser)
'   - Indirectly: SafeTimer (through frmWv2Browser)
'   - Indirectly: UserFormStyler (through frmWv2Browser)
'   - Indirectly: Tools_MonitorInfo (through frmWv2Browser)
'   - Indirectly: Tools_GoToLink (through frmWv2Browser)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Edge WebView2 Runtime (WebView2Loader.dll)
'   - Host: Any (x64 Office)
'   - Project supplies: only when it calls ShowWv2Browser with
'     AppLinks:=True -
'       Public Sub Wv2_OnAppLink(ByVal Caller As frmWv2Browser, _
'           ByVal Link As String)
'     (does what the link asks; a modal window is already closed, a
'     modeless one is still open). Called through Application.Run. Type
'     Caller as the project's own frmWv2Browser, never As Object. It
'     handles its own errors. Missing, the link is logged and dropped.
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
'       * ShowWv2Browser: new optional CloseMessage, the web message that closes the
'         window (frmWv2Browser 2.0). Default "": no message does; it was always one
'         fixed message.
'   v1.9 - 26-12-26
'       * ShowWv2Browser: new optional CloseKeys and AskUnsaved (default
'         False): Ctrl+W, Ctrl+Shift+W and Ctrl+F4 close the window, and a
'         close asks first when text was typed in the page (frmWv2Browser 1.11).
'   v1.8 - 26-12-22
'       * The wait for a modeless window's verdict sleeps 1 ms on every pass;
'         it kept a CPU core busy.
'   v1.7 - 26-12-11
'       * ShowWv2Browser: new optional ExternalLinks (default False). True: a
'         web page on another host than URL's opens in the default browser;
'         a new window on the site opens in the window's tab (frmWv2Browser 1.7).
'   v1.6 - 26-12-06
'       * Documentation only: Owned False also gives minimize and maximize
'         buttons; BringToFront and the favicon icon (frmWv2Browser 1.5).
'   v1.5 - 26-12-06
'       * ShowWv2Browser: new optional Owned (default True). False: the window
'         has no owner and its own taskbar button, so the host's window can
'         come in front of it (frmWv2Browser 1.4).
'   v1.4 - 26-11-10
'       * ShowWv2Browser: new optional AppLinks (default False). True: an app
'         link the page follows goes to the project's Wv2_OnAppLink instead of
'         Edge's prompt; a modal window closes first, a modeless one stays open.
'   v1.3 - 26-11-02
'       * Docs only: a modeless window closed before its page loads returns
'         Nothing (frmWv2Browser 1.2's Status "closed"). No code changed.
'   v1.2 - 26-11-02
'       * ShowWv2Browser: new optional WidthShare and HeightShare, the window's
'         size as shares of the host monitor's work area (frmWv2Browser 1.1).
'   v1.1 - 26-11-01
'       * ShowWv2Browser: new optional DataName, a fixed name for the
'         WebView2 data folder (Tools_Wv2Loader.SetWv2DataName).
'   Full wording and older entries: ChangeLogs/Tools_Wv2Modal.txt (VBA-Utilities repo)
'=======================================================

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Private Const MODULE_NAME As String = "Tools_Wv2Modal"

' Longest wait for a modeless window's verdict: frmWv2Browser gives up
' after its own 30 s (LOAD_TIMEOUT_SECS), so this is a margin over that
Private Const MODELESS_WAIT_SECS As Single = 45

' Log level, numbered as Tools_Log's LogLevel enum
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning

'=======================================================
' Function: ShowWv2Browser
' Purpose: Show a page in a new frmWv2Browser window
'
' Description:
'   Loads WebView2Loader.dll, then creates, configures and shows a new
'   frmWv2Browser. The window stays off-screen until its first page has
'   completed; with no page within its timeout, or a first page that
'   failed (unless CloseOnFail is False), it shows a message and closes
'   unseen.
'
' Parameters:
'   URL          - the page for the first tab. Required.
'   Title        - the window caption and the caption of its messages.
'                  Optional, default "".
'   Modal        - True: block the host until the window closes.
'                  Optional, default True.
'   TabBar       - show the tab bar. Optional, default False.
'   NavBar       - show the nav bar (back, forward, reload, address).
'                  Optional, default False.
'   Anchor       - a GetCustomControlLocation Dictionary
'                  (Tools_RibbonLocate) to place the window under the
'                  control and span the host window; Nothing centres it.
'                  Optional, default Nothing.
'   Borderless   - drop the title bar and border (no resizing).
'                  Optional, default False.
'   LoaderFolder - a folder holding a copy of WebView2Loader.dll, tried
'                  before the installed runtime's. Optional, default "".
'   CloseOnFail  - True: a first page that fails (no network, DNS, an
'                  HTTP error) ends in a message and the window closes.
'                  False: the window comes on-screen with Edge's error
'                  page. The browser not starting, or no page within the
'                  form's 30 s, closes either way. Optional, default True.
'   DataName     - a fixed name for the project's WebView2 data folder
'                  (SetWv2DataName): %LOCALAPPDATA%\<DataName>\WebView2
'                  holds the Edge profile, so sign-ins survive a renamed
'                  file. Set on every call, before the window is made.
'                  Optional, default "" (leaves the name as it is: the
'                  file name unless SetWv2DataName was called). A name
'                  with \ / : * ? " < > | raises error 5.
'   WidthShare   - the window's width as a share of the work area (the
'                  screen without the taskbar) of the monitor the host
'                  window is on: 0.75 = 75%. The window is centred on the
'                  host window and moved back inside the work area where
'                  it would cross an edge. Not used with an Anchor.
'                  Optional, default 0 (the designed width, 480 pt).
'                  Below 0 or above 1 raises error 5.
'   HeightShare  - the same for the height. Optional, default 0 (the
'                  designed height, 720 pt).
'   AppLinks     - True: an app link the page follows (ms-word:,
'                  mailto:, ...) is cancelled and goes to the project's
'                  Wv2_OnAppLink; a modal window closes first, a
'                  modeless one stays open. Optional, default False
'                  (Edge asks the user whether to open the application).
'   Owned        - True: the host's window owns the window, which stays
'                  above it and minimizes with it. False: no owner and a
'                  taskbar button of its own, minimize and maximize
'                  buttons; clicking the host's window brings it in
'                  front. Optional, default True.
'   ExternalLinks - True: a web page on another host than URL's (scheme
'                  and port not compared) opens in the default browser,
'                  not in the window; a new window the page asks for
'                  opens in the window's tab when it is on the site.
'                  Optional, default False.
'   CloseKeys    - True: Ctrl+W, Ctrl+Shift+W and Ctrl+F4 in the page
'                  close the window. No effect with TabBar. Optional,
'                  default False.
'   AskUnsaved   - True: a close by key, from the page, with X or Alt+F4
'                  asks first when text was typed in the page. Optional,
'                  default False.
'   CloseMessage - the text the page posts with
'                  window.chrome.webview.postMessage to close the window.
'                  Optional, default "" (no message closes it).
'
' Returns:
'   frmWv2Browser - the open window when Modal is False; Nothing when
'                   Modal (it has closed by then), when it could not open,
'                   or when it was closed before its page loaded
'
' Usage:
'   Set Frm = ShowWv2Browser("https://example.com", "Docs", Modal:=False, NavBar:=True)
'=======================================================
Public Function ShowWv2Browser(ByVal URL As String, _
        Optional ByVal Title As String = "", _
        Optional ByVal Modal As Boolean = True, _
        Optional ByVal TabBar As Boolean = False, _
        Optional ByVal NavBar As Boolean = False, _
        Optional ByVal Anchor As Object = Nothing, _
        Optional ByVal Borderless As Boolean = False, _
        Optional ByVal LoaderFolder As String = "", _
        Optional ByVal CloseOnFail As Boolean = True, _
        Optional ByVal DataName As String = "", _
        Optional ByVal WidthShare As Single = 0, _
        Optional ByVal HeightShare As Single = 0, _
        Optional ByVal AppLinks As Boolean = False, _
        Optional ByVal Owned As Boolean = True, _
        Optional ByVal ExternalLinks As Boolean = False, _
        Optional ByVal CloseKeys As Boolean = False, _
        Optional ByVal AskUnsaved As Boolean = False, _
        Optional ByVal CloseMessage As String = "") As frmWv2Browser
#If Win64 Then
    Dim Frm As frmWv2Browser
    Dim Status As Collection
    Dim T0 As Single

    If WidthShare < 0 Or WidthShare > 1 Or HeightShare < 0 Or HeightShare > 1 Then
        Err.Raise 5, MODULE_NAME & ".ShowWv2Browser", _
            "WidthShare and HeightShare must be between 0 and 1 (got " & WidthShare & ", " & HeightShare & ")"
    End If
    If LenB(DataName) <> 0 Then SetWv2DataName DataName

    If Not EnsureWebView2Loader(LoaderFolder) Then
        LogIt LOG_WARNING, "ShowWv2Browser", "WebView2Loader.dll not found (LoaderFolder """ & LoaderFolder & """)"
        MsgBox "Could not load WebView2Loader.dll (the Microsoft Edge WebView2 " & _
               "Runtime). Install the Evergreen WebView2 Runtime and try again.", _
               vbExclamation, Title
        Exit Function
    End If
    ' The form adds "revealed", "failed" or "closed" to Status. Asking the form
    ' itself is not safe: any member of a form that has unloaded itself loads it again.
    Set Status = New Collection
    Set Frm = New frmWv2Browser
    Frm.Configure URL, Title, TabBar, NavBar, Anchor, Borderless, CloseOnFail, Status, _
        WidthShare, HeightShare, Modal, AppLinks, Owned, ExternalLinks, CloseKeys, AskUnsaved, CloseMessage
    If Modal Then
        Frm.Show vbModal
        ' The form hid itself on an app link and is still loaded
        If HasKey(Status, "applink") Then HandOffAppLink Frm, CStr(Status("applink"))
    Else
        Frm.Show vbModeless
        ' Called through Application.Run, Show vbModeless came back in 0.1 s with no
        ' verdict from the form yet: wait for it, running DoEvents.
        T0 = Timer
        Do While Status.Count = 0
            If Timer < T0 Then T0 = T0 - 86400   ' Timer went back to 0 at midnight
            If Timer - T0 >= MODELESS_WAIT_SECS Then Exit Do
            DoEvents
            Sleep WAIT_PAUSE_MS
        Loop
        If HasKey(Status, "revealed") Then
            Set ShowWv2Browser = Frm
        ElseIf Status.Count = 0 Then
            LogIt LOG_WARNING, "ShowWv2Browser", "The window gave no verdict within " & MODELESS_WAIT_SECS & " s"
        End If
    End If
#Else
    LogIt LOG_WARNING, "ShowWv2Browser", "32-bit Office: the Wv2 engine is 64-bit only"
    MsgBox "This window requires 64-bit Office.", vbExclamation, Title
#End If
End Function

'=======================================================
' Sub: HandOffAppLink
' Purpose: Pass the app link that closed a modal window to the project's hook
'
' Description:
'   The modal frmWv2Browser hides itself, still loaded, on an app link
'   (AppLinks only), which ends Show. This shuts its browser down, runs
'   the project's Wv2_OnAppLink with the form and the link
'   (RunAppLinkHook), then unloads the form.
'
' Parameters:
'   Frm  - the hidden window. Required.
'   Link - the app link. Required.
'
' Usage:
'   If HasKey(Status, "applink") Then HandOffAppLink Frm, CStr(Status("applink"))
'=======================================================
Private Sub HandOffAppLink(ByVal Frm As frmWv2Browser, ByVal Link As String)
    On Error GoTo Failed
    Frm.ShutdownBrowser
    Frm.RunAppLinkHook Link
    Unload Frm
    Exit Sub
Failed:
    LogIt LOG_WARNING, "HandOffAppLink", "Error " & Err.Number & ": " & Err.Description & " (" & Link & ")"
    On Error Resume Next
    Unload Frm
End Sub

'=======================================================
' Function: HasKey
' Purpose: Whether a Collection holds a key
'
' Parameters:
'   Coll - the Collection. Required.
'   Key  - the key. Required.
'
' Returns:
'   Boolean - True when Coll has an item under Key
'
' Usage:
'   If HasKey(Status, "revealed") Then ...
'=======================================================
Private Function HasKey(ByVal Coll As Collection, ByVal Key As String) As Boolean
    Dim v As Variant

    On Error Resume Next
    v = Coll(Key)
    HasKey = (Err.Number = 0)
End Function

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
'   Level    - LOG_WARNING. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_WARNING, "ShowWv2Browser", "WebView2Loader.dll not found"
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " WARNING " & MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
