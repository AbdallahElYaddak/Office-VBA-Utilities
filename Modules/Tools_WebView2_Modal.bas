Attribute VB_Name = "Tools_WebView2_Modal"
Option Explicit

'=======================================================
' Module: Tools_WebView2_Modal
' Library: VBA-Utilities
' Purpose: Show a web page inside the Office host as a modal WebView2 window
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.0
' Platforms: Windows (x64 only; Microsoft Edge WebView2)
'
' Description:
'   Entry point for the WebView2 web window. ShowWebpageModal stores the
'   URL and the Edge profile folder, makes sure WebView2Loader.dll is
'   loaded, then shows the UserForm frmWeb with vbModal. frmWeb hosts a
'   WebView2 browser (class WebView2), which reads the page URL from
'   GetUserformURL and its Edge user-data folder from GetUserDataFolder.
'   Because the form is modal, the host application is blocked until the
'   window is closed. frmWeb reads where to place itself (GetWebAnchor),
'   whether to drop its title bar (IsWebBorderless), the caption for
'   its "page did not load" message (GetWebTitle), whether a failed
'   page closes the window (IsWebCloseOnFail) and its size as shares of
'   the host monitor's work area (GetWebWidthShare, GetWebHeightShare)
'   from here as well.
'
'   App links (AppLinks:=True): a link the page follows to an
'   application, such as ms-word:, would otherwise end in Edge's
'   "open this application?" prompt inside the window. With AppLinks,
'   frmWeb cancels it and closes, and ShowWebpageModal passes it to the
'   project's WebView_OnAppLink (see Dependencies) once the browser is
'   released, then unloads the form.
'
'   Requirements and notes:
'   - x64 Office only: the WebView2 modules are 64-bit. On 32-bit Office
'     ShowWebpageModal shows a message and returns.
'   - The Microsoft Edge WebView2 Runtime (Evergreen) must be installed;
'     it ships with current Edge / Windows 11.
'   - WebView2Loader.dll is loaded by Tools_Wv2Loader.EnsureWebView2Loader,
'     which searches in this order: already loaded in
'     the process; the standard DLL search path; LoaderFolder; the newest
'     version folder of the installed Evergreen Runtime (per-machine under
'     Program Files (x86) / Program Files, then per-user under
'     LocalAppData).
'   - The Edge profile is the project's own, as the Wv2 window's:
'     UserDataFolder if given, else %LOCALAPPDATA%\<DataName>\WebView2\Profile
'     with a DataName, else %LOCALAPPDATA%\<project file name>\WebView2\Profile
'     (Tools_Wv2Loader.Wv2DataFolder).
'   - The page can close the window by posting the web message given as
'     CloseMessage (window.chrome.webview.postMessage); without one, no
'     message closes it. window.close() always does.
'
' Usage:
'   ShowWebpageModal "https://example.com"                 ' the project's own profile
'   ShowWebpageModal "https://example.com", "My Page"      ' own caption
'   ShowWebpageModal URL, "My Page", LoaderDir, ProfileDir ' own folders
'   ShowWebpageModal URL, "Tasks", _
'       Anchor:=GetCustomControlLocation("Tasks"), Borderless:=True ' under a ribbon button
'   ShowWebpageModal URL, CloseOnFail:=False     ' a failed page shows Edge's error page
'   ShowWebpageModal URL, AppLinks:=True         ' app links go to WebView_OnAppLink
'   ShowWebpageModal URL, CloseMessage:="my-close"   ' the page posts it to close the window
'   ShowWebpageModal URL, WidthShare:=0.75, HeightShare:=0.75   ' 75% of the host's monitor
'   ShowWebpageModal URL, DataName:="My App" ' profile in %LOCALAPPDATA%\My App\WebView2\Profile
'
' Module Variables:
'   mUserformURL    - URL of the page to show; read by WebView2 via GetUserformURL
'   mUserDataFolder - Edge profile folder; read by WebView2 via GetUserDataFolder
'   mTitle          - caption for frmWeb's messages; read via GetWebTitle
'   mAnchor         - screen rectangles to lay frmWeb out from; read via
'                     GetWebAnchor, released when ShowWebpageModal returns
'   mBorderless     - frmWeb hides its title bar; read via IsWebBorderless
'   mCloseOnFail    - frmWeb closes on a failed first page; read via
'                     IsWebCloseOnFail
'   mAppLinks       - frmWeb hands app links over; read via IsWebAppLinks
'   mCloseMessage   - the web message that closes frmWeb; read via
'                     GetWebCloseMessage
'   mWidthShare, mHeightShare - frmWeb's size as shares of the host
'                     monitor's work area; read via GetWebWidthShare and
'                     GetWebHeightShare
'   MODULE_NAME    - module name constant
'   HOOK_APP_LINK   - name of the project's app-link hook
'   LOG_WARNING     - Tools_Log's llWarning, as a number
'
' Dependencies:
'   - frmWeb: Show (the modal UserForm hosting the browser); AppLink,
'     ReleaseBrowser (1.9 or later)
'   - Indirectly: WebView2 (through frmWeb; calls back GetUserformURL
'     and GetUserDataFolder)
'   - Indirectly: Tools_WebView2_Api (through WebView2)
'   - Indirectly: Tools_WebView2_Helper (through WebView2)
'   - Indirectly: UserFormStyler (through frmWeb)
'   - Indirectly: Tools_MonitorInfo (through frmWeb)
'   - Tools_Wv2Loader: EnsureWebView2Loader; SetWv2DataName, Wv2DataFolder
'     (the profile folder; version 1.1 or later)
'   - Indirectly: Tools_FileFolder (through Tools_Wv2Loader: the project's
'     file name)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, which prints to the Immediate window instead)
'   - Reference: Microsoft Edge WebView2 Runtime (WebView2Loader.dll)
'   - Host: Any (x64 Office)
'   - Project supplies: only when it calls ShowWebpageModal with
'     AppLinks:=True -
'       Public Sub WebView_OnAppLink(ByVal Caller As frmWeb, _
'           ByVal Link As String)
'     (does what the link asks; the window is already closed). Called
'     through Application.Run. Type Caller as the project's own frmWeb,
'     never As Object: from an add-in the hook is also found by other
'     files' windows, and the type turns them away. It handles its own
'     errors. Missing, the link is logged and dropped.
'
' Change Log:
'   v3.0 - 27-01-01
'       * ShowWebpageModal: new optional CloseMessage, the web message that closes the
'         window (frmWeb 1.13); default "" (none), it was always one fixed message. New
'         GetWebCloseMessage.
'       * Title defaults to "" (was a fixed title) and LoaderFolder "" adds no folder of
'         its own (was a fixed one in %LOCALAPPDATA%).
'   v2.0 - 26-11-10
'       * ShowWebpageModal: with no UserDataFolder and no DataName, the Edge profile is
'         the project's own, %LOCALAPPDATA%\<file name>\WebView2\Profile, instead of one
'         fixed folder. A caller that relied on the old default passes it as
'         UserDataFolder. Breaking: recorded in manifest.json.
'   v1.13 - 26-11-10
'       * ShowWebpageModal: new optional DataName - the Edge profile in
'         %LOCALAPPDATA%\<DataName>\WebView2\Profile (Wv2DataFolder), the
'         folder ShowWv2Browser uses with the same name. UserDataFolder wins.
'   v1.12 - 26-11-10
'       * ShowWebpageModal: new optional WidthShare and HeightShare, the
'         window's size as shares of the host monitor's work area (frmWeb
'         1.10). New GetWebWidthShare and GetWebHeightShare. A value below 0
'         or above 1 raises error 5.
'   v1.11 - 26-11-09
'       * ShowWebpageModal: new optional AppLinks (default False). True: an app link the
'         page follows (myapp:, mailto:, ...) closes the window and goes to the
'         project's WebView_OnAppLink instead of Edge's prompt. New IsWebAppLinks, read
'         by frmWeb 1.9.
'       * A frmWeb still loaded from an earlier call is unloaded before
'         Show. Logs through LogIt (Tools_Log, or NO_TOOLS_LOG).
'   v1.10 - 26-10-25
'       * EnsureWebView2Loader and FindRuntimeLoader moved to the new
'         Tools_Wv2Loader (shared with the Wv2 engine); the search is the
'         same. No change for callers.
'       * ShowWebpageModal: new optional CloseOnFail (default True, as
'         before). False: a first page that fails is shown as Edge's error
'         page; frmWeb 1.8 reads it through the new IsWebCloseOnFail.
'   v1.9 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.8 - 26-10-24
'       * Comment only: a commented-out line in ShowWebpageModal removed. No code
'         changed.
'   v1.7 - 26-10-23
'       * ShowWebpageModal: new optional Anchor and Borderless, passed to
'         frmWeb 1.5 through the new GetWebAnchor and IsWebBorderless.
'       * New GetWebTitle: frmWeb captions its "did not load" message.
'   v1.6 - 26-10-22
'       * Docs only: Tools_MonitorInfo and Dictionary no longer listed;
'         frmWeb 1.4 does not use them. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_WebView2_Modal.txt (VBA-Utilities repo)
'=======================================================

Private mUserformURL As String
Private mUserDataFolder As String
Private mTitle As String
Private mAnchor As Object
Private mBorderless As Boolean
Private mCloseOnFail As Boolean
Private mAppLinks As Boolean
Private mCloseMessage As String
Private mWidthShare As Single
Private mHeightShare As Single
Private Const MODULE_NAME As String = "Tools_WebView2_Modal"
' The project's hook for an app link (AppLinks only)
Private Const HOOK_APP_LINK As String = "WebView_OnAppLink"
' Tools_Log's llWarning, as a number - Tools_Log is optional
Private Const LOG_WARNING As Long = 2
'private cosnt PROC_NAME as string ="Tools_ShowWebpageModal"

'=======================================================
' Function: GetWebTitle
' Purpose: Return the title the WebView2 window's messages are captioned with
'
' Description:
'   Called by frmWeb for the message it shows when the page does not load.
'
' Returns:
'   String - the Title last passed to ShowWebpageModal ("" before any call)
'
' Usage:
'   MsgBox Text, vbExclamation, GetWebTitle()   ' inside frmWeb
'=======================================================
Public Function GetWebTitle() As String
    GetWebTitle = mTitle
End Function

'=======================================================
' Function: GetWebAnchor
' Purpose: Return the screen rectangles frmWeb lays itself out from
'
' Description:
'   Called by frmWeb when it reveals itself. Valid only while
'   ShowWebpageModal is showing the form; released when it returns.
'
' Returns:
'   Object - the Anchor passed to ShowWebpageModal (a
'            GetCustomControlLocation Dictionary), or Nothing
'
' Usage:
'   Set Anchor = GetWebAnchor()   ' inside frmWeb
'=======================================================
Public Function GetWebAnchor() As Object
    Set GetWebAnchor = mAnchor
End Function

'=======================================================
' Function: IsWebBorderless
' Purpose: Tell frmWeb whether to hide its title bar and border
'
' Returns:
'   Boolean - the Borderless last passed to ShowWebpageModal
'
' Usage:
'   If IsWebBorderless() Then ...   ' inside frmWeb
'=======================================================
Public Function IsWebBorderless() As Boolean
    IsWebBorderless = mBorderless
End Function

'=======================================================
' Function: IsWebCloseOnFail
' Purpose: Tell frmWeb whether a failed first page closes the window
'
' Returns:
'   Boolean - the CloseOnFail last passed to ShowWebpageModal
'
' Usage:
'   If Not IsWebCloseOnFail() Then RevealForm   ' inside frmWeb
'=======================================================
Public Function IsWebCloseOnFail() As Boolean
    IsWebCloseOnFail = mCloseOnFail
End Function

'=======================================================
' Function: IsWebAppLinks
' Purpose: Tell frmWeb whether to hand app links to the project
'
' Returns:
'   Boolean - the AppLinks last passed to ShowWebpageModal
'
' Usage:
'   If Not IsWebAppLinks() Then Exit Sub   ' inside frmWeb
'=======================================================
Public Function IsWebAppLinks() As Boolean
    IsWebAppLinks = mAppLinks
End Function

'=======================================================
' Function: GetWebCloseMessage
' Purpose: Tell frmWeb which web message from the page closes it
'
' Returns:
'   String - the CloseMessage last passed to ShowWebpageModal; "" = none
'
' Usage:
'   If MessageString = GetWebCloseMessage() Then ...   ' inside frmWeb
'=======================================================
Public Function GetWebCloseMessage() As String
    GetWebCloseMessage = mCloseMessage
End Function

'=======================================================
' Function: GetWebWidthShare
' Purpose: Tell frmWeb its width as a share of the host monitor's work area
'
' Returns:
'   Single - the WidthShare last passed to ShowWebpageModal; 0 keeps the
'            designed width
'
' Usage:
'   If GetWebWidthShare() > 0 Then ...   ' inside frmWeb
'=======================================================
Public Function GetWebWidthShare() As Single
    GetWebWidthShare = mWidthShare
End Function

'=======================================================
' Function: GetWebHeightShare
' Purpose: Tell frmWeb its height as a share of the host monitor's work area
'
' Returns:
'   Single - the HeightShare last passed to ShowWebpageModal; 0 keeps the
'            designed height
'
' Usage:
'   If GetWebHeightShare() > 0 Then ...   ' inside frmWeb
'=======================================================
Public Function GetWebHeightShare() As Single
    GetWebHeightShare = mHeightShare
End Function
'=======================================================
' Function: GetUserformURL
' Purpose: Return the URL the WebView2 window should load
'
' Description:
'   Called by the WebView2 class when the browser is ready. The URL is
'   kept here rather than in the vendored class, so that class differs
'   from upstream only at the call site that reads it.
'
' Returns:
'   String - the URL last passed to ShowWebpageModal ("" before any call)
'
' Usage:
'   Navigate GetUserformURL()   ' inside WebView2
'=======================================================
Public Function GetUserformURL() As String
    GetUserformURL = mUserformURL
End Function

'=======================================================
' Function: GetUserDataFolder
' Purpose: Return the Edge user-data (profile) folder for the WebView2 window
'
' Description:
'   Called by the WebView2 class when it creates the WebView2 environment.
'
' Returns:
'   String - the folder set by the last ShowWebpageModal call ("" before
'            any call)
'
' Usage:
'   userDataPath = GetUserDataFolder()   ' inside WebView2
'=======================================================
Public Function GetUserDataFolder() As String
    GetUserDataFolder = mUserDataFolder
End Function

'=======================================================
' Sub: ShowWebpageModal
' Purpose: Show a web page in the modal WebView2 window (frmWeb)
'
' Description:
'   Stores URL and UserDataFolder for the WebView2 class, and Title,
'   Anchor and Borderless for frmWeb, loads WebView2Loader.dll (see
'   EnsureWebView2Loader), then shows frmWeb vbModal. Shows a message
'   and returns if the loader cannot be found, or if Office is 32-bit.
'   frmWeb stays off-screen until the page has loaded; if it fails to
'   load, frmWeb shows a message and closes without appearing (with
'   CloseOnFail False, a failed page is shown instead).
'
' Parameters:
'   URL            - the page to show. Required.
'   Title          - caption for the error messages. Default "".
'   LoaderFolder   - folder holding a copy of WebView2Loader.dll.
'                    Default "": the places EnsureWebView2Loader
'                    searches by itself.
'   UserDataFolder - Edge profile folder for the browser. Default "" =
'                    the project's own: %LOCALAPPDATA%\<DataName or the
'                    project's file name>\WebView2\Profile (Wv2DataFolder).
'   Anchor         - where to lay the window out: a Dictionary as
'                    GetCustomControlLocation (Tools_RibbonLocate)
'                    returns it. With both "Element" and "Application",
'                    frmWeb sits just below the control and spans the
'                    window; otherwise it is centred on the host window
'                    at its designed size. Default Nothing (centred).
'   Borderless     - True: frmWeb hides its title bar and makes its
'                    back colour transparent (UserFormStyler).
'                    Default False.
'   CloseOnFail    - True: a first page that fails (no network, DNS,
'                    an HTTP error) ends in a message and the window
'                    closes. False: frmWeb comes on-screen with Edge's
'                    error page. A failed browser process, or no page
'                    within frmWeb's 30 s, closes either way.
'                    Default True.
'   AppLinks       - True: an app link the page follows closes the
'                    window and goes to the project's WebView_OnAppLink.
'                    Default False.
'   WidthShare     - the window's width as a share of the work area (the
'                    screen without the taskbar) of the monitor the host
'                    window is on: 0.75 = 75%. The window is centred on
'                    the host window and moved back inside the work area
'                    where it would cross an edge. Not used with an
'                    Anchor. Default 0 (the designed width). Below 0 or
'                    above 1 raises error 5.
'   HeightShare    - the same for the height. Default 0.
'   DataName       - a fixed name for the Edge profile folder:
'                    %LOCALAPPDATA%\<DataName>\WebView2\Profile, the
'                    folder ShowWv2Browser uses with the same DataName
'                    (Tools_Wv2Loader.SetWv2DataName, Wv2DataFolder), so
'                    sign-ins survive a renamed file and a move between
'                    the two windows. Used only when UserDataFolder is "".
'                    Default "" (the project's file name, or a name set
'                    earlier by SetWv2DataName). A name with
'                    \ / : * ? " < > | raises error 5. When no folder can
'                    be made (with or without DataName), a message and
'                    nothing is shown.
'   CloseMessage   - the text the page posts with
'                    window.chrome.webview.postMessage to close the
'                    window. Default "" (no message closes it).
'
' Usage:
'   ShowWebpageModal "https://example.com"     ' profile: %LOCALAPPDATA%\<file name>\WebView2\Profile
'   ShowWebpageModal "https://example.com", "Tasks", "C:\MyApp", "C:\MyApp\Profile"
'   ShowWebpageModal URL, "Tasks", Anchor:=GetCustomControlLocation("Tasks"), Borderless:=True
'   ShowWebpageModal URL, CloseOnFail:=False
'   ShowWebpageModal URL, WidthShare:=0.75, HeightShare:=0.75
'   ShowWebpageModal URL, "My App", DataName:="My App"   ' its own Edge profile
'=======================================================
Public Sub ShowWebpageModal(URL As String, _
    Optional ByVal Title As String = "", _
    Optional ByVal LoaderFolder As String = "", _
    Optional ByVal UserDataFolder As String = "", _
    Optional ByVal Anchor As Object = Nothing, _
    Optional ByVal Borderless As Boolean = False, _
    Optional ByVal CloseOnFail As Boolean = True, _
    Optional ByVal AppLinks As Boolean = False, _
    Optional ByVal WidthShare As Single = 0, _
    Optional ByVal HeightShare As Single = 0, _
    Optional ByVal DataName As String = "", _
    Optional ByVal CloseMessage As String = "")
If WidthShare < 0 Or WidthShare > 1 Or HeightShare < 0 Or HeightShare > 1 Then
    Err.Raise 5, MODULE_NAME & ".ShowWebpageModal", _
        "WidthShare and HeightShare must be between 0 and 1 (got " & WidthShare & ", " & HeightShare & ")"
End If
' The project's own profile, as the Wv2 window's: UserDataFolder wins, then
' DataName, then the project's file name (or a name SetWv2DataName set)
If LenB(UserDataFolder) = 0 Then
    If LenB(DataName) <> 0 Then SetWv2DataName DataName     ' raises error 5 on a bad name
    UserDataFolder = Wv2DataFolder("Profile")
    If LenB(UserDataFolder) = 0 Then
        LogIt LOG_WARNING, "ShowWebpageModal", "No WebView2 data folder (DataName """ & DataName & _
            """): LOCALAPPDATA not set, or the folder could not be made"
        MsgBox "The page could not be opened: no folder for the browser's data could be made " & _
               "under " & Environ$("LOCALAPPDATA") & ".", vbExclamation, Title
        Exit Sub
    End If
End If
mWidthShare = WidthShare
mHeightShare = HeightShare
mUserformURL = URL
mTitle = Title
Set mAnchor = Anchor
mBorderless = Borderless
mCloseOnFail = CloseOnFail
mAppLinks = AppLinks
mCloseMessage = CloseMessage
mUserDataFolder = UserDataFolder
#If Win64 Then
    If Not EnsureWebView2Loader(LoaderFolder) Then
        MsgBox "Could not load WebView2Loader.dll (the Microsoft Edge WebView2 " & _
               "Runtime). Install the Evergreen WebView2 Runtime and try again.", _
               vbExclamation, Title
        Set mAnchor = Nothing
        Exit Sub
    End If
    UnloadLeftoverForm
    ' A modal UserForm blocks all Word interaction until it is closed.
    frmWeb.Show vbModal
    Set mAnchor = Nothing               ' do not hold the caller's Dictionary
    If AppLinks Then HandOffAppLink
#Else
    MsgBox "This window requires 64-bit Office.", vbExclamation, Title
#End If
End Sub

'=======================================================
' Sub: HandOffAppLink
' Purpose: Pass the app link that closed frmWeb to the project's hook
'
' Description:
'   frmWeb hides itself, still loaded, when the page follows an app link
'   (AppLinks only). This releases its browser, calls the project's
'   WebView_OnAppLink with the form and the link, then unloads the form.
'   The form is found in VBA.UserForms, never by its name: naming an
'   unloaded frmWeb would load a fresh one. A missing hook, or another
'   project's (typed for its own frmWeb), is logged as a warning and the
'   link is dropped.
'
' Usage:
'   If AppLinks Then HandOffAppLink   ' in ShowWebpageModal, after Show
'=======================================================
Private Sub HandOffAppLink()
    Const PROC_NAME As String = "HandOffAppLink"
    Dim Frm As Object
    Dim Link As String
    Dim ErrText As String

    Set Frm = LoadedWebForm()
    If Frm Is Nothing Then Exit Sub         ' closed the ordinary way
    Link = Frm.AppLink
    Frm.ReleaseBrowser

    If Len(Link) > 0 Then
        On Error Resume Next
        Application.Run HOOK_APP_LINK, Frm, Link
        If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
        On Error GoTo 0
        If Len(ErrText) > 0 Then
            LogIt LOG_WARNING, PROC_NAME, HOOK_APP_LINK & " failed or is missing - " & ErrText & _
                " (expected: Public Sub " & HOOK_APP_LINK & _
                "(ByVal Caller As frmWeb, ByVal Link As String)); dropped " & Link
        End If
    End If

    On Error Resume Next
    Unload Frm
End Sub

'=======================================================
' Sub: UnloadLeftoverForm
' Purpose: Unload a frmWeb still loaded from an earlier call
'
' Description:
'   A hook that opens the web window again runs while the form that
'   handed it the link is still loaded (hidden, browser released). Show
'   would reuse that instance, whose browser is gone, so it is unloaded
'   first.
'
' Usage:
'   UnloadLeftoverForm   ' in ShowWebpageModal, before Show
'=======================================================
Private Sub UnloadLeftoverForm()
    Dim Frm As Object
    Set Frm = LoadedWebForm()
    If Frm Is Nothing Then Exit Sub
    On Error Resume Next
    Frm.ReleaseBrowser
    Unload Frm
End Sub

'=======================================================
' Function: LoadedWebForm
' Purpose: The loaded frmWeb instance, without loading one
'
' Returns:
'   Object - the frmWeb in VBA.UserForms, or Nothing when none is loaded
'
' Usage:
'   Set Frm = LoadedWebForm()
'=======================================================
Private Function LoadedWebForm() As Object
    Dim i As Long
    For i = VBA.UserForms.Count - 1 To 0 Step -1
        If TypeName(VBA.UserForms(i)) = "frmWeb" Then
            Set LoadedWebForm = VBA.UserForms(i)
            Exit Function
        End If
    Next i
End Function

'=======================================================
' Sub: LogIt
' Purpose: Write one entry to the project's log
'
' Parameters:
'   Level    - LogLevel number (LOG_WARNING)
'   ProcName - the procedure writing it
'   Text     - the entry
'
' Usage:
'   LogIt LOG_WARNING, PROC_NAME, "..."
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " WARNING " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
