Attribute VB_Name = "Tools_GoToLink"
Option Explicit

'=======================================================
' Module: Tools_GoToLink
' Library: VBA-Utilities
' Purpose: Open a URL, file or folder in its default application
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.14
' Platforms: Windows (ShellExecuteW, WScript.Shell, Shell.Application)
'
' Description:
'   GoToLocation opens whatever Windows can open - a web URL, a local
'   or UNC file path, a folder, or any registered protocol (mailto: and
'   so on) - in the default application, and returns True when it did.
'   A local or UNC path ("C:\...", "\\server\...") is checked first
'   (GetFileAttributesW): when Windows says it does not exist, no way of
'   opening is tried and the call fails at once. When the check itself
'   cannot tell (access denied, API blocked), the ways are tried anyway.
'   Different security setups block different ways of opening, so it
'   has four, tried in this order:
'     1. ShellExecuteW (shell32 API) - says why it failed
'        (GetShellExecuteError). Office patches shell32's ShellExecuteW
'        and ShellExecuteExW in every Office process to jump into its own
'        mso30win32client.dll. In Office 16.0.20326.20232 that handler
'        passed the call on in Excel but returned 0, with no error set,
'        in Word, so Word fell through to the next way (measured
'        26-10-23; also in "winword /a", so not an add-in). In
'        16.0.20326.20318 it opens in Word too (measured 26-11-20, under
'        automation). Either way the next way takes over when it fails
'     2. WScript.Shell.Run (late bound)
'     3. FollowHyperlink on the active document (Word) or workbook
'        (Excel), late bound; skipped in other hosts. When the user
'        answers No to Office's security notice, no further way is tried:
'        the call fails with "opening was declined"
'     4. Shell.Application.ShellExecute (late bound) - reports no
'        failure, so reaching it counts as opened (True) but is logged as
'        not confirmed, and LastOpenConfirmed is False
'   The way that opened a link is remembered (mWorkingWay) and tried
'   first on the next call; if it fails, the others are tried in order
'   and whichever works is remembered instead. Shell.Application is
'   never remembered. LastOpenConfirmed tells a caller that needs to
'   know whether the last call's True was confirmed.
'   Each way that fails is logged as a warning. When none opens the
'   link it is logged as an error, the user is shown a message box
'   (unless ShowError is False) and the result is False.
'   For a URL "opened" means the browser was given the address: a page
'   that does not exist shows in the browser. For an unregistered
'   protocol ShellExecuteW succeeds and Windows asks the user to pick an
'   app (measured 26-10-22).
'   GoToEmail checks an e-mail address and opens a new message to it
'   in the default e-mail client (mailto: through GoToLocation).
'
' Usage:
'   GoToLocation "https://www.example.com"      ' web page
'   GoToLocation "C:\Documents\report.pdf"      ' local file
'   GoToLocation "\\server\share\document.docx" ' UNC path
'   GoToLocation "mailto:user@example.com"      ' e-mail client
'   If Not GoToLocation(Path, False) Then ...   ' no box; caller reports
'   If GoToLocation(Path) And Not LastOpenConfirmed Then ... ' handed over, not confirmed
'   GoToEmail "user@example.com"                ' same, address checked first
'
' Module Variables:
'   mWorkingWay     - the way (WAY_*) that last opened a link; tried first
'   mLastConfirmed  - whether the last GoToLocation call confirmed it
'                     opened the link (read through LastOpenConfirmed)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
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
'   v2.14 - 26-11-21
'       * A No to Office's prompt now stops GoToLocation in Word too: Word
'         raises 4198 there, not E_ABORT, which 2.13 took for a failure
'         and went on to open the link through Shell.Application.
'   v2.13 - 26-11-20
'       * The last way of opening calls Shell.Application.ShellExecute
'         instead of .Open, which opens folders only and opened no file.
'       * New LastOpenConfirmed: False after a call whose True came from
'         Shell.Application (handed over, not confirmed) or that failed.
'       * A network path that cannot be reached (errors 53, 67) reports
'         "not found, or the network path cannot be reached".
'       * A No to Office's security notice (FollowHyperlink) stops
'         GoToLocation: False, "opening was declined", no other way tried.
'         It used to go on and open the link through Shell.Application.
'       * Docs: ShellExecuteW opens in Word from Office 16.0.20326.20318.
'   v2.12 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.11 - 26-10-23
'       * A missing network server is found even when Windows first answers
'         error 64: the existence check asks once more. It used to try every
'         way, show Office's security notice and return True.
'   v2.10 - 26-10-23
'       * Docs only: why ShellExecuteW returns 0 in Word - Office's own
'         hook in mso30win32client.dll; FollowHyperlink's security notice
'         for a local path. No code changed.
'   v2.9 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.8 - 26-10-22
'       * GoToLocation and GoToEmail are Functions returning True when the
'         link opened; GoToLocation takes Optional ShowError (default True).
'       * Ways of opening: ShellExecuteW (new, first), WScript.Shell,
'         FollowHyperlink, Shell.Application, each a private Try* helper
'         that logs its own failure; the working way is remembered.
'       * Fixed: a failing WScript.Shell.Run skipped every fallback, and a
'         failing Shell.Application raised the error to the caller.
'       * A local or UNC path that does not exist fails at once, before
'         any way is tried (GetFileAttributesW).
'       * ShellExecuteA declaration replaced by ShellExecuteW.
'   v2.7 - 26-10-21
'       * Compiles in Excel: the FollowHyperlink fallback is late bound
'         (Word's ActiveDocument, Excel's ActiveWorkbook) instead of a bare
'         ActiveDocument ("Variable not defined" outside Word).
'   v2.6 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v2.5 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   Full wording and older entries: ChangeLogs/Tools_GoToLink.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' WINDOWS API DECLARATIONS
'=======================================================

' Opens a file, folder or URL with its default verb; > 32 means success
#If VBA7 Then
Private Declare PtrSafe Function ShellExecuteW Lib "shell32.dll" ( _
    ByVal hwnd As LongPtr, ByVal lpOperation As LongPtr, ByVal lpFile As LongPtr, _
    ByVal lpParameters As LongPtr, ByVal lpDirectory As LongPtr, _
    ByVal nShowCmd As Long) As LongPtr
#Else
Private Declare Function ShellExecuteW Lib "shell32.dll" ( _
    ByVal hwnd As Long, ByVal lpOperation As Long, ByVal lpFile As Long, _
    ByVal lpParameters As Long, ByVal lpDirectory As Long, _
    ByVal nShowCmd As Long) As Long
#End If

' A file's or folder's attributes; INVALID_FILE_ATTRIBUTES when it cannot be read
#If VBA7 Then
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr) As Long
#Else
Private Declare Function GetFileAttributesW Lib "kernel32" ( _
    ByVal lpFileName As Long) As Long
#End If

Private Const MODULE_NAME As String = "Tools_GoToLink"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' ShellExecute return code constants
Private Const SE_ERR_FNF As Long = 2                ' File not found
Private Const SE_ERR_PATH As Long = 3               ' Path not found
Private Const SE_ERR_ACCESSDENIED As Long = 5       ' Access denied
Private Const SE_ERR_OOM As Long = 8                ' Out of memory
Private Const SE_ERR_DLLNOTFOUND As Long = 32       ' DLL not found
Private Const SE_ERR_SHARE As Long = 26             ' Sharing violation
Private Const SE_ERR_ASSOCINCOMPLETE As Long = 27   ' Association incomplete
Private Const SE_ERR_DDETIMEOUT As Long = 28        ' DDE timeout
Private Const SE_ERR_DDEFAIL As Long = 29           ' DDE failed
Private Const SE_ERR_DDEBUSY As Long = 30           ' DDE busy
Private Const SE_ERR_NOASSOC As Long = 31           ' No association
Private Const SUCCESS_THRESHOLD As Long = 32        ' Values > 32 indicate success
Private Const SW_SHOWNORMAL As Long = 1

' GetFileAttributesW failure, and the GetLastError codes that mean "not there"
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const ERROR_FILE_NOT_FOUND As Long = 2
Private Const ERROR_PATH_NOT_FOUND As Long = 3
Private Const ERROR_BAD_NETPATH As Long = 53        ' no such server
Private Const ERROR_BAD_NET_NAME As Long = 67       ' no such share
Private Const ERROR_NETNAME_DELETED As Long = 64    ' first lookup of an unknown server, sometimes

' Ways of opening, in the order GoToLocation tries them
Private Const WAY_NONE As Long = 0
Private Const WAY_SHELLEXECUTE As Long = 1
Private Const WAY_WSCRIPT As Long = 2
Private Const WAY_FOLLOWHYPERLINK As Long = 3
Private Const WAY_SHELLAPP As Long = 4
Private Const WAY_COUNT As Long = 4

' What one way of opening reports
Private Const TRY_FAILED As Long = 0        ' did not open; try the next way
Private Const TRY_OPENED As Long = 1        ' opened
Private Const TRY_UNCONFIRMED As Long = 2   ' handed over, cannot tell (Shell.Application)
Private Const TRY_DECLINED As Long = 3      ' the user said No to Office's notice; try no other way

' What FollowHyperlink raises when the user answers No to Office's prompt.
' Excel: E_ABORT, "The hyperlink cannot be followed to the destination."
' (field test, 26-11-20). Word: 4198, "Command failed" (field test,
' 26-11-21) - which Word also raises for an unregistered protocol, so it
' counts as a No only for a local or UNC path.
Private Const E_ABORT As Long = &H80004004
Private Const WD_ERR_COMMAND_FAILED As Long = 4198

Private mWorkingWay As Long
Private mLastConfirmed As Boolean

'=======================================================
' PUBLIC PROCEDURES
'=======================================================

'=======================================================
' Function: GoToLocation
' Purpose: Open a file, folder, URL or protocol link in its default application
'
' Description:
'   Can handle local paths (C:\folder\file.ext), UNC paths
'   (\\server\share\file.ext), http/https URLs and any other protocol
'   Windows recognises. A local or UNC path that Windows says does not
'   exist, or whose server cannot be reached (PathMissing), fails at
'   once. Otherwise tries the remembered way first (mWorkingWay), then
'   the others in order: ShellExecuteW, WScript.Shell, FollowHyperlink,
'   Shell.Application (see the banner). An empty path is logged as a
'   warning and returns False. When nothing opens the link it is logged
'   as an error and, unless ShowError is False, the user is shown a
'   message box. When the user answers No to Office's security notice
'   (FollowHyperlink) no other way is tried, and the call fails the same
'   way with "opening was declined". Every call sets LastOpenConfirmed: True only when a way
'   confirmed it opened the link.
'
' Parameters:
'   LinkPath  - file path, folder, URL or protocol link. Required.
'   ShowError - True (default): show a message box when nothing opens
'               the link. False: no box; the caller reads the result.
'
' Returns:
'   Boolean - True when the link was opened (or handed to
'             Shell.Application, which cannot confirm it - then
'             LastOpenConfirmed is False); False otherwise
'
' Usage:
'   GoToLocation "C:\Documents\report.pdf"
'   If Not GoToLocation("https://example.com", False) Then MsgBox "..."
'=======================================================
Function GoToLocation(ByVal LinkPath As String, Optional ByVal ShowError As Boolean = True) As Boolean
    Const PROC_NAME As String = "GoToLocation"
    Dim Way As Long
    Dim Remembered As Long
    Dim Result As Long
    Dim Reason As String

    mLastConfirmed = False
    If Len(LinkPath) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty link Path provided"
        Exit Function
    End If

    LogIt LOG_INFO, PROC_NAME, "Opening location: " & LinkPath

    If PathMissing(LinkPath, Reason) Then
        ' No way can open it; Result stays TRY_FAILED, Reason says why
    Else
        ' The way that worked last time first, then the rest in order
        Remembered = mWorkingWay
        If Remembered <> WAY_NONE Then
            Result = TryWay(Remembered, LinkPath, Reason)
            Way = Remembered
        End If
        If Result = TRY_FAILED Then
            For Way = 1 To WAY_COUNT
                If Way <> Remembered Then
                    Result = TryWay(Way, LinkPath, Reason)
                    If Result <> TRY_FAILED Then Exit For
                End If
            Next Way
        End If
    End If

    Select Case Result
    Case TRY_OPENED
        mWorkingWay = Way
        mLastConfirmed = True
        GoToLocation = True
    Case TRY_UNCONFIRMED
        GoToLocation = True      ' never remembered: next call tries the others again
    Case TRY_DECLINED
        ' The user refused it: no other way was tried, nothing is remembered
        LogIt LOG_WARNING, PROC_NAME, "Declined by the user: " & LinkPath
        If ShowError Then
            MsgBox "Failed to open:" & vbCrLf & LinkPath & vbCrLf & vbCrLf & _
                   "Error details: " & Reason, vbCritical, "Execution Blocked"
        End If
    Case Else
        LogIt LOG_ERROR, PROC_NAME, "Could not open " & LinkPath & " - " & Reason
        If ShowError Then
            MsgBox "Failed to open:" & vbCrLf & LinkPath & vbCrLf & vbCrLf & _
                   "Error details: " & Reason, vbCritical, "Execution Blocked"
        End If
    End Select
End Function

'=======================================================
' Function: GoToEmail
' Purpose: Open the default e-mail client with a new message to an address
'
' Description:
'   Checks the address with a basic pattern ("*@*.*": an @ and a dot
'   after it), then opens "mailto:<address>" through GoToLocation. An
'   empty address is logged as a warning and returns False; an address
'   that fails the pattern is logged, the user is shown a message box
'   and it returns False. Any other error is shown in a message box and
'   logged.
'
' Parameters:
'   EmailAddress - recipient e-mail address. Required.
'
' Returns:
'   Boolean - GoToLocation's result; False for an empty or invalid address
'
' Usage:
'   GoToEmail "user@example.com"
'=======================================================
Function GoToEmail(ByVal EmailAddress As String) As Boolean
    Const PROC_NAME As String = "GoToEmail"

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(EmailAddress) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty email address provided"
        Exit Function
    End If

    ' Validate email format (basic check)
    If Not (EmailAddress Like "*@*.*") Then
        LogIt LOG_WARNING, PROC_NAME, "Invalid email format: " & EmailAddress

        MsgBox "Invalid email address format:" & vbNewLine & vbNewLine & _
            EmailAddress & vbNewLine & vbNewLine & _
            "Email addresses must contain @ and a domain.", _
            vbExclamation, "Invalid Email Address"
        Exit Function
    End If

    LogIt LOG_INFO, PROC_NAME, "Opening email client for: " & EmailAddress

    ' Open email client with mailto: protocol
    GoToEmail = GoToLocation("mailto:" & EmailAddress)
    Exit Function

ErrorHandler:
    ' MsgBox before LogIt: LogIt's On Error clears Err, and the message
    ' box shows Err.Description
    MsgBox "An error occurred while opening the email client:" & vbNewLine & vbNewLine & _
        "Error: " & Err.Description, _
        vbCritical, "Error Opening Email"

    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Property: LastOpenConfirmed
' Purpose: Whether the last GoToLocation (or GoToEmail) call confirmed it
'          opened the link
'
' Description:
'   True only when one of the first three ways (ShellExecuteW,
'   WScript.Shell, FollowHyperlink) reported that it opened the link.
'   False when the call failed, and when its True came from
'   Shell.Application, which reports no failure: the link was handed
'   over, but whether anything opened is not known. False before any
'   call.
'
' Returns:
'   Boolean - True when the last call's success was confirmed
'
' Usage:
'   If GoToLocation(Path) And Not LastOpenConfirmed Then LogIt ...
'=======================================================
Public Property Get LastOpenConfirmed() As Boolean
    LastOpenConfirmed = mLastConfirmed
End Property

'=======================================================
' PRIVATE HELPER FUNCTIONS
'=======================================================

'=======================================================
' Function: IsLocalPath
' Purpose: Whether a link is a local or UNC path
'
' Parameters:
'   LinkPath - the link. Required.
'
' Returns:
'   Boolean - True when it starts with a drive ("C:\", "C:/") or "\\"
'
' Usage:
'   If Not IsLocalPath(LinkPath) Then Exit Function
'=======================================================
Private Function IsLocalPath(ByVal LinkPath As String) As Boolean
    IsLocalPath = (LinkPath Like "[A-Za-z]:[\/]*" Or Left$(LinkPath, 2) = "\\")
End Function

'=======================================================
' Function: PathMissing
' Purpose: Whether a local or UNC path is known not to exist
'
' Description:
'   Only for a path that starts with a drive ("C:\", "C:/") or "\\";
'   anything else (URLs, mailto: and other protocols) gives False.
'   Asks GetFileAttributesW (Unicode-safe, files and folders alike) and
'   counts the path missing only when Windows says so: file or path not
'   found (2, 3), or no such server or share (53, 67). Errors 53 and 67
'   also come from a real server that cannot be reached: with the
'   cable pulled or the adapter disabled, the first check took 7-26 s
'   and answered 53, then 53 at once (field test, Excel, 26-11-20), so
'   their Reason says both. Error 64 ("network name no longer
'   available") is asked again once: the first lookup of a server that
'   does not exist gave 64 in 2 of 4 tries (after ~2.3 s), and asking
'   again gave 53 at once every time (measured 26-10-23). Any other
'   failure (access denied, the API call blocked) gives False, so the
'   ways of opening are still tried.
'
' Parameters:
'   LinkPath - the link GoToLocation was given. Required.
'   Reason   - set to why the path counts as missing, when it does.
'              Required (ByRef).
'
' Returns:
'   Boolean - True when the path is local or UNC and does not exist, or
'             its server or share cannot be reached
'
' Usage:
'   If PathMissing(LinkPath, Reason) Then ...
'=======================================================
Private Function PathMissing(ByVal LinkPath As String, ByRef Reason As String) As Boolean
    Const PROC_NAME As String = "PathMissing"
    Dim LastError As Long

    If Not IsLocalPath(LinkPath) Then Exit Function

    On Error GoTo CannotTell
    If GetFileAttributesW(StrPtr(LinkPath)) <> INVALID_FILE_ATTRIBUTES Then Exit Function
    LastError = Err.LastDllError
    If LastError = ERROR_NETNAME_DELETED Then
        ' The first lookup of a server that does not exist sometimes answers
        ' 64; asked again at once it answers 53 (measured 26-10-23)
        LogIt LOG_INFO, PROC_NAME, "Error 64 (network name not available), asking again: " & LinkPath
        If GetFileAttributesW(StrPtr(LinkPath)) <> INVALID_FILE_ATTRIBUTES Then Exit Function
        LastError = Err.LastDllError
    End If
    Select Case LastError
    Case ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND
        Reason = "no such file or folder"
        PathMissing = True
    Case ERROR_BAD_NETPATH, ERROR_BAD_NET_NAME
        Reason = "not found, or the network path cannot be reached"
        PathMissing = True
    End Select
    Exit Function

CannotTell:
    ' The check could not run (API call blocked): let the ways try
    LogIt LOG_WARNING, PROC_NAME, "Existence check skipped - error " & Err.Number & _
        ": " & Err.Description
End Function

'=======================================================
' Function: TryWay
' Purpose: Open a link one given way
'
' Parameters:
'   Way      - WAY_SHELLEXECUTE, WAY_WSCRIPT, WAY_FOLLOWHYPERLINK or
'              WAY_SHELLAPP. Required.
'   LinkPath - the link to open. Required.
'   Reason   - set to why it failed, when it fails. Required (ByRef).
'
' Returns:
'   Long - TRY_OPENED, TRY_FAILED, TRY_UNCONFIRMED or TRY_DECLINED
'
' Usage:
'   Result = TryWay(WAY_WSCRIPT, LinkPath, Reason)
'=======================================================
Private Function TryWay(ByVal Way As Long, ByVal LinkPath As String, ByRef Reason As String) As Long
    Select Case Way
    Case WAY_SHELLEXECUTE: TryWay = TryShellExecute(LinkPath, Reason)
    Case WAY_WSCRIPT: TryWay = TryWScriptShell(LinkPath, Reason)
    Case WAY_FOLLOWHYPERLINK: TryWay = TryFollowHyperlink(LinkPath, Reason)
    Case WAY_SHELLAPP: TryWay = TryShellApplication(LinkPath, Reason)
    Case Else: TryWay = TRY_FAILED
    End Select
End Function

'=======================================================
' Function: TryShellExecute
' Purpose: Open a link with shell32's ShellExecuteW (default verb)
'
' Description:
'   A return code above 32 is success; any other code, or the call itself
'   failing (an API call blocked by policy), gives TRY_FAILED. A failure
'   is logged as a warning with GetShellExecuteError's text. For a URL or
'   an unregistered protocol it returns success. In Word, Office build
'   16.0.20326.20232 returned 0 for every path, because Office's hook in
'   mso30win32client.dll refused it there; build 16.0.20326.20318 opens
'   (see the banner; measured 26-10-23 and 26-11-20).
'
' Parameters:
'   LinkPath - the link to open. Required.
'   Reason   - set to why it failed, when it fails. Required (ByRef).
'
' Returns:
'   Long - TRY_OPENED or TRY_FAILED
'
' Usage:
'   Result = TryShellExecute(LinkPath, Reason)
'=======================================================
Private Function TryShellExecute(ByVal LinkPath As String, ByRef Reason As String) As Long
    Const PROC_NAME As String = "TryShellExecute"
#If VBA7 Then
    Dim Code As LongPtr
#Else
    Dim Code As Long
#End If

    On Error GoTo ErrorHandler
    Code = ShellExecuteW(0, 0, StrPtr(LinkPath), 0, 0, SW_SHOWNORMAL)
    If Code > SUCCESS_THRESHOLD Then
        TryShellExecute = TRY_OPENED
        Exit Function
    End If

    Reason = "ShellExecute: " & GetShellExecuteError(CLng(Code))
    LogIt LOG_WARNING, PROC_NAME, Reason & " - " & LinkPath
    TryShellExecute = TRY_FAILED
    Exit Function

ErrorHandler:
    Reason = "ShellExecute: error " & Err.Number & ": " & Err.Description
    LogIt LOG_WARNING, PROC_NAME, Reason
    TryShellExecute = TRY_FAILED
End Function

'=======================================================
' Function: TryWScriptShell
' Purpose: Open a link with WScript.Shell.Run (late bound)
'
' Description:
'   Fails when WScript.Shell cannot be created (Windows Script Host
'   disabled) or Run raises (no such file, for example). A failure is
'   logged as a warning.
'
' Parameters:
'   LinkPath - the link to open. Required.
'   Reason   - set to why it failed, when it fails. Required (ByRef).
'
' Returns:
'   Long - TRY_OPENED or TRY_FAILED
'
' Usage:
'   Result = TryWScriptShell(LinkPath, Reason)
'=======================================================
Private Function TryWScriptShell(ByVal LinkPath As String, ByRef Reason As String) As Long
    Const PROC_NAME As String = "TryWScriptShell"
    Dim WshShell As Object

    On Error GoTo ErrorHandler
    Set WshShell = CreateObject("WScript.Shell")
    WshShell.Run Chr$(34) & LinkPath & Chr$(34)
    TryWScriptShell = TRY_OPENED
    Exit Function

ErrorHandler:
    Reason = "WScript.Shell: error " & Err.Number & ": " & Err.Description
    LogIt LOG_WARNING, PROC_NAME, Reason
    TryWScriptShell = TRY_FAILED
End Function

'=======================================================
' Function: TryFollowHyperlink
' Purpose: Open a link with Office's FollowHyperlink (Word or Excel)
'
' Description:
'   Late bound through an Object, so the module compiles in every host:
'   Word's ActiveDocument and Excel's ActiveWorkbook both have
'   FollowHyperlink. Other hosts, Mac, or no open document fail without
'   trying. For a local path Office may first ask the user to confirm it:
'   in Word and in Excel (new, unsaved file) a local .txt brought up
'   "Microsoft Office has identified a potential security concern. This
'   location may be unsafe." [Yes] [No], and Yes opened it; a URL opened
'   with no notice (field test, 26-10-23). From a saved workbook the
'   same .txt opened with no notice (field test, Excel, 26-11-20).
'   Answered No, nothing opened and the call raised:
'     Excel - E_ABORT (-2147467260, "The hyperlink cannot be followed to
'             the destination.") (field test, 26-11-20). Excel raises it
'             too when the user cancels its other prompt, "Some files can
'             contain viruses ... Would you like to open this file?",
'             shown for a file with no program (measured 26-11-21).
'     Word  - 4198, "Command failed" (field test, 26-11-21). Word also
'             raises 4198 for an unregistered protocol (measured
'             26-10-22), so 4198 counts as a No only for a local or UNC
'             path; for an existing file with no program Word raised
'             nothing (measured 26-11-21).
'   Either gives TRY_DECLINED, so GoToLocation does not open the link
'   another way. A missing file raises -2147221014 instead. In Office
'   started hidden by automation the notice is never seen and the call
'   waits. A failure is logged as a warning.
'
' Parameters:
'   LinkPath - the link to open. Required.
'   Reason   - set to why it failed or was declined. Required (ByRef).
'
' Returns:
'   Long - TRY_OPENED, TRY_DECLINED or TRY_FAILED
'
' Usage:
'   Result = TryFollowHyperlink(LinkPath, Reason)
'=======================================================
Private Function TryFollowHyperlink(ByVal LinkPath As String, ByRef Reason As String) As Long
    Const PROC_NAME As String = "TryFollowHyperlink"
    Dim App As Object

    On Error GoTo ErrorHandler
#If Mac Then
    Reason = "FollowHyperlink: not used on Mac"
#Else
    Set App = Application
    Select Case App.Name
    Case "Microsoft Word"
        App.ActiveDocument.FollowHyperlink Address:=LinkPath, NewWindow:=True
        TryFollowHyperlink = TRY_OPENED
        Exit Function
    Case "Microsoft Excel"
        App.ActiveWorkbook.FollowHyperlink Address:=LinkPath, NewWindow:=True
        TryFollowHyperlink = TRY_OPENED
        Exit Function
    Case Else
        Reason = "FollowHyperlink: not available in " & App.Name
    End Select
#End If
    LogIt LOG_WARNING, PROC_NAME, Reason
    TryFollowHyperlink = TRY_FAILED
    Exit Function

ErrorHandler:
    If Err.Number = E_ABORT Or (Err.Number = WD_ERR_COMMAND_FAILED And IsLocalPath(LinkPath)) Then
        Reason = "opening was declined (Office's prompt answered No)"
        LogIt LOG_INFO, PROC_NAME, "FollowHyperlink: " & Reason
        TryFollowHyperlink = TRY_DECLINED
        Exit Function
    End If
    Reason = "FollowHyperlink: error " & Err.Number & ": " & Err.Description
    LogIt LOG_WARNING, PROC_NAME, Reason
    TryFollowHyperlink = TRY_FAILED
End Function

'=======================================================
' Function: TryShellApplication
' Purpose: Hand a link to Shell.Application.ShellExecute (late bound) -
'          last resort
'
' Description:
'   Shell.ShellExecute "Performs a specified operation on a specified
'   file" (Microsoft Learn); with no operation given it uses the default
'   verb. It opened a .txt and a folder from Excel and a .txt from Word
'   (both under automation, 26-10-22 and 26-10-23), and for a missing
'   path Windows showed its own error box. It raises nothing either way,
'   so a call that does not raise gives TRY_UNCONFIRMED and is logged as
'   a warning. It fails only when Shell.Application cannot be created or
'   the call raises. Not Shell.Open: that "Opens the specified folder"
'   (Microsoft Learn) and opened no file, from Excel started by hand or
'   by automation (field test 26-11-20, measured 26-10-22).
'
' Parameters:
'   LinkPath - the link to open. Required.
'   Reason   - set to why it failed, when it fails. Required (ByRef).
'
' Returns:
'   Long - TRY_UNCONFIRMED or TRY_FAILED
'
' Usage:
'   Result = TryShellApplication(LinkPath, Reason)
'=======================================================
Private Function TryShellApplication(ByVal LinkPath As String, ByRef Reason As String) As Long
    Const PROC_NAME As String = "TryShellApplication"
    Dim AppShell As Object

    On Error GoTo ErrorHandler
    Set AppShell = CreateObject("Shell.Application")
    AppShell.ShellExecute LinkPath
    LogIt LOG_WARNING, PROC_NAME, "Handed to Shell.Application.ShellExecute, not confirmed " & _
        "(it reports no failure): " & LinkPath
    TryShellApplication = TRY_UNCONFIRMED
    Exit Function

ErrorHandler:
    Reason = "Shell.Application: error " & Err.Number & ": " & Err.Description
    LogIt LOG_WARNING, PROC_NAME, Reason
    TryShellApplication = TRY_FAILED
End Function

'=======================================================
' Function: GetShellExecuteError
' Purpose: Get a user-friendly message for a ShellExecute return code
'
' Description:
'   Translates ShellExecute error codes (SE_ERR_* constants, values
'   of 32 and below) into readable text for display to users.
'
' Parameters:
'   ErrorCode - ShellExecute return code. Required.
'
' Returns:
'   String - the message, or "Unknown error (code n)"
'
' Usage:
'   Reason = GetShellExecuteError(CLng(Code))
'=======================================================
Private Function GetShellExecuteError(ByVal ErrorCode As Long) As String
    Select Case ErrorCode
        Case SE_ERR_FNF
            GetShellExecuteError = "File not found"
        Case SE_ERR_PATH
            GetShellExecuteError = "Path not found"
        Case SE_ERR_ACCESSDENIED
            GetShellExecuteError = "Access denied"
        Case SE_ERR_OOM
            GetShellExecuteError = "Out of memory"
        Case SE_ERR_DLLNOTFOUND
            GetShellExecuteError = "Required DLL not found"
        Case SE_ERR_SHARE
            GetShellExecuteError = "Sharing violation"
        Case SE_ERR_ASSOCINCOMPLETE
            GetShellExecuteError = "File association incomplete"
        Case SE_ERR_DDETIMEOUT
            GetShellExecuteError = "DDE timeout"
        Case SE_ERR_DDEFAIL
            GetShellExecuteError = "DDE operation failed"
        Case SE_ERR_DDEBUSY
            GetShellExecuteError = "DDE operation busy"
        Case SE_ERR_NOASSOC
            GetShellExecuteError = "No application associated with this file type"
        Case Else
            GetShellExecuteError = "Unknown error (code " & ErrorCode & ")"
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
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
'=======================================================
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

'=======================================================
' END OF MODULE
'=======================================================
