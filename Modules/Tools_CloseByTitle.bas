Attribute VB_Name = "Tools_CloseByTitle"
Option Explicit

'=======================================================
' Module: Tools_CloseByTitle
' Library: VBA-Utilities
' Purpose: Close other programs' windows by a text in their title
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows (user32, kernel32; 32- and 64-bit Office, 64-bit tested)
'
' Description:
'   CloseWindowsByTitle closes the windows whose title contains a given
'   text, as a click on their X would: a program may still ask to save,
'   and then its window stays open. A typical use is closing the PDF
'   viewer that holds a file about to be written again.
'   ListWindowsByTitle returns the titles the same text would match and
'   closes nothing: try a text with it first.
'
'   Both look at the main windows of every program, whatever the text
'   was meant for, so use a text only the right window has, such as a
'   whole file name. Upper and lower case count as the same. Hidden
'   windows and those of the Office program running the code are left
'   out unless asked for.
'
'   In a program with tabs, the title shows only the tab in front: a
'   file in a tab behind is not found, and closing the window closes
'   all its tabs.
'
' Usage:
'   Dim StillOpen As Long
'   CloseWindowsByTitle "Invoice 1042.pdf", WaitSeconds:=5, StillOpen:=StillOpen
'   If StillOpen > 0 Then MsgBox "Please close Invoice 1042.pdf first."
'
'   Dim Title As Variant
'   For Each Title In ListWindowsByTitle("Invoice")
'       Debug.Print Title
'   Next Title
'
' Module Variables:
'   mHandles - the window handles EnumWindows hands to CollectWindow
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
'   v2.1 - 27-01-02
'       * Description: what happens in a program with tabs. No code changed.
'   v2.0 - 27-01-02
'       * Promoted from Pending. CloseFilesContaining is now
'         CloseWindowsByTitle, a Function returning how many windows it
'         asked to close; WaitSeconds and StillOpen are new.
'       * ListWindowsByTitle: the titles a text matches, closing nothing.
'       * A text under 4 characters is refused (an empty one matched every
'         window with a title).
'       * Hidden windows and the running Office program's own are left out
'         unless asked for; upper and lower case no longer matter.
'       * Finds the windows first, then closes them (one that closed at
'         once ended the search, and the rest stayed open).
'       * Titles are read as Unicode; handles are LongPtr.
'       * Closes as the X does (SC_CLOSE, was WM_CLOSE).
'       * Removed test, which closed one project's windows.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was CloseFilesContaining); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_CloseByTitle.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' DECLARES
'=======================================================
#If VBA7 Then
Private Declare PtrSafe Function EnumWindows Lib "user32" (ByVal lpEnumFunc As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetWindowTextLengthW Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetWindowTextW Lib "user32" (ByVal hwnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
Private Declare Function EnumWindows Lib "user32" (ByVal lpEnumFunc As Long, ByVal lParam As Long) As Long
Private Declare Function GetWindowTextLengthW Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetWindowTextW Lib "user32" (ByVal hwnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function IsWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function PostMessageW Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

'=======================================================
' CONSTANTS
'=======================================================
Private Const MODULE_NAME As String = "Tools_CloseByTitle"

' Tools_Log levels (LogLevel), as Longs so the module compiles without Tools_Log
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private Const WM_SYSCOMMAND As Long = &H112
Private Const SC_CLOSE As Long = &HF060&      ' what a click on the X sends

Private Const MIN_TEXT_LENGTH As Long = 4     ' shorter texts match far too much
Private Const SECONDS_PER_DAY As Long = 86400

'=======================================================
' MODULE VARIABLES
'=======================================================
Private mHandles As Collection

'=======================================================
' Function: CloseWindowsByTitle
' Purpose: Close the windows whose title contains a text
'
' Description:
'   Posts each window the command its X sends, and returns at once
'   unless WaitSeconds is given. A window may stay open: its program
'   asks to save, has a dialog open, or runs as administrator (Windows
'   refuses the message, which is logged). A program can hold its file
'   for a moment after its window has gone.
'
' Parameters:
'   TitleText     - the text to look for, in any case; at least 4
'                   characters without the spaces around it. Required.
'   CloseAll      - False closes only the topmost match. Default True.
'   IncludeHidden - True also closes hidden windows. Default False.
'   IncludeOwnApp - True also closes windows of the Office program
'                   running this code, this file's own included. Default
'                   False.
'   WaitSeconds   - wait up to this long for the windows to close.
'                   Default 0, no wait.
'   StillOpen     - returns how many of them are still open at the end.
'                   Without a wait that is usually all of them.
'
' Returns:
'   Long - how many windows were asked to close; 0 when none matches;
'          -1 when TitleText is too short (logged) or an error occurred
'
' Usage:
'   CloseWindowsByTitle "Invoice 1042.pdf"
'   Asked = CloseWindowsByTitle("Invoice 1042.pdf", WaitSeconds:=5, StillOpen:=n)
'=======================================================
'@EntryPoint
Public Function CloseWindowsByTitle(ByVal TitleText As String, _
                                    Optional ByVal CloseAll As Boolean = True, _
                                    Optional ByVal IncludeHidden As Boolean = False, _
                                    Optional ByVal IncludeOwnApp As Boolean = False, _
                                    Optional ByVal WaitSeconds As Double = 0, _
                                    Optional ByRef StillOpen As Long = 0) As Long
    Const PROC_NAME As String = "CloseWindowsByTitle"
    Dim Matches As Collection
    Dim Handle As Variant
    Dim Asked As Long
    Dim StartTime As Double
    Dim Elapsed As Double

    On Error GoTo ErrorHandler

    StillOpen = 0
    If Len(Trim$(TitleText)) < MIN_TEXT_LENGTH Then
        LogIt LOG_ERROR, PROC_NAME, "Nothing closed: the text """ & TitleText & """ has fewer than " & _
            MIN_TEXT_LENGTH & " characters and could match any window"
        CloseWindowsByTitle = -1
        Exit Function
    End If

    Set Matches = MatchingWindows(TitleText, IncludeHidden, IncludeOwnApp)
    If Not CloseAll Then
        Do While Matches.Count > 1
            Matches.Remove Matches.Count
        Loop
    End If

    For Each Handle In Matches
        If PostMessageW(Handle, WM_SYSCOMMAND, SC_CLOSE, 0) <> 0 Then
            Asked = Asked + 1
        ElseIf IsWindow(Handle) <> 0 Then
            LogIt LOG_WARNING, PROC_NAME, "Windows refused to pass the close on to """ & WindowTitle(Handle) & """"
        End If
    Next Handle

    StillOpen = CountOpen(Matches, IncludeHidden)
    StartTime = Timer
    Do While StillOpen > 0 And Elapsed < WaitSeconds
        Sleep 100
        DoEvents
        StillOpen = CountOpen(Matches, IncludeHidden)
        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + SECONDS_PER_DAY
    Loop
    CloseWindowsByTitle = Asked
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    CloseWindowsByTitle = -1
End Function

'=======================================================
' Function: ListWindowsByTitle
' Purpose: The titles of the windows a text matches; closes nothing
'
' Description:
'   Shows what CloseWindowsByTitle would close with the same options. It
'   takes a text of any length; "" lists every window with a title.
'
' Parameters:
'   TitleText     - the text to look for, in any case. Required.
'   IncludeHidden - True also lists hidden windows. Default False.
'   IncludeOwnApp - True also lists windows of the Office program
'                   running this code. Default False.
'
' Returns:
'   Collection - the titles (String), topmost window first; empty when
'                none matches
'
' Usage:
'   If ListWindowsByTitle("Invoice 1042.pdf").Count > 0 Then ...
'=======================================================
'@EntryPoint
Public Function ListWindowsByTitle(ByVal TitleText As String, _
                                   Optional ByVal IncludeHidden As Boolean = False, _
                                   Optional ByVal IncludeOwnApp As Boolean = False) As Collection
    Const PROC_NAME As String = "ListWindowsByTitle"
    Dim Titles As Collection
    Dim Handle As Variant

    Set Titles = New Collection
    Set ListWindowsByTitle = Titles
    On Error GoTo ErrorHandler

    For Each Handle In MatchingWindows(TitleText, IncludeHidden, IncludeOwnApp)
        Titles.Add WindowTitle(Handle)
    Next Handle
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: MatchingWindows
' Purpose: The handles of the main windows whose title contains a text
'
' Parameters:
'   TitleText     - the text to look for, in any case. Required.
'   IncludeHidden - True keeps hidden windows. Required.
'   IncludeOwnApp - True keeps this process's windows. Required.
'
' Returns:
'   Collection - window handles, topmost first; empty when none matches
'
' Usage:
'   Set Matches = MatchingWindows(TitleText, False, False)
'=======================================================
Private Function MatchingWindows(ByVal TitleText As String, ByVal IncludeHidden As Boolean, _
                                 ByVal IncludeOwnApp As Boolean) As Collection
    Dim Matches As Collection
    Dim Handle As Variant
    Dim Title As String
    Dim ProcessId As Long
    Dim Keep As Boolean

    Set Matches = New Collection
    Set mHandles = New Collection
    EnumWindows AddressOf CollectWindow, 0

    For Each Handle In mHandles
        Keep = IncludeHidden
        If Not Keep Then Keep = (IsWindowVisible(Handle) <> 0)
        If Keep And Not IncludeOwnApp Then
            ProcessId = 0
            GetWindowThreadProcessId Handle, ProcessId
            Keep = (ProcessId <> GetCurrentProcessId())
        End If
        If Keep Then
            Title = WindowTitle(Handle)
            If Len(Title) > 0 Then
                If InStr(1, Title, TitleText, vbTextCompare) > 0 Then Matches.Add Handle
            End If
        End If
    Next Handle

    Set mHandles = Nothing
    Set MatchingWindows = Matches
End Function

'=======================================================
' Function: CollectWindow
' Purpose: EnumWindows' callback: keep one window handle
'
' Description:
'   Windows calls it, so no error may leave it.
'
' Parameters:
'   hwnd   - the window. Required.
'   lParam - not used. Required by EnumWindows.
'
' Returns:
'   Long - 1, go on to the next window
'
' Usage:
'   EnumWindows AddressOf CollectWindow, 0
'=======================================================
#If VBA7 Then
Private Function CollectWindow(ByVal hwnd As LongPtr, ByVal lParam As LongPtr) As Long
#Else
Private Function CollectWindow(ByVal hwnd As Long, ByVal lParam As Long) As Long
#End If
    On Error Resume Next
    mHandles.Add hwnd
    CollectWindow = 1
End Function

'=======================================================
' Function: WindowTitle
' Purpose: A window's title, as Unicode
'
' Parameters:
'   Handle - the window's handle, as MatchingWindows returns it. Required.
'
' Returns:
'   String - the title, or "" when it has none or the window has gone
'
' Usage:
'   Title = WindowTitle(Handle)
'=======================================================
Private Function WindowTitle(ByVal Handle As Variant) As String
    Dim Length As Long
    Dim Buffer As String

    Length = GetWindowTextLengthW(Handle)
    If Length = 0 Then Exit Function
    Buffer = String$(Length + 1, vbNullChar)
    Length = GetWindowTextW(Handle, StrPtr(Buffer), Length + 1)
    WindowTitle = Left$(Buffer, Length)
End Function

'=======================================================
' Function: CountOpen
' Purpose: How many of some windows are still open
'
' Description:
'   A program can hide its window instead of destroying it: that counts
'   as closed, unless hidden windows were asked for.
'
' Parameters:
'   Handles       - window handles. Required.
'   IncludeHidden - True counts a hidden window as open. Required.
'
' Returns:
'   Long - the number still open
'
' Usage:
'   StillOpen = CountOpen(Matches, IncludeHidden)
'=======================================================
Private Function CountOpen(ByVal Handles As Collection, ByVal IncludeHidden As Boolean) As Long
    Dim Handle As Variant
    Dim n As Long

    For Each Handle In Handles
        If IncludeHidden Then
            If IsWindow(Handle) <> 0 Then n = n + 1
        Else
            If IsWindowVisible(Handle) <> 0 Then n = n + 1
        End If
    Next Handle
    CountOpen = n
End Function

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it, as one reached
'   through Application.Run could. A project without Tools_Log defines
'   NO_TOOLS_LOG = 1 (see Conditional compilation in the banner) and the
'   entries go to the Immediate window (Debug.Print). There is no error
'   trap: WriteLog handles its own errors.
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
