Attribute VB_Name = "Tools_Application"
Option Explicit

'=======================================================
' Module: Tools_Application
' Library: VBA-Utilities
' Purpose: Get a running Office application, or start one
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.5
' Platforms: Windows (GetObject / CreateObject of an Office application is
'             COM automation)
'
' Description:
'   GetApplication attaches to a running instance of an Office
'   application (GetObject) and starts a new one (CreateObject) only
'   when none is running. WasOpen tells the caller which happened, so
'   it knows whether it owns the instance and should quit it when done.
'   Late bound: no reference to the target application is needed.
'   If the application cannot be started, the failure is logged and
'   the user is shown a message box; the function returns Nothing.
'
' Usage:
'   Dim Wrd As Object, WasOpen As Boolean
'   Set Wrd = GetApplication("Word", WasOpen)
'   If Wrd Is Nothing Then Exit Sub
'   ' ... work with Word ...
'   If Not WasOpen Then Wrd.Quit        ' only quit what we started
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
'   v1.5 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.4 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v1.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v1.2 - 26-09-27
'       * Docs only: Platforms line; LOG_* comments name llInfo,
'         llWarning, llError. No code changed.
'   v1.1 - 26-09-26
'       * Tools_Log no longer required: WriteLog calls go through a private
'         LogIt (Application.Run, else the Immediate window). LOG_INFO /
'         LOG_WARNING / LOG_ERROR replace the LogLevel enum names.
'   v1.0 - 26-09-24
'       * Original code, now documented: module banner and a comment
'         block on every procedure. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_Application.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Application"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
'=======================================================
' Function: GetApplication
' Purpose: Return a running instance of an Office application, or a new one
'
' Description:
'   Tries GetObject(, AppName & ".Application") first and falls back to
'   CreateObject. Errors are suppressed (On Error Resume Next); when
'   neither call yields an object, logs an error, shows a critical
'   message box and returns Nothing.
'
' Parameters:
'   AppName - ProgID stem of the application, e.g. "Word", "Excel",
'             "Outlook". Required.
'   WasOpen - out: True when an existing instance was found, False when
'             a new one was started (or none could be). Optional.
'
' Returns:
'   Object - the application object, or Nothing on failure
'
' Usage:
'   Set Wrd = GetApplication("Word", WasOpen)
'=======================================================
Function GetApplication(AppName As String, Optional ByRef WasOpen As Boolean) As Object
    Const PROC_NAME As String = "GetApplication"
    On Error Resume Next
    Set GetApplication = GetObject(, AppName & ".Application")
    WasOpen = Not GetApplication Is Nothing
    
    If Not WasOpen Then
        Set GetApplication = CreateObject(AppName & ".Application")
        If GetApplication Is Nothing Then
            LogIt LOG_ERROR, PROC_NAME, "Failed to create Excel application"
            MsgBox "Microsoft " & AppName & " is required but could not be started.", _
                        vbCritical, "Error"
        End If
    End If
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
