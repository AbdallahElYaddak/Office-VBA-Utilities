Attribute VB_Name = "Tools_Log"
Option Explicit

'=======================================================
' Module: Tools_Log
' Library: VBA-Utilities
' Purpose: Application logging utility for diagnostics
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.1
' Platforms: Windows (the log folder is made by Tools_FileFolder.CreateDir,
'             which uses Scripting.FileSystemObject; lines are written with
'             kernel32 WriteFile; the Windows version is read with
'             WScript.Shell). The #If Mac branches keep Print # (untested)
'
' Description:
'   Provides logging capabilities to CSV files for debugging
'   and diagnostic purposes. Supports multiple log levels
'   (INFO, WARNING, ERROR) and automatic log file rotation.
'
' Features:
'   - CSV format log files: date, time to the hundredth, project file,
'     host application, module, procedure, level, text
'   - Configurable log levels (None, Info, Warning, Error)
'   - Automatic log file rotation (keeps newest files)
'   - Log file compression for archiving
'   - Debug output option for development
'   - Source filter: library modules' INFO entries can be left out
'   - Timers: lap and elapsed seconds logged as INFO entries, switched
'     on with EnableLogTimers (off by default)
'   - Every line reaches the file as it is written (kernel32 WriteFile),
'     so a crash or a killed host loses none of the log
'   - A session header at the top of every log file: host and build,
'     32/64-bit, Windows version, user and computer, date and decimal
'     format, and the project's own line set by SetLogSessionInfo
'
' Dependencies:
'   - Tools_FileFolder: CreateDir, GetProjectPath, GetProjectName
'   - Optional: Tools_Zip (CreateZipFile, ZipFiles through Application.Run
'     by ZipLog; without it ZipLog returns "". Called by name, they may come
'     from another loaded add-in when this project lacks Tools_Zip: the same
'     library code, doing the same job)
'   - Host: Any (Excel, Word, Access, PowerPoint)
'   Listed before, no longer called by the code - kept for the record:
'   '- Tools_FileFolder (GetInstallationPath)
'   '- Global_Variables (ProjectNameStr, LogZip)
'
' Log File Location:
'   <folder of the project file>\Logs\ - GetProjectPath, which falls
'   back to %APPDATA%\VBA-Utilities for a file never saved. One folder
'   for every host; the Application column tells the hosts apart.
'
' Usage:
'   CreateLogFile          ' Initialize logging
'   SetLogFolder Environ$("APPDATA") & "\MyApp\Logs"  ' log elsewhere (before the first WriteLog)
'   CreateLogFile "D:\Logs"  ' or name the folder when starting a log
'   SetLogDestination ldBoth  ' write to the log file as well as the Immediate window
'   SetLogSourceFilter lsProjectOnly  ' library modules log WARNING and ERROR only
'   SetLogSessionInfo "Signed in as jdoe on https://site"  ' logged now and atop every new file
'    WriteLog llInfo, "Module", "Sub", "Message"  ' Write INFO
'    WriteLog llWarning, "Module", "Sub", "Message"  ' Write WARNING
'   WriteLog llError, "Module", "Sub", "Message"  ' Write ERROR
'   CloseLog               ' Close log file
'   EnableLogTimers        ' timers write nothing until switched on
'   LogElapsed             ' start the elapsed clock
'   LogLap "loaded data"   ' INFO "0.42: loaded data" - since the last lap
'   LogElapsed "done"      ' INFO "1.37: done" - since LogElapsed started
'   ZipPath = ZipLog()     ' zip the newest 5 log files to send
'   ZipPath = ZipLog(0)    ' zip every log file in the folder
'
' Change Log:
'   v3.1 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v3.0 - 26-12-26
'       * WriteLog leaves Err as it was after an llError line: a handler that
'         logs and then shows or raises Err.Description gives the real error
'         (it was cleared). After INFO and WARNING lines Err is clear, as before.
'   v2.18 - 26-12-07
'       * ZipLog: new Optional MaxFiles (default LOG_SEND_COUNT, 5); 0 or
'         less zips every log file in the folder.
'       * ZipLog's error line names Tools_Log.ZipLog (was Zip.PrepareLogZip).
'   v2.17 - 26-12-03
'       * A line that cannot be written to the file after the retry is
'         counted (and printed to the Immediate window); the next line that
'         is written is followed by a WARNING "N log line(s) could not be
'         written to the file and are lost".
'   v2.16 - 26-12-02
'       * Lines go to the file through kernel32 WriteFile, not Print #: a
'         crash or a killed host lost up to 512 bytes of the newest lines.
'         Flush only matters on Mac now.
'       * Each new log file starts with session rows (host, build, bitness,
'         Windows version, user, computer, date and decimal format).
'       * New SetLogSessionInfo: a project's line (who is signed in, where),
'         logged at once and repeated atop every later log file.
'   v2.15 - 26-10-23
'       * New LogLap, LogElapsed, EnableLogTimers, DisableLogTimers, moved
'         here from Tools_Boost (PrintTimer, EnableDebugMode,
'         DisableDebugMode) and Tools_Xl_Cells (Timestamp). Their lines go
'         through WriteLog as INFO entries; off until EnableLogTimers.
'   v2.14 - 26-10-23
'       * New Enum LogSourceFilter (lsAll, lsProjectOnly), SetLogSourceFilter
'         and LOG_SOURCE_FILTER (default 0, all); lsProjectOnly drops
'         library modules' INFO entries and keeps their warnings and errors.
'       * WriteLog: new Optional SourceIsLibrary (default False), passed True
'         by every library module's LogIt.
'   v2.13 - 26-10-13
'       * WriteLog handles its own errors (the line and the error go to the
'         Immediate window): reached by name from other projects' modules, an
'         error inside it showed VBA's error box.
'       * Dependencies: ZipLog's by-name Tools_Zip calls may be answered by
'         another loaded add-in's copy (same code).
'   v2.12 - 26-10-11
'       * Logs to the file and the Immediate window by default
'         (LOG_DESTINATION 2); was the Immediate window only.
'   v2.11 - 26-10-10
'       * ZipLog: lines logged while it zips are held and written to the
'         next log file instead of opening a new one.
'       * CreateLogFile clears m_Creating when no log folder exists; later
'         file lines were held and never written.
'   Full wording and older entries: ChangeLogs/Tools_Log.txt (VBA-Utilities repo)
'=======================================================

'-------------------------------------------------------
' CONSTANTS - Log Configuration
'-------------------------------------------------------

' Path separator for the platform
#If Mac Then
Private Const PthSep As String = "/"
#Else
Private Const PthSep As String = "\"
#End If

' kernel32: each line is written straight to the file, so a crash or a
' killed host loses none (Print # held up to 512 bytes; measured 26-12-02)
#If Not Mac Then
#If VBA7 Then
Private Declare PtrSafe Function CreateFileW Lib "kernel32" (ByVal lpFileName As LongPtr, _
    ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As LongPtr, _
    ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, _
    ByVal hTemplateFile As LongPtr) As LongPtr
Private Declare PtrSafe Function WriteFile Lib "kernel32" (ByVal hFile As LongPtr, _
    ByRef lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, _
    ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As LongPtr) As Long
Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
#Else
Private Declare Function CreateFileW Lib "kernel32" (ByVal lpFileName As Long, _
    ByVal dwDesiredAccess As Long, ByVal dwShareMode As Long, ByVal lpSecurityAttributes As Long, _
    ByVal dwCreationDisposition As Long, ByVal dwFlagsAndAttributes As Long, _
    ByVal hTemplateFile As Long) As Long
Private Declare Function WriteFile Lib "kernel32" (ByVal hFile As Long, _
    ByRef lpBuffer As Any, ByVal nNumberOfBytesToWrite As Long, _
    ByRef lpNumberOfBytesWritten As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
#End If
#End If

' CreateFileW: append access, others may read and write, open or create
Private Const LOG_FILE_APPEND_DATA As Long = &H4
Private Const LOG_FILE_SHARE_RW As Long = &H3
Private Const LOG_OPEN_ALWAYS As Long = 4
Private Const LOG_FILE_ATTRIBUTE_NORMAL As Long = &H80

' Folder for log files, under the project's folder (GetProjectPath)
Private Const LOG_FOLDER As String = "Logs" & PthSep

' Log level filter: 0=None, 1=INFO+, 2=WARNING+, 3=ERROR only
Private Const LOG_LEVEL_FILTER As Long = 1

' Source filter: 0=All, 1=Project modules only - library modules' INFO
' entries (WriteLog's SourceIsLibrary) are dropped, their WARNING and ERROR
' kept. The default until a project calls SetLogSourceFilter
Private Const LOG_SOURCE_FILTER As Long = 0

' Log destination: 0=Immediate Window, 1=File, 2=Both - the default until a
' project calls SetLogDestination
Private Const LOG_DESTINATION As Long = 2

' Maximum number of log files to retain
Private Const LOG_KEEP_COUNT As Long = 30

' Maximum number of files to include in zip archive
Private Const LOG_SEND_COUNT As Long = 5

'-------------------------------------------------------
' CONSTANTS - Log Levels
'-------------------------------------------------------

Private Const LOG_LEVEL_INFO As Long = 1
Private Const LOG_LEVEL_WARNING As Long = 2
Private Const LOG_LEVEL_ERROR As Long = 3

'-------------------------------------------------------
' CONSTANTS - Log Destinations
'-------------------------------------------------------

Private Const LOG_TO_IMMEDIATE As Long = 0
Private Const LOG_TO_FILE As Long = 1
Private Const LOG_TO_BOTH As Long = 2

'-------------------------------------------------------
' CONSTANTS - Log Source Filters
'-------------------------------------------------------

Private Const LOG_SOURCE_ALL As Long = 0
Private Const LOG_SOURCE_PROJECT_ONLY As Long = 1

'-------------------------------------------------------
' CONSTANTS - CSV Format
'-------------------------------------------------------

Private Const CSV_HEADER As String = "Date dd-mm-yyyy,Time hh:mm:ss.00,Project Name,Application,Module Name,Sub Name,Log Level,Description"
Private Const CSV_DELIMITER As String = ","
Private Const CSV_QUOTE As String = """"

'-------------------------------------------------------
' CONSTANTS - Log Level Labels
'-------------------------------------------------------

Private Const LABEL_INFO As String = "INFO"
Private Const LABEL_WARNING As String = "WARNING"
Private Const LABEL_ERROR As String = "ERROR"

'-------------------------------------------------------
' MODULE-LEVEL VARIABLES
'-------------------------------------------------------

' File number for the open log file
Private m_FileNumber As Long

' Full Path to the current log file
Private m_LogFullName As String

' Flag indicating if log file is currently open
Private m_IsLogOpen As Boolean

' Windows: the kernel32 handle every line is written through
#If Not Mac Then
#If VBA7 Then
Private m_Handle As LongPtr
#Else
Private m_Handle As Long
#End If
#End If

' The project's session line (SetLogSessionInfo), repeated atop every new file
Private m_SessionInfo As String

' Project file name and host application, read once for the rows
Private m_ProjectName As String
Private m_AppName As String
Private m_SourceLoaded As Boolean

' Log folder chosen by SetLogFolder / CreateLogFile(LogFolder), ending in a
' separator; "" = the default, GetProjectPath() & LOG_FOLDER
Private m_LogFolder As String

' Destination chosen by SetLogDestination; used once m_DestinationSet is True
Private m_Destination As Long
Private m_DestinationSet As Boolean

' Source filter chosen by SetLogSourceFilter; used once m_SourceFilterSet is True
Private m_SourceFilter As Long
Private m_SourceFilterSet As Boolean

' True while CreateLogFile runs; lines logged meanwhile wait in m_Pending
Private m_Creating As Boolean
Private m_Pending As String

' True while ZipLog runs; file lines wait in m_Pending for the next log file
Private m_Zipping As Boolean

' Lines WriteToFile gave up on since the last one it reported
Private m_Dropped As Long

' Timers (LogLap, LogElapsed): on only after EnableLogTimers; Timer values
' at the last lap and at the elapsed clock's start; whether each has started
Private m_TimersOn As Boolean
Private m_LapT As Double
Private m_LapStarted As Boolean
Private m_ElapsedT As Double
Private m_ElapsedStarted As Boolean

Public Enum LogLevel
    llInfo = 1
    llWarning = 2
    llError = 3
End Enum

' Where WriteLog sends entries (SetLogDestination)
Public Enum LogDestination
    ldImmediate = 0
    ldFile = 1
    ldBoth = 2
End Enum

' Whose entries WriteLog keeps (SetLogSourceFilter)
Public Enum LogSourceFilter
    lsAll = 0
    lsProjectOnly = 1
End Enum

'=======================================================
' PUBLIC FUNCTIONS AND SUBS
'=======================================================

'=======================================================
' Sub: SetLogDestination
' Purpose: Choose where WriteLog sends entries
'
' Description:
'   Overrides LOG_DESTINATION for the rest of the session: ldImmediate
'   (the Immediate window), ldFile (the log file) or ldBoth. Switching to
'   ldImmediate closes a log file that is open; switching to a file opens
'   one with the next entry. A value outside 0-2 is ignored, with a note
'   in the Immediate window.
'
' Parameters:
'   Destination - ldImmediate, ldFile or ldBoth. Required.
'
' Usage:
'   SetLogDestination ldBoth           ' at start-up, before the first WriteLog
'=======================================================
Public Sub SetLogDestination(ByVal Destination As LogDestination)
    If Destination < ldImmediate Or Destination > ldBoth Then
        Debug.Print "Tools_Log.SetLogDestination: ignored unknown destination " & Destination
        Exit Sub
    End If
    m_Destination = Destination
    m_DestinationSet = True
    ' No file any more: close the one that is open
    If Destination = ldImmediate And m_IsLogOpen Then CloseLogFileInternal
End Sub

'=======================================================
' Sub: SetLogSourceFilter
' Purpose: Choose whether library modules' INFO entries are logged
'
' Description:
'   Overrides LOG_SOURCE_FILTER for the rest of the session: lsAll logs
'   every caller; lsProjectOnly drops the INFO entries of library modules
'   (WriteLog's SourceIsLibrary = True, which every VBA-Utilities LogIt
'   passes) and keeps their warnings and errors. The project's own
'   entries are not affected. It applies to every destination. A value
'   outside 0-1 is ignored, with a note in the Immediate window.
'
' Parameters:
'   SourceFilter - lsAll or lsProjectOnly. Required.
'
' Usage:
'   SetLogSourceFilter lsProjectOnly   ' at start-up, before the first WriteLog
'=======================================================
Public Sub SetLogSourceFilter(ByVal SourceFilter As LogSourceFilter)
    If SourceFilter < lsAll Or SourceFilter > lsProjectOnly Then
        Debug.Print "Tools_Log.SetLogSourceFilter: ignored unknown filter " & SourceFilter
        Exit Sub
    End If
    m_SourceFilter = SourceFilter
    m_SourceFilterSet = True
End Sub

'=======================================================
' Sub: SetLogFolder
' Purpose: Choose the folder the log files go to
'
' Description:
'   For a project that never calls CreateLogFile itself and lets the
'   first WriteLog open the log. If a log is already open in another
'   folder it is closed, so the next line starts a new log in the new
'   folder. The folder is created when the log is. "" goes back to the
'   default, <project folder>\Logs\.
'
' Parameters:
'   LogFolder - the folder, with or without a trailing separator; "" for
'               the default. Required.
'
' Usage:
'   SetLogFolder Environ$("APPDATA") & "\My Company\Word Log"
'=======================================================
Public Sub SetLogFolder(ByVal LogFolder As String)
    Dim NewFolder As String

    If Len(LogFolder) > 0 Then NewFolder = WithSeparator(LogFolder)
    If StrComp(NewFolder, m_LogFolder, vbTextCompare) = 0 Then Exit Sub
    m_LogFolder = NewFolder
    ' A log open in the old folder: close it; the next WriteLog opens one here
    If m_IsLogOpen Then CloseLogFileInternal
End Sub

'=======================================================
' Sub: SetLogSessionInfo
' Purpose: Give the log the project's own session line
'
' Description:
'   A line such as who is signed in and to which site. It is written at
'   once, as an INFO entry of Tools_Log's "Session", when a log file is
'   open, and as a session row at the top of every log file made after
'   it. The same text again writes nothing; "" clears it.
'
' Parameters:
'   Info - the line. Required.
'
' Usage:
'   SetLogSessionInfo "Signed in as jdoe on https://site.example"
'=======================================================
Public Sub SetLogSessionInfo(ByVal Info As String)
    If Info = m_SessionInfo Then Exit Sub
    m_SessionInfo = Info
    ' A file made later carries it in its header instead
    If Len(Info) > 0 And m_IsLogOpen Then WriteLog llInfo, "Tools_Log", "Session", Info
End Sub

'=======================================================
' Function: CreateLogFile
' Purpose: Start a new timestamped CSV log file
'
' Description:
'   Closes any log already open, makes sure the log folder exists,
'   deletes the oldest files beyond LOG_KEEP_COUNT, then creates
'   "yy.mm.dd_hh.mm.ss_Log.csv", writes the CSV header row and leaves
'   the file open for appending. Calling it again starts another file.
'
'   The folder is LogFolder when given (it then stays the log folder, as
'   with SetLogFolder), else the one SetLogFolder chose, else
'   GetProjectPath() & LOG_FOLDER. Lines logged while it
'   runs (CreateDir logs the folder it makes) are held and written just
'   after the header; a call from inside itself returns at once.
'
' Parameters:
'   LogFolder - folder for this and later log files. Optional, default ""
'               (keep the current folder)
'
' Returns:
'   Integer - 0 on success, or the error number that stopped it. Also 0
'             when there is no folder at all (nothing is created; it
'             still stops holding lines, so later ones are not kept back).
'
' Usage:
'   If CreateLogFile() <> 0 Then Debug.Print "logging unavailable"
'   CreateLogFile Environ$("APPDATA") & "\MyApp\Logs"
''=======================================================
Public Function CreateLogFile(Optional ByVal LogFolder As String = "") As Integer
    Dim LogFolderPath As String
    Dim LogFileName As String
    
    ' Called back from inside itself (CreateDir logs): nothing to do
    If m_Creating Then Exit Function
    If Len(LogFolder) > 0 Then m_LogFolder = WithSeparator(LogFolder)
    m_Creating = True
    
    On Error GoTo ErrorHandler
    
    ' Close any existing log file
    CloseLogFileInternal
    m_SourceLoaded = False          ' re-read the project name for this file
    LogFolderPath = GetLogFolderPath()
    If Len(LogFolderPath) = 0 Then
        ' No folder: leave as the normal exit does, or every later line
        ' would be held in m_Pending for good
        m_Creating = False
        Exit Function
    End If
    ' Ensure the log folder exists
    CreateDir LogFolderPath
    
    ' Rotate old log files
    KeepOnlyNewestFiles LogFolderPath
    
    ' Generate unique filename with timestamp
    LogFileName = GenerateLogFileName()
    m_LogFullName = LogFolderPath & LogFileName
    
    ' Open file for writing
    m_FileNumber = FreeFile
    Open m_LogFullName For Output As #m_FileNumber
    Close #m_FileNumber
    
    ' Reopen for appending (Windows: a kernel32 handle)
    If Not OpenLogHandle() Then Err.Raise vbObjectError + 513, "Tools_Log", _
        "Cannot open " & m_LogFullName & " for appending"
    m_IsLogOpen = True
    
    ' Write CSV header, the session rows, then anything logged while the
    ' file was being made
    WriteRaw CSV_HEADER
    WriteRaw SessionHeaderRows()
    If Len(m_Pending) > 0 Then
        WriteRaw Left$(m_Pending, Len(m_Pending) - 2)
        m_Pending = vbNullString
    End If
    
    m_Creating = False
    CreateLogFile = 0
    Exit Function
    
ErrorHandler:
    CreateLogFile = Err.Number
    m_Creating = False
    m_IsLogOpen = False
    On Error Resume Next
    CloseLogHandle                      ' never leave a handle open behind a failure
End Function

'=======================================================
' Sub: WriteLog
' Purpose: Write one log entry to the Immediate window and/or the log file
'
' Description:
'   Entries below LOG_LEVEL_FILTER, and entries with no module name, are
'   dropped; with LOG_LEVEL_FILTER = 0 every entry is dropped. Where the
'   entry goes is set by SetLogDestination, else by LOG_DESTINATION.
'   With the source filter at lsProjectOnly (SetLogSourceFilter, else
'   LOG_SOURCE_FILTER), INFO entries from library modules are dropped too.
'   Writing to a file that is not
'   open creates a new log file and retries once. Errors end here: the
'   line goes to the Immediate window with the error - library modules of
'   other projects still reach WriteLog by name (Application.Run), and an
'   error raised inside a procedure run that way does not come back to
'   the caller but shows VBA's error box.
'   Err after the call: an llError line leaves the error that was in Err,
'   so a handler can log it and then show or raise it. Any other line
'   leaves Err clear.
'
' Parameters:
'   LogLevel    - severity: llInfo (1), llWarning (2) or llError (3). Required.
'   MODULE_NAME - name of the calling module; empty means "do not log".
'                 Required.
'   CurrentSub  - name of the calling procedure. Required.
'   LogText     - the message. Default "".
'   Flush       - Mac only: True to close and reopen the file after
'                 writing. On Windows every line reaches the file as it
'                 is written (WriteFile), so it changes nothing there.
'                 Default False.
'   SourceIsLibrary - True when the caller is a library module (every
'                 VBA-Utilities LogIt passes it); the source filter
'                 applies to these entries. Default False.
'
' Usage:
'   WriteLog llInfo, MODULE_NAME, "LoadData", "Loaded " & n & " rows"
'   WriteLog llError, MODULE_NAME, PROC_NAME, "Error " & Err.Number & ": " & Err.Description, True
'   WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True  ' a library's LogIt
''=======================================================
Public Sub WriteLog(ByVal LogLevel As Long, ByVal MODULE_NAME As String, _
    ByVal CurrentSub As String, Optional ByVal LogText As String, _
    Optional ByVal Flush As Boolean = False, _
    Optional ByVal SourceIsLibrary As Boolean = False)
    Dim Logline As String
    Dim ErrNum As Long
    Dim ErrSrc As String
    Dim ErrDesc As String
    
    ' Kept first: every On Error statement clears Err
    ErrNum = Err.Number
    ErrSrc = Err.Source
    ErrDesc = Err.Description
    
    On Error GoTo WriteFailed
    ' Validate inputs and check log level
    If Not ShouldLog(LogLevel, MODULE_NAME, SourceIsLibrary) Then GoTo PutErrBack
    
    ' Format the log line
    Logline = FormatLogLine(LogLevel, MODULE_NAME, CurrentSub, LogText)
    
    ' Write to configured destination
    Select Case CurrentDestination()
    Case LOG_TO_IMMEDIATE
        Debug.Print Logline
    Case LOG_TO_FILE
        WriteToFile Logline, Flush
    Case LOG_TO_BOTH
        Debug.Print Logline
        WriteToFile Logline, Flush
    End Select

PutErrBack:
    ' ERROR lines only. A caller under On Error Resume Next that logs a
    ' warning and goes on must not carry the old error to its next Err test
    On Error Resume Next
    If LogLevel = llError And ErrNum <> 0 Then
        Err.Number = ErrNum
        Err.Source = ErrSrc
        Err.Description = ErrDesc
    End If
    Exit Sub

WriteFailed:
    ' Never raised: see Description
    Debug.Print "WriteLog failed (Error " & Err.Number & ": " & Err.Description & "): " & _
        MODULE_NAME & "." & CurrentSub & ": " & LogText
    Resume PutErrBack
End Sub
'=======================================================
' Sub: WriteToFile
' Purpose: Append a formatted line to the log file, reopening it if needed
'
' Description:
'   A line still not written after MaxRetry attempts cannot be logged as
'   a failure (that would need the same file), so it is printed to the
'   Immediate window and counted in m_Dropped. The next line that is
'   written is followed by one WARNING line from Tools_Log.WriteToFile
'   giving the count, and the count starts again.
'
' Parameters:
'   Logline  - the formatted line to write. Required.
'   Flush    - passed on to TryWriteToFile. Required.
'   MaxRetry - attempts before giving up; after the first failure a new
'              log file is created. Default 2.
'
' Usage:
'   WriteToFile Logline, Flush         ' internal, from WriteLog
''=======================================================
Private Sub WriteToFile(Logline As String, Flush As Boolean, Optional MaxRetry As Long = 2)
    ' Write to file with retry logic
    Dim RetryCount As Long
    ' CreateLogFile is running, or ZipLog has closed the log to zip it:
    ' hold the line for the next log file instead of opening one now
    If m_Creating Or m_Zipping Then
        m_Pending = m_Pending & Logline & vbCrLf
        Exit Sub
    End If
    For RetryCount = 1 To MaxRetry
        If TryWriteToFile(Logline, Flush) Then Exit For
        ' On first failure, try to create new log file
        If RetryCount = 1 Then CreateLogFile
    Next RetryCount

    If RetryCount > MaxRetry Then
        ' Not written: keep count, and show it where it can still be seen
        m_Dropped = m_Dropped + 1
        Debug.Print "Tools_Log could not write to the log file: " & Logline
    ElseIf m_Dropped > 0 Then
        ' Writing works again: say how many lines are missing before this
        If TryWriteToFile(FormatLogLine(llWarning, "Tools_Log", "WriteToFile", _
                m_Dropped & " log line(s) could not be written to the file and are lost"), _
                Flush) Then m_Dropped = 0
    End If
End Sub
'=======================================================
' Sub: CloseLog
' Purpose: Close the current log file
'
' Description:
'   Safe to call when no log file is open.
'
' Usage:
'   CloseLog                           ' when logging is finished
''=======================================================
Public Sub CloseLog()
    CloseLogFileInternal
End Sub

'=======================================================
' Function: ZipLog
' Purpose: Zip the newest log files into an archive for sending
'
' Description:
'   Closes the current log, gathers up to MaxFiles of the most recent
'   log files (every one when MaxFiles is 0 or less) and zips them into
'   %TEMP%\Log_<yy.mm.dd_hh.mm.ss>.zip - the name Tools_Zip's
'   CreateZipFile "Log" makes, so Tools_Zip's LogZip holds it and its
'   DeleteZip removes it.
'   Tools_Zip is optional: CreateZipFile and ZipFiles are called by name
'   through Application.Run, so this module compiles without it. When
'   the project has no Tools_Zip one INFO line is logged and "" returned.
'   No archive is made when there are no log files. Other failures are
'   logged and otherwise ignored.
'   While it runs, lines meant for the log file - its own, and those
'   Tools_Zip logs while zipping - are held (m_Zipping) instead of
'   opening a new log file; the next log file opened writes them after
'   its header. The Immediate window gets them at once as usual.
'
' Parameters:
'   MaxFiles - how many of the newest log files to zip; 0 or less zips
'              every log file in the folder. Default LOG_SEND_COUNT (5)
'
' Returns:
'   String - full path of the archive; "" when nothing was zipped (no log
'            files, no Tools_Zip, no archive written, or an error)
'
' Usage:
'   ZipLog                                 ' result not needed
'   ZipPath = ZipLog()
'   ZipPath = ZipLog(0)                    ' every log file in the folder
'   If Len(ZipPath) > 0 Then ...           ' attach and send it
''=======================================================
Public Function ZipLog(Optional ByVal MaxFiles As Long = LOG_SEND_COUNT) As String
    Dim LogFolderPath As String
    Dim FileNames() As String
    Dim FileCount As Long
    Dim i As Long
    Dim FilesToZip As Long
    Dim ZipPath As String
    
    On Error GoTo ErrorHandler
    
    ZipLog = vbNullString
    
    ' Close current log file
    CloseLog
    ' From here to CleanExit, file lines wait in m_Pending: a line logged
    ' now must not open a new log file (and rotate) while it is zipped
    m_Zipping = True
    
    ' Get log folder Path
    LogFolderPath = GetLogFolderPath()
    If Len(LogFolderPath) = 0 Then GoTo CleanExit
    
    ' Collect and sort log files
    FileCount = CollectLogFileNames(LogFolderPath, FileNames)
    If FileCount = 0 Then GoTo CleanExit
    
    SortFileNamesDescending FileNames, FileCount
    
    ' Initialize zip file - Tools_Zip is optional, so it is called by name
    ZipPath = Environ$("temp") & PthSep & "Log_" & Format$(Now, "yy.mm.dd_hh.mm.ss") & ".zip"
    On Error Resume Next
    Application.Run "CreateZipFile", ZipPath
    If Err.Number <> 0 Then
        WriteLog llInfo, "Tools_Log", "ZipLog", "Log files not zipped: Tools_Zip is not " & _
            "in the project (CreateZipFile - error " & Err.Number & ")"
        GoTo CleanExit
    End If
    On Error GoTo ErrorHandler
    
    ' CreateZipFile logs its own failures and does not raise them
    If Len(Dir$(ZipPath)) = 0 Then GoTo CleanExit
    
    ' Zip the most recent files
    If MaxFiles <= 0 Then
        FilesToZip = FileCount
    Else
        FilesToZip = MinLong(FileCount, MaxFiles)
    End If
    For i = 0 To FilesToZip - 1
        Application.Run "ZipFiles", ZipPath, LogFolderPath & FileNames(i)
    Next i
    
    ZipLog = ZipPath
    
CleanExit:
    m_Zipping = False
    Exit Function
    
ErrorHandler:
    WriteLog llError, "Tools_Log", "ZipLog", "Error " & Err.Number & ": " & Err.Description
    ' Log zipping is non-critical, silently fail
    ZipLog = vbNullString
    Resume CleanExit
End Function

'=======================================================
' Sub: EnableLogTimers
' Purpose: Switch LogLap and LogElapsed on and start both clocks
'
' Description:
'   The timers write nothing until this is called (they used to be
'   Tools_Boost's EnableDebugMode and PrintTimer).
'
' Usage:
'   EnableLogTimers
'=======================================================
Public Sub EnableLogTimers()
    m_TimersOn = True
    m_LapT = Timer: m_LapStarted = True
    m_ElapsedT = m_LapT: m_ElapsedStarted = True
End Sub

'=======================================================
' Sub: DisableLogTimers
' Purpose: Switch LogLap and LogElapsed off
'
' Usage:
'   DisableLogTimers
'=======================================================
Public Sub DisableLogTimers()
    m_TimersOn = False
End Sub

'=======================================================
' Sub: LogLap
' Purpose: Log the seconds since the previous lap
'
' Description:
'   Development and field-timing aid, silent until EnableLogTimers. Logs
'   "<seconds>: <Label>" as an INFO entry of Tools_Log (WriteLog, so it
'   follows SetLogDestination and the level filter) and restarts the lap
'   clock. An empty Label restarts the clock without logging. Was
'   Tools_Boost's PrintTimer.
'
' Parameters:
'   Label - text logged next to the seconds; "" restarts the clock.
'           Required.
'
' Usage:
'   LogLap ""                  ' restart the lap clock
'   LogLap "loaded data"       ' INFO "0.42: loaded data"
'=======================================================
Public Sub LogLap(ByVal Label As String)
    Dim TNow As Double

    If Not m_TimersOn Then Exit Sub
    TNow = Timer
    If m_LapStarted And Len(Label) > 0 Then
        WriteLog llInfo, "Tools_Log", "LogLap", Format$(SecondsSince(m_LapT, TNow), "0.00") & ": " & Label
    End If
    m_LapT = TNow: m_LapStarted = True
End Sub

'=======================================================
' Sub: LogElapsed
' Purpose: Log the seconds since the elapsed clock started
'
' Description:
'   Silent until EnableLogTimers. With no Label it starts (or restarts)
'   the clock; with one it logs "<seconds>: <Label>" as an INFO entry of
'   Tools_Log, counting from that start (cumulative - the clock is not
'   restarted). Was Tools_Xl_Cells' Timestamp.
'
' Parameters:
'   Label - text logged next to the seconds; "" starts the clock.
'           Default "".
'
' Usage:
'   LogElapsed                 ' start the clock
'   LogElapsed "step 1"        ' INFO "0.42: step 1"
'   LogElapsed "step 2"        ' INFO "1.37: step 2"
'=======================================================
Public Sub LogElapsed(Optional ByVal Label As String = "")
    If Not m_TimersOn Then Exit Sub
    If Len(Label) = 0 Or Not m_ElapsedStarted Then
        m_ElapsedT = Timer: m_ElapsedStarted = True
        If Len(Label) = 0 Then Exit Sub
    End If
    WriteLog llInfo, "Tools_Log", "LogElapsed", Format$(SecondsSince(m_ElapsedT, Timer), "0.00") & ": " & Label
End Sub

'=======================================================
' PRIVATE HELPER FUNCTIONS
'=======================================================

'=======================================================
' Function: SecondsSince
' Purpose: Seconds between two Timer readings, across midnight
'
' Parameters:
'   StartT - the earlier Timer value. Required.
'   EndT   - the later Timer value. Required.
'
' Returns:
'   Double - EndT - StartT, plus a day when Timer wrapped at midnight
'
' Usage:
'   Secs = SecondsSince(m_LapT, Timer)   ' internal, from the timers
'=======================================================
Private Function SecondsSince(ByVal StartT As Double, ByVal EndT As Double) As Double
    SecondsSince = EndT - StartT
    If SecondsSince < 0 Then SecondsSince = SecondsSince + 86400#
End Function

'=======================================================
' Function: ShouldLog
' Purpose: Decide whether an entry passes the level and source filters
'
' Parameters:
'   LogLevel        - severity of the entry. Required.
'   MODULE_NAME     - calling module; must not be empty. Required.
'   SourceIsLibrary - True for an entry from a library module. Required.
'
' Returns:
'   Boolean - True when logging is enabled, the level is at or above
'             LOG_LEVEL_FILTER, a module name was given, and the entry
'             is not a library's INFO entry under lsProjectOnly
'
' Usage:
'   If Not ShouldLog(LogLevel, MODULE_NAME, SourceIsLibrary) Then Exit Sub   ' internal
''=======================================================
Private Function ShouldLog(ByVal LogLevel As Long, ByVal MODULE_NAME As String, _
    ByVal SourceIsLibrary As Boolean) As Boolean
    ShouldLog = False
    
    ' Check if logging is disabled
    If LOG_LEVEL_FILTER = 0 Then Exit Function
    
    ' Check if level is below threshold
    If LogLevel < LOG_LEVEL_FILTER Then Exit Function
    
    ' Validate module name
    If Len(MODULE_NAME) = 0 Then Exit Function
    
    ' Library modules' INFO entries, when only the project's are wanted
    If SourceIsLibrary And LogLevel < LOG_LEVEL_WARNING Then
        If CurrentSourceFilter() = LOG_SOURCE_PROJECT_ONLY Then Exit Function
    End If
    
    ShouldLog = True
End Function

'=======================================================
' Function: FormatLogLine
' Purpose: Format an entry as a CSV line
'
' Parameters:
'   LogLevel    - severity. Required.
'   MODULE_NAME - module name. Required.
'   CurrentSub  - procedure name. Required.
'   LogText     - message, escaped for CSV. Required.
'
' Returns:
'   String - "Date,Time,Project,Application,Module,Sub,Level,Description",
'            e.g. "26-09-2026,12:12:07.52,Budget.xlsm,Microsoft Excel,..."
'
' Usage:
'   Logline = FormatLogLine(LogLevel, MODULE_NAME, CurrentSub, LogText)
''=======================================================
Private Function FormatLogLine(ByVal LogLevel As Long, ByVal MODULE_NAME As String, _
    ByVal CurrentSub As String, ByVal LogText As String) As String
    Dim LevelLabel As String
    Dim SafeText As String
    
    ' Get level label
    LevelLabel = GetLogLevelLabel(LogLevel)
    
    ' Escape text for CSV format
    SafeText = EscapeForCSV(LogText)
    
    ' Project and host are read once; ProjectContainer is a CallByName
    If Not m_SourceLoaded Then
        m_ProjectName = EscapeForCSV(GetProjectName())
        m_AppName = Application.Name
        m_SourceLoaded = True
    End If
    
    ' Build CSV line: Date, Time, Project, Application, Module, Sub,
    ' Level, Description
    FormatLogLine = Format$(Date, "dd-mm-yyyy") & CSV_DELIMITER & _
        TimeWithHundredths(Timer) & CSV_DELIMITER & _
        m_ProjectName & CSV_DELIMITER & _
        m_AppName & CSV_DELIMITER & _
        MODULE_NAME & CSV_DELIMITER & _
        CurrentSub & CSV_DELIMITER & _
        LevelLabel & CSV_DELIMITER & _
        SafeText
End Function

'=======================================================
' Function: TimeWithHundredths
' Purpose: Seconds since midnight (Timer) as hh:mm:ss.00
'
' Description:
'   Built from whole numbers, so the decimal point is always "." - a
'   Format$ of the seconds would give "07,52" on a system that uses a
'   decimal comma, and split the CSV column in two. Rounded to the
'   nearest hundredth and held below 24:00:00.00.
'
' Parameters:
'   Seconds - seconds since midnight, as Timer returns them. Required.
'
' Returns:
'   String - e.g. "12:12:07.52"
'
' Usage:
'   Debug.Print TimeWithHundredths(Timer)
'=======================================================
Private Function TimeWithHundredths(ByVal Seconds As Single) As String
    Dim Hundredths As Long

    ' Round, not truncate: Timer is a Single, so 7.52 is held as 7.5199...
    Hundredths = CLng(CDbl(Seconds) * 100)
    If Hundredths < 0 Then Hundredths = 0
    If Hundredths > 8639999 Then Hundredths = 8639999   ' never 24:00:00.00
    TimeWithHundredths = Format$(Hundredths \ 360000, "00") & ":" & _
        Format$((Hundredths \ 6000) Mod 60, "00") & ":" & _
        Format$((Hundredths \ 100) Mod 60, "00") & "." & _
        Format$(Hundredths Mod 100, "00")
End Function

'=======================================================
' Function: FormatLogLineAlternate
' Purpose: Format an entry as readable text rather than CSV
'
' Parameters:
'   LogLevel    - severity. Required.
'   MODULE_NAME - module name. Required.
'   CurrentSub  - procedure name. Required.
'   LogText     - message. Required.
'
' Returns:
'   String - "[Now] {Module-Sub} LEVEL: text"
'
' Usage:
'   Debug.Print FormatLogLineAlternate(llInfo, "Mod", "Proc", "msg")
''=======================================================
Private Function FormatLogLineAlternate(ByVal LogLevel As Long, ByVal MODULE_NAME As String, _
    ByVal CurrentSub As String, ByVal LogText As String) As String
    Dim LevelLabel As String
    
    LevelLabel = GetLogLevelLabel(LogLevel)
    
    FormatLogLineAlternate = "[" & Now & "] {" & MODULE_NAME & "-" & CurrentSub & "} " & _
        LevelLabel & ": " & LogText
End Function

'=======================================================
' Function: GetLogLevelLabel
' Purpose: Turn a numeric level into its label
'
' Parameters:
'   LogLevel - 1, 2 or 3. Required.
'
' Returns:
'   String - "INFO", "WARNING", "ERROR", or "UNKNOWN" for anything else
'
' Usage:
'   LevelLabel = GetLogLevelLabel(LogLevel)
''=======================================================
Private Function GetLogLevelLabel(ByVal LogLevel As Long) As String
    Select Case LogLevel
        Case LOG_LEVEL_INFO
            GetLogLevelLabel = LABEL_INFO
        Case LOG_LEVEL_WARNING
            GetLogLevelLabel = LABEL_WARNING
        Case LOG_LEVEL_ERROR
            GetLogLevelLabel = LABEL_ERROR
        Case Else
            GetLogLevelLabel = "UNKNOWN"
    End Select
End Function

'=======================================================
' Function: EscapeForCSV
' Purpose: Make text safe to place in one CSV field
'
' Description:
'   Double quotes become single quotes; text containing a comma or a
'   line break is then wrapped in double quotes.
'
' Parameters:
'   Text - the text to escape. Required.
'
' Returns:
'   String - the CSV-safe text
'
' Usage:
'   SafeText = EscapeForCSV(LogText)
''=======================================================
Private Function EscapeForCSV(ByVal Text As String) As String
    Dim NeedsQuoting As Boolean
    
    ' Replace double quotes with single quotes
    If InStr(Text, CSV_QUOTE) > 0 Then
        Text = Replace(Text, CSV_QUOTE, "'")
    End If
    
    ' Check if text needs quoting
    NeedsQuoting = (InStr(Text, CSV_DELIMITER) > 0) Or _
        (InStr(Text, vbCr) > 0) Or _
        (InStr(Text, vbLf) > 0)
    
    ' Wrap in quotes if needed
    If NeedsQuoting Then
        Text = CSV_QUOTE & Text & CSV_QUOTE
    End If
    
    EscapeForCSV = Text
End Function

'=======================================================
' Function: TryWriteToFile
' Purpose: Write one line to the open log file, reporting success
'
' Parameters:
'   Logline - the line to write. Required.
'   Flush   - True to close and reopen the file so the line reaches
'             disk at once. Default False.
'
' Returns:
'   Boolean - True if the line was written; False if no log is open or
'             the write failed
'
' Usage:
'   If TryWriteToFile(Logline, Flush) Then Exit For
''=======================================================
Private Function TryWriteToFile(ByVal Logline As String, Optional ByVal Flush As Boolean = False) As Boolean
    On Error GoTo ErrorHandler
    
    If Not m_IsLogOpen Then
        TryWriteToFile = False
        Exit Function
    End If
    
    If Not WriteRaw(Logline) Then Exit Function
#If Mac Then
    If Flush Then
        Close #m_FileNumber
        Open m_LogFullName For Append As #m_FileNumber
    End If
#End If
    TryWriteToFile = True
    Exit Function
    
ErrorHandler:
    TryWriteToFile = False
End Function

'=======================================================
' Sub: CloseLogFileInternal
' Purpose: Close the log file and reset the module's file state
'
' Usage:
'   CloseLogFileInternal               ' internal, from CloseLog / CreateLogFile
''=======================================================
Private Sub CloseLogFileInternal()
    On Error Resume Next
    
    If m_IsLogOpen Then CloseLogHandle
    
    m_IsLogOpen = False
    m_FileNumber = 0
End Sub

'=======================================================
' Function: OpenLogHandle
' Purpose: Open m_LogFullName for appending
'
' Description:
'   Windows: a kernel32 handle (CreateFileW, append access, shared for
'   reading and writing), so WriteRaw's lines go straight to the file.
'   Mac: Open For Append on m_FileNumber, as before 2.16.
'
' Returns:
'   Boolean - True when the file is open
'
' Usage:
'   If Not OpenLogHandle() Then Err.Raise ...   ' internal, from CreateLogFile
'=======================================================
Private Function OpenLogHandle() As Boolean
    On Error GoTo Failed
#If Mac Then
    m_FileNumber = FreeFile
    Open m_LogFullName For Append As #m_FileNumber
    OpenLogHandle = True
#Else
    m_Handle = CreateFileW(StrPtr(m_LogFullName), LOG_FILE_APPEND_DATA, LOG_FILE_SHARE_RW, 0, _
        LOG_OPEN_ALWAYS, LOG_FILE_ATTRIBUTE_NORMAL, 0)
    OpenLogHandle = (m_Handle <> -1 And m_Handle <> 0)
    If Not OpenLogHandle Then m_Handle = 0
#End If
    Exit Function
Failed:
    OpenLogHandle = False
End Function

'=======================================================
' Function: WriteRaw
' Purpose: Append text and a line break to the open log file
'
' Description:
'   Windows: the text in the machine's ANSI code page (the bytes Print #
'   wrote) through WriteFile, so it is in the file when this returns.
'   Mac: Print #. Several lines may be passed at once, joined by vbCrLf.
'
' Parameters:
'   Text - the line(s), without a final line break. Required.
'
' Returns:
'   Boolean - True when every byte was written
'
' Usage:
'   If Not WriteRaw(Logline) Then ...   ' internal
'=======================================================
Private Function WriteRaw(ByVal Text As String) As Boolean
    On Error GoTo Failed
#If Mac Then
    Print #m_FileNumber, Text
    WriteRaw = True
#Else
    Dim Bytes() As Byte
    Dim Written As Long
    If m_Handle = 0 Then Exit Function
    Bytes = StrConv(Text & vbCrLf, vbFromUnicode)
    If WriteFile(m_Handle, Bytes(0), UBound(Bytes) + 1, Written, 0) = 0 Then Exit Function
    WriteRaw = (Written = UBound(Bytes) + 1)
#End If
    Exit Function
Failed:
    WriteRaw = False
End Function

'=======================================================
' Sub: CloseLogHandle
' Purpose: Close the file OpenLogHandle opened
'
' Usage:
'   CloseLogHandle                      ' internal
'=======================================================
Private Sub CloseLogHandle()
    On Error Resume Next
#If Mac Then
    If m_FileNumber > 0 Then Close #m_FileNumber
#Else
    If m_Handle <> 0 Then CloseHandle m_Handle
    m_Handle = 0
#End If
End Sub

'=======================================================
' Function: SessionHeaderRows
' Purpose: The session rows written under the CSV header of a new file
'
' Description:
'   INFO rows of Tools_Log's "Session", in the file's own format:
'     Host     - application, version, build where it has one, and
'                whether VBA runs 32- or 64-bit
'     Windows  - product name, version and build (registry; a name of
'                "Windows 10" with a build of 22000 or more is Windows 11,
'                and says so)
'     User     - Windows user and computer name
'     Regional - how a date and a decimal number come out here
'     Session  - SetLogSessionInfo's line, when one was set
'   A part that cannot be read is left out; nothing here raises.
'
' Returns:
'   String - the rows joined by vbCrLf, without a final line break
'
' Usage:
'   WriteRaw SessionHeaderRows()        ' internal, from CreateLogFile
'=======================================================
Private Function SessionHeaderRows() As String
    Dim Rows As String
    Dim Part As String
    Dim Build As String
    Dim WshShell As Object
    Dim WinName As String
    Dim WinVer As String
    Dim WinBuild As String
    Dim WinUbr As String

    On Error Resume Next

    ' Host
    Err.Clear
    Build = CStr(CallByName(Application, "Build", VbGet))
    If Err.Number <> 0 Then Build = vbNullString
    Err.Clear
    Part = Application.Name & " " & Application.Version
    If Len(Build) > 0 Then Part = Part & " (build " & Build & ")"
#If Mac Then
    Part = Part & ", Mac"
#ElseIf Win64 Then
    Part = Part & ", VBA 64-bit"
#Else
    Part = Part & ", VBA 32-bit"
#End If
    Rows = FormatLogLine(llInfo, "Tools_Log", "Session", "Host: " & Part)

#If Not Mac Then
    ' Windows
    Set WshShell = CreateObject("WScript.Shell")
    If Not WshShell Is Nothing Then
        WinName = CStr(WshShell.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProductName"))
        WinVer = CStr(WshShell.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\DisplayVersion"))
        WinBuild = CStr(WshShell.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\CurrentBuild"))
        WinUbr = CStr(WshShell.RegRead("HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\UBR"))
        Err.Clear
        If Len(WinName) > 0 Then
            If Val(WinBuild) >= 22000 And InStr(WinName, "Windows 10") > 0 Then
                WinName = Replace(WinName, "Windows 10", "Windows 11")
            End If
            Part = WinName
            If Len(WinVer) > 0 Then Part = Part & " " & WinVer
            If Len(WinBuild) > 0 Then Part = Part & " (build " & WinBuild
            If Len(WinBuild) > 0 And Len(WinUbr) > 0 Then Part = Part & "." & WinUbr
            If Len(WinBuild) > 0 Then Part = Part & ")"
            Rows = Rows & vbCrLf & FormatLogLine(llInfo, "Tools_Log", "Session", "Windows: " & Part)
        End If
    End If
#End If

    ' User
    Part = Environ$("USERNAME")
    If Len(Environ$("COMPUTERNAME")) > 0 Then Part = Part & " on " & Environ$("COMPUTERNAME")
    If Len(Part) > 0 Then Rows = Rows & vbCrLf & FormatLogLine(llInfo, "Tools_Log", "Session", "User: " & Part)

    ' Regional: 3 February 2001 and one and a half, as this machine writes them
    Part = "3 Feb 2001 shows as " & Format$(DateSerial(2001, 2, 3), "Short Date") & _
        ", 1.5 as " & Format$(1.5, "0.0")
    Rows = Rows & vbCrLf & FormatLogLine(llInfo, "Tools_Log", "Session", "Regional: " & Part)

    ' The project's own line
    If Len(m_SessionInfo) > 0 Then
        Rows = Rows & vbCrLf & FormatLogLine(llInfo, "Tools_Log", "Session", m_SessionInfo)
    End If

    Err.Clear
    SessionHeaderRows = Rows
End Function

'=======================================================
' Function: GenerateLogFileName
' Purpose: Build a timestamped log file name
'
' Returns:
'   String - "yy.mm.dd_hh.mm.ss_Log.csv"; sorting these names sorts by age
'
' Usage:
'   LogFileName = GenerateLogFileName()
''=======================================================
Private Function GenerateLogFileName() As String
    GenerateLogFileName = Format$(Now, "yy.mm.dd_hh.mm.ss") & "_Log.csv"
End Function

'=======================================================
' Function: CurrentDestination
' Purpose: Return where WriteLog sends entries now
'
' Returns:
'   Long - the SetLogDestination choice once made, else LOG_DESTINATION
'
' Usage:
'   Select Case CurrentDestination()
'=======================================================
Private Function CurrentDestination() As Long
    If m_DestinationSet Then
        CurrentDestination = m_Destination
    Else
        CurrentDestination = LOG_DESTINATION
    End If
End Function

'=======================================================
' Function: CurrentSourceFilter
' Purpose: Return which callers' INFO entries WriteLog keeps now
'
' Returns:
'   Long - the SetLogSourceFilter choice once made, else LOG_SOURCE_FILTER
'
' Usage:
'   If CurrentSourceFilter() = LOG_SOURCE_PROJECT_ONLY Then Exit Function
'=======================================================
Private Function CurrentSourceFilter() As Long
    If m_SourceFilterSet Then
        CurrentSourceFilter = m_SourceFilter
    Else
        CurrentSourceFilter = LOG_SOURCE_FILTER
    End If
End Function

'=======================================================
' Function: WithSeparator
' Purpose: Return a folder path that ends in the path separator
'
' Parameters:
'   FolderPath - a folder path. Required.
'
' Returns:
'   String - FolderPath, with PthSep added when it did not end in one
'
' Usage:
'   m_LogFolder = WithSeparator(LogFolder)
'=======================================================
Private Function WithSeparator(ByVal FolderPath As String) As String
    If Right$(FolderPath, 1) <> PthSep Then FolderPath = FolderPath & PthSep
    WithSeparator = FolderPath
End Function

'=======================================================
' Function: GetLogFolderPath
' Purpose: Return the folder the log files live in
'
' Returns:
'   String - the folder SetLogFolder / CreateLogFile(LogFolder) chose, else
'            GetProjectPath() & LOG_FOLDER; ending in a separator;
'            "" when GetProjectPath has no folder either
'
' Usage:
'   LogFolderPath = GetLogFolderPath()
''=======================================================
Private Function GetLogFolderPath() As String
    Dim FolderPath As String
    
    If Len(m_LogFolder) > 0 Then
        GetLogFolderPath = m_LogFolder
        Exit Function
    End If
    FolderPath = GetProjectPath()
    If Len(FolderPath) = 0 Then Exit Function
    
    If Right$(FolderPath, 1) <> PthSep Then FolderPath = FolderPath & PthSep
    FolderPath = FolderPath & LOG_FOLDER
    
    GetLogFolderPath = FolderPath
End Function

'=======================================================
' Sub: KeepOnlyNewestFiles
' Purpose: Delete the oldest log files beyond LOG_KEEP_COUNT
'
' Description:
'   File names carry their timestamp, so sorting by name sorts by age.
'   Rotation is not critical: any error is ignored.
'
' Parameters:
'   LogFolderPath - folder holding the .csv logs. Required.
'
' Usage:
'   KeepOnlyNewestFiles LogFolderPath
''=======================================================
Private Sub KeepOnlyNewestFiles(ByVal LogFolderPath As String)
    Dim FileNames() As String
    Dim FileCount As Long
    Dim FilesToDelete As Long
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' Collect All log file names
    FileCount = CollectLogFileNames(LogFolderPath, FileNames)
    
    ' Check if rotation is needed
    If FileCount <= LOG_KEEP_COUNT Then Exit Sub
    
    ' Sort files ascending (oldest first based on timestamp in name)
    SortFileNamesAscending FileNames, FileCount
    
    ' Delete oldest files
    FilesToDelete = FileCount - LOG_KEEP_COUNT
    For i = 0 To FilesToDelete - 1
        DeleteFileIfExists LogFolderPath & FileNames(i)
    Next i
    
    Exit Sub
    
ErrorHandler:
    ' File rotation is non-critical, continue silently
End Sub

'=======================================================
' Function: CollectLogFileNames
' Purpose: List the .csv files in a folder
'
' Parameters:
'   FolderPath - folder to search, with trailing backslash. Required.
'   FileNames  - out: the names found, 0-based. Required.
'
' Returns:
'   Long - how many files were found (0 on error)
'
' Usage:
'   FileCount = CollectLogFileNames(LogFolderPath, FileNames)
''=======================================================
Private Function CollectLogFileNames(ByVal FolderPath As String, _
    ByRef FileNames() As String) As Long
    Dim FileName As String
    Dim Count As Long
    
    On Error GoTo ErrorHandler
    
    ' Initialize array
    ReDim FileNames(0 To 99)
    Count = 0
    
    ' Iterate through CSV files
    FileName = Dir(FolderPath & "*.csv")
    Do While Len(FileName) > 0
        ' Expand array if needed
        If Count > UBound(FileNames) Then
            ReDim Preserve FileNames(0 To Count + 99)
        End If
        
        FileNames(Count) = FileName
        Count = Count + 1
        FileName = Dir
    Loop
    
    ' Resize to actual count
    If Count > 0 Then
        ReDim Preserve FileNames(0 To Count - 1)
    Else
        ReDim FileNames(0 To 0)
    End If
    
    CollectLogFileNames = Count
    Exit Function
    
ErrorHandler:
    CollectLogFileNames = 0
End Function

'=======================================================
' Sub: SortFileNamesAscending
' Purpose: Sort file names A-Z in place (oldest log first)
'
' Parameters:
'   FileNames - the array to sort, 0-based. Required.
'   Count     - number of elements to sort. Required.
'
' Usage:
'   SortFileNamesAscending FileNames, FileCount
''=======================================================
Private Sub SortFileNamesAscending(ByRef FileNames() As String, ByVal Count As Long)
    Dim i As Long
    Dim j As Long
    Dim Temp As String
    
    If Count <= 1 Then Exit Sub
    
    For i = 0 To Count - 2
        For j = i + 1 To Count - 1
            If FileNames(j) < FileNames(i) Then
                Temp = FileNames(i)
                FileNames(i) = FileNames(j)
                FileNames(j) = Temp
            End If
        Next j
    Next i
End Sub

'=======================================================
' Sub: SortFileNamesDescending
' Purpose: Sort file names Z-A in place (newest log first)
'
' Parameters:
'   FileNames - the array to sort, 0-based. Required.
'   Count     - number of elements to sort. Required.
'
' Usage:
'   SortFileNamesDescending FileNames, FileCount
''=======================================================
Private Sub SortFileNamesDescending(ByRef FileNames() As String, ByVal Count As Long)
    Dim i As Long
    Dim j As Long
    Dim Temp As String
    
    If Count <= 1 Then Exit Sub
    
    For i = 0 To Count - 2
        For j = i + 1 To Count - 1
            If FileNames(j) > FileNames(i) Then
                Temp = FileNames(i)
                FileNames(i) = FileNames(j)
                FileNames(j) = Temp
            End If
        Next j
    Next i
End Sub

'=======================================================
' Sub: DeleteFileIfExists
' Purpose: Delete a file, ignoring any error
'
' Parameters:
'   FilePath - full path of the file. Required.
'
' Usage:
'   DeleteFileIfExists LogFolderPath & FileNames(i)
''=======================================================
Private Sub DeleteFileIfExists(ByVal FilePath As String)
    On Error Resume Next
    Kill FilePath
    On Error GoTo 0
End Sub

'=======================================================
' Function: MinLong
' Purpose: Return the smaller of two Longs
'
' Parameters:
'   Value1 - first value. Required.
'   Value2 - second value. Required.
'
' Returns:
'   Long - the smaller value
'
' Usage:
'   FilesToZip = MinLong(FileCount, LOG_SEND_COUNT)
''=======================================================
Private Function MinLong(ByVal Value1 As Long, ByVal Value2 As Long) As Long
    If Value1 < Value2 Then
        MinLong = Value1
    Else
        MinLong = Value2
    End If
End Function

'=======================================================
' END OF MODULE
'=======================================================




