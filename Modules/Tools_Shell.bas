Attribute VB_Name = "Tools_Shell"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Shell
' Library: VBA-Utilities
' Purpose: Run a command line hidden and wait for it, optionally returning its output
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.2
' Platforms: Windows (kernel32 OpenProcess / WaitForSingleObject, cmd.exe)
'
' Description:
'   ShellAndWait runs a command hidden and waits until it ends;
'   GetShellAndWait does the same and returns what it printed. Split
'   out of Tools_Utilities 3.6 (code unchanged).
'
' Usage:
'   ShellAndWait "copy ""C:\a.txt"" ""C:\b.txt"""
'   s = GetShellAndWait("ipconfig")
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
'
' Change Log:
'   v1.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.1 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.0 - 26-10-21
'       * ShellAndWait and GetShellAndWait moved here from Tools_Utilities 3.6
'   Full wording and older entries: ChangeLogs/Tools_Shell.txt (VBA-Utilities repo)
'=======================================================

#If VBA7 Then
    Private Declare PtrSafe Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As LongPtr
    Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, ByVal dwMilliseconds As Long) As Long
    Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
#Else
    Private Declare Function OpenProcess Lib "kernel32" (ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwProcessId As Long) As Long
    Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
    Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
#End If

Private Const MODULE_NAME As String = "Tools_Shell"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' Sub: ShellAndWait
' Purpose: Run a command hidden and wait until it ends
'
' Description:
'   Prefixes "cmd /c " unless the command already starts with "cmd",
'   starts it with a hidden window (Shell, vbHide), then waits without a
'   time limit on the process handle (OpenProcess / WaitForSingleObject).
'   Returns at once if Shell gives no process id. Output is not captured;
'   use GetShellAndWait for that.
'
' Parameters:
'   CommandStr - the command line to run. Required.
'
' Usage:
'   ShellAndWait "copy ""C:\a.txt"" ""C:\b.txt"""
'=======================================================
Sub ShellAndWait(ByVal CommandStr As String)
    Dim PID As Long
    #If VBA7 Then
        Dim HProcess As LongPtr
    #Else
        Dim HProcess As Long
    #End If
    Dim CMD As String

    ' vbHide (0) works here just like in .Run
    If Left$(CommandStr, 3) <> "cmd" Then
        CommandStr = "cmd /c " & CommandStr
    End If
    CMD = CommandStr

    ' 1. Launch Hidden
    PID = Shell(CMD, 0) '0

    If PID <> 0 Then
        ' 2. Get process handle (SYNCHRONIZE = &H100000)
        HProcess = OpenProcess(&H100000, 0, PID)
        If HProcess <> 0 Then
            ' 3. Wait indefinitely (-1)
            WaitForSingleObject HProcess, -1
            CloseHandle HProcess
        End If
    End If
End Sub

'=======================================================
' Function: GetShellAndWait
' Purpose: Run a command hidden, wait for it, and return its output
'
' Description:
'   As ShellAndWait, but redirects the command's standard output to a
'   temp file of its own, reads that file once the process has ended,
'   deletes it and returns its text. The file is named
'   %TEMP%\api_output_<yymmdd_hhnnss>_<ms>_<random>.txt and a name that
'   already exists is not reused, so two calls do not share a file.
'   Standard error is not captured.
'   Returns "" when the process could not be started or opened, or no
'   output file was written. An error reading or deleting the file is
'   logged; the file is closed and deleted, and whatever was read is
'   returned ("" when the read itself failed). When the process handle
'   cannot be opened the function returns at once and leaves the file,
'   which the still-running command may be writing.
'
' Parameters:
'   CommandStr - the command line to run. Required.
'
' Returns:
'   String - the command's standard output, or ""
'
' Usage:
'   s = GetShellAndWait("curl -s https://example.com/api")
'=======================================================
Function GetShellAndWait(ByVal CommandStr As String) As String
    Const PROC_NAME As String = "GetShellAndWait"
    Dim PID As Long
    #If VBA7 Then
        Dim HProcess As LongPtr
    #Else
        Dim HProcess As Long
    #End If
    Dim TempFile As String
    Dim CMD As String
    Dim FileNum As Integer
    Dim ShellOutput As String

    ' A file name of this call's own: time to the second, the
    ' milliseconds of Timer and a random part; skip a name in use
    Do
        TempFile = Environ$("TEMP") & "\api_output_" & _
            Format$(Now, "yymmdd_hhnnss") & "_" & _
            Format$(Int((Timer - Int(Timer)) * 1000), "000") & "_" & _
            Format$(Int(Rnd * 1000000), "000000") & ".txt"
    Loop While Len(Dir$(TempFile)) > 0

    ' vbHide (0) works here just like in .Run
    If Left$(CommandStr, 3) <> "cmd" Then
        CommandStr = "cmd /c " & CommandStr
    End If
    CMD = CommandStr & " > """ & TempFile & """"
    ' 1. Launch Hidden
    PID = Shell(CMD, 0) '0
    If PID = 0 Then Exit Function

    ' 2. Get process handle (SYNCHRONIZE = &H100000)
    HProcess = OpenProcess(&H100000, 0, PID)
    If HProcess = 0 Then Exit Function

    ' 3. Wait indefinitely (-1)
    WaitForSingleObject HProcess, -1
    CloseHandle HProcess

    ' 4. Read the file (native VBA Open - no FSO object needed), then
    '    delete it
    On Error GoTo ErrorHandler
    If Len(Dir$(TempFile)) = 0 Then Exit Function
    FileNum = FreeFile
    Open TempFile For Input As #FileNum
    If LOF(FileNum) > 0 Then ShellOutput = Input$(LOF(FileNum), FileNum)
    Close #FileNum
    FileNum = 0
    Kill TempFile

    GetShellAndWait = ShellOutput
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & _
        " (temp file: " & TempFile & ")"
    Resume CleanUp

CleanUp:
    ' Close and delete the temp file whatever state it was left in
    On Error Resume Next
    If FileNum <> 0 Then Close #FileNum
    If Len(Dir$(TempFile)) > 0 Then Kill TempFile
    GetShellAndWait = ShellOutput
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
