Attribute VB_Name = "Tools_Wd_Boost"
Option Explicit

'=======================================================
' Module: Tools_Wd_Boost
' Library: VBA-Utilities
' Purpose: Application performance optimization utilities (Word)
' Deprecated: superseded by Tools_Boost (Host: Any; Excel, Word, Access,
'             PowerPoint). Kept for projects not yet moved. Its Wrd*
'             names do not clash with Tools_Boost, but the two keep
'             separate boost levels, so use one or the other.
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.6
' Platforms: Windows, Mac (untested)
'
' Description:
'   Provides functions to temporarily disable screen updating
'   and alerts on a Word application object to improve performance
'   during bulk operations. Uses reference counting to safely handle
'   nested boost calls. The application is passed in (App), so the
'   code can drive a Word instance automated from another host.
'
'   The module also includes timing utilities for performance
'   profiling during development.
'
' Usage:
'   WrdBoost True, , Wrd        ' Start performance boost on Wrd
'   ' ... perform operations ...
'   WrdBoost False, , Wrd       ' End performance boost
'
'   ' For nested operations:
'   WrdBoost True, , Wrd        ' BCount = 1
'     WrdBoost True, , Wrd      ' BCount = 2
'     WrdBoost False, , Wrd     ' BCount = 1 (still boosted)
'   WrdBoost False, , Wrd       ' BCount = 0 (unboosted)
'
'   ' Force immediate restore:
'   WrdBoost False, True, Wrd   ' Resets counter and restores immediately
'
' Module Variables:
'   BCount - Reference counter for nested boost calls
'   LastT - Last timer value for WrdPrintTimer
'   DebugMode - Enable/disable debug timing output
'
' Dependencies:
'   - Optional: Tools_Log (WriteLog, called through Application.Run by
'     LogIt; without it the entries go to the Immediate window)
'   - Host: Word
'
' Change Log:
'   v2.6 - 26-09-27
'       * Renamed from Tools_Boost_Word. Still deprecated in favour of
'         Tools_Boost.
'       * LOG_* constant comments name llInfo, llWarning, llError. No
'         other code changed.
'   v2.5 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v2.4 - 26-09-26
'       * Marked deprecated in favour of Tools_Boost. No code changed.
'   v2.3 - 26-09-26
'       * Logs through a private LogIt, so Tools_Log is optional;
'         LOG_INFO / LOG_WARNING / LOG_ERROR replace the LogLevel names.
'       * MODULE_NAME corrected to Tools_Boost_Word (was Tools_WordBoost).
'   v2.2 - 26-09-25
'       * Dependencies: Host set back to Word. No code changed.
'   v2.1 - 26-09-24
'       * Docs only: banner Module name, Library line, Dependencies,
'         Usage and procedure blocks corrected. No code changed.
'   v2.0 - Nov 2025
'       * Added comprehensive module documentation
'       * Replaced On Error Resume Next with proper error handling
'       * Added error recovery that always restores UI state
'       * Added function documentation headers
'       * Removed unused variable (Fnd As Range)
'       * Added logging support
'       * Fixed typo in comments ("Falst" -> "False")
'   v1.0 - Original version (23-06-16 23:59)
'   Full wording and older entries: ChangeLogs/Tools_Wd_Boost.txt (VBA-Utilities repo)
'=======================================================

' Module constants
Private Const MODULE_NAME As String = "Tools_Wd_Boost"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Module-level variables
Private BCount As Long          ' Boost reference counter
Private LastT As Single         ' Last timer value for performance tracking
Private DebugMode As Boolean    ' Enable debug output

'=======================================================
' Sub: WrdBoost
' Purpose: Optimize or restore application performance settings
'
' Description:
'   Temporarily disables screen updating and alerts to improve
'   performance during bulk operations. Uses reference counting
'   to safely handle nested boost calls, ensuring the UI is only
'   restored when all operations complete.
'
'   On the first boost (BCount=0->1), screen updating and
'   alerts are disabled. On the final unboost (BCount=1->0),
'   they are re-enabled and the status bar is cleared.
'
'   If an error occurs, the UI state is always restored and the
'   counter reset, to prevent a lockup.
'
' Parameters:
'   Flag - True to boost performance, False to restore. Default: True.
'   ForceUnboost - force immediate restore regardless of depth.
'                  Default: False.
'   App - the Word Application object to boost. Optional in the
'         signature but needed in practice: without it every App call
'         fails and the error handler only logs the error.
'
' Usage:
'   ' Simple usage
'   WrdBoost True, , Wrd        ' Disable updates
'   ' ... do work ...
'   WrdBoost False, , Wrd       ' Re-enable updates
'
'   WrdBoost App:=Wrd           ' Named-argument form
'
'   ' Emergency restore
'   WrdBoost False, True, Wrd   ' Force restore regardless of counter
'=======================================================
Public Sub WrdBoost(Optional ByVal Flag As Boolean = True, _
    Optional ByVal ForceUnboost As Boolean = False, _
    Optional App As Object)
    
    Const PROC_NAME As String = "WrdBoost"
    
    On Error GoTo ErrorHandler
    
    ' Handle force unboost
    If ForceUnboost Then
        BCount = 0
        Flag = False
        LogIt LOG_INFO, PROC_NAME, "Force unboost requested"
    End If
    
    ' Update reference counter
    If Flag Then
        BCount = BCount + 1
        LogIt LOG_INFO, PROC_NAME, "Boost count increased to " & BCount
    Else
        BCount = BCount - 1
        LogIt LOG_INFO, PROC_NAME, "Boost count decreased to " & BCount
    End If
    
    ' Prevent negative counter
    If BCount < 0 Then BCount = 0
    
    ' Apply boost on first (0->1)
    If Flag And BCount = 1 Then
        App.ScreenUpdating = False
        App.DisplayAlerts = False
        LogIt LOG_INFO, PROC_NAME, "Performance boost enabled (screen updating OFF)"
        
        ' Restore on final unboost (1->0)
    ElseIf BCount = 0 Then
        App.StatusBar = vbNullString
        App.ScreenUpdating = True
        App.DisplayAlerts = True
        LogIt LOG_INFO, PROC_NAME, "Performance boost disabled (screen updating ON)"
    End If
    
    Exit Sub
    
ErrorHandler:
    ' CRITICAL: Always restore UI state on error to prevent lockup
    On Error Resume Next  ' Prevent cascading errors during cleanup
    
    App.StatusBar = vbNullString
    App.ScreenUpdating = True
    App.DisplayAlerts = True
    BCount = 0
    
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & _
        " - UI state restored"
End Sub

'=======================================================
' Sub: WrdEndAll
' Purpose: Force immediate unboost and terminate execution
'
' Description:
'   Emergency stop function that forces UI restoration
'   and terminates code execution. Use only for critical
'   error situations where normal flow cannot continue.
'
' Warning:
'   This sub calls End statement which terminates VBA
'   execution immediately. Use with caution.
'
' Usage:
'   If criticalError Then
'       WrdEndAll
'   End If
'
' Note:
'   Calls WrdBoost without an App, so the force unboost resets the
'   counter but cannot restore the Word UI itself.
'=======================================================
Public Sub WrdEndAll()
    Const PROC_NAME As String = "EndAll"
    
    On Error Resume Next  ' Ensure we can clean up even on error
    
    LogIt LOG_WARNING, PROC_NAME, "Emergency stop requested - forcing unboost"
    
    ' Force restore UI state
    WrdBoost False, True
    
    ' Terminate execution
    End
End Sub

'=======================================================
' Sub: WrdPrintTimer
' Purpose: Print elapsed time since the last call (debug utility)
'
' Description:
'   Development/debugging utility that prints the elapsed
'   time since the previous call. Only active when DebugMode
'   is True. Useful for performance profiling.
'
' Parameters:
'   Status - description text to print with the timing. Required.
'
' Usage:
'   WrdPrintTimer "Started process"
'   ' ... do work ...
'   WrdPrintTimer "Completed step 1"  ' Prints: "2.34: Completed step 1"
'   ' ... do more work ...
'   WrdPrintTimer "Completed step 2"  ' Prints: "1.56: Completed step 2"
'
' Note:
'   To enable timing output, call WrdEnableDebugMode first.
'
' Output Format:
'   "X.XX: <status text>"
'   where X.XX is elapsed seconds since last call
'=======================================================
Public Sub WrdPrintTimer(ByVal Status As String)
    Const PROC_NAME As String = "PrintTimer"
    
    On Error GoTo ErrorHandler
    
    ' Exit if debug mode not enabled
    If Not DebugMode Then Exit Sub
    
    ' Print elapsed time if we have a previous timestamp
    If LastT > 0 Then
        If Len(Status) > 0 Then
            Debug.Print Format$(Timer - LastT, "0.00") & ": " & Status
        End If
    End If
    
    ' Store current time for next call
    LastT = Timer
    Exit Sub
    
ErrorHandler:
    ' Don't log timer errors - would create infinite loop
    ' Just reset and continue
    LastT = Timer
End Sub

'=======================================================
' Sub: WrdEnableDebugMode
' Purpose: Enable debug timing output
'
' Description:
'   Public helper to enable WrdPrintTimer output and start the timer.
'   Call this at the start of your debugging session.
'
' Usage:
'   WrdEnableDebugMode
'   WrdPrintTimer "Starting operations"
'=======================================================
Public Sub WrdEnableDebugMode()
    DebugMode = True
    LastT = Timer
    Debug.Print "Debug mode enabled - timing started"
End Sub

'=======================================================
' Sub: WrdDisableDebugMode
' Purpose: Disable debug timing output
'
' Description:
'   Public helper to disable WrdPrintTimer output.
'
' Usage:
'   WrdDisableDebugMode
'=======================================================
Public Sub WrdDisableDebugMode()
    DebugMode = False
    Debug.Print "Debug mode disabled"
End Sub

'=======================================================
' END OF MODULE
'=======================================================

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls WriteLog by name through Application.Run, so this module
'   compiles and runs without Tools_Log. When the call fails - no
'   Tools_Log in the project, or WriteLog itself raised - the entry goes
'   to the Immediate window instead (Debug.Print).
'   The bare name "WriteLog" is used because it is the one form that
'   resolved in Excel, Word, Access and PowerPoint alike (tested 26-09-26
'   under automation; "Tools_Log.WriteLog" fails in Access), and Excel and
'   Word resolved it to the caller's own project even with another open
'   file holding a WriteLog.
'   Its On Error statement clears Err: read Err before calling, as the
'   usual "Error " & Err.Number argument does.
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
    Dim LevelName As String

    On Error GoTo NoWriteLog
    Application.Run "WriteLog", Level, MODULE_NAME, ProcName, Text
    Exit Sub

NoWriteLog:
    Select Case Level
    Case LOG_INFO: LevelName = "INFO"
    Case LOG_WARNING: LevelName = "WARNING"
    Case Else: LevelName = "ERROR"
    End Select
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
End Sub
