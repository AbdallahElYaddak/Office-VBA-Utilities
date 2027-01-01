VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SafeTimer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: SafeTimer
' Library: VBA-Utilities
' Purpose: A Windows timer that raises an event and does not crash Office
' Author: Cristian Buse, VBA-SafeTimer (https://github.com/cristianbuse/VBA-SafeTimer),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/cristianbuse/VBA-SafeTimer)
' Version: 1.3
' Platforms: Windows; Mac partly (untested: compiles, the timer never
'            fires and StartTimer logs a warning)
'
' Description:
'   Raises TimerCall every uElapse milliseconds until stopped. The timer
'   is a Windows SetTimer timer owned by a Frame on a hidden TimerForm
'   that each instance holds, so it dies with that window: releasing the
'   instance (Set t = Nothing) or StartTimer 0 kills it, and Windows can
'   never call back into an instance that is gone. Each tick enters
'   through Tools_SafeTimerProc.GetTimerProc, whose VBA entry stub skips
'   the call while the project is in break mode, so pausing in the
'   debugger does not run timer code mid-debug.
'
'   Ticks are window messages: they arrive only while Office processes
'   messages (idle, a modal form open, DoEvents), never in the middle of
'   running code, and ticks missed while code ran are merged into one.
'   It repeats; for a one-shot, stop it in the TimerCall handler.
'
'   A TimerCall handler needs its own error handling. An error it does
'   not handle is shown by VBA in the handler (its run-time error box,
'   on every tick) and never reaches TimerProc, under either Error
'   Trapping setting (measured in Word 16.0 x64, 26-10-24).
'
'   SafeTimer logs its own failures through LogIt: SetTimer returning 0
'   or an error inside StartTimer (ERROR), and StartTimer on a Mac
'   (WARNING). After a failure the next StartTimer tries again.
'
' WARNING - TimerProc's place in the class is load-bearing:
'   Tools_SafeTimerProc's machine code calls method-table slot 8 of this class (offset
'   0x40 on x64), which VBA gives to TimerProc only while the class keeps its shape.
'   Measured in Word 16.0 x64, 26-10-24:
'     - breaks it: any new Public Sub, Function or Property, wherever
'       it is placed (Public members come first in the table); a Public
'       variable (its hidden Property Get takes the slot, and the timer
'       stops with no error at all); any Private procedure above
'       TimerProc
'     - safe: comments, Events, Private constants, and Private
'       procedures below TimerProc (LogIt sits there for this reason)
'     - not measured: anything else, such as a new Private variable
'   A broken copy still compiles: its ticks call the wrong method, which
'   can crash Office. Re-run the lab after any edit to this class.
'
' Usage:
'   Private WithEvents t As SafeTimer          ' in a class or form
'   Set t = New SafeTimer
'   t.StartTimer 500, someData                 ' TimerCall every 500 ms
'   Private Sub t_TimerCall(ByVal wTime As Long, ByRef varData As Variant)
'       t.StartTimer 0                         ' stop here for a one-shot
'   End Sub
'   Set t = Nothing                            ' stops it as well
'
' Module Variables:
'   m_form    - the hidden TimerForm whose Frame window owns the timer;
'               set to Nothing to kill the timer
'   m_uElapse - interval of the running timer in ms, 0 when stopped
'   m_data    - the data passed to StartTimer, handed to every TimerCall
'
' Dependencies:
'   - Tools_SafeTimerProc: GetTimerProc
'   - TimerForm: the hidden form that owns the timer's window
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Forms 2.0 Object Library (TimerForm,
'     Controls.Add)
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
' Third-party license (MIT):
'   Copyright (c) 2025 Cristian Buse (VBA-SafeTimer)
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
'   v1.2 - 26-11-10
'       * Comments name Tools_SafeTimerProc (was LibTimers). No code change.
'   v1.1 - 26-10-24
'       * StartTimer 0 followed by StartTimer at the same interval
'         restarts the timer (it was ignored).
'       * StartTimer at the running interval passes its new varData to
'         the next TimerCall (it was ignored).
'       * StartTimer logs its own failures through LogIt (SetTimer
'         returning 0, an error in StartTimer, a Mac) and accepts a retry.
'       * House documentation: banner, WARNING on TimerProc's place,
'         procedure blocks.
'   v1.0 - 25-09-24
'       * Original code (Cristian Buse, VBA-SafeTimer).
'   Full wording and older entries: ChangeLogs/SafeTimer.txt (VBA-Utilities repo)
'=======================================================

#Const Windows = (Mac = 0)
#If Windows Then
    #If VBA7 Then
        Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    #Else
        Private Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
    #End If
#End If

Private m_form As New TimerForm
Private m_uElapse As Long
Private m_data As Variant

Private Const MODULE_NAME As String = "SafeTimer"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Raised on every tick: wTime is the Windows tick time in ms, varData the
' data last passed to StartTimer.
Public Event TimerCall(ByVal wTime As Long, ByRef varData As Variant)

'=======================================================
' Sub: StartTimer
' Purpose: Start, restart, change or stop the timer
'
' Description:
'   Stores varData on every call, so the next TimerCall carries it. At
'   the interval already running it changes nothing else; any other
'   interval kills the running timer and starts one at the new interval;
'   0 stops it. A failure to start is logged (ERROR) and leaves the
'   timer stopped, so the next call tries again.
'
' Parameters:
'   uElapse - interval in milliseconds; 0 stops the timer. Required.
'   varData - data handed to every TimerCall (object or value).
'             Optional, default Missing.
'
' Usage:
'   t.StartTimer 1000              ' every second
'   t.StartTimer 1000, "next"      ' same timer, new data for TimerCall
'   t.StartTimer 0                 ' stop
'=======================================================
Public Sub StartTimer(ByVal uElapse As Long, Optional ByRef varData As Variant)
    On Error GoTo Failed
    If IsObject(varData) Then Set m_data = varData Else m_data = varData
    If uElapse = m_uElapse Then Exit Sub
    Set m_form = Nothing 'Kills existing timer, if any
    m_uElapse = uElapse
    If uElapse = 0 Then Exit Sub
    '
#If Windows Then
    If SetTimer(m_form.Controls.Add("Forms.Frame.1").[_GethWnd], ObjPtr(Me) _
              , uElapse, GetTimerProc(Me)) = 0 Then
        m_uElapse = 0
        LogIt LOG_ERROR, "StartTimer", "SetTimer failed (Windows error " & Err.LastDllError & "); the timer will not fire"
    End If
#Else
    m_uElapse = 0
    LogIt LOG_WARNING, "StartTimer", "SafeTimer works on Windows only; the timer will not fire"
#End If
    Exit Sub
Failed:
    m_uElapse = 0
    LogIt LOG_ERROR, "StartTimer", "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: TimerProc
' Purpose: Receive a tick from Tools_SafeTimerProc's code; raise TimerCall
'
' Description:
'   Never called from VBA: Tools_SafeTimerProc.GetTimerProc's code calls it
'   through this class's method-table slot 8 - see WARNING in the
'   banner before adding anything to this class. On Error Resume Next
'   keeps an error in this procedure from escaping into Windows' timer
'   callback; an error in the TimerCall handler never reaches it (VBA
'   reports that one in the handler).
'
' Parameters:
'   wMsg     - WM_TIMER. Supplied by Windows.
'   nIDEvent - the timer id (ObjPtr of this instance). Supplied by Windows.
'   wTime    - tick time in ms. Supplied by Windows.
'
' Usage:
'   ' Not called from VBA: Tools_SafeTimerProc's machine code calls it
'   ' on every tick
'=======================================================
'Do not move. This must be the 8th position in virtual table
Private Sub TimerProc(ByVal wMsg As Long, ByVal nIDEvent As Long, ByVal wTime As Long)
    On Error Resume Next
    RaiseEvent TimerCall(wTime, m_data)
    On Error GoTo 0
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
'   (SourceIsLibrary:=True). Stays below TimerProc: see WARNING.
'
' Parameters:
'   Level    - LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "StartTimer", "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & IIf(Level = LOG_WARNING, "WARNING", "ERROR") & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
