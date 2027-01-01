Attribute VB_Name = "Tools_Wv2Log"
Option Explicit

'=======================================================
' Module: Tools_Wv2Log
' Library: VBA-Utilities
' Purpose: The Wv2 engine's logging calls (LogE/LogW/LogI/LogD), written through Tools_Log
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.1
' Platforms: Windows, Mac (untested)
'
' Description:
'   The Wv2 classes log through LogE, LogW, LogI and LogD with one text
'   argument, usually "Class.Procedure: message". This module keeps that
'   interface from tarboh's Wv2Log and hands every entry to Tools_Log's
'   WriteLog, so the engine's lines land in the project's own log file
'   with everything else:
'     - "Class.Procedure: message" becomes WriteLog's module and
'       procedure columns and the message; any other text is logged
'       under Tools_Wv2Log
'     - LogE -> llError, LogW -> llWarning, LogI and LogD -> llInfo;
'       errors and warnings are flushed to disk at once
'     - Wv2LogLevel filters first: LOG_DEBUG (the default) passes all four,
'       LOG_INFO drops LogD, LOG_WARN keeps LogW and LogE, LOG_ERROR
'       LogE only
'     - entries are marked as a library's (SourceIsLibrary:=True)
'   A call that arrives while an entry is being written (a WebView2
'   callback during the write) is queued and written after it, in order,
'   as tarboh's logger did.
'
'   tarboh's own log file (%APPDATA%\Wv2Browser\logs\wv2_*.log), its
'   rotation and its UTF-8 writer are gone: Tools_Log decides the file.
'   LogStart, LogStop, LogFlush, LogPath and Debug_SetLogDepth are kept
'   so code written for Wv2Log still compiles; see each for what is left.
'
' Usage:
'   Tools_Wv2Log.LogI "Wv2Browser.AddTab: tab added (count=3)"
'   Tools_Wv2Log.LogW "Wv2Pane.Init: controller creation timed out"
'   Tools_Wv2Log.Wv2LogLevel = LOG_INFO       ' drop LogD lines
'   Tools_Wv2Log.LogEcho = True            ' also print each line to the Immediate window
'
' Module Variables:
'   m_logLevel   - the most detailed level written (LOG_ERROR..LOG_DEBUG)
'   m_logEcho    - also Debug.Print each entry (default False)
'   m_logInit    - defaults set
'   m_logBusy    - an entry is being written (re-entry guard)
'   m_logPending - entries that arrived during a write: level, text pairs
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogWrite; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: every entry goes to
'                     the Immediate window instead of calling WriteLog.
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
'   v1.1 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.0 - 26-10-24
'       * tarboh's Wv2Log.LogLevel is named Wv2LogLevel here: a bare
'         LogLevel would clash with Tools_Log's Enum LogLevel.
'       * Original interface (tarboh, WebView2-For-Excel-VBA 7da8e24, module
'         Wv2Log), vendored as Tools_Wv2Log and rewritten to log through
'         Tools_Log's WriteLog: its own log file, rotation, timestamps and
'         UTF-8 writer removed; LogEcho off by default; LogStart, LogStop,
'         LogFlush, LogPath and Debug_SetLogDepth kept as stubs.
'   Full wording and older entries: ChangeLogs/Tools_Wv2Log.txt (VBA-Utilities repo)
'=======================================================

' Levels for Wv2LogLevel (tarboh's values; not Tools_Log's)
Public Const LOG_ERROR As Long = 1
Public Const LOG_WARN As Long = 2
Public Const LOG_INFO As Long = 3
Public Const LOG_DEBUG As Long = 4

Private Const MODULE_NAME As String = "Tools_Wv2Log"

' Tools_Log's LogLevel values
Private Const TL_INFO As Long = 1        'LogLevel.llInfo
Private Const TL_WARNING As Long = 2     'LogLevel.llWarning
Private Const TL_ERROR As Long = 3       'LogLevel.llError

Private m_logLevel As Long
Private m_logEcho As Boolean
Private m_logInit As Boolean
Private m_logBusy As Boolean
Private m_logPending As Collection

'=======================================================
' Sub: LogE
' Purpose: Log an error
'
' Parameters:
'   LogMsg - "Class.Procedure: message", or any text. Required.
'
' Usage:
'   Tools_Wv2Log.LogE "Wv2Pane.Init: CreateCoreWebView2Controller failed hr=&H" & Hex(hr)
'=======================================================
Public Sub LogE(ByVal LogMsg As String)
    LogWrite LOG_ERROR, LogMsg
End Sub

'=======================================================
' Sub: LogW
' Purpose: Log a warning
'
' Parameters:
'   LogMsg - "Class.Procedure: message", or any text. Required.
'
' Usage:
'   Tools_Wv2Log.LogW "Wv2Element.Click: element not found"
'=======================================================
Public Sub LogW(ByVal LogMsg As String)
    LogWrite LOG_WARN, LogMsg
End Sub

'=======================================================
' Sub: LogI
' Purpose: Log an information line
'
' Parameters:
'   LogMsg - "Class.Procedure: message", or any text. Required.
'
' Usage:
'   Tools_Wv2Log.LogI "Wv2Browser.AddTab: tab added"
'=======================================================
Public Sub LogI(ByVal LogMsg As String)
    LogWrite LOG_INFO, LogMsg
End Sub

'=======================================================
' Sub: LogD
' Purpose: Log a detail line (written only while Wv2LogLevel is LOG_DEBUG)
'
' Parameters:
'   LogMsg - "Class.Procedure: message", or any text. Required.
'
' Usage:
'   Tools_Wv2Log.LogD "Wv2Pane.Terminate: start (pCtrl=" & m_pCtrl & ")"
'=======================================================
Public Sub LogD(ByVal LogMsg As String)
    LogWrite LOG_DEBUG, LogMsg
End Sub

'=======================================================
' Property: LogPath (Get)
' Purpose: Kept from Wv2Log; Tools_Log decides the file now
'
' Returns:
'   String - always "" (Tools_Log's file is not exposed)
'
' Usage:
'   Debug.Print Tools_Wv2Log.LogPath   ' ""
'=======================================================
Public Property Get LogPath() As String
    LogPath = ""
End Property

'=======================================================
' Property: Wv2LogLevel (Get)
' Purpose: The most detailed level written
'
' Returns:
'   Long - LOG_ERROR (1) .. LOG_DEBUG (4); LOG_DEBUG until set
'
' Usage:
'   If Tools_Wv2Log.Wv2LogLevel = LOG_DEBUG Then ...
'=======================================================
Public Property Get Wv2LogLevel() As Long
    If Not m_logInit Then InitDefaults
    Wv2LogLevel = m_logLevel
End Property

'=======================================================
' Property: Wv2LogLevel (Let)
' Purpose: Set the most detailed level written
'
' Parameters:
'   LogArg - LOG_ERROR, LOG_WARN, LOG_INFO or LOG_DEBUG; values outside
'            the range are clamped to it. Required.
'
' Usage:
'   Tools_Wv2Log.Wv2LogLevel = LOG_INFO    ' drop LogD lines
'=======================================================
Public Property Let Wv2LogLevel(ByVal LogArg As Long)
    If Not m_logInit Then InitDefaults
    If LogArg < LOG_ERROR Then
        m_logLevel = LOG_ERROR
    ElseIf LogArg > LOG_DEBUG Then
        m_logLevel = LOG_DEBUG
    Else
        m_logLevel = LogArg
    End If
End Property

'=======================================================
' Property: LogEcho (Get)
' Purpose: Whether each entry is also printed to the Immediate window
'
' Returns:
'   Boolean - False until set
'
' Usage:
'   If Tools_Wv2Log.LogEcho Then ...
'=======================================================
Public Property Get LogEcho() As Boolean
    If Not m_logInit Then InitDefaults
    LogEcho = m_logEcho
End Property

'=======================================================
' Property: LogEcho (Let)
' Purpose: Also print each entry to the Immediate window, or stop
'
' Description:
'   Tools_Log can print to the Immediate window itself
'   (SetLogDestination); this is for watching the engine alone. Ignored
'   under NO_TOOLS_LOG = 1, where every entry is printed anyway.
'
' Parameters:
'   LogArg - True to print. Required.
'
' Usage:
'   Tools_Wv2Log.LogEcho = True
'=======================================================
Public Property Let LogEcho(ByVal LogArg As Boolean)
    If Not m_logInit Then InitDefaults
    m_logEcho = LogArg
End Property

'=======================================================
' Sub: InitDefaults
' Purpose: Set the defaults on first use: LOG_DEBUG, no echo
'
' Usage:
'   If Not m_logInit Then InitDefaults
'=======================================================
Private Sub InitDefaults()
    If m_logInit Then Exit Sub
    m_logInit = True
    m_logLevel = LOG_DEBUG
    m_logEcho = False
End Sub

'=======================================================
' Sub: LogStart
' Purpose: Kept from Wv2Log; does nothing but set the defaults
'
' Description:
'   Wv2Log opened its own file here. Tools_Log opens its file on the
'   first entry.
'
' Usage:
'   Tools_Wv2Log.LogStart
'=======================================================
Public Sub LogStart()
    InitDefaults
End Sub

'=======================================================
' Sub: LogStop
' Purpose: Kept from Wv2Log; does nothing
'
' Description:
'   Wv2Log closed its own file here. Tools_Log's file belongs to the
'   whole project: close it with Tools_Log's CloseLog.
'
' Usage:
'   Tools_Wv2Log.LogStop
'=======================================================
Public Sub LogStop()
End Sub

'=======================================================
' Sub: LogFlush
' Purpose: Kept from Wv2Log; does nothing
'
' Description:
'   Errors and warnings are flushed as they are written (WriteLog's
'   Flush), as Wv2Log flushed after them.
'
' Usage:
'   Tools_Wv2Log.LogFlush
'=======================================================
Public Sub LogFlush()
End Sub

'=======================================================
' Sub: LogWrite
' Purpose: Filter, split and write one entry, or queue it during a write
'
' Description:
'   Drops entries above Wv2LogLevel. While an entry is being written, a
'   new one (re-entry from a WebView2 callback) is queued and written
'   after it; the queue drains in order. Errors never leave: logging
'   must not break the code that logs.
'
' Parameters:
'   LogArg - LOG_ERROR .. LOG_DEBUG. Required.
'   LogMsg - the text. Required.
'
' Usage:
'   LogWrite LOG_INFO, LogMsg
'=======================================================
Private Sub LogWrite(ByVal LogArg As Long, ByVal LogMsg As String)
    If Not m_logInit Then InitDefaults
    If LogArg > m_logLevel Then Exit Sub

    If m_logBusy Then
        If m_logPending Is Nothing Then Set m_logPending = New Collection
        m_logPending.Add Array(LogArg, LogMsg)
        Exit Sub
    End If

    m_logBusy = True
    On Error Resume Next
    WriteEntry LogArg, LogMsg
    Dim Item As Variant
    Do While Not m_logPending Is Nothing
        If m_logPending.Count = 0 Then Exit Do
        Item = m_logPending(1)
        m_logPending.Remove 1
        WriteEntry Item(0), Item(1)
    Loop
    On Error GoTo 0
    m_logBusy = False
End Sub

'=======================================================
' Sub: WriteEntry
' Purpose: Hand one entry to Tools_Log (or the Immediate window)
'
' Description:
'   "Class.Procedure: message" is split into WriteLog's module,
'   procedure and text; other text is logged under Tools_Wv2Log, with
'   the level name as the procedure.
'
' Parameters:
'   LogArg - LOG_ERROR .. LOG_DEBUG. Required.
'   LogMsg - the text. Required.
'
' Usage:
'   WriteEntry LOG_WARN, "Wv2Pane.Init: env is Nothing"
'=======================================================
Private Sub WriteEntry(ByVal LogArg As Long, ByVal LogMsg As String)
    Dim ModName As String
    Dim ProcName As String
    Dim Text As String
    Dim Level As Long

    SplitSource LogMsg, ModName, ProcName, Text
    Select Case LogArg
    Case LOG_ERROR: Level = TL_ERROR
    Case LOG_WARN: Level = TL_WARNING
    Case Else: Level = TL_INFO
    End Select

#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelTag(LogArg) & " " & _
        ModName & "." & ProcName & ": " & Text
#Else
    If m_logEcho Then Debug.Print Format$(Now, "hh:nn:ss") & " " & LevelTag(LogArg) & " " & LogMsg
    WriteLog Level, ModName, ProcName, Text, (LogArg <= LOG_WARN), SourceIsLibrary:=True
#End If
End Sub

'=======================================================
' Sub: SplitSource
' Purpose: Split "Class.Procedure: message" into its three parts
'
' Description:
'   The part before the first ": " counts as a source when it is two
'   names joined by one dot, with no spaces. Otherwise the module is
'   Tools_Wv2Log, the procedure "Log" and the text the whole message.
'
' Parameters:
'   LogMsg   - the text. Required.
'   ModName  - receives the module (class) name. Required.
'   ProcName - receives the procedure name. Required.
'   Text     - receives the message. Required.
'
' Usage:
'   SplitSource "Wv2Pane.Init: env is Nothing", m, p, t   ' "Wv2Pane", "Init", "env is Nothing"
'=======================================================
Private Sub SplitSource(ByVal LogMsg As String, ByRef ModName As String, _
    ByRef ProcName As String, ByRef Text As String)
    Dim p As Long
    Dim Head As String
    Dim d As Long

    ModName = MODULE_NAME
    ProcName = "Log"
    Text = LogMsg
    p = InStr(1, LogMsg, ": ")
    If p < 4 Then Exit Sub
    Head = Left$(LogMsg, p - 1)
    If InStr(Head, " ") > 0 Then Exit Sub
    d = InStr(Head, ".")
    If d < 2 Or d = Len(Head) Then Exit Sub
    If InStr(d + 1, Head, ".") > 0 Then Exit Sub
    ModName = Left$(Head, d - 1)
    ProcName = Mid$(Head, d + 1)
    Text = Mid$(LogMsg, p + 2)
End Sub

'=======================================================
' Function: LevelTag
' Purpose: The tag printed for a level in the Immediate window
'
' Parameters:
'   LogArg - LOG_ERROR .. LOG_DEBUG. Required.
'
' Returns:
'   String - "ERROR", "WARNING", "INFO" or "DEBUG"
'
' Usage:
'   Debug.Print LevelTag(LOG_WARN)   ' WARNING
'=======================================================
Private Function LevelTag(ByVal LogArg As Long) As String
    Select Case LogArg
    Case LOG_ERROR: LevelTag = "ERROR"
    Case LOG_WARN: LevelTag = "WARNING"
    Case LOG_INFO: LevelTag = "INFO"
    Case Else: LevelTag = "DEBUG"
    End Select
End Function

'=======================================================
' Sub: Debug_SetLogDepth
' Purpose: Kept from Wv2Log (a test hook for its re-entry buffer); does nothing
'
' Description:
'   Wv2Log's tests forced its write-depth counter to check the queue.
'   The queue here is driven by m_logBusy alone.
'
' Parameters:
'   LogArg - ignored. Required.
'
' Usage:
'   Tools_Wv2Log.Debug_SetLogDepth 0
'=======================================================
Public Sub Debug_SetLogDepth(ByVal LogArg As Long)
End Sub
