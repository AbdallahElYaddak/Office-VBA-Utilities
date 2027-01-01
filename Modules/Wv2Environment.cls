VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2Environment"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2Environment
' Library: VBA-Utilities
' Purpose: The WebView2 environment (ICoreWebView2Environment), created asynchronously
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.1
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   The VBA wrapper of ICoreWebView2Environment, the object every
'   WebView2 controller (Wv2Pane) is created from. Init gets one
'   HK_EnvironmentCompleted handler from Tools_Wv2Thunks and calls
'   CreateCoreWebView2EnvironmentWithOptions with the user data
'   folder; WebView2 answers through the handler, whose Handler_Invoke
'   calls OnEnvironmentCompleted here. On success the environment
'   pointer is AddRef'ed and kept; Class_Terminate releases it.
'
'   The handler is one-shot: OnEnvironmentCompleted drops this class's
'   reference to it, and when WebView2 releases it Tools_Wv2Thunks
'   frees the slot and clears the handler's owner, so the cycle
'   Wv2Environment <-> ComCallbackHandler is broken.
'
'   Init returns at once; the caller waits (DoEvents) until IsReady or
'   IsFailed. State: Es_Created after New, Es_Waiting once Init has
'   called the API, then Es_Ready (errorCode 0) or Es_Failed. Init sets
'   Es_Waiting BEFORE the call, because WebView2Loader may run the
'   whole callback synchronously inside it (seen in real logs); set
'   after, it would overwrite Es_Ready and the caller would wait for
'   ever.
'
'   Init returns False and logs an ERROR (LogIt) when it cannot start:
'   called twice, no user data folder, no handler, or an API error.
'   Given no user data folder it uses the project's own,
'   Wv2DataFolder("Profile") (%LOCALAPPDATA%\<project>\WebView2\Profile).
'
' Usage:
'   Set env = New Wv2Environment
'   If Not env.Init("") Then Exit Sub       ' "" -> Wv2DataFolder("Profile")
'   Do While Not (env.IsReady Or env.IsFailed): DoEvents: Loop
'   pane.Init env, hwnd                    ' Wv2Pane uses env.EnvironmentPtr
'
' Module Variables:
'   m_handler      - the HK_EnvironmentCompleted handler; Nothing once it
'                    has completed
'   m_pEnvironment - the ICoreWebView2Environment, AddRef'ed; released in
'                    Class_Terminate
'   m_state        - the EnvironmentState
'   m_lastError    - the last HRESULT (API or callback errorCode)
'
' Dependencies:
'   - Tools_Wv2Thunks: AcquireHandlerFor, HK_EnvironmentCompleted,
'     VTABLE_OBJ_OFFSET, EnsureFolder, CreateCoreWebView2EnvironmentWithOptions
'     (Declare), ComAddRef, ComRelease
'   - Tools_Wv2Loader: Wv2DataFolder
'   - ComCallbackHandler: the handler (Slot); it calls OnEnvironmentCompleted
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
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
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2Environment), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * Init is a Function: False when it could not start. Its
'         failures are logged (LogIt, Tools_Log) instead of shown in a
'         MsgBox. With no user data folder it uses
'         Wv2DataFolder("Profile") instead of C:\Temp\VBA_WebView2.
'   Full wording and older entries: ChangeLogs/Wv2Environment.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This class requires 64-bit VBA (x64)."
#End If

Public Enum EnvironmentState
    Es_Created = 0
    Es_Waiting = 1
    Es_Ready = 2
    Es_Failed = 3
End Enum

Private m_handler      As ComCallbackHandler
Private m_pEnvironment As LongPtr
Private m_state        As EnvironmentState
Private m_lastError    As Long

Private Const MODULE_NAME As String = "Wv2Environment"

' Log level for LogIt (Tools_Log's LogLevel value). Private: it hides
' Tools_Wv2Log's LOG_ERROR (an engine level) inside this class only.
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' Sub: Class_Initialize
' Purpose: Start in Es_Created with no environment and no error
'
' Usage:
'   ' Called by VBA on New Wv2Environment
'=======================================================
Private Sub Class_Initialize()
    m_state = Es_Created
    m_pEnvironment = 0
    m_lastError = 0
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Release the environment pointer and any handler still held
'
' Description:
'   Releases the reference OnEnvironmentCompleted took. m_handler is
'   normally Nothing by now; if a failure left it set, it is dropped
'   here so the slot's automatic release can run.
'
' Usage:
'   ' Called by VBA when the last reference goes (Set env = Nothing)
'=======================================================
Private Sub Class_Terminate()
    If m_pEnvironment <> 0 Then
        Debug.Print "Wv2Environment.Terminate: Releasing m_pEnvironment = " & m_pEnvironment
        ComRelease m_pEnvironment
        m_pEnvironment = 0
    End If

    If Not (m_handler Is Nothing) Then
        Debug.Print "Wv2Environment.Terminate: m_handler still set; dropping it (abnormal exit path)"
        Set m_handler = Nothing
    End If
End Sub

'=======================================================
' Function: Init
' Purpose: Start creating the WebView2 environment; returns without waiting
'
' Description:
'   Resolves the user data folder ("" -> Wv2DataFolder("Profile")),
'   gets an HK_EnvironmentCompleted handler, makes sure the folder
'   exists (EnsureFolder), sets Es_Waiting and calls
'   CreateCoreWebView2EnvironmentWithOptions (no browser folder, no
'   options). The result arrives in OnEnvironmentCompleted, possibly
'   before the call returns. A second call, no folder, a failed
'   handler and a failing HRESULT each log an ERROR and return False;
'   all but the second call leave Es_Failed, and the HRESULT goes to
'   LastError. When the API fails, the handler and its slot are not
'   released until Tools_Wv2Thunks.Thunks_Shutdown.
'
' Parameters:
'   userDataPath - the WebView2 user data folder (profile, cache).
'                  Required; "" uses Wv2DataFolder("Profile").
'
' Returns:
'   Boolean - True when creation was started (wait for IsReady or
'             IsFailed); False when it could not start (logged)
'
' Usage:
'   If Not env.Init("") Then Exit Sub
'=======================================================
Public Function Init(ByVal userDataPath As String) As Boolean

    If m_state <> Es_Created Then
        LogIt LOG_ERROR, "Init", "Init cannot be called twice"
        Exit Function
    End If

    Dim path As String
    path = userDataPath
    If LenB(path) = 0 Then path = Wv2DataFolder("Profile")
    If LenB(path) = 0 Then
        LogIt LOG_ERROR, "Init", "No user data folder: LOCALAPPDATA is not set or the folder could not be created"
        m_state = Es_Failed
        Exit Function
    End If

    Set m_handler = AcquireHandlerFor(HK_EnvironmentCompleted, Me)
    If m_handler Is Nothing Then
        LogIt LOG_ERROR, "Init", "Could not acquire a handler"
        m_state = Es_Failed
        Exit Function
    End If

    Dim pVTableObj As LongPtr
    pVTableObj = m_handler.Slot + VTABLE_OBJ_OFFSET

    EnsureFolder path

    m_state = Es_Waiting

    Dim hr As Long
    hr = CreateCoreWebView2EnvironmentWithOptions(0, StrPtr(path), 0, pVTableObj)

    If hr <> 0 Then
        LogIt LOG_ERROR, "Init", "CreateCoreWebView2EnvironmentWithOptions failed, HRESULT &H" & Hex(hr)
        m_state = Es_Failed
        m_lastError = hr
        Exit Function
    End If

    Init = True
End Function

'=======================================================
' Sub: OnEnvironmentCompleted
' Purpose: Receive the environment from WebView2 and set the final state
'
' Description:
'   Must stay Public: ComCallbackHandler calls it late-bound through
'   IDispatch, which cannot reach a Friend member (run-time error
'   438). On errorCode 0 with a pointer it AddRefs and keeps the
'   environment (WebView2 releases its own reference after the
'   callback) and sets Es_Ready; otherwise Es_Failed. Then drops the
'   handler: WebView2's following Release frees it.
'
' Parameters:
'   errorCode    - the HRESULT, 0 (S_OK) on success. Required.
'   pEnvironment - the ICoreWebView2Environment pointer. Required.
'
' Usage:
'   ' Called by ComCallbackHandler.Handler_Invoke (HK_EnvironmentCompleted)
'=======================================================
Public Sub OnEnvironmentCompleted( _
    ByVal errorCode As Long, _
    ByVal pEnvironment As LongPtr)

    Debug.Print "Wv2Environment.OnEnvironmentCompleted: errorCode=" & errorCode & _
                ", pEnvironment=" & pEnvironment

    m_lastError = errorCode

    If errorCode = 0 And pEnvironment <> 0 Then
        m_pEnvironment = pEnvironment
        ComAddRef m_pEnvironment
        m_state = Es_Ready
    Else
        m_pEnvironment = 0
        m_state = Es_Failed
    End If

    Set m_handler = Nothing
End Sub

'=======================================================
' Property Get: state
' Purpose: Where environment creation stands
'
' Returns:
'   EnvironmentState - Es_Created, Es_Waiting, Es_Ready or Es_Failed
'
' Usage:
'   Debug.Print env.state
'=======================================================
Public Property Get state() As EnvironmentState
    state = m_state
End Property

'=======================================================
' Property Get: IsReady
' Purpose: Whether the environment was created
'
' Returns:
'   Boolean - True in Es_Ready
'
' Usage:
'   Do Until env.IsReady Or env.IsFailed: DoEvents: Loop
'=======================================================
Public Property Get IsReady() As Boolean
    IsReady = (m_state = Es_Ready)
End Property

'=======================================================
' Property Get: IsFailed
' Purpose: Whether environment creation failed
'
' Returns:
'   Boolean - True in Es_Failed
'
' Usage:
'   If env.IsFailed Then Debug.Print Hex(env.LastError)
'=======================================================
Public Property Get IsFailed() As Boolean
    IsFailed = (m_state = Es_Failed)
End Property

'=======================================================
' Property Get: LastError
' Purpose: The last HRESULT: the API's on failure, else the callback's
'
' Returns:
'   Long - the HRESULT; 0 when none
'
' Usage:
'   Debug.Print "&H" & Hex(env.LastError)
'=======================================================
Public Property Get LastError() As Long
    LastError = m_lastError
End Property

'=======================================================
' Property Get: EnvironmentPtr
' Purpose: The ICoreWebView2Environment pointer this class owns
'
' Description:
'   Borrowed: the caller does not Release it, and it is valid only
'   while this instance lives.
'
' Returns:
'   LongPtr - the pointer; 0 until Es_Ready
'
' Usage:
'   pEnv = env.EnvironmentPtr   ' in Wv2Pane.Init
'=======================================================
Public Property Get EnvironmentPtr() As LongPtr
    EnvironmentPtr = m_pEnvironment
End Property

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
'   Level    - LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "Init", "Could not acquire a handler"
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
