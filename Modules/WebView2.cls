VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebView2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: WebView2
' Library: VBA-Utilities
' Purpose: Host a Microsoft Edge WebView2 browser inside an MSForms Frame (x64 VBA)
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.6
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   WebView2 wrapper class from tarboh's WebView2-For-Excel-VBA
'   ("Complete Edition"). It creates a WebView2 environment and
'   controller parented to an MSForms Frame's window and drives the
'   ICoreWebView2Environment, ICoreWebView2Controller,
'   ICoreWebView2 and ICoreWebView2Settings interfaces through raw
'   vtable calls (its own Private dcf, over oleaut32 DispCallFunc).
'
'   COM callbacks are implemented without a type library: for every
'   handler it allocates executable memory holding a fake COM object
'   and a 4-slot vtable (QueryInterface / AddRef / Release stubs and
'   Invoke), where Invoke is an x64 thunk that shifts the register
'   arguments (this, arg1, arg2) one slot right, puts ObjPtr(Me) in
'   RCX and jumps to the matching Public Invoke_* method of this
'   class. The method addresses are read once from the class's own
'   ITypeInfo (BuildFuncPtrCache). Consequence: a callback can carry
'   at most 3 parameters (this + Me fill the 4 register slots RCX,
'   RDX, R8, R9).
'
'   Events: navigation, content, frame, script dialog, permission,
'   process-failed, web message, new window, title, full screen,
'   web resource and window-close events of ICoreWebView2, the
'   controller's focus / zoom / accelerator-key events, and
'   completion events for AddScriptToExecuteOnDocumentCreated,
'   ExecuteScript, CapturePreview, CallDevToolsProtocolMethod and
'   DevTools protocol event receivers. All ICoreWebView2 events are
'   registered automatically once the controller is ready.
'
'   Start page and profile folder: after the controller is created
'   it navigates to Tools_WebView2_Modal.GetUserformURL,
'   and the environment's user-data (Edge profile) folder comes from
'   Tools_WebView2_Modal.GetUserDataFolder.
'
'   Requirements and cautions (from the upstream header):
'     - 64-bit VBA only: under 32-bit VBA the #Error directive stops
'       compilation with "This module requires 64-bit VBA (x64)."
'     - WebView2Loader.dll must be loadable (the Declare names it
'       without a path) and the Microsoft Edge WebView2 Runtime must
'       be installed.
'     - ObjPtr(Me) is hard-coded into the thunks, so never stop the
'       project with the VBA IDE Stop (Reset) button or an End
'       statement while a WebView2 is live: always release it with
'       Finalize or Set obj = Nothing first.
'     - Scripting.Dictionary is created late-bound (CreateObject);
'       no reference is needed for it.
'     - The upstream header lists mWebView2Api and mWebView2Helper
'       as required modules; they are vendored here as
'       Tools_WebView2_Api and Tools_WebView2_Helper.
'
' Usage:
'   Private WithEvents WV2 As WebView2        ' in the host UserForm
'   Set WV2 = New WebView2
'   WV2.CreateWebView2Environment Frame1      ' async; opens GetUserformURL
'   WV2.ResizeWebView                         ' from UserForm_Resize
'   WV2.NavigateSync "https://example.com"    ' wait for NavigationCompleted
'   s = WV2.ExecuteScriptSync("document.title")
'   Private Sub WV2_WebMessageReceived(...)   ' page -> VBA messages
'   WV2.Finalize: Set WV2 = Nothing           ' always, before the form goes
'
' Module Variables:
'   m_pEnv, m_pController, m_pWebView, m_pSettings - COM interface
'     pointers (environment, controller, core webview, settings)
'   m_targetFrame, m_targetHWnd - the host Frame and its window handle
'   m_pStubQI, m_pStubAddRefRelease - shared machine-code stubs used
'     as slots 0-2 of every handler vtable
'   m_funcPtrs - Dictionary: Public method name -> code address
'   m_handlers, m_fakeObjToKey, m_handlerData(), m_handlerCount -
'     registered handlers by key, reverse lookup by fake object, and
'     the HandlerEntry array
'   m_CDPRequests(), m_CDPRequestCount, m_CDPNextId - pending
'     CallDevToolsProtocolMethod calls and the next request id
'   m_Scripts(), m_ScriptCount, m_PendingScript, m_IsScriptPending -
'     scripts added with AddScriptToExecuteOnDocumentCreated
'   m_IsExecuteScriptPending, m_IsScriptRunning - ExecuteScript state
'   LastScriptResult - (Public) JSON result of the last ExecuteScript
'   m_IsNavigating - set by NavigateSync, cleared by NavigationCompleted
'   m_pCaptureStream - file stream of a running CapturePreviewToFile
'   m_Initialized - True between Class_Initialize and Finalize
'
' Dependencies:
'   - Tools_WebView2_Api: TYPEATTR, FUNCDESC, vbLongPtr,
'     COREWEBVIEW2_MOVE_FOCUS_REASON, COREWEBVIEW2_WEB_RESOURCE_CONTEXT
'     (COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL),
'     COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT
'   - Tools_WebView2_Helper: GetBoolProperty, LetBoolProperty
'   - Tools_WebView2_Modal: GetUserformURL, GetUserDataFolder
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.Frame,
'     MSForms.Control)
'   - Host: Any (x64 only)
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
'   v1.6 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.5 - 26-12-22
'       * WaitNavigation and ExecuteScriptSync sleep 1 ms on every pass;
'         they kept a CPU core busy.
'   v1.4 - 26-10-20
'       * Environment_CreateWebResourceResponse returns As Variant, spelled
'         out (it returns Empty, as documented).
'   v1.3 - 26-09-27
'       * Docs only: Description and Dependencies name Tools_WebView2_Modal
'         (was Tools_WebView2_ShowWebpageModal). No code changed.
'   v1.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.1 - 26-09-25
'       * Author and License lines credit tarboh with the upstream
'         GitHub URL. No code changed.
'   v1.0 - 26-09-24
'       * Original code (tarboh, WebView2-For-Excel-VBA), vendored and
'         documented; comments lost to '?' rewritten in English; ASCII.
'       * Local edits kept: start page from GetUserformURL; dead upstream
'         procedures that did not compile under Option Explicit commented.
'       * Edge profile folder from Tools_WebView2_ShowWebpageModal's GetUserDataFolder,
'         not a hard-coded folder.
'       * #Error message, lost to '?' characters, rewritten in English.
'   Full wording and older entries: ChangeLogs/WebView2.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This module requires 64-bit VBA (x64)."
#End If

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" ( _
    ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef Dest As Any, ByRef Src As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, _
    ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare PtrSafe Function VirtualFree Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, _
    ByVal dwFreeType As Long) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, _
    ByVal cc As Long, ByVal vtReturn As Integer, _
    ByVal cActuals As Long, ByRef prgvt As Any, _
    ByRef prgpvarg As Any, ByRef pvargResult As Any) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" ( _
    ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExW" ( _
    ByVal hWndParent As LongPtr, ByVal hwndChildAfter As LongPtr, _
    ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function MoveWindow Lib "user32" ( _
    ByVal hwnd As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal nWidth As Long, ByVal nHeight As Long, ByVal bRepaint As Long) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare PtrSafe Sub SysFreeString Lib "oleaut32" (ByVal bstr As LongPtr)
Private Declare PtrSafe Function SysStringLen Lib "oleaut32" (ByVal bstr As LongPtr) As Long
Private Declare PtrSafe Function CreateCoreWebView2EnvironmentWithOptions Lib "WebView2Loader" ( _
    ByVal browserExecutableFolder As LongPtr, ByVal userDataFolder As LongPtr, _
    ByVal environmentOptions As LongPtr, ByVal environmentCreatedHandler As LongPtr) As Long
Private Declare PtrSafe Function SHCreateStreamOnFileW Lib "shlwapi" ( _
    ByVal pszFile As LongPtr, ByVal grfMode As Long, ByRef ppstm As LongPtr) As Long
Private Declare PtrSafe Function CryptStringToBinary Lib "crypt32" Alias "CryptStringToBinaryW" ( _
    ByVal pszString As LongPtr, ByVal cchString As Long, ByVal dwFlags As Long, _
    ByVal pbBinary As LongPtr, ByRef pcbBinary As Long, _
    ByRef pdwSkip As Long, ByRef pdwFlags As Long) As Long

' Sleep per pass of a DoEvents wait: without it the loop keeps a CPU core busy
Private Const WAIT_PAUSE_MS As Long = 1

Private Const MEM_COMMIT As Long = &H1000
Private Const MEM_RESERVE As Long = &H2000
Private Const MEM_RELEASE As Long = &H8000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40
Private Const CC_STDCALL As Long = 4
Private Const S_OK As Long = 0
Private Const E_NOINTERFACE As Long = &H80004002
Private Const E_PENDING As Long = &H8000000A
Private Const LOGPIXELSX As Long = 88
Private Const LOGPIXELSY As Long = 90
Private Const STGM_CREATE As Long = &H1000
Private Const STGM_READWRITE As Long = &H2
Private Const STGM_SHARE_DENY_NONE As Long = &H40
Private Const CRYPT_STRING_BASE64 As Long = 1

' ==============================================
' Section 1: Event declarations
' ==============================================

' --- ICoreWebView2Controller Events ---
Public Event ControllerZoomFactorChanged()
Public Event ControllerMoveFocusRequested(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event ControllerGotFocus()
Public Event ControllerLostFocus()
Public Event ControllerAcceleratorKeyPressed(ByVal sender As LongPtr, ByVal args As LongPtr)

' --- ICoreWebView2 Events ---
Public Event NavigationStarting(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event ContentLoading(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event SourceChanged(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event HistoryChanged()
Public Event NavigationCompleted(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event FrameNavigationStarting(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event FrameNavigationCompleted(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event ScriptDialogOpening(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event PermissionRequested(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event ProcessFailed(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event WebMessageReceived( _
    ByVal Source As String, ByVal jsonMessage As String, ByVal webMessage As String)
Public Event NewWindowRequested(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event DocumentTitleChanged()
Public Event ContainsFullScreenElementChanged()
Public Event WebResourceRequested(ByVal sender As LongPtr, ByVal args As LongPtr)
Public Event WindowCloseRequested(ByVal sender As LongPtr, ByVal args As LongPtr)

' --- Completion / Protocol Events ---
Public Event AddScriptCompleted(ByVal scriptId As String, ByVal javascript As String)
Public Event AddScriptFailed(ByVal javascript As String, ByVal errorCode As Long)
Public Event ReceiveScriptResult(ByVal jsonResult As String)
Public Event CapturePreviewCompleted(ByVal errorCode As Long)
Public Event CDPMethodCompleted( _
    ByVal requestId As Long, ByVal methodName As String, _
    ByVal errorCode As Long, ByVal result As String)
Public Event DevToolsProtocolEventReceived( _
    ByVal eventName As String, ByVal paramJson As String)


' ==============================================
' Section 2: Private type definitions
' ==============================================

' HandlerEntry - one callback handler. Holds event registrations
' (add_/remove_) and one-shot completion callbacks alike.
Private Type HandlerEntry
    Key As String              ' Key given by the caller (defaults to the callback name)
    vtblBlock As LongPtr       ' VirtualAlloc: vtable(32) + thunk(48) = 80 bytes
    fakeObj As LongPtr         ' VirtualAlloc: 8 bytes (COM Object)

    ' --- Event registrations only (meaningful when isEvent=True) ---
    isEvent As Boolean         ' True: an add_/remove_ pair
    pInterface As LongPtr      ' interface remove_ is called on
    removeIndex As Long        ' vtable index of remove_
    token As LongPtr           ' EventRegistrationToken (8 bytes)
    pExtraRelease As LongPtr   ' extra COM pointer that also needs a Release

    active As Boolean          ' entry is live
End Type

' CDPRequestEntry - one pending CDP (DevTools Protocol) method call
Private Type CDPRequestEntry
    requestId As Long
    methodName As String
    vtblBlock As LongPtr
    fakeObj As LongPtr
End Type

' ScriptEntry - one script registered to run on document creation
Private Type ScriptEntry
    scriptId As String
    javascript As String
End Type


' ==============================================
' Section 3: Member variables
' ==============================================

' --- COM interface pointers ---
Private m_pEnv As LongPtr
Private m_pController As LongPtr
Private m_pWebView As LongPtr
Private m_pSettings As LongPtr

' --- Target window ---
Private m_targetFrame As MSForms.Frame
Private m_targetHWnd As LongPtr

' --- Shared stubs (used by every handler; one of each per instance) ---
Private m_pStubQI As LongPtr
Private m_pStubAddRefRelease As LongPtr

' --- Function pointer cache ---
Private m_funcPtrs As Object  ' Dictionary: methodName -> pFunc (LongPtr)

' --- Callback handler management ---
Private m_handlers As Object        ' Dictionary: key(String) -> index(Long)
Private m_fakeObjToKey As Object    ' Dictionary: CStr(fakeObj) -> key(String)
Private m_handlerData() As HandlerEntry
Private m_handlerCount As Long

' --- CDP method calls ---
Private m_CDPRequests() As CDPRequestEntry
Private m_CDPRequestCount As Long
Private m_CDPNextId As Long

' --- Script management ---
Private m_Scripts() As ScriptEntry
Private m_ScriptCount As Long
Private m_PendingScript As String
Private m_IsScriptPending As Boolean

' --- ExecuteScript state ---
Private m_IsExecuteScriptPending As Boolean
Private m_IsScriptRunning As Boolean
Public LastScriptResult As String

' --- Navigation state ---
Private m_IsNavigating As Boolean

' --- Capture state ---
Private m_pCaptureStream As LongPtr

' --- Initialization flag ---
Private m_Initialized As Boolean


' ==============================================
' Section 4: Lifecycle
' ==============================================

'=======================================================
' Sub: Class_Initialize
' Purpose: Create the handler dictionaries, the method-address cache and the shared stubs
'
' Description:
'   Runs BuildFuncPtrCache and allocates the QueryInterface and
'   AddRef/Release stubs, then sets m_Initialized.
'
' Usage:
'   Set WV2 = New WebView2   ' runs automatically
'=======================================================
Private Sub Class_Initialize()
    Set m_handlers = CreateObject("Scripting.Dictionary")
    m_handlers.CompareMode = 1  ' vbTextCompare

    Set m_fakeObjToKey = CreateObject("Scripting.Dictionary")

    Call BuildFuncPtrCache

    m_pStubQI = CreateStubThunk_QI()
    m_pStubAddRefRelease = CreateStubThunk_AddRefRelease()

    m_Initialized = True
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Release everything the instance still holds
'
' Description:
'   Calls Finalize (a no-op if Finalize already ran).
'
' Usage:
'   Set WV2 = Nothing   ' runs automatically
'=======================================================
Private Sub Class_Terminate()
    Call Finalize
End Sub


' ==============================================
' Section 5: Shared stubs
' ==============================================

'=======================================================
' Function: CreateStubThunk_QI
' Purpose: Build the shared QueryInterface stub
'
' Description:
'   Machine code 'mov eax, E_NOINTERFACE / ret': answers every IID with
'   E_NOINTERFACE. WebView2 still calls IUnknown::QueryInterface on a
'   handler, so the fake object needs a slot 0 that refuses cleanly.
'   The memory is VirtualAlloc'd as executable and freed in Finalize.
'
' Returns:
'   LongPtr - address of the stub, or 0 if VirtualAlloc failed.
'
' Usage:
'   m_pStubQI = CreateStubThunk_QI()
'=======================================================
Private Function CreateStubThunk_QI() As LongPtr
    ' mov eax, E_NOINTERFACE / ret
    Dim addr As LongPtr
    addr = VirtualAlloc(0, 16, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If addr = 0 Then Exit Function

    Dim b(7) As Byte
    b(0) = &HB8  ' mov eax, imm32
    Dim hr As Long: hr = E_NOINTERFACE
    CopyMemory b(1), hr, 4
    b(5) = &HC3  ' ret
    RtlMoveMemory addr, VarPtr(b(0)), 6

    CreateStubThunk_QI = addr
End Function

'=======================================================
' Function: CreateStubThunk_AddRefRelease
' Purpose: Build the shared AddRef / Release stub
'
' Description:
'   Machine code 'mov eax, 1 / ret': always returns 1, so no reference
'   counting is done on the fake handler objects (their memory is
'   managed by this class).
'
' Returns:
'   LongPtr - address of the stub, or 0 if VirtualAlloc failed.
'
' Usage:
'   m_pStubAddRefRelease = CreateStubThunk_AddRefRelease()
'=======================================================
Private Function CreateStubThunk_AddRefRelease() As LongPtr
    ' mov eax, 1 / ret
    Dim addr As LongPtr
    addr = VirtualAlloc(0, 16, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If addr = 0 Then Exit Function

    Dim b(7) As Byte
    b(0) = &HB8: b(1) = &H1: b(2) = &H0: b(3) = &H0: b(4) = &H0  ' mov eax, 1
    b(5) = &HC3  ' ret
    RtlMoveMemory addr, VarPtr(b(0)), 6

    CreateStubThunk_AddRefRelease = addr
End Function


' ==============================================
' Section 6: Function pointer cache
' ==============================================

'=======================================================
' Sub: BuildFuncPtrCache
' Purpose: Cache the code address of every Public method of this class
'
' Description:
'   Walks the class's own ITypeInfo (IDispatch::GetTypeInfo, then
'   GetTypeAttr / GetFuncDesc / GetDocumentation) and reads each
'   function's address from the instance vtable at FUNCDESC.oVft,
'   storing name -> address in m_funcPtrs. CreateHandlerVTable uses
'   these addresses as the jump targets of its thunks. Called from
'   Class_Initialize; Public only because it has to be.
'
' Usage:
'   WV2.BuildFuncPtrCache   ' normally only Class_Initialize calls it
'=======================================================
Public Sub BuildFuncPtrCache()
    Set m_funcPtrs = Nothing
    Set m_funcPtrs = CreateObject("Scripting.Dictionary")
    m_funcPtrs.CompareMode = 1

    Dim pDisp As LongPtr: pDisp = ObjPtr(Me)
    Dim pTInfo As LongPtr
    Dim hr As Long, res As Variant

    ' --- IDispatch::GetTypeInfo (vtable index 4) ---
    hr = CallCOM3(pDisp, 4, 0&, 0&, VarPtr(pTInfo))
    If hr <> 0 Then Exit Sub

    ' --- ITypeInfo::GetTypeAttr (vtable index 3) ---
    Dim pTypeAttr As LongPtr
    hr = CallCOM1(pTInfo, 3, VarPtr(pTypeAttr))
    If hr <> 0 Then GoTo Cleanup

    Dim uTypeAttr As TYPEATTR
    CopyMemory uTypeAttr, ByVal pTypeAttr, LenB(uTypeAttr)

    Dim pVTable As LongPtr
    CopyMemory pVTable, ByVal pDisp, LenB(pVTable)

    Dim i As Long
    For i = 0 To uTypeAttr.cFuncs - 1
        ' --- ITypeInfo::GetFuncDesc (vtable index 5) ---
        Dim pFuncDesc As LongPtr
        hr = CallCOM2(pTInfo, 5, CLng(i), VarPtr(pFuncDesc))
        If hr <> 0 Then GoTo NextFunc

        Dim uFuncDesc As FUNCDESC
        CopyMemory uFuncDesc, ByVal pFuncDesc, LenB(uFuncDesc)

        ' --- ITypeInfo::GetDocumentation (vtable index 12) ---
        Dim pBstr As LongPtr: pBstr = 0
        hr = CallCOM5(pTInfo, 12, uFuncDesc.memid, VarPtr(pBstr), 0, 0, 0)

        If hr = 0 And pBstr <> 0 Then
            Dim funcName As String
            funcName = PtrToStrW(pBstr)
            SysFreeString pBstr
            pBstr = 0

            Dim pRealAddr As LongPtr
            CopyMemory pRealAddr, ByVal (pVTable + uFuncDesc.oVft), LenB(pRealAddr)
            m_funcPtrs(funcName) = pRealAddr
        End If

        ' --- ITypeInfo::ReleaseFuncDesc (vtable index 20) ---
        CallCOM1V pTInfo, 20, pFuncDesc
NextFunc:
    Next i

    ' --- ITypeInfo::ReleaseTypeAttr (vtable index 19) ---
    CallCOM1V pTInfo, 19, pTypeAttr

Cleanup:
    ' --- ITypeInfo::Release (vtable index 2) ---
    CallCOM0V pTInfo, 2
End Sub

' --- DispCallFunc wrappers (used by BuildFuncPtrCache) ---

'=======================================================
' Function: CallCOM0V
' Purpose: Call a no-argument vtable method through DispCallFunc
'
' Description:
'   Used by BuildFuncPtrCache for ITypeInfo::Release.
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'
' Returns:
'   Long - DispCallFunc's HRESULT (the method's own result is discarded).
'
' Usage:
'   CallCOM0V pTInfo, 2   ' ITypeInfo::Release
'=======================================================
Private Function CallCOM0V(ByVal p As LongPtr, ByVal idx As Long) As Long
    Dim res As Variant
    CallCOM0V = DispCallFunc(p, idx * LenB(p), CC_STDCALL, vbLong, 0, 0, 0, res)
End Function

'=======================================================
' Function: CallCOM1
' Purpose: Call a one-argument vtable method through DispCallFunc
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'   a1 - the argument, passed as a pointer-sized value. Required.
'
' Returns:
'   Long - the method's HRESULT, or DispCallFunc's if the call failed.
'
' Usage:
'   hr = CallCOM1(pTInfo, 3, VarPtr(pTypeAttr))   ' GetTypeAttr
'=======================================================
Private Function CallCOM1(ByVal p As LongPtr, ByVal idx As Long, ByVal a1 As LongPtr) As Long
    Dim res As Variant
    Dim v(0) As Variant: v(0) = a1
    Dim t(0) As Integer: t(0) = vbLongPtr
    Dim vp(0) As LongPtr: vp(0) = VarPtr(v(0))
    CallCOM1 = DispCallFunc(p, idx * LenB(p), CC_STDCALL, vbLong, 1, t(0), vp(0), res)
    If CallCOM1 = 0 Then CallCOM1 = CLng(res)
End Function

'=======================================================
' Sub: CallCOM1V
' Purpose: Call a one-argument vtable method and ignore the result
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'   a1 - the argument, passed as a pointer-sized value. Required.
'
' Usage:
'   CallCOM1V pTInfo, 20, pFuncDesc   ' ReleaseFuncDesc
'=======================================================
Private Sub CallCOM1V(ByVal p As LongPtr, ByVal idx As Long, ByVal a1 As LongPtr)
    Dim res As Variant
    Dim v(0) As Variant: v(0) = a1
    Dim t(0) As Integer: t(0) = vbLongPtr
    Dim vp(0) As LongPtr: vp(0) = VarPtr(v(0))
    DispCallFunc p, idx * LenB(p), CC_STDCALL, vbLong, 1, t(0), vp(0), res
End Sub

'=======================================================
' Function: CallCOM2
' Purpose: Call a two-argument (Long, LongPtr) vtable method through DispCallFunc
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'   a1 - first argument (Long). Required.
'   a2 - second argument (LongPtr). Required.
'
' Returns:
'   Long - the method's HRESULT, or DispCallFunc's if the call failed.
'
' Usage:
'   hr = CallCOM2(pTInfo, 5, i, VarPtr(pFuncDesc))   ' GetFuncDesc
'=======================================================
Private Function CallCOM2(ByVal p As LongPtr, ByVal idx As Long, _
    ByVal a1 As Long, ByVal a2 As LongPtr) As Long
    Dim res As Variant
    Dim v(1) As Variant: v(0) = a1: v(1) = a2
    Dim t(1) As Integer: t(0) = vbLong: t(1) = vbLongPtr
    Dim vp(1) As LongPtr: vp(0) = VarPtr(v(0)): vp(1) = VarPtr(v(1))
    CallCOM2 = DispCallFunc(p, idx * LenB(p), CC_STDCALL, vbLong, 2, t(0), vp(0), res)
    If CallCOM2 = 0 Then CallCOM2 = CLng(res)
End Function

'=======================================================
' Function: CallCOM3
' Purpose: Call a three-argument (Long, Long, LongPtr) vtable method through DispCallFunc
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'   a1 - first argument (Long). Required.
'   a2 - second argument (Long). Required.
'   a3 - third argument (LongPtr). Required.
'
' Returns:
'   Long - the method's HRESULT, or DispCallFunc's if the call failed.
'
' Usage:
'   hr = CallCOM3(pDisp, 4, 0&, 0&, VarPtr(pTInfo))   ' GetTypeInfo
'=======================================================
Private Function CallCOM3(ByVal p As LongPtr, ByVal idx As Long, _
    ByVal a1 As Long, ByVal a2 As Long, ByVal a3 As LongPtr) As Long
    Dim res As Variant
    Dim v(2) As Variant: v(0) = a1: v(1) = a2: v(2) = a3
    Dim t(2) As Integer: t(0) = vbLong: t(1) = vbLong: t(2) = vbLongPtr
    Dim vp(2) As LongPtr: vp(0) = VarPtr(v(0)): vp(1) = VarPtr(v(1)): vp(2) = VarPtr(v(2))
    CallCOM3 = DispCallFunc(p, idx * LenB(p), CC_STDCALL, vbLong, 3, t(0), vp(0), res)
    If CallCOM3 = 0 Then CallCOM3 = CLng(res)
End Function

'=======================================================
' Function: CallCOM5
' Purpose: Call a five-argument (Long, then 4 x LongPtr) vtable method through DispCallFunc
'
' Parameters:
'   p - interface pointer. Required.
'   idx - vtable slot. Required.
'   a1 - first argument (Long). Required.
'   a2 - second argument (LongPtr). Required.
'   a3 - third argument (LongPtr). Required.
'   a4 - fourth argument (LongPtr). Required.
'   a5 - fifth argument (LongPtr). Required.
'
' Returns:
'   Long - the method's HRESULT, or DispCallFunc's if the call failed.
'
' Usage:
'   hr = CallCOM5(pTInfo, 12, memid, VarPtr(pBstr), 0, 0, 0)   ' GetDocumentation
'=======================================================
Private Function CallCOM5(ByVal p As LongPtr, ByVal idx As Long, _
    ByVal a1 As Long, ByVal a2 As LongPtr, _
    ByVal a3 As LongPtr, ByVal a4 As LongPtr, ByVal a5 As LongPtr) As Long
    Dim res As Variant
    Dim v(4) As Variant: v(0) = a1: v(1) = a2: v(2) = a3: v(3) = a4: v(4) = a5
    Dim t(4) As Integer
    t(0) = vbLong: t(1) = vbLongPtr: t(2) = vbLongPtr: t(3) = vbLongPtr: t(4) = vbLongPtr
    Dim vp(4) As LongPtr
    vp(0) = VarPtr(v(0)): vp(1) = VarPtr(v(1)): vp(2) = VarPtr(v(2))
    vp(3) = VarPtr(v(3)): vp(4) = VarPtr(v(4))
    CallCOM5 = DispCallFunc(p, idx * LenB(p), CC_STDCALL, vbLong, 5, t(0), vp(0), res)
    If CallCOM5 = 0 Then CallCOM5 = CLng(res)
End Function


' ==============================================
' Section 7: Handler VTable + thunk generation
' ==============================================

'=======================================================
' Function: CreateHandlerVTable
' Purpose: Build the COM callback vtable and thunk for a Public method
'
' Description:
'   Looks up methodName's address in m_funcPtrs and allocates one
'   80-byte executable block: a 4-slot vtable (32 bytes) followed by
'   the thunk (48 bytes). VTable layout (8 bytes per slot):
'     [0] QueryInterface -> m_pStubQI
'     [1] AddRef         -> m_pStubAddRefRelease
'     [2] Release        -> m_pStubAddRefRelease
'     [3] Invoke         -> thunk
'   The thunk receives the COM call (this, arg1, arg2, arg3), shifts
'   the arguments one register right to (ObjPtr(Me), this, arg1,
'   arg2) and jumps to the VBA method. Limit: at most 3 arguments
'   (4 registers).
'
' Parameters:
'   methodName - name of a Public method of this class. Required.
'
' Returns:
'   LongPtr - address of the vtable (start of the block), or 0 if the
'     method is unknown or the allocation failed.
'
' Usage:
'   vtbl = CreateHandlerVTable("Invoke_CDPMethodCompleted")
'=======================================================
Private Function CreateHandlerVTable(ByVal methodName As String) As LongPtr

    If Not m_funcPtrs.Exists(methodName) Then
        'Debug.Print "CreateHandlerVTable: method not found - " & methodName
        Exit Function
    End If

    Dim pFunc As LongPtr
    pFunc = m_funcPtrs(methodName)
    If pFunc = 0 Then Exit Function

    ' Allocate one block: vtable(32) + thunk(48) = 80 bytes
    Dim blockAddr As LongPtr
    blockAddr = VirtualAlloc(0, 80, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If blockAddr = 0 Then Exit Function

    Dim vtblAddr As LongPtr:  vtblAddr = blockAddr
    Dim thunkAddr As LongPtr: thunkAddr = blockAddr + 32

    ' --- Build the thunk (x64 machine code) ---
    Dim b(47) As Byte, i As Long
    ' mov r9, r8       (arg2 -> slot3)
    b(i) = &H4D: b(i + 1) = &H89: b(i + 2) = &HC1: i = i + 3
    ' mov r8, rdx      (arg1 -> slot2)
    b(i) = &H49: b(i + 1) = &H89: b(i + 2) = &HD0: i = i + 3
    ' mov rdx, rcx     (this -> slot1)
    b(i) = &H48: b(i + 1) = &H89: b(i + 2) = &HCA: i = i + 3
    ' mov rcx, imm64   (ObjPtr(Me) -> slot0)
    b(i) = &H48: b(i + 1) = &HB9: i = i + 2
    Dim mePtr As LongPtr: mePtr = ObjPtr(Me)
    CopyMemory b(i), mePtr, 8: i = i + 8
    ' mov rax, imm64   (pFunc)
    b(i) = &H48: b(i + 1) = &HB8: i = i + 2
    CopyMemory b(i), pFunc, 8: i = i + 8
    ' jmp rax
    b(i) = &HFF: b(i + 1) = &HE0: i = i + 2

    RtlMoveMemory thunkAddr, VarPtr(b(0)), CLngPtr(i)

    ' --- Build the VTable ---
    RtlMoveMemory vtblAddr + 0, VarPtr(m_pStubQI), 8
    RtlMoveMemory vtblAddr + 8, VarPtr(m_pStubAddRefRelease), 8
    RtlMoveMemory vtblAddr + 16, VarPtr(m_pStubAddRefRelease), 8
    RtlMoveMemory vtblAddr + 24, VarPtr(thunkAddr), 8

    CreateHandlerVTable = vtblAddr
End Function

'=======================================================
' Function: AllocFakeObj
' Purpose: Allocate the fake COM object that points at a handler vtable
'
' Description:
'   An 8-byte block holding only the vtable pointer; its address is
'   what gets passed to WebView2 as the COM handler object.
'
' Parameters:
'   vtblAddr - vtable from CreateHandlerVTable. Required.
'
' Returns:
'   LongPtr - address of the fake object, or 0 if VirtualAlloc failed.
'
' Usage:
'   fakeObj = AllocFakeObj(vtbl)
'=======================================================
Private Function AllocFakeObj(ByVal vtblAddr As LongPtr) As LongPtr
    Dim p As LongPtr
    p = VirtualAlloc(0, 8, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If p = 0 Then Exit Function
    RtlMoveMemory p, VarPtr(vtblAddr), 8
    AllocFakeObj = p
End Function

'=======================================================
' Sub: FreeHandlerMemory
' Purpose: Free a handler's fake object and vtable/thunk block
'
' Parameters:
'   vtblBlock - vtable/thunk block; set to 0 once freed. Required.
'   fakeObj - fake object; set to 0 once freed. Required.
'
' Usage:
'   FreeHandlerMemory .vtblBlock, .fakeObj
'=======================================================
Private Sub FreeHandlerMemory(ByRef vtblBlock As LongPtr, ByRef fakeObj As LongPtr)
    If fakeObj <> 0 Then VirtualFree fakeObj, 0, MEM_RELEASE: fakeObj = 0
    If vtblBlock <> 0 Then VirtualFree vtblBlock, 0, MEM_RELEASE: vtblBlock = 0
End Sub


' ==============================================
' Section 8: Unified event registration system
' ==============================================
'
' How to use:
'   Register: key = AddEventHandler(pInterface, addIdx, removeIdx, "Invoke_XXX", "MyKey")
'   Remove:   RemoveEventHandler "MyKey"
'   Check:    If HasEventHandler("MyKey") Then ...
'
' One-shot callbacks (no add_/remove_):
'   fakeObj = EnsureCallbackHandler("__exec_script", "Invoke_ExecuteScript")
'

'=======================================================
' Function: AddEventHandler
' Purpose: Register a Public Invoke_* method as a COM event handler
'
' Description:
'   Builds a handler for callbackMethod and calls the interface's
'   add_Xxx method (vtable slot addIndex); the returned token and
'   removeIndex are kept so RemoveEventHandler / Finalize can call
'   remove_Xxx later. Fails (returns "") on a null interface, a key
'   that is already registered, or an HRESULT other than 0.
'
' Parameters:
'   pInterface - COM interface pointer that raises the event. Required.
'   addIndex - vtable index of add_Xxx. Required.
'   removeIndex - vtable index of remove_Xxx. Required.
'   callbackMethod - name of the VBA callback method. Required.
'   Key - management key. Default: "" (callbackMethod is used).
'
' Returns:
'   String - the registered key, or "" on failure.
'
' Usage:
'   key = WV2.AddEventHandler(pWV, 7, 8, "Invoke_NavigationStarting", "MyKey")
'=======================================================
Public Function AddEventHandler( _
    ByVal pInterface As LongPtr, _
    ByVal addIndex As Long, _
    ByVal removeIndex As Long, _
    ByVal callbackMethod As String, _
    Optional ByVal Key As String = "") As String

    If pInterface = 0 Then
        'Debug.Print "AddEventHandler: interface is null"
        Exit Function
    End If

    If Key = "" Then Key = callbackMethod

    ' Reject a duplicate key
    If m_handlers.Exists(Key) Then
        'Debug.Print "AddEventHandler: duplicate key - " & Key
        Exit Function
    End If

    ' Build the handler
    Dim vtbl As LongPtr: vtbl = CreateHandlerVTable(callbackMethod)
    If vtbl = 0 Then Exit Function
    Dim fakeObj As LongPtr: fakeObj = AllocFakeObj(vtbl)
    If fakeObj = 0 Then
        VirtualFree vtbl, 0, MEM_RELEASE
        Exit Function
    End If

    ' Register it with COM
    Dim token As LongPtr
    Dim hr As Long
    hr = dcf(pInterface, addIndex, callbackMethod, fakeObj, VarPtr(token))

    If hr <> 0 Then
        'Debug.Print "AddEventHandler: registration failed - " & Key & " hr=&H" & Hex(hr)
        FreeHandlerMemory vtbl, fakeObj
        Exit Function
    End If

    ' Add the entry
    m_handlerCount = m_handlerCount + 1
    ReDim Preserve m_handlerData(0 To m_handlerCount - 1)
    Dim idx As Long: idx = m_handlerCount - 1

    With m_handlerData(idx)
        .Key = Key
        .vtblBlock = vtbl
        .fakeObj = fakeObj
        .isEvent = True
        .pInterface = pInterface
        .removeIndex = removeIndex
        .token = token
        .pExtraRelease = 0
        .active = True
    End With

    m_handlers(Key) = idx
    m_fakeObjToKey(CStr(fakeObj)) = Key

    'Debug.Print "Event Registered: " & Key & " on &H" & Hex(pInterface)
    AddEventHandler = Key
End Function

'=======================================================
' Function: RemoveEventHandler
' Purpose: Unregister a handler by key and free its memory
'
' Description:
'   Calls remove_Xxx for event handlers, releases any extra COM
'   pointer (a DevTools event receiver), drops the reverse lookup and
'   frees the fake object and thunk.
'
' Parameters:
'   Key - key the handler was registered under. Required.
'
' Returns:
'   Long - the remove_ HRESULT (0 on success), -1 if the key is not
'     registered, 0 for a handler without remove_.
'
' Usage:
'   hr = WV2.RemoveEventHandler("MyKey")
'=======================================================
Public Function RemoveEventHandler(ByVal Key As String) As Long
    If Not m_handlers.Exists(Key) Then
        'Debug.Print "RemoveEventHandler: not registered - " & Key
        RemoveEventHandler = -1
        Exit Function
    End If

    Dim idx As Long: idx = m_handlers(Key)

    With m_handlerData(idx)
        If Not .active Then Exit Function

        ' Call remove_ on the COM interface
        If .isEvent And .pInterface <> 0 Then
            Dim hr As Long
            hr = dcf(.pInterface, .removeIndex, "remove_" & Key, .token)
            RemoveEventHandler = hr
            If hr <> 0 Then
                'Debug.Print "RemoveEventHandler: remove failed - " & Key & " hr=&H" & Hex(hr)
            End If
        End If

        ' Release the extra COM pointer
        If .pExtraRelease <> 0 Then
            dcf .pExtraRelease, 2, "Release_extra"
            .pExtraRelease = 0
        End If

        ' Drop it from the reverse lookup
        Dim fakeObjKey As String: fakeObjKey = CStr(.fakeObj)
        If m_fakeObjToKey.Exists(fakeObjKey) Then m_fakeObjToKey.Remove fakeObjKey

        ' Free the memory
        FreeHandlerMemory .vtblBlock, .fakeObj
        .active = False
        .pInterface = 0
        .token = 0
    End With

    m_handlers.Remove Key
    'Debug.Print "Event Removed: " & Key
End Function

'=======================================================
' Function: HasEventHandler
' Purpose: Check whether a key is registered
'
' Parameters:
'   Key - handler key. Required.
'
' Returns:
'   Boolean - True if registered.
'
' Usage:
'   If WV2.HasEventHandler("WV.NavigationStarting") Then ...
'=======================================================
Public Function HasEventHandler(ByVal Key As String) As Boolean
    HasEventHandler = m_handlers.Exists(Key)
End Function

'=======================================================
' Function: EnsureCallbackHandler
' Purpose: Get, or create, a reusable one-shot completion handler
'
' Description:
'   For completion callbacks that have no add_/remove_ (environment
'   and controller creation, AddScript, ExecuteScript,
'   CapturePreview). Created on first use and cached under Key.
'
' Parameters:
'   Key - cache key, e.g. "__exec_script". Required.
'   callbackMethod - name of the VBA callback method. Required.
'
' Returns:
'   LongPtr - the fake handler object, or 0 on failure.
'
' Usage:
'   fakeObj = EnsureCallbackHandler("__exec_script", "Invoke_ExecuteScript")
'=======================================================
Private Function EnsureCallbackHandler( _
    ByVal Key As String, ByVal callbackMethod As String) As LongPtr

    ' Reuse the handler if it already exists
    If m_handlers.Exists(Key) Then
        Dim existIdx As Long: existIdx = m_handlers(Key)
        If m_handlerData(existIdx).active Then
            EnsureCallbackHandler = m_handlerData(existIdx).fakeObj
            Exit Function
        End If
    End If

    ' Create a new one
    Dim vtbl As LongPtr: vtbl = CreateHandlerVTable(callbackMethod)
    If vtbl = 0 Then Exit Function
    Dim fakeObj As LongPtr: fakeObj = AllocFakeObj(vtbl)
    If fakeObj = 0 Then
        VirtualFree vtbl, 0, MEM_RELEASE
        Exit Function
    End If

    m_handlerCount = m_handlerCount + 1
    ReDim Preserve m_handlerData(0 To m_handlerCount - 1)
    Dim idx As Long: idx = m_handlerCount - 1

    With m_handlerData(idx)
        .Key = Key
        .vtblBlock = vtbl
        .fakeObj = fakeObj
        .isEvent = False
        .active = True
    End With

    m_handlers(Key) = idx
    m_fakeObjToKey(CStr(fakeObj)) = Key

    EnsureCallbackHandler = fakeObj
End Function

'=======================================================
' Function: LookupKeyByFakeObj
' Purpose: Find a handler's key from its fake object address
'
' Parameters:
'   fakeObj - fake object address (pThis in a callback). Required.
'
' Returns:
'   String - the key, or "" if unknown.
'
' Usage:
'   Key = LookupKeyByFakeObj(pThis)
'=======================================================
Private Function LookupKeyByFakeObj(ByVal fakeObj As LongPtr) As String
    Dim k As String: k = CStr(fakeObj)
    If m_fakeObjToKey.Exists(k) Then
        LookupKeyByFakeObj = m_fakeObjToKey(k)
    End If
End Function


' ==============================================
' Section 9: WebView2 lifecycle
' ==============================================

'=======================================================
' Sub: CreateWebView2Environment
' Purpose: Start creating the WebView2 environment inside a Frame
'
' Description:
'   Asynchronous. Records the Frame and its hWnd, then calls
'   CreateCoreWebView2EnvironmentWithOptions with the user-data
'   folder from GetUserDataFolder. Invoke_EnvironmentCompleted
'   then creates the controller, and Invoke_ControllerCompleted
'   registers the handlers and navigates to GetUserformURL.
'
' Parameters:
'   TargetFrame - MSForms Frame that hosts the browser. Required.
'
' Usage:
'   WV2.CreateWebView2Environment Frame1
'=======================================================
Public Sub CreateWebView2Environment(ByVal TargetFrame As MSForms.Frame)

    Set m_targetFrame = TargetFrame
    Dim TargetCtrl As MSForms.Control
    Set TargetCtrl = m_targetFrame
    m_targetHWnd = TargetCtrl.[_GethWnd]
'    TargetFrame.parent.Hide
    ' Callback for when the environment has been created
    Dim fakeObj As LongPtr
    fakeObj = EnsureCallbackHandler("__env_completed", "Invoke_EnvironmentCompleted")
    If fakeObj = 0 Then
        'Debug.Print "Failed to create Environment Handler"
        Exit Sub
    End If

    Dim userDataPath As String: userDataPath = GetUserDataFolder()
'    If Dir("C:\Temp", vbDirectory) = "" Then MkDir "C:\Temp"

    Dim hr As Long
    hr = CreateCoreWebView2EnvironmentWithOptions(0, StrPtr(userDataPath), 0, fakeObj)

    If hr <> S_OK Then
        'Debug.Print "CreateCoreWebView2EnvironmentWithOptions failed. hr=&H" & Hex(hr)
    Else
        'Debug.Print "Environment creation started..."
    End If
End Sub



'MIDL_INTERFACE ("b96d755e-0319-4e92-a296-23436f46a1fc")
'ICoreWebView2Environment:  Public IUnknown
'{
'public:
'3
'    virtual HRESULT STDMETHODCALLTYPE CreateCoreWebView2Controller(
'        HWND parentWindow,
'        ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *handler) = 0;
' [VBA-Utilities] Dead upstream code, commented out: this private function is never
' called (the live path is StartControllerCreation) and it references two
' undefined names (targetHWnd, m_fakeObj_ctrl), which fails compilation
' under Option Explicit.
'Private Function Environment_CreateCoreWebView2Controller(ByVal parentWindow As LongPtr)
'    Call StartControllerCreation
'    'm_fakeObj_ctrl = CreateWebView2Handler("Invoke_ControllerCompleted")
'    'Debug.Print "Target HWND: &H" & Hex(targetHWnd)
'    Dim hr As Long
'    hr = dcf(m_pEnv, 3, "CreateCoreWebView2Controller", targetHWnd, m_fakeObj_ctrl)
'    If hr = 0 Then
'        'Debug.Print "Controller creation requested..."
'    Else
'        'Debug.Print "Failed to call CreateCoreWebView2Controller. hr: &H" & Hex(hr)
'    End If
'End Function
'4
'    virtual HRESULT STDMETHODCALLTYPE CreateWebResourceResponse(
'        /* [in] */ IStream *content,
'        /* [in] */ int StatusCode,
'        /* [in] */ LPCWSTR reasonPhrase,
'        /* [in] */ LPCWSTR headers,
'        /* [retval][out] */ ICoreWebView2WebResourceResponse **response) = 0;

'=======================================================
' Function: Environment_CreateWebResourceResponse
' Purpose: Call ICoreWebView2Environment::CreateWebResourceResponse
'
' Description:
'   Slot 4. As written it discards both the HRESULT and the
'   response pointer (the return value is never assigned), so it
'   currently returns Empty.
'
' Parameters:
'   pContent - IStream with the response body, or 0. Required.
'   StatusCode - HTTP status code. Required.
'   resasonPhrase - HTTP reason phrase (sic). Required.
'   headers - HTTP response headers. Required.
'
' Returns:
'   Variant - Empty (see Description).
'
' Usage:
'   WV2.Environment_CreateWebResourceResponse pStream, 200, "OK", ""
'=======================================================
Public Function Environment_CreateWebResourceResponse(ByVal pContent As LongPtr, ByVal StatusCode As Long, ByVal resasonPhrase As String, ByVal headers As String) As Variant
    Dim pResponse As LongPtr
    Dim hr As Long
    hr = dcf(m_pEnv, 4, "CreateWebResourceResponse", pContent, StatusCode, StrPtr(resasonPhrase), StrPtr(headers), VarPtr(pResponse))
    
End Function

'5
'    virtual /* [propget] */ HRESULT STDMETHODCALLTYPE get_BrowserVersionString(
'        /* [retval][out] */ LPWSTR *versionInfo) = 0;

'=======================================================
' Property Get: Environment_BrowserVersionString
' Purpose: Version string of the WebView2 runtime
'
' Description:
'   ICoreWebView2Environment::get_BrowserVersionString (slot 5).
'
' Returns:
'   String - e.g. "120.0.2210.91".
'
' Usage:
'   Debug.Print WV2.Environment_BrowserVersionString
'=======================================================
Public Property Get Environment_BrowserVersionString() As String
    Dim versionInfo As LongPtr
    Dim hr As Long
    hr = dcf(m_pEnv, 5, "Environment_get_BrowserVersionString", VarPtr(versionInfo))
    Environment_BrowserVersionString = PtrToStrW(versionInfo)
End Property
'6
'    virtual HRESULT STDMETHODCALLTYPE add_NewBrowserVersionAvailable(
'        /* [in] */ ICoreWebView2NewBrowserVersionAvailableEventHandler *eventHandler,
'        /* [out] */ EventRegistrationToken *token) = 0;
' [VBA-Utilities] Dead upstream code, commented out: RegisterHandlerEx is not
' defined anywhere, which fails compilation under Option Explicit.
'Public Function Environment_add_NewBrowserVersionAvailable() As Long
'    Environment_add_NewBrowserVersionAvailable = RegisterHandlerEx(m_pEnv, 6, "Invoke_Environment_NewBrowserVersionAvailable")
'End Function
' [VBA-Utilities] Dead upstream code, commented out: raises the undeclared event
' EnvironmentNewBrowserVersionAvailable ("event not found" on compile).
' Its only registration site (Environment_add_NewBrowserVersionAvailable)
' is itself dead and already commented out above.
'Public Function Invoke_Environment_NewBrowserVersionAvailable(ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
'    RaiseEvent EnvironmentNewBrowserVersionAvailable
'    Invoke_Environment_NewBrowserVersionAvailable = 0
'End Function
'7
'    virtual HRESULT STDMETHODCALLTYPE remove_NewBrowserVersionAvailable(
'        /* [in] */ EventRegistrationToken token) = 0;
'
' [VBA-Utilities] Dead upstream code, commented out: references undefined names
' (remove_Handler, m_tokens) and fails compilation under Option Explicit.
'Public Function remove_Environment_NewBrowserVersionAvailable(token As Long) As Long
'    remove_Environment_NewBrowserVersionAvailable = remove_Handler(Me, 7, m_tokens(6), "remove_Environment_NewBrowserVersionAvailable")
'End Function
'};





'=======================================================
' Sub: Invoke_EnvironmentCompleted
' Purpose: Callback: the environment has been created
'
' Description:
'   Keeps and AddRefs the environment, then starts controller
'   creation. Called by WebView2 through the thunk.
'
' Parameters:
'   pHandlerThis - the fake handler object (supplied by the thunk).
'   errorCode - HRESULT of environment creation; non-zero aborts.
'   pEnvironment - the ICoreWebView2Environment.
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Sub Invoke_EnvironmentCompleted( _
    ByVal pHandlerThis As LongPtr, _
    ByVal errorCode As LongPtr, _
    ByVal pEnvironment As LongPtr)

    If errorCode <> 0 Then
        'Debug.Print "Environment Failed. HRESULT=&H" & Hex(errorCode)
        Exit Sub
    End If

    m_pEnv = pEnvironment
    ' AddRef so that the VBA side holds its own reference
    dcf m_pEnv, 1, "Env.AddRef"
    'Debug.Print "Environment Ready: &H" & Hex(m_pEnv)

    Call StartControllerCreation
End Sub

'=======================================================
' Sub: StartControllerCreation
' Purpose: Ask the environment to create the controller in the target window
'
' Description:
'   ICoreWebView2Environment::CreateCoreWebView2Controller (slot 3)
'   with m_targetHWnd; completes in Invoke_ControllerCompleted.
'
' Usage:
'   Call StartControllerCreation
'=======================================================
Private Sub StartControllerCreation()
    Dim fakeObj As LongPtr
    fakeObj = EnsureCallbackHandler("__ctrl_completed", "Invoke_ControllerCompleted")
    If fakeObj = 0 Then Exit Sub

    'Debug.Print "Target HWND: &H" & Hex(m_targetHWnd)

    Dim hr As Long
    hr = dcf(m_pEnv, 3, "CreateCoreWebView2Controller", m_targetHWnd, fakeObj)

    If hr = 0 Then
        'Debug.Print "Controller creation requested..."
    Else
        'Debug.Print "Controller creation failed. hr=&H" & Hex(hr)
    End If
End Sub

'=======================================================
' Sub: Invoke_ControllerCompleted
' Purpose: Callback: the controller is ready; finish setting up the browser
'
' Description:
'   Keeps the controller, makes it visible, sizes it to the Frame,
'   gets ICoreWebView2 and its Settings, registers the default event
'   handlers and navigates to GetUserformURL.
'
' Parameters:
'   pHandlerThis - the fake handler object (supplied by the thunk).
'   errorCode - HRESULT of controller creation; non-zero aborts.
'   pController - the ICoreWebView2Controller.
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Sub Invoke_ControllerCompleted( _
    ByVal pHandlerThis As LongPtr, _
    ByVal errorCode As LongPtr, _
    ByVal pController As LongPtr)

    If errorCode <> 0 Or pController = 0 Then
        'Debug.Print "Controller Error: &H" & Hex(errorCode)
        Exit Sub
    End If

    ' --- 1. Keep the Controller ---
    m_pController = pController
    dcf m_pController, 1, "Controller.AddRef"

    ' --- 2. Make it visible (put_IsVisible: Index 4) ---
    dcf m_pController, 4, "put_IsVisible", 1&

    ' --- 3. Set the size (put_Bounds: Index 6) ---
    Dim L(3) As Long
    L(0) = 0: L(1) = 0
    L(2) = PtsToPx(m_targetFrame.InsideWidth, False)
    L(3) = PtsToPx(m_targetFrame.InsideHeight, True)
    dcf m_pController, 6, "put_Bounds", VarPtr(L(0))

    ' --- 4. Get the WebView2 core (ICoreWebView2) ---
    Dim pWV As LongPtr
    dcf m_pController, 25, "get_CoreWebView2", VarPtr(pWV)
    m_pWebView = pWV
    If m_pWebView = 0 Then
        'Debug.Print "Failed to get ICoreWebView2"
        Exit Sub
    End If
    ' get_ returns an already AddRef'd pointer, so no extra AddRef is needed

    ' --- 5. Get Settings ---
    dcf m_pWebView, 3, "get_Settings", VarPtr(m_pSettings)

    ' --- 6. Register event handlers ---
    Call RegisterDefaultHandlers

    ' --- 7. Navigate to the start page (upstream: a test page) ---
    'Debug.Print "Navigating to Google..."
    dcf m_pWebView, 5, "Navigate", StrPtr(GetUserformURL())

    DoEvents
End Sub

























' ==============================================
' Section 10: ICoreWebView2Controller
' ==============================================

' MIDL_INTERFACE("4d00c0d1-9434-4eb6-8078-8697a560334f")
' VTable Layout (IUnknown=0,1,2):
'  3: get_IsVisible        4: put_IsVisible
'  5: get_Bounds            6: put_Bounds
'  7: get_ZoomFactor        8: put_ZoomFactor
'  9: add_ZoomFactorChanged 10: remove_ZoomFactorChanged
' 11: SetBoundsAndZoomFactor
' 12: MoveFocus
' 13: add_MoveFocusRequested 14: remove_MoveFocusRequested
' 15: add_GotFocus           16: remove_GotFocus
' 17: add_LostFocus          18: remove_LostFocus
' 19: add_AcceleratorKeyPressed 20: remove_AcceleratorKeyPressed
' 21: get_ParentWindow       22: put_ParentWindow
' 23: NotifyParentWindowPositionChanged
' 24: Close
' 25: get_CoreWebView2

' --- Properties ---

'=======================================================
' Property Get: Controller_IsVisible
' Purpose: Whether the browser is visible
'
' Description:
'   ICoreWebView2Controller::get_IsVisible (slot 3).
'
' Returns:
'   Boolean - True if visible.
'
' Usage:
'   If WV2.Controller_IsVisible Then ...
'=======================================================
Public Property Get Controller_IsVisible() As Boolean
    Controller_IsVisible = GetBoolProperty(m_pController, 3)
End Property

'=======================================================
' Property Let: Controller_IsVisible
' Purpose: Show or hide the browser
'
' Description:
'   ICoreWebView2Controller::put_IsVisible (slot 4).
'
' Parameters:
'   Value - True to show. Required.
'
' Usage:
'   WV2.Controller_IsVisible = False
'=======================================================
Public Property Let Controller_IsVisible(ByVal Value As Boolean)
    LetBoolProperty m_pController, 4, Value
End Property

'=======================================================
' Function: Controller_get_Bounds
' Purpose: Read the browser's bounds rectangle in pixels
'
' Description:
'   ICoreWebView2Controller::get_Bounds (slot 5).
'
' Parameters:
'   L - Long array (0 To 3) filled with left, top, right, bottom. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   Dim r(3) As Long: hr = WV2.Controller_get_Bounds(r)
'=======================================================
Public Function Controller_get_Bounds(L() As Long) As Long
    Controller_get_Bounds = dcf(m_pController, 5, "get_Bounds", VarPtr(L(0)))
End Function

'=======================================================
' Function: Controller_put_Bounds
' Purpose: Set the browser's bounds rectangle in pixels
'
' Description:
'   ICoreWebView2Controller::put_Bounds (slot 6).
'
' Parameters:
'   L - Long array (0 To 3): left, top, right, bottom. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   hr = WV2.Controller_put_Bounds(r)
'=======================================================
Public Function Controller_put_Bounds(L() As Long) As Long
    Controller_put_Bounds = dcf(m_pController, 6, "put_Bounds", VarPtr(L(0)))
End Function

'=======================================================
' Property Get: Controller_ZoomFactor
' Purpose: Current zoom factor
'
' Description:
'   ICoreWebView2Controller::get_ZoomFactor (slot 7).
'
' Returns:
'   Double - 1.0 = 100%.
'
' Usage:
'   z = WV2.Controller_ZoomFactor
'=======================================================
Public Property Get Controller_ZoomFactor() As Double
    Dim zf As Double
    dcf m_pController, 7, "get_ZoomFactor", VarPtr(zf)
    Controller_ZoomFactor = zf
End Property

'=======================================================
' Property Let: Controller_ZoomFactor
' Purpose: Set the zoom factor
'
' Description:
'   ICoreWebView2Controller::put_ZoomFactor (slot 8).
'
' Parameters:
'   zf - zoom factor, 1.0 = 100%. Required.
'
' Usage:
'   WV2.Controller_ZoomFactor = 1.25
'=======================================================
Public Property Let Controller_ZoomFactor(ByVal zf As Double)
    dcf m_pController, 8, "put_ZoomFactor", zf
End Property

'=======================================================
' Property Get: Controller_ParentWindow
' Purpose: Window handle the browser is parented to
'
' Description:
'   ICoreWebView2Controller::get_ParentWindow (slot 21).
'
' Returns:
'   LongPtr - the parent hWnd.
'
' Usage:
'   h = WV2.Controller_ParentWindow
'=======================================================
Public Property Get Controller_ParentWindow() As LongPtr
    Dim pw As LongPtr
    dcf m_pController, 21, "get_ParentWindow", VarPtr(pw)
    Controller_ParentWindow = pw
End Property

'=======================================================
' Property Let: Controller_ParentWindow
' Purpose: Re-parent the browser to another window
'
' Description:
'   ICoreWebView2Controller::put_ParentWindow (slot 22).
'
' Parameters:
'   pw - new parent hWnd. Required.
'
' Usage:
'   WV2.Controller_ParentWindow = hWndNew
'=======================================================
Public Property Let Controller_ParentWindow(ByVal pw As LongPtr)
    dcf m_pController, 22, "put_ParentWindow", pw
End Property

' --- Methods ---

'=======================================================
' Function: Controller_SetBoundsAndZoomFactor
' Purpose: Set bounds and zoom factor in one call
'
' Description:
'   ICoreWebView2Controller::SetBoundsAndZoomFactor (slot 11).
'
' Parameters:
'   Left - left edge in pixels. Required.
'   Top - top edge in pixels. Required.
'   Right - right edge in pixels. Required.
'   Bottom - bottom edge in pixels. Required.
'   zoomFactor - zoom factor, 1.0 = 100%. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   hr = WV2.Controller_SetBoundsAndZoomFactor(0, 0, 800, 600, 1#)
'=======================================================
Public Function Controller_SetBoundsAndZoomFactor( _
    ByVal Left As Long, ByVal Top As Long, _
    ByVal Right As Long, ByVal Bottom As Long, _
    ByVal zoomFactor As Double) As Long
    Dim bounds(3) As Long
    bounds(0) = Left: bounds(1) = Top: bounds(2) = Right: bounds(3) = Bottom
    Controller_SetBoundsAndZoomFactor = dcf(m_pController, 11, _
        "SetBoundsAndZoomFactor", VarPtr(bounds(0)), zoomFactor)
End Function

'=======================================================
' Function: Controller_MoveFocus
' Purpose: Move keyboard focus into the browser
'
' Description:
'   ICoreWebView2Controller::MoveFocus (slot 12).
'
' Parameters:
'   reason - COREWEBVIEW2_MOVE_FOCUS_REASON value. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.Controller_MoveFocus COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC
'=======================================================
Public Function Controller_MoveFocus(ByVal reason As COREWEBVIEW2_MOVE_FOCUS_REASON) As Long
    Controller_MoveFocus = dcf(m_pController, 12, "MoveFocus", reason)
End Function

'=======================================================
' Sub: Controller_NotifyParentWindowPositionChanged
' Purpose: Tell WebView2 the parent window has moved
'
' Description:
'   ICoreWebView2Controller::NotifyParentWindowPositionChanged (slot 23).
'
' Usage:
'   WV2.Controller_NotifyParentWindowPositionChanged
'=======================================================
Public Sub Controller_NotifyParentWindowPositionChanged()
    dcf m_pController, 23, "NotifyParentWindowPositionChanged"
End Sub

'=======================================================
' Sub: Controller_Close
' Purpose: Close the controller (and the browser)
'
' Description:
'   ICoreWebView2Controller::Close (slot 24). Finalize also does this.
'
' Usage:
'   WV2.Controller_Close
'=======================================================
Public Sub Controller_Close()
    dcf m_pController, 24, "Close"
End Sub

'=======================================================
' Function: Controller_get_CoreWebView2
' Purpose: Get the controller's ICoreWebView2 pointer
'
' Description:
'   ICoreWebView2Controller::get_CoreWebView2 (slot 25).
'
' Returns:
'   LongPtr - the ICoreWebView2 interface pointer.
'
' Usage:
'   p = WV2.Controller_get_CoreWebView2()
'=======================================================
Public Function Controller_get_CoreWebView2() As LongPtr
    Dim p As LongPtr
    dcf m_pController, 25, "get_CoreWebView2", VarPtr(p)
    Controller_get_CoreWebView2 = p
End Function

' --- Controller Events ---

'=======================================================
' Function: Controller_add_ZoomFactorChanged
' Purpose: Subscribe to the controller's ZoomFactorChanged event
'
' Description:
'   Registers Invoke_Controller_ZoomFactorChanged on ICoreWebView2Controller
'   (add_ slot 9, remove_ slot 10); the class then raises
'   ControllerZoomFactorChanged.
'
' Parameters:
'   Key - handler key. Default: "Ctrl.ZoomFactorChanged".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   WV2.Controller_add_ZoomFactorChanged
'=======================================================
Public Function Controller_add_ZoomFactorChanged( _
    Optional ByVal Key As String = "Ctrl.ZoomFactorChanged") As String
    Controller_add_ZoomFactorChanged = _
        AddEventHandler(m_pController, 9, 10, "Invoke_Controller_ZoomFactorChanged", Key)
End Function

'=======================================================
' Function: Invoke_Controller_ZoomFactorChanged
' Purpose: Callback: raise ControllerZoomFactorChanged
'
' Description:
'   Called by WebView2 through the thunk. The event carries no arguments.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_Controller_ZoomFactorChanged( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ControllerZoomFactorChanged
    Invoke_Controller_ZoomFactorChanged = 0
End Function

'=======================================================
' Function: Controller_add_MoveFocusRequested
' Purpose: Subscribe to the controller's MoveFocusRequested event
'
' Description:
'   Registers Invoke_Controller_MoveFocusRequested on ICoreWebView2Controller
'   (add_ slot 13, remove_ slot 14); the class then raises
'   ControllerMoveFocusRequested.
'
' Parameters:
'   Key - handler key. Default: "Ctrl.MoveFocusRequested".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   WV2.Controller_add_MoveFocusRequested
'=======================================================
Public Function Controller_add_MoveFocusRequested( _
    Optional ByVal Key As String = "Ctrl.MoveFocusRequested") As String
    Controller_add_MoveFocusRequested = _
        AddEventHandler(m_pController, 13, 14, "Invoke_Controller_MoveFocusRequested", Key)
End Function

'=======================================================
' Function: Invoke_Controller_MoveFocusRequested
' Purpose: Callback: raise ControllerMoveFocusRequested
'
' Description:
'   Called by WebView2 through the thunk. Passes sender and args on.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_Controller_MoveFocusRequested( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ControllerMoveFocusRequested(sender, args)
    Invoke_Controller_MoveFocusRequested = 0
End Function

'=======================================================
' Function: Controller_add_GotFocus
' Purpose: Subscribe to the controller's GotFocus event
'
' Description:
'   Registers Invoke_Controller_GotFocus on ICoreWebView2Controller
'   (add_ slot 15, remove_ slot 16); the class then raises
'   ControllerGotFocus.
'
' Parameters:
'   Key - handler key. Default: "Ctrl.GotFocus".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   WV2.Controller_add_GotFocus
'=======================================================
Public Function Controller_add_GotFocus( _
    Optional ByVal Key As String = "Ctrl.GotFocus") As String
    Controller_add_GotFocus = _
        AddEventHandler(m_pController, 15, 16, "Invoke_Controller_GotFocus", Key)
End Function

'=======================================================
' Function: Invoke_Controller_GotFocus
' Purpose: Callback: raise ControllerGotFocus
'
' Description:
'   Called by WebView2 through the thunk. The event carries no arguments.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_Controller_GotFocus( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ControllerGotFocus
    Invoke_Controller_GotFocus = 0
End Function

'=======================================================
' Function: Controller_add_LostFocus
' Purpose: Subscribe to the controller's LostFocus event
'
' Description:
'   Registers Invoke_Controller_LostFocus on ICoreWebView2Controller
'   (add_ slot 17, remove_ slot 18); the class then raises
'   ControllerLostFocus.
'
' Parameters:
'   Key - handler key. Default: "Ctrl.LostFocus".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   WV2.Controller_add_LostFocus
'=======================================================
Public Function Controller_add_LostFocus( _
    Optional ByVal Key As String = "Ctrl.LostFocus") As String
    Controller_add_LostFocus = _
        AddEventHandler(m_pController, 17, 18, "Invoke_Controller_LostFocus", Key)
End Function

'=======================================================
' Function: Invoke_Controller_LostFocus
' Purpose: Callback: raise ControllerLostFocus
'
' Description:
'   Called by WebView2 through the thunk. The event carries no arguments.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_Controller_LostFocus( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ControllerLostFocus
    Invoke_Controller_LostFocus = 0
End Function

'=======================================================
' Function: Controller_add_AcceleratorKeyPressed
' Purpose: Subscribe to the controller's AcceleratorKeyPressed event
'
' Description:
'   Registers Invoke_Controller_AcceleratorKeyPressed on ICoreWebView2Controller
'   (add_ slot 19, remove_ slot 20); the class then raises
'   ControllerAcceleratorKeyPressed.
'   Upstream note: the correct slots are 19/20 (the original code
'   used 17).
'
' Parameters:
'   Key - handler key. Default: "Ctrl.AcceleratorKeyPressed".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   WV2.Controller_add_AcceleratorKeyPressed
'=======================================================
Public Function Controller_add_AcceleratorKeyPressed( _
    Optional ByVal Key As String = "Ctrl.AcceleratorKeyPressed") As String
    Controller_add_AcceleratorKeyPressed = _
        AddEventHandler(m_pController, 19, 20, "Invoke_Controller_AcceleratorKeyPressed", Key)
End Function

'=======================================================
' Function: Invoke_Controller_AcceleratorKeyPressed
' Purpose: Callback: raise ControllerAcceleratorKeyPressed
'
' Description:
'   Called by WebView2 through the thunk. Passes sender and args on.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_Controller_AcceleratorKeyPressed( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ControllerAcceleratorKeyPressed(sender, args)
    Invoke_Controller_AcceleratorKeyPressed = 0
End Function

' --- Individual remove wrappers (a custom key can be given) ---

'=======================================================
' Function: Controller_remove_ZoomFactorChanged
' Purpose: Unsubscribe from the controller's ZoomFactorChanged event
'
' Parameters:
'   Key - handler key. Default: "Ctrl.ZoomFactorChanged".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.Controller_remove_ZoomFactorChanged
'=======================================================
Public Function Controller_remove_ZoomFactorChanged( _
    Optional ByVal Key As String = "Ctrl.ZoomFactorChanged") As Long
    Controller_remove_ZoomFactorChanged = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: Controller_remove_MoveFocusRequested
' Purpose: Unsubscribe from the controller's MoveFocusRequested event
'
' Parameters:
'   Key - handler key. Default: "Ctrl.MoveFocusRequested".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.Controller_remove_MoveFocusRequested
'=======================================================
Public Function Controller_remove_MoveFocusRequested( _
    Optional ByVal Key As String = "Ctrl.MoveFocusRequested") As Long
    Controller_remove_MoveFocusRequested = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: Controller_remove_GotFocus
' Purpose: Unsubscribe from the controller's GotFocus event
'
' Parameters:
'   Key - handler key. Default: "Ctrl.GotFocus".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.Controller_remove_GotFocus
'=======================================================
Public Function Controller_remove_GotFocus( _
    Optional ByVal Key As String = "Ctrl.GotFocus") As Long
    Controller_remove_GotFocus = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: Controller_remove_LostFocus
' Purpose: Unsubscribe from the controller's LostFocus event
'
' Parameters:
'   Key - handler key. Default: "Ctrl.LostFocus".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.Controller_remove_LostFocus
'=======================================================
Public Function Controller_remove_LostFocus( _
    Optional ByVal Key As String = "Ctrl.LostFocus") As Long
    Controller_remove_LostFocus = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: Controller_remove_AcceleratorKeyPressed
' Purpose: Unsubscribe from the controller's AcceleratorKeyPressed event
'
' Parameters:
'   Key - handler key. Default: "Ctrl.AcceleratorKeyPressed".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.Controller_remove_AcceleratorKeyPressed
'=======================================================
Public Function Controller_remove_AcceleratorKeyPressed( _
    Optional ByVal Key As String = "Ctrl.AcceleratorKeyPressed") As Long
    Controller_remove_AcceleratorKeyPressed = RemoveEventHandler(Key)
End Function


' ==============================================
' Section 11: ICoreWebView2 Settings
' ==============================================

' MIDL_INTERFACE("e562e4f0-d7fa-43ac-8d71-c05150499f00")
' ICoreWebView2Settings : IUnknown
'  3: get_IsScriptEnabled              4: put_IsScriptEnabled
'  5: get_IsWebMessageEnabled          6: put_IsWebMessageEnabled
'  7: get_AreDefaultScriptDialogsEnabled  8: put_AreDefaultScriptDialogsEnabled
'  9: get_IsStatusBarEnabled          10: put_IsStatusBarEnabled
' 11: get_AreDevToolsEnabled          12: put_AreDevToolsEnabled
' 13: get_AreDefaultContextMenusEnabled 14: put_AreDefaultContextMenusEnabled
' 15: get_AreHostObjectsAllowed       16: put_AreHostObjectsAllowed
' 17: get_IsZoomControlEnabled        18: put_IsZoomControlEnabled
' 19: get_IsBuiltInErrorPageEnabled   20: put_IsBuiltInErrorPageEnabled

'=======================================================
' Property Get: IsScriptEnabled
' Purpose: Whether JavaScript is enabled
'
' Description:
'   ICoreWebView2Settings::get_IsScriptEnabled (slot 3).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.IsScriptEnabled
'=======================================================
Public Property Get IsScriptEnabled() As Boolean
    IsScriptEnabled = GetBoolProperty(m_pSettings, 3)
End Property

'=======================================================
' Property Let: IsScriptEnabled
' Purpose: Set whether JavaScript is enabled
'
' Description:
'   ICoreWebView2Settings::put_IsScriptEnabled (slot 4).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.IsScriptEnabled = False
'=======================================================
Public Property Let IsScriptEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 4, Value
End Property

'=======================================================
' Property Get: IsWebMessageEnabled
' Purpose: Whether web messages (postMessage) are enabled
'
' Description:
'   ICoreWebView2Settings::get_IsWebMessageEnabled (slot 5).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.IsWebMessageEnabled
'=======================================================
Public Property Get IsWebMessageEnabled() As Boolean
    IsWebMessageEnabled = GetBoolProperty(m_pSettings, 5)
End Property

'=======================================================
' Property Let: IsWebMessageEnabled
' Purpose: Set whether web messages (postMessage) are enabled
'
' Description:
'   ICoreWebView2Settings::put_IsWebMessageEnabled (slot 6).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.IsWebMessageEnabled = False
'=======================================================
Public Property Let IsWebMessageEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 6, Value
End Property

'=======================================================
' Property Get: AreDefaultScriptDialogsEnabled
' Purpose: Whether the default alert/confirm/prompt dialogs are shown
'
' Description:
'   ICoreWebView2Settings::get_AreDefaultScriptDialogsEnabled (slot 7).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.AreDefaultScriptDialogsEnabled
'=======================================================
Public Property Get AreDefaultScriptDialogsEnabled() As Boolean
    AreDefaultScriptDialogsEnabled = GetBoolProperty(m_pSettings, 7)
End Property

'=======================================================
' Property Let: AreDefaultScriptDialogsEnabled
' Purpose: Set whether the default alert/confirm/prompt dialogs are shown
'
' Description:
'   ICoreWebView2Settings::put_AreDefaultScriptDialogsEnabled (slot 8).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.AreDefaultScriptDialogsEnabled = False
'=======================================================
Public Property Let AreDefaultScriptDialogsEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 8, Value
End Property

'=======================================================
' Property Get: IsStatusBarEnabled
' Purpose: Whether the status bar is shown
'
' Description:
'   ICoreWebView2Settings::get_IsStatusBarEnabled (slot 9).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.IsStatusBarEnabled
'=======================================================
Public Property Get IsStatusBarEnabled() As Boolean
    IsStatusBarEnabled = GetBoolProperty(m_pSettings, 9)
End Property

'=======================================================
' Property Let: IsStatusBarEnabled
' Purpose: Set whether the status bar is shown
'
' Description:
'   ICoreWebView2Settings::put_IsStatusBarEnabled (slot 10).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.IsStatusBarEnabled = False
'=======================================================
Public Property Let IsStatusBarEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 10, Value
End Property

'=======================================================
' Property Get: AreDevToolsEnabled
' Purpose: Whether DevTools can be opened
'
' Description:
'   ICoreWebView2Settings::get_AreDevToolsEnabled (slot 11).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.AreDevToolsEnabled
'=======================================================
Public Property Get AreDevToolsEnabled() As Boolean
    AreDevToolsEnabled = GetBoolProperty(m_pSettings, 11)
End Property

'=======================================================
' Property Let: AreDevToolsEnabled
' Purpose: Set whether DevTools can be opened
'
' Description:
'   ICoreWebView2Settings::put_AreDevToolsEnabled (slot 12).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.AreDevToolsEnabled = False
'=======================================================
Public Property Let AreDevToolsEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 12, Value
End Property

'=======================================================
' Property Get: AreDefaultContextMenusEnabled
' Purpose: Whether the default context menus are shown
'
' Description:
'   ICoreWebView2Settings::get_AreDefaultContextMenusEnabled (slot 13).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.AreDefaultContextMenusEnabled
'=======================================================
Public Property Get AreDefaultContextMenusEnabled() As Boolean
    AreDefaultContextMenusEnabled = GetBoolProperty(m_pSettings, 13)
End Property

'=======================================================
' Property Let: AreDefaultContextMenusEnabled
' Purpose: Set whether the default context menus are shown
'
' Description:
'   ICoreWebView2Settings::put_AreDefaultContextMenusEnabled (slot 14).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.AreDefaultContextMenusEnabled = False
'=======================================================
Public Property Let AreDefaultContextMenusEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 14, Value
End Property

'=======================================================
' Property Get: AreHostObjectsAllowed
' Purpose: Whether host objects are reachable from script
'
' Description:
'   ICoreWebView2Settings::get_AreHostObjectsAllowed (slot 15).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.AreHostObjectsAllowed
'=======================================================
Public Property Get AreHostObjectsAllowed() As Boolean
    AreHostObjectsAllowed = GetBoolProperty(m_pSettings, 15)
End Property

'=======================================================
' Property Let: AreHostObjectsAllowed
' Purpose: Set whether host objects are reachable from script
'
' Description:
'   ICoreWebView2Settings::put_AreHostObjectsAllowed (slot 16).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.AreHostObjectsAllowed = False
'=======================================================
Public Property Let AreHostObjectsAllowed(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 16, Value
End Property

'=======================================================
' Property Get: IsZoomControlEnabled
' Purpose: Whether the user can zoom (Ctrl+wheel, Ctrl+/-)
'
' Description:
'   ICoreWebView2Settings::get_IsZoomControlEnabled (slot 17).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.IsZoomControlEnabled
'=======================================================
Public Property Get IsZoomControlEnabled() As Boolean
    IsZoomControlEnabled = GetBoolProperty(m_pSettings, 17)
End Property

'=======================================================
' Property Let: IsZoomControlEnabled
' Purpose: Set whether the user can zoom (Ctrl+wheel, Ctrl+/-)
'
' Description:
'   ICoreWebView2Settings::put_IsZoomControlEnabled (slot 18).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.IsZoomControlEnabled = False
'=======================================================
Public Property Let IsZoomControlEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 18, Value
End Property

'=======================================================
' Property Get: IsBuiltInErrorPageEnabled
' Purpose: Whether the built-in error page is shown
'
' Description:
'   ICoreWebView2Settings::get_IsBuiltInErrorPageEnabled (slot 19).
'
' Returns:
'   Boolean - the setting.
'
' Usage:
'   b = WV2.IsBuiltInErrorPageEnabled
'=======================================================
Public Property Get IsBuiltInErrorPageEnabled() As Boolean
    IsBuiltInErrorPageEnabled = GetBoolProperty(m_pSettings, 19)
End Property

'=======================================================
' Property Let: IsBuiltInErrorPageEnabled
' Purpose: Set whether the built-in error page is shown
'
' Description:
'   ICoreWebView2Settings::put_IsBuiltInErrorPageEnabled (slot 20).
'
' Parameters:
'   Value - True to enable. Required.
'
' Usage:
'   WV2.IsBuiltInErrorPageEnabled = False
'=======================================================
Public Property Let IsBuiltInErrorPageEnabled(ByVal Value As Boolean)
    LetBoolProperty m_pSettings, 20, Value
End Property


' ==============================================
' Section 12: ICoreWebView2 Properties & Methods
' ==============================================

' MIDL_INTERFACE("76eceacb-0462-4d94-ac83-423a6793775e")
' ICoreWebView2 : IUnknown
'  3: get_Settings
'  4: get_Source
'  5: Navigate
'  6: NavigateToString
'  7/8:   add/remove_NavigationStarting
'  9/10:  add/remove_ContentLoading
' 11/12:  add/remove_SourceChanged
' 13/14:  add/remove_HistoryChanged
' 15/16:  add/remove_NavigationCompleted
' 17/18:  add/remove_FrameNavigationStarting
' 19/20:  add/remove_FrameNavigationCompleted
' 21/22:  add/remove_ScriptDialogOpening
' 23/24:  add/remove_PermissionRequested
' 25/26:  add/remove_ProcessFailed
' 27:     AddScriptToExecuteOnDocumentCreated
' 28:     RemoveScriptToExecuteOnDocumentCreated
' 29:     ExecuteScript
' 30:     CapturePreview
' 31:     Reload
' 32:     PostWebMessageAsJson
' 33:     PostWebMessageAsString
' 34/35:  add/remove_WebMessageReceived
' 36:     CallDevToolsProtocolMethod
' 37:     get_BrowserProcessId
' 38:     get_CanGoBack
' 39:     get_CanGoForward
' 40:     GoBack
' 41:     GoForward
' 42:     GetDevToolsProtocolEventReceiver
' 43:     Stop
' 44/45:  add/remove_NewWindowRequested
' 46/47:  add/remove_DocumentTitleChanged
' 48:     get_DocumentTitle
' 49:     AddHostObjectToScript
' 50:     RemoveHostObjectFromScript
' 51:     OpenDevToolsWindow
' 52/53:  add/remove_ContainsFullScreenElementChanged
' 54:     get_ContainsFullScreenElement
' 55/56:  add/remove_WebResourceRequested
' 57:     AddWebResourceRequestedFilter
' 58:     RemoveWebResourceRequestedFilter
' 59/60:  add/remove_WindowCloseRequested

' --- Properties ---

'=======================================================
' Property Get: Source
' Purpose: URI of the current page
'
' Description:
'   ICoreWebView2::get_Source (slot 4); the string is freed.
'
' Returns:
'   String - the current URI.
'
' Usage:
'   Debug.Print WV2.Source
'=======================================================
Public Property Get Source() As String
    Dim pStr As LongPtr
    dcf m_pWebView, 4, "get_Source", VarPtr(pStr)
    If pStr <> 0 Then
        Source = PtrToStrW(pStr)
        CoTaskMemFree pStr
    End If
End Property

'=======================================================
' Property Get: BrowserProcessId
' Purpose: Process id of the browser process
'
' Description:
'   ICoreWebView2::get_BrowserProcessId (slot 37).
'
' Returns:
'   Long - the process id.
'
' Usage:
'   pid = WV2.BrowserProcessId
'=======================================================
Public Property Get BrowserProcessId() As Long
    Dim Value As Long
    dcf m_pWebView, 37, "get_BrowserProcessId", VarPtr(Value)
    BrowserProcessId = Value
End Property

'=======================================================
' Property Get: CanGoBack
' Purpose: Whether there is history to go back to
'
' Description:
'   ICoreWebView2::get_CanGoBack (slot 38).
'
' Returns:
'   Boolean - True if GoBack would work.
'
' Usage:
'   If WV2.CanGoBack Then WV2.GoBack
'=======================================================
Public Property Get CanGoBack() As Boolean
    Dim v As Long
    dcf m_pWebView, 38, "get_CanGoBack", VarPtr(v)
    CanGoBack = (v <> 0)
End Property

'=======================================================
' Property Get: CanGoForward
' Purpose: Whether there is history to go forward to
'
' Description:
'   ICoreWebView2::get_CanGoForward (slot 39).
'
' Returns:
'   Boolean - True if GoForward would work.
'
' Usage:
'   If WV2.CanGoForward Then WV2.GoForward
'=======================================================
Public Property Get CanGoForward() As Boolean
    Dim v As Long
    dcf m_pWebView, 39, "get_CanGoForward", VarPtr(v)
    CanGoForward = (v <> 0)
End Property

'=======================================================
' Property Get: DocumentTitle
' Purpose: Title of the current document
'
' Description:
'   ICoreWebView2::get_DocumentTitle (slot 48); the string is freed.
'
' Returns:
'   String - the title.
'
' Usage:
'   Me.Caption = WV2.DocumentTitle
'=======================================================
Public Property Get DocumentTitle() As String
    Dim pStr As LongPtr
    dcf m_pWebView, 48, "get_DocumentTitle", VarPtr(pStr)
    If pStr <> 0 Then
        DocumentTitle = PtrToStrW(pStr)
        CoTaskMemFree pStr
    End If
End Property

'=======================================================
' Property Get: ContainsFullScreenElement
' Purpose: Whether the page has an element in full screen
'
' Description:
'   ICoreWebView2::get_ContainsFullScreenElement (slot 54).
'
' Returns:
'   Boolean - True if an element is full screen.
'
' Usage:
'   If WV2.ContainsFullScreenElement Then ...
'=======================================================
Public Property Get ContainsFullScreenElement() As Boolean
    Dim v As Long
    dcf m_pWebView, 54, "get_ContainsFullScreenElement", VarPtr(v)
    ContainsFullScreenElement = (v <> 0)
End Property


' --- Navigation ---

'=======================================================
' Function: NavigateAsync
' Purpose: Start navigating to a URI without waiting
'
' Description:
'   ICoreWebView2::Navigate (slot 5).
'
' Parameters:
'   uri - absolute URI. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   hr = WV2.NavigateAsync("https://example.com")
'=======================================================
Public Function NavigateAsync(ByVal uri As String) As Long
    NavigateAsync = dcf(m_pWebView, 5, "Navigate", StrPtr(uri))
End Function

'=======================================================
' Sub: NavigateSync
' Purpose: Navigate to a URL and wait until NavigationCompleted or timeout
'
' Description:
'   Pumps DoEvents in WaitNavigation until Invoke_NavigationCompleted
'   clears m_IsNavigating. Does not wait if Navigate fails.
'
' Parameters:
'   URL - absolute URL. Required.
'   TimeoutSec - maximum wait in seconds. Default: 10.
'
' Usage:
'   WV2.NavigateSync "https://example.com", 20
'=======================================================
Public Sub NavigateSync(ByVal URL As String, Optional ByVal TimeoutSec As Double = 10)
    m_IsNavigating = True
    If NavigateAsync(URL) = 0 Then
        WaitNavigation TimeoutSec
    End If
End Sub

'=======================================================
' Sub: WaitNavigation
' Purpose: Wait (DoEvents loop) until the navigation flag clears or timeout
'
' Parameters:
'   TimeoutSec - maximum wait in seconds. Required.
'
' Usage:
'   WaitNavigation TimeoutSec
'=======================================================
Private Sub WaitNavigation(ByVal TimeoutSec As Double)
    Dim start As Double: start = Timer
    Do While m_IsNavigating
        DoEvents
        If Timer - start > TimeoutSec Then
            'Debug.Print "WaitNavigation: Timeout!"
            Exit Do
        End If
        Sleep WAIT_PAUSE_MS
    Loop
End Sub

'=======================================================
' Function: NavigateToString
' Purpose: Show an HTML string as the page
'
' Description:
'   ICoreWebView2::NavigateToString (slot 6).
'
' Parameters:
'   htmlContent - the HTML to show. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   hr = WV2.NavigateToString("<h1>Hello</h1>")
'=======================================================
Public Function NavigateToString(ByVal htmlContent As String) As Long
    NavigateToString = dcf(m_pWebView, 6, "NavigateToString", StrPtr(htmlContent))
End Function

'=======================================================
' Function: Reload
' Purpose: Reload the current page
'
' Description:
'   ICoreWebView2::Reload (slot 31).
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.Reload
'=======================================================
Public Function Reload() As Long
    Reload = dcf(m_pWebView, 31, "Reload")
End Function

'=======================================================
' Function: GoBack
' Purpose: Go back in history
'
' Description:
'   ICoreWebView2::GoBack (slot 40).
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.GoBack
'=======================================================
Public Function GoBack() As Long
    GoBack = dcf(m_pWebView, 40, "GoBack")
End Function

'=======================================================
' Function: GoForward
' Purpose: Go forward in history
'
' Description:
'   ICoreWebView2::GoForward (slot 41).
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.GoForward
'=======================================================
Public Function GoForward() As Long
    GoForward = dcf(m_pWebView, 41, "GoForward")
End Function

'=======================================================
' Function: Stop_
' Purpose: Stop the current navigation
'
' Description:
'   ICoreWebView2::Stop (slot 43). The trailing underscore keeps the
'   name off the reserved word Stop.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.Stop_
'=======================================================
Public Function Stop_() As Long
    Stop_ = dcf(m_pWebView, 43, "Stop")
End Function


' --- Web Message ---

'=======================================================
' Function: PostWebMessageAsJson
' Purpose: Post a JSON message to the page
'
' Description:
'   ICoreWebView2::PostWebMessageAsJson (slot 32); the page receives
'   it as a parsed object in window.chrome.webview 'message'.
'
' Parameters:
'   jsonString - valid JSON text. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.PostWebMessageAsJson "{""cmd"":""refresh""}"
'=======================================================
Public Function PostWebMessageAsJson(ByVal jsonString As String) As Long
    PostWebMessageAsJson = dcf(m_pWebView, 32, "PostWebMessageAsJson", StrPtr(jsonString))
End Function

'=======================================================
' Function: PostWebMessageAsString
' Purpose: Post a plain string message to the page
'
' Description:
'   ICoreWebView2::PostWebMessageAsString (slot 33).
'
' Parameters:
'   webMessage - the string. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.PostWebMessageAsString "hello"
'=======================================================
Public Function PostWebMessageAsString(ByVal webMessage As String) As Long
    PostWebMessageAsString = dcf(m_pWebView, 33, "PostWebMessageAsString", StrPtr(webMessage))
End Function


' --- Host Object ---

'=======================================================
' Function: AddHostObjectToScript
' Purpose: Expose a VBA object to page script
'
' Description:
'   ICoreWebView2::AddHostObjectToScript (slot 49). Script reaches it
'   as chrome.webview.hostObjects.<Name>; needs AreHostObjectsAllowed.
'
' Parameters:
'   Name - name the object gets in script. Required.
'   Instance - the object to expose. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   hr = WV2.AddHostObjectToScript("vba", myObj)
'=======================================================
Public Function AddHostObjectToScript(ByVal Name As String, ByVal Instance As Object) As Long
    Dim vObj As Variant
    Set vObj = Instance
    AddHostObjectToScript = dcf(m_pWebView, 49, "AddHostObjectToScript", StrPtr(Name), VarPtr(vObj))
End Function

'=======================================================
' Function: RemoveHostObjectFromScript
' Purpose: Withdraw an object added with AddHostObjectToScript
'
' Description:
'   ICoreWebView2::RemoveHostObjectFromScript (slot 50).
'
' Parameters:
'   ObjName - name it was added under. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.RemoveHostObjectFromScript "vba"
'=======================================================
Public Function RemoveHostObjectFromScript(ByVal ObjName As String) As Long
    RemoveHostObjectFromScript = dcf(m_pWebView, 50, "RemoveHostObjectFromScript", StrPtr(ObjName))
End Function


' --- DevTools ---

'=======================================================
' Sub: OpenDevToolsWindow
' Purpose: Open the DevTools window
'
' Description:
'   ICoreWebView2::OpenDevToolsWindow (slot 51).
'
' Usage:
'   WV2.OpenDevToolsWindow
'=======================================================
Public Sub OpenDevToolsWindow()
    dcf m_pWebView, 51, "OpenDevToolsWindow"
End Sub


' --- Filter ---

'=======================================================
' Function: AddWebResourceRequestedFilter
' Purpose: Raise WebResourceRequested for matching requests
'
' Description:
'   ICoreWebView2::AddWebResourceRequestedFilter (slot 57).
'
' Parameters:
'   uri - URI wildcard pattern, e.g. "*". Required.
'   resourceContext - COREWEBVIEW2_WEB_RESOURCE_CONTEXT value. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.AddWebResourceRequestedFilter "*", COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL
'=======================================================
Public Function AddWebResourceRequestedFilter( _
    ByVal uri As String, ByVal resourceContext As COREWEBVIEW2_WEB_RESOURCE_CONTEXT) As Long
    AddWebResourceRequestedFilter = dcf(m_pWebView, 57, _
        "AddWebResourceRequestedFilter", StrPtr(uri), resourceContext)
End Function

'=======================================================
' Function: RemoveWebResourceRequestedFilter
' Purpose: Remove a filter added with AddWebResourceRequestedFilter
'
' Description:
'   ICoreWebView2::RemoveWebResourceRequestedFilter (slot 58).
'
' Parameters:
'   uri - the same pattern it was added with. Required.
'   resourceContext - the same context it was added with. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.RemoveWebResourceRequestedFilter "*", COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL
'=======================================================
Public Function RemoveWebResourceRequestedFilter( _
    ByVal uri As String, ByVal resourceContext As COREWEBVIEW2_WEB_RESOURCE_CONTEXT) As Long
    RemoveWebResourceRequestedFilter = dcf(m_pWebView, 58, _
        "RemoveWebResourceRequestedFilter", StrPtr(uri), resourceContext)
End Function


' ==============================================
' Section 13: ICoreWebView2 event handler registration
' ==============================================

'=======================================================
' Sub: RegisterDefaultHandlers
' Purpose: Register every ICoreWebView2 event handler
'
' Description:
'   Called once the controller is ready. Registers all 16
'   ICoreWebView2 events under their default "WV.*" keys, adds a
'   WebResourceRequested filter for "*" (all contexts) and adds
'   an upstream demo script that logs to the console on every
'   document.
'
' Usage:
'   Call RegisterDefaultHandlers
'=======================================================
Private Sub RegisterDefaultHandlers()
    ' --- ICoreWebView2 Events ---
    AddEventHandler m_pWebView, 7, 8, "Invoke_NavigationStarting", "WV.NavigationStarting"
    AddEventHandler m_pWebView, 9, 10, "Invoke_ContentLoading", "WV.ContentLoading"
    AddEventHandler m_pWebView, 11, 12, "Invoke_SourceChanged", "WV.SourceChanged"
    AddEventHandler m_pWebView, 13, 14, "Invoke_HistoryChanged", "WV.HistoryChanged"
    AddEventHandler m_pWebView, 15, 16, "Invoke_NavigationCompleted", "WV.NavigationCompleted"
    AddEventHandler m_pWebView, 17, 18, "Invoke_FrameNavigationStarting", "WV.FrameNavigationStarting"
    AddEventHandler m_pWebView, 19, 20, "Invoke_FrameNavigationCompleted", "WV.FrameNavigationCompleted"
    AddEventHandler m_pWebView, 21, 22, "Invoke_ScriptDialogOpening", "WV.ScriptDialogOpening"
    AddEventHandler m_pWebView, 23, 24, "Invoke_PermissionRequested", "WV.PermissionRequested"
    AddEventHandler m_pWebView, 25, 26, "Invoke_ProcessFailed", "WV.ProcessFailed"
    AddEventHandler m_pWebView, 34, 35, "Invoke_WebMessageReceived", "WV.WebMessageReceived"
    AddEventHandler m_pWebView, 44, 45, "Invoke_NewWindowRequested", "WV.NewWindowRequested"
    AddEventHandler m_pWebView, 46, 47, "Invoke_DocumentTitleChanged", "WV.DocumentTitleChanged"
    AddEventHandler m_pWebView, 52, 53, "Invoke_ContainsFullScreenElementChanged", "WV.ContainsFullScreenElementChanged"
    AddEventHandler m_pWebView, 55, 56, "Invoke_WebResourceRequested", "WV.WebResourceRequested"
    AddEventHandler m_pWebView, 59, 60, "Invoke_WindowCloseRequested", "WV.WindowCloseRequested"

    ' --- Filter & Script ---
    AddWebResourceRequestedFilter "*", COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL

    Dim script1 As String
    script1 = "console.log('script on document created!');"
    AddScriptToExecuteOnDocumentCreated script1
End Sub

' --- Individual add wrappers (can register under a custom key) ---

'=======================================================
' Function: add_NavigationStarting
' Purpose: Subscribe to ICoreWebView2's NavigationStarting event
'
' Description:
'   Registers Invoke_NavigationStarting (add_ slot 7, remove_ slot 8).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.NavigationStarting".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_NavigationStarting("My.NavigationStarting")
'=======================================================
Public Function add_NavigationStarting( _
    Optional ByVal Key As String = "WV.NavigationStarting") As String
    add_NavigationStarting = AddEventHandler(m_pWebView, 7, 8, "Invoke_NavigationStarting", Key)
End Function

'=======================================================
' Function: add_ContentLoading
' Purpose: Subscribe to ICoreWebView2's ContentLoading event
'
' Description:
'   Registers Invoke_ContentLoading (add_ slot 9, remove_ slot 10).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.ContentLoading".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_ContentLoading("My.ContentLoading")
'=======================================================
Public Function add_ContentLoading( _
    Optional ByVal Key As String = "WV.ContentLoading") As String
    add_ContentLoading = AddEventHandler(m_pWebView, 9, 10, "Invoke_ContentLoading", Key)
End Function

'=======================================================
' Function: add_SourceChanged
' Purpose: Subscribe to ICoreWebView2's SourceChanged event
'
' Description:
'   Registers Invoke_SourceChanged (add_ slot 11, remove_ slot 12).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.SourceChanged".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_SourceChanged("My.SourceChanged")
'=======================================================
Public Function add_SourceChanged( _
    Optional ByVal Key As String = "WV.SourceChanged") As String
    add_SourceChanged = AddEventHandler(m_pWebView, 11, 12, "Invoke_SourceChanged", Key)
End Function

'=======================================================
' Function: add_HistoryChanged
' Purpose: Subscribe to ICoreWebView2's HistoryChanged event
'
' Description:
'   Registers Invoke_HistoryChanged (add_ slot 13, remove_ slot 14).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.HistoryChanged".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_HistoryChanged("My.HistoryChanged")
'=======================================================
Public Function add_HistoryChanged( _
    Optional ByVal Key As String = "WV.HistoryChanged") As String
    add_HistoryChanged = AddEventHandler(m_pWebView, 13, 14, "Invoke_HistoryChanged", Key)
End Function

'=======================================================
' Function: add_NavigationCompleted
' Purpose: Subscribe to ICoreWebView2's NavigationCompleted event
'
' Description:
'   Registers Invoke_NavigationCompleted (add_ slot 15, remove_ slot 16).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.NavigationCompleted".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_NavigationCompleted("My.NavigationCompleted")
'=======================================================
Public Function add_NavigationCompleted( _
    Optional ByVal Key As String = "WV.NavigationCompleted") As String
    add_NavigationCompleted = AddEventHandler(m_pWebView, 15, 16, "Invoke_NavigationCompleted", Key)
End Function

'=======================================================
' Function: add_FrameNavigationStarting
' Purpose: Subscribe to ICoreWebView2's FrameNavigationStarting event
'
' Description:
'   Registers Invoke_FrameNavigationStarting (add_ slot 17, remove_ slot 18).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.FrameNavigationStarting".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_FrameNavigationStarting("My.FrameNavigationStarting")
'=======================================================
Public Function add_FrameNavigationStarting( _
    Optional ByVal Key As String = "WV.FrameNavigationStarting") As String
    add_FrameNavigationStarting = AddEventHandler(m_pWebView, 17, 18, "Invoke_FrameNavigationStarting", Key)
End Function

'=======================================================
' Function: add_FrameNavigationCompleted
' Purpose: Subscribe to ICoreWebView2's FrameNavigationCompleted event
'
' Description:
'   Registers Invoke_FrameNavigationCompleted (add_ slot 19, remove_ slot 20).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.FrameNavigationCompleted".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_FrameNavigationCompleted("My.FrameNavigationCompleted")
'=======================================================
Public Function add_FrameNavigationCompleted( _
    Optional ByVal Key As String = "WV.FrameNavigationCompleted") As String
    add_FrameNavigationCompleted = AddEventHandler(m_pWebView, 19, 20, "Invoke_FrameNavigationCompleted", Key)
End Function

'=======================================================
' Function: add_ScriptDialogOpening
' Purpose: Subscribe to ICoreWebView2's ScriptDialogOpening event
'
' Description:
'   Registers Invoke_ScriptDialogOpening (add_ slot 21, remove_ slot 22).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.ScriptDialogOpening".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_ScriptDialogOpening("My.ScriptDialogOpening")
'=======================================================
Public Function add_ScriptDialogOpening( _
    Optional ByVal Key As String = "WV.ScriptDialogOpening") As String
    add_ScriptDialogOpening = AddEventHandler(m_pWebView, 21, 22, "Invoke_ScriptDialogOpening", Key)
End Function

'=======================================================
' Function: add_PermissionRequested
' Purpose: Subscribe to ICoreWebView2's PermissionRequested event
'
' Description:
'   Registers Invoke_PermissionRequested (add_ slot 23, remove_ slot 24).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.PermissionRequested".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_PermissionRequested("My.PermissionRequested")
'=======================================================
Public Function add_PermissionRequested( _
    Optional ByVal Key As String = "WV.PermissionRequested") As String
    add_PermissionRequested = AddEventHandler(m_pWebView, 23, 24, "Invoke_PermissionRequested", Key)
End Function

'=======================================================
' Function: add_ProcessFailed
' Purpose: Subscribe to ICoreWebView2's ProcessFailed event
'
' Description:
'   Registers Invoke_ProcessFailed (add_ slot 25, remove_ slot 26).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.ProcessFailed".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_ProcessFailed("My.ProcessFailed")
'=======================================================
Public Function add_ProcessFailed( _
    Optional ByVal Key As String = "WV.ProcessFailed") As String
    add_ProcessFailed = AddEventHandler(m_pWebView, 25, 26, "Invoke_ProcessFailed", Key)
End Function

'=======================================================
' Function: add_WebMessageReceived
' Purpose: Subscribe to ICoreWebView2's WebMessageReceived event
'
' Description:
'   Registers Invoke_WebMessageReceived (add_ slot 34, remove_ slot 35).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.WebMessageReceived".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_WebMessageReceived("My.WebMessageReceived")
'=======================================================
Public Function add_WebMessageReceived( _
    Optional ByVal Key As String = "WV.WebMessageReceived") As String
    add_WebMessageReceived = AddEventHandler(m_pWebView, 34, 35, "Invoke_WebMessageReceived", Key)
End Function

'=======================================================
' Function: add_NewWindowRequested
' Purpose: Subscribe to ICoreWebView2's NewWindowRequested event
'
' Description:
'   Registers Invoke_NewWindowRequested (add_ slot 44, remove_ slot 45).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.NewWindowRequested".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_NewWindowRequested("My.NewWindowRequested")
'=======================================================
Public Function add_NewWindowRequested( _
    Optional ByVal Key As String = "WV.NewWindowRequested") As String
    add_NewWindowRequested = AddEventHandler(m_pWebView, 44, 45, "Invoke_NewWindowRequested", Key)
End Function

'=======================================================
' Function: add_DocumentTitleChanged
' Purpose: Subscribe to ICoreWebView2's DocumentTitleChanged event
'
' Description:
'   Registers Invoke_DocumentTitleChanged (add_ slot 46, remove_ slot 47).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.DocumentTitleChanged".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_DocumentTitleChanged("My.DocumentTitleChanged")
'=======================================================
Public Function add_DocumentTitleChanged( _
    Optional ByVal Key As String = "WV.DocumentTitleChanged") As String
    add_DocumentTitleChanged = AddEventHandler(m_pWebView, 46, 47, "Invoke_DocumentTitleChanged", Key)
End Function

'=======================================================
' Function: add_ContainsFullScreenElementChanged
' Purpose: Subscribe to ICoreWebView2's ContainsFullScreenElementChanged event
'
' Description:
'   Registers Invoke_ContainsFullScreenElementChanged (add_ slot 52, remove_ slot 53).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.ContainsFullScreenElementChanged".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_ContainsFullScreenElementChanged("My.ContainsFullScreenElementChanged")
'=======================================================
Public Function add_ContainsFullScreenElementChanged( _
    Optional ByVal Key As String = "WV.ContainsFullScreenElementChanged") As String
    add_ContainsFullScreenElementChanged = AddEventHandler(m_pWebView, 52, 53, _
        "Invoke_ContainsFullScreenElementChanged", Key)
End Function

'=======================================================
' Function: add_WebResourceRequested
' Purpose: Subscribe to ICoreWebView2's WebResourceRequested event
'
' Description:
'   Registers Invoke_WebResourceRequested (add_ slot 55, remove_ slot 56).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.WebResourceRequested".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_WebResourceRequested("My.WebResourceRequested")
'=======================================================
Public Function add_WebResourceRequested( _
    Optional ByVal Key As String = "WV.WebResourceRequested") As String
    add_WebResourceRequested = AddEventHandler(m_pWebView, 55, 56, "Invoke_WebResourceRequested", Key)
End Function

'=======================================================
' Function: add_WindowCloseRequested
' Purpose: Subscribe to ICoreWebView2's WindowCloseRequested event
'
' Description:
'   Registers Invoke_WindowCloseRequested (add_ slot 59, remove_ slot 60).
'   RegisterDefaultHandlers already does this under the default
'   key, so call it only after removing that, or with another key
'   (a duplicate key is refused).
'
' Parameters:
'   Key - handler key. Default: "WV.WindowCloseRequested".
'
' Returns:
'   String - the key, or "" on failure.
'
' Usage:
'   k = WV2.add_WindowCloseRequested("My.WindowCloseRequested")
'=======================================================
Public Function add_WindowCloseRequested( _
    Optional ByVal Key As String = "WV.WindowCloseRequested") As String
    add_WindowCloseRequested = AddEventHandler(m_pWebView, 59, 60, "Invoke_WindowCloseRequested", Key)
End Function

' --- Individual remove wrappers ---

'=======================================================
' Function: remove_NavigationStarting
' Purpose: Unsubscribe from ICoreWebView2's NavigationStarting event
'
' Parameters:
'   Key - handler key. Default: "WV.NavigationStarting".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_NavigationStarting
'=======================================================
Public Function remove_NavigationStarting( _
    Optional ByVal Key As String = "WV.NavigationStarting") As Long
    remove_NavigationStarting = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_ContentLoading
' Purpose: Unsubscribe from ICoreWebView2's ContentLoading event
'
' Parameters:
'   Key - handler key. Default: "WV.ContentLoading".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_ContentLoading
'=======================================================
Public Function remove_ContentLoading( _
    Optional ByVal Key As String = "WV.ContentLoading") As Long
    remove_ContentLoading = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_SourceChanged
' Purpose: Unsubscribe from ICoreWebView2's SourceChanged event
'
' Parameters:
'   Key - handler key. Default: "WV.SourceChanged".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_SourceChanged
'=======================================================
Public Function remove_SourceChanged( _
    Optional ByVal Key As String = "WV.SourceChanged") As Long
    remove_SourceChanged = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_HistoryChanged
' Purpose: Unsubscribe from ICoreWebView2's HistoryChanged event
'
' Parameters:
'   Key - handler key. Default: "WV.HistoryChanged".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_HistoryChanged
'=======================================================
Public Function remove_HistoryChanged( _
    Optional ByVal Key As String = "WV.HistoryChanged") As Long
    remove_HistoryChanged = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_NavigationCompleted
' Purpose: Unsubscribe from ICoreWebView2's NavigationCompleted event
'
' Parameters:
'   Key - handler key. Default: "WV.NavigationCompleted".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_NavigationCompleted
'=======================================================
Public Function remove_NavigationCompleted( _
    Optional ByVal Key As String = "WV.NavigationCompleted") As Long
    remove_NavigationCompleted = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_FrameNavigationStarting
' Purpose: Unsubscribe from ICoreWebView2's FrameNavigationStarting event
'
' Parameters:
'   Key - handler key. Default: "WV.FrameNavigationStarting".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_FrameNavigationStarting
'=======================================================
Public Function remove_FrameNavigationStarting( _
    Optional ByVal Key As String = "WV.FrameNavigationStarting") As Long
    remove_FrameNavigationStarting = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_FrameNavigationCompleted
' Purpose: Unsubscribe from ICoreWebView2's FrameNavigationCompleted event
'
' Parameters:
'   Key - handler key. Default: "WV.FrameNavigationCompleted".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_FrameNavigationCompleted
'=======================================================
Public Function remove_FrameNavigationCompleted( _
    Optional ByVal Key As String = "WV.FrameNavigationCompleted") As Long
    remove_FrameNavigationCompleted = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_ScriptDialogOpening
' Purpose: Unsubscribe from ICoreWebView2's ScriptDialogOpening event
'
' Parameters:
'   Key - handler key. Default: "WV.ScriptDialogOpening".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_ScriptDialogOpening
'=======================================================
Public Function remove_ScriptDialogOpening( _
    Optional ByVal Key As String = "WV.ScriptDialogOpening") As Long
    remove_ScriptDialogOpening = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_PermissionRequested
' Purpose: Unsubscribe from ICoreWebView2's PermissionRequested event
'
' Parameters:
'   Key - handler key. Default: "WV.PermissionRequested".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_PermissionRequested
'=======================================================
Public Function remove_PermissionRequested( _
    Optional ByVal Key As String = "WV.PermissionRequested") As Long
    remove_PermissionRequested = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_ProcessFailed
' Purpose: Unsubscribe from ICoreWebView2's ProcessFailed event
'
' Parameters:
'   Key - handler key. Default: "WV.ProcessFailed".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_ProcessFailed
'=======================================================
Public Function remove_ProcessFailed( _
    Optional ByVal Key As String = "WV.ProcessFailed") As Long
    remove_ProcessFailed = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_WebMessageReceived
' Purpose: Unsubscribe from ICoreWebView2's WebMessageReceived event
'
' Parameters:
'   Key - handler key. Default: "WV.WebMessageReceived".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_WebMessageReceived
'=======================================================
Public Function remove_WebMessageReceived( _
    Optional ByVal Key As String = "WV.WebMessageReceived") As Long
    remove_WebMessageReceived = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_NewWindowRequested
' Purpose: Unsubscribe from ICoreWebView2's NewWindowRequested event
'
' Parameters:
'   Key - handler key. Default: "WV.NewWindowRequested".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_NewWindowRequested
'=======================================================
Public Function remove_NewWindowRequested( _
    Optional ByVal Key As String = "WV.NewWindowRequested") As Long
    remove_NewWindowRequested = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_DocumentTitleChanged
' Purpose: Unsubscribe from ICoreWebView2's DocumentTitleChanged event
'
' Parameters:
'   Key - handler key. Default: "WV.DocumentTitleChanged".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_DocumentTitleChanged
'=======================================================
Public Function remove_DocumentTitleChanged( _
    Optional ByVal Key As String = "WV.DocumentTitleChanged") As Long
    remove_DocumentTitleChanged = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_ContainsFullScreenElementChanged
' Purpose: Unsubscribe from ICoreWebView2's ContainsFullScreenElementChanged event
'
' Parameters:
'   Key - handler key. Default: "WV.ContainsFullScreenElementChanged".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_ContainsFullScreenElementChanged
'=======================================================
Public Function remove_ContainsFullScreenElementChanged( _
    Optional ByVal Key As String = "WV.ContainsFullScreenElementChanged") As Long
    remove_ContainsFullScreenElementChanged = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_WebResourceRequested
' Purpose: Unsubscribe from ICoreWebView2's WebResourceRequested event
'
' Parameters:
'   Key - handler key. Default: "WV.WebResourceRequested".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_WebResourceRequested
'=======================================================
Public Function remove_WebResourceRequested( _
    Optional ByVal Key As String = "WV.WebResourceRequested") As Long
    remove_WebResourceRequested = RemoveEventHandler(Key)
End Function

'=======================================================
' Function: remove_WindowCloseRequested
' Purpose: Unsubscribe from ICoreWebView2's WindowCloseRequested event
'
' Parameters:
'   Key - handler key. Default: "WV.WindowCloseRequested".
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_WindowCloseRequested
'=======================================================
Public Function remove_WindowCloseRequested( _
    Optional ByVal Key As String = "WV.WindowCloseRequested") As Long
    remove_WindowCloseRequested = RemoveEventHandler(Key)
End Function


' ==============================================
' Section 14: Invoke callbacks (ICoreWebView2 Events)
' ==============================================

'=======================================================
' Function: Invoke_NavigationStarting
' Purpose: Callback: WebView2 raised NavigationStarting
'
' Description:
'   Raises NavigationStarting with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_NavigationStarting( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent NavigationStarting(sender, args)
    Invoke_NavigationStarting = 0
End Function

'=======================================================
' Function: Invoke_ContentLoading
' Purpose: Callback: WebView2 raised ContentLoading
'
' Description:
'   Raises ContentLoading with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_ContentLoading( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ContentLoading(sender, args)
    Invoke_ContentLoading = 0
End Function

'=======================================================
' Function: Invoke_SourceChanged
' Purpose: Callback: WebView2 raised SourceChanged
'
' Description:
'   Raises SourceChanged with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_SourceChanged( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent SourceChanged(sender, args)
    Invoke_SourceChanged = 0
End Function

'=======================================================
' Function: Invoke_HistoryChanged
' Purpose: Callback: WebView2 raised HistoryChanged
'
' Description:
'   Raises HistoryChanged (no arguments).
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_HistoryChanged( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent HistoryChanged
    Invoke_HistoryChanged = 0
End Function

'=======================================================
' Function: Invoke_NavigationCompleted
' Purpose: Callback: WebView2 raised NavigationCompleted
'
' Description:
'   Clears the NavigateSync wait flag, then raises
'   NavigationCompleted with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_NavigationCompleted( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    m_IsNavigating = False
    RaiseEvent NavigationCompleted(sender, args)
    Invoke_NavigationCompleted = 0
End Function

'=======================================================
' Function: Invoke_FrameNavigationStarting
' Purpose: Callback: WebView2 raised FrameNavigationStarting
'
' Description:
'   Raises FrameNavigationStarting with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_FrameNavigationStarting( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent FrameNavigationStarting(sender, args)
    Invoke_FrameNavigationStarting = 0
End Function

'=======================================================
' Function: Invoke_FrameNavigationCompleted
' Purpose: Callback: WebView2 raised FrameNavigationCompleted
'
' Description:
'   Raises FrameNavigationCompleted with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_FrameNavigationCompleted( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent FrameNavigationCompleted(sender, args)
    Invoke_FrameNavigationCompleted = 0
End Function

'=======================================================
' Function: Invoke_ScriptDialogOpening
' Purpose: Callback: WebView2 raised ScriptDialogOpening
'
' Description:
'   Raises ScriptDialogOpening with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_ScriptDialogOpening( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ScriptDialogOpening(sender, args)
    Invoke_ScriptDialogOpening = 0
End Function

'=======================================================
' Function: Invoke_PermissionRequested
' Purpose: Callback: WebView2 raised PermissionRequested
'
' Description:
'   Raises PermissionRequested with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_PermissionRequested( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent PermissionRequested(sender, args)
    Invoke_PermissionRequested = 0
End Function

'=======================================================
' Function: Invoke_ProcessFailed
' Purpose: Callback: WebView2 raised ProcessFailed
'
' Description:
'   Raises ProcessFailed with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_ProcessFailed( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ProcessFailed(sender, args)
    Invoke_ProcessFailed = 0
End Function

'=======================================================
' Function: Invoke_WebMessageReceived
' Purpose: Callback: WebView2 raised WebMessageReceived
'
' Description:
'   Reads the source URI, the message as JSON and, if it is a
'   string, the message as text from the args interface (slots
'   3, 4, 5), frees each string and raises WebMessageReceived.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_WebMessageReceived( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long

    ' get_Source (index 3)
    Dim strSource As String, pStr As LongPtr
    dcf args, 3, "get_Source", VarPtr(pStr)
    If pStr <> 0 Then strSource = PtrToStrW(pStr): CoTaskMemFree pStr: pStr = 0

    ' get_WebMessageAsJson (index 4)
    Dim strJson As String
    dcf args, 4, "get_WebMessageAsJson", VarPtr(pStr)
    If pStr <> 0 Then strJson = PtrToStrW(pStr): CoTaskMemFree pStr: pStr = 0

    ' TryGetWebMessageAsString (index 5)
    Dim strMsg As String
    dcf args, 5, "TryGetWebMessageAsString", VarPtr(pStr)
    If pStr <> 0 Then strMsg = PtrToStrW(pStr): CoTaskMemFree pStr: pStr = 0

    RaiseEvent WebMessageReceived(strSource, strJson, strMsg)
    Invoke_WebMessageReceived = 0
End Function

'=======================================================
' Function: Invoke_NewWindowRequested
' Purpose: Callback: WebView2 raised NewWindowRequested
'
' Description:
'   Raises NewWindowRequested with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_NewWindowRequested( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent NewWindowRequested(sender, args)
    Invoke_NewWindowRequested = 0
End Function

'=======================================================
' Function: Invoke_DocumentTitleChanged
' Purpose: Callback: WebView2 raised DocumentTitleChanged
'
' Description:
'   Raises DocumentTitleChanged (no arguments).
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_DocumentTitleChanged( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent DocumentTitleChanged
    Invoke_DocumentTitleChanged = 0
End Function

'=======================================================
' Function: Invoke_ContainsFullScreenElementChanged
' Purpose: Callback: WebView2 raised ContainsFullScreenElementChanged
'
' Description:
'   Raises ContainsFullScreenElementChanged (no arguments).
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_ContainsFullScreenElementChanged( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent ContainsFullScreenElementChanged
    Invoke_ContainsFullScreenElementChanged = 0
End Function

'=======================================================
' Function: Invoke_WebResourceRequested
' Purpose: Callback: WebView2 raised WebResourceRequested
'
' Description:
'   Raises WebResourceRequested with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_WebResourceRequested( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent WebResourceRequested(sender, args)
    Invoke_WebResourceRequested = 0
End Function

'=======================================================
' Function: Invoke_WindowCloseRequested
' Purpose: Callback: WebView2 raised WindowCloseRequested
'
' Description:
'   Raises WindowCloseRequested with sender and args.
'   Called by WebView2 through the thunk.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the interface that raised the event (ICoreWebView2 or
'     ICoreWebView2Controller).
'   args - the event's args interface, or 0 when it has none.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_WindowCloseRequested( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long
    RaiseEvent WindowCloseRequested(sender, args)
    Invoke_WindowCloseRequested = 0
End Function


' ==============================================
' Section 15: AddScriptToExecuteOnDocumentCreated (Index 27/28)
' ==============================================

'=======================================================
' Function: AddScriptToExecuteOnDocumentCreated
' Purpose: Add a script that runs on every new document
'
' Description:
'   ICoreWebView2::AddScriptToExecuteOnDocumentCreated (slot 27).
'   Asynchronous: Invoke_AddScriptCompleted records the script id and
'   raises AddScriptCompleted or AddScriptFailed. Only one call can
'   be pending at a time; a second returns E_PENDING.
'
' Parameters:
'   javascript - the script. Required.
'
' Returns:
'   Long - HRESULT of the call; E_PENDING if one is already pending.
'
' Usage:
'   WV2.AddScriptToExecuteOnDocumentCreated "window.isVba = true;"
'=======================================================
Public Function AddScriptToExecuteOnDocumentCreated(ByVal javascript As String) As Long

    If m_IsScriptPending Then
        'Debug.Print "AddScriptToExecuteOnDocumentCreated: previous call still pending"
        AddScriptToExecuteOnDocumentCreated = E_PENDING
        Exit Function
    End If

    m_IsScriptPending = True
    m_PendingScript = javascript

    Dim fakeObj As LongPtr
    fakeObj = EnsureCallbackHandler("__add_script", "Invoke_AddScriptCompleted")
    If fakeObj = 0 Then
        m_IsScriptPending = False
        Exit Function
    End If

    AddScriptToExecuteOnDocumentCreated = dcf(m_pWebView, 27, _
        "AddScriptToExecuteOnDocumentCreated", StrPtr(javascript), fakeObj)
End Function

'=======================================================
' Function: Invoke_AddScriptCompleted
' Purpose: Callback: the document-created script has been added
'
' Description:
'   Stores the id with the script in m_Scripts, clears the pending
'   state and raises AddScriptCompleted or AddScriptFailed.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   errorCode - HRESULT of the operation; 0 on success.
'   resultIdPtr - LPCWSTR id of the added script.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_AddScriptCompleted( _
    ByVal pThis As LongPtr, _
    ByVal errorCode As Long, _
    ByVal resultIdPtr As LongPtr) As Long

    Dim scriptId As String
    Dim javascript As String
    scriptId = PtrToStrW(resultIdPtr)
    javascript = m_PendingScript

    If errorCode = 0 Then
        m_ScriptCount = m_ScriptCount + 1
        ReDim Preserve m_Scripts(0 To m_ScriptCount - 1)
        m_Scripts(m_ScriptCount - 1).scriptId = scriptId
        m_Scripts(m_ScriptCount - 1).javascript = javascript
    End If

    m_PendingScript = ""
    m_IsScriptPending = False

    If errorCode = 0 Then
        RaiseEvent AddScriptCompleted(scriptId, javascript)
    Else
        RaiseEvent AddScriptFailed(javascript, errorCode)
    End If

    Invoke_AddScriptCompleted = 0
End Function

'=======================================================
' Function: RemoveScriptToExecuteOnDocumentCreated
' Purpose: Remove a document-created script by id
'
' Description:
'   ICoreWebView2::RemoveScriptToExecuteOnDocumentCreated (slot 28),
'   then drops it from m_Scripts.
'
' Parameters:
'   scriptId - id from the AddScriptCompleted event. Required.
'
' Returns:
'   Long - HRESULT.
'
' Usage:
'   WV2.RemoveScriptToExecuteOnDocumentCreated scriptId
'=======================================================
Public Function RemoveScriptToExecuteOnDocumentCreated(ByVal scriptId As String) As Long
    RemoveScriptToExecuteOnDocumentCreated = dcf(m_pWebView, 28, _
        "RemoveScriptToExecuteOnDocumentCreated", StrPtr(scriptId))

    ' Remove it from the internal list
    Dim i As Long, j As Long
    For i = 0 To m_ScriptCount - 1
        If m_Scripts(i).scriptId = scriptId Then
            For j = i To m_ScriptCount - 2
                m_Scripts(j) = m_Scripts(j + 1)
            Next j
            m_ScriptCount = m_ScriptCount - 1
            If m_ScriptCount = 0 Then Erase m_Scripts _
            Else ReDim Preserve m_Scripts(0 To m_ScriptCount - 1)
            Exit For
        End If
    Next i
End Function


' ==============================================
' Section 16: ExecuteScript (Index 29)
' ==============================================

'=======================================================
' Function: ExecuteScriptAsync
' Purpose: Run a script in the current page without waiting
'
' Description:
'   ICoreWebView2::ExecuteScript (slot 29). The JSON result arrives in
'   Invoke_ExecuteScript, which sets LastScriptResult and raises
'   ReceiveScriptResult. Only one call can be pending at a time.
'
' Parameters:
'   script - the JavaScript to run. Required.
'
' Returns:
'   Long - HRESULT of the call; E_PENDING if one is already pending.
'
' Usage:
'   WV2.ExecuteScriptAsync "document.title"
'=======================================================
Public Function ExecuteScriptAsync(ByVal script As String) As Long

    If m_IsExecuteScriptPending Then
        'Debug.Print "ExecuteScript: previous call still pending"
        ExecuteScriptAsync = E_PENDING
        Exit Function
    End If

    m_IsExecuteScriptPending = True

    Dim fakeObj As LongPtr
    fakeObj = EnsureCallbackHandler("__exec_script", "Invoke_ExecuteScript")
    If fakeObj = 0 Then
        m_IsExecuteScriptPending = False
        Exit Function
    End If

    ExecuteScriptAsync = dcf(m_pWebView, 29, "ExecuteScript", StrPtr(script), fakeObj)
End Function

'=======================================================
' Function: Invoke_ExecuteScript
' Purpose: Callback: ExecuteScript has finished
'
' Description:
'   Stores the JSON result in LastScriptResult, clears the pending
'   and running flags and raises ReceiveScriptResult.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   errorCode - HRESULT of the operation; 0 on success.
'   resultJsonPtr - LPCWSTR JSON result, or 0.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_ExecuteScript( _
    ByVal pThis As LongPtr, _
    ByVal errorCode As Long, _
    ByVal resultJsonPtr As LongPtr) As Long

    Dim jsonResult As String
    If resultJsonPtr <> 0 Then jsonResult = PtrToStrW(resultJsonPtr)
    LastScriptResult = jsonResult

    m_IsExecuteScriptPending = False
    m_IsScriptRunning = False

    RaiseEvent ReceiveScriptResult(jsonResult)
    Invoke_ExecuteScript = 0
End Function

'=======================================================
' Function: ExecuteScriptSync
' Purpose: Run a script and wait for its JSON result
'
' Description:
'   Calls ExecuteScriptAsync and pumps DoEvents until the result
'   arrives or the timeout passes.
'
' Parameters:
'   script - the JavaScript to run. Required.
'   TimeoutSec - maximum wait in seconds. Default: 5.
'
' Returns:
'   String - the JSON result (LastScriptResult; on timeout, whatever
'     the previous call left there).
'
' Usage:
'   t = WV2.ExecuteScriptSync("document.title")   ' returns a JSON string
'=======================================================
Public Function ExecuteScriptSync( _
    ByVal script As String, Optional ByVal TimeoutSec As Double = 5) As String

    m_IsScriptRunning = True
    ExecuteScriptAsync script

    Dim start As Double: start = Timer
    Do While m_IsScriptRunning
        DoEvents
        If Timer - start > TimeoutSec Then
            'Debug.Print "ExecuteScriptSync: Timeout!"
            m_IsScriptRunning = False
            Exit Do
        End If
        Sleep WAIT_PAUSE_MS
    Loop

    ExecuteScriptSync = LastScriptResult
End Function


' ==============================================
' Section 17: CapturePreview (Index 30)
' ==============================================

'=======================================================
' Function: CapturePreview
' Purpose: Capture the visible page into a stream
'
' Description:
'   ICoreWebView2::CapturePreview (slot 30). Completes in
'   Invoke_CapturePreviewCompleted (CapturePreviewCompleted event).
'
' Parameters:
'   Format - COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT (PNG or JPEG). Required.
'   pStream - IStream to write the image to. Required.
'
' Returns:
'   Long - HRESULT of the call.
'
' Usage:
'   hr = WV2.CapturePreview(COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT_PNG, pStream)
'=======================================================
Public Function CapturePreview( _
    ByVal Format As COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT, _
    ByVal pStream As LongPtr) As Long

    Dim fakeObj As LongPtr
    fakeObj = EnsureCallbackHandler("__capture_preview", "Invoke_CapturePreviewCompleted")
    If fakeObj = 0 Then Exit Function

    CapturePreview = dcf(m_pWebView, 30, "CapturePreview", CLng(Format), pStream, fakeObj)
End Function

'=======================================================
' Function: CapturePreviewToFile
' Purpose: Capture the visible page into an image file
'
' Description:
'   Creates the folder, opens a file stream (SHCreateStreamOnFileW)
'   and calls CapturePreview; the stream is released when the
'   capture completes. FolderPath and FilePath are joined as is, so
'   FolderPath needs its trailing backslash.
'
' Parameters:
'   FolderPath - output folder, ending in "\". Required.
'   FilePath - file name inside that folder. Required.
'   isJpeg - True for JPEG, False for PNG. Default: False.
'
' Returns:
'   Long - HRESULT of opening the stream or of the capture call.
'
' Usage:
'   hr = WV2.CapturePreviewToFile("C:\Temp\", "page.png")
'=======================================================
Public Function CapturePreviewToFile( _
    ByVal FolderPath As String, ByVal FilePath As String, _
    Optional ByVal isJpeg As Boolean = False) As Long

    Dim fullPath As String: fullPath = FolderPath & FilePath
    CreateDeepFolder FolderPath

    Dim pStream As LongPtr
    Dim hr As Long
    hr = SHCreateStreamOnFileW(StrPtr(fullPath), _
        STGM_CREATE Or STGM_READWRITE Or STGM_SHARE_DENY_NONE, pStream)
    If hr <> 0 Or pStream = 0 Then
        CapturePreviewToFile = hr
        Exit Function
    End If

    m_pCaptureStream = pStream
    CapturePreviewToFile = CapturePreview(IIf(isJpeg, 1, 0), pStream)
End Function

'=======================================================
' Function: Invoke_CapturePreviewCompleted
' Purpose: Callback: CapturePreview has finished
'
' Description:
'   Releases the file stream (if CapturePreviewToFile opened one) and
'   raises CapturePreviewCompleted.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   errorCode - HRESULT of the operation; 0 on success.
'   dummy - unused.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_CapturePreviewCompleted( _
    ByVal pThis As LongPtr, _
    ByVal errorCode As Long, _
    ByVal dummy As LongPtr) As Long

    'Debug.Print "CapturePreviewCompleted: hr=&H" & Hex(errorCode)

    If m_pCaptureStream <> 0 Then
        dcf m_pCaptureStream, 2, "IStream.Release"
        m_pCaptureStream = 0
    End If

    RaiseEvent CapturePreviewCompleted(errorCode)
    Invoke_CapturePreviewCompleted = 0
End Function


' ==============================================
' Section 18: CallDevToolsProtocolMethod (Index 36)
' ==============================================

'=======================================================
' Function: CallDevToolsProtocolMethod
' Purpose: Call a Chrome DevTools Protocol method asynchronously
'
' Description:
'   ICoreWebView2::CallDevToolsProtocolMethod (slot 36). Each call
'   gets its own handler (not reused) and a request id; the result
'   arrives as the CDPMethodCompleted event.
'
' Parameters:
'   methodName - CDP method, e.g. "Page.captureScreenshot". Required.
'   parameterAsJson - its parameters as a JSON object, e.g. "{}". Required.
'
' Returns:
'   Long - the request id (> 0) on success, otherwise the failing HRESULT.
'
' Usage:
'   id = WV2.CallDevToolsProtocolMethod("Browser.getVersion", "{}")
'=======================================================
Public Function CallDevToolsProtocolMethod( _
    ByVal methodName As String, ByVal parameterAsJson As String) As Long

    m_CDPNextId = m_CDPNextId + 1
    Dim requestId As Long: requestId = m_CDPNextId

    ' Create a handler for this request (not reused)
    Dim vtbl As LongPtr: vtbl = CreateHandlerVTable("Invoke_CDPMethodCompleted")
    If vtbl = 0 Then
        CallDevToolsProtocolMethod = &H80004005  ' E_FAIL
        Exit Function
    End If
    Dim fakeObj As LongPtr: fakeObj = AllocFakeObj(vtbl)
    If fakeObj = 0 Then
        VirtualFree vtbl, 0, MEM_RELEASE
        CallDevToolsProtocolMethod = &H80004005
        Exit Function
    End If

    ' Record the request
    m_CDPRequestCount = m_CDPRequestCount + 1
    ReDim Preserve m_CDPRequests(0 To m_CDPRequestCount - 1)
    With m_CDPRequests(m_CDPRequestCount - 1)
        .requestId = requestId
        .methodName = methodName
        .vtblBlock = vtbl
        .fakeObj = fakeObj
    End With

    ' Register the fakeObj -> Key reverse lookup
    m_fakeObjToKey(CStr(fakeObj)) = "__cdp_" & requestId

    Dim hr As Long
    hr = dcf(m_pWebView, 36, "CallDevToolsProtocolMethod", _
        StrPtr(methodName), StrPtr(parameterAsJson), fakeObj)

    If hr = 0 Then
        CallDevToolsProtocolMethod = requestId
    Else
        ' Clean up after a failure
        FreeHandlerMemory vtbl, fakeObj
        m_fakeObjToKey.Remove CStr(fakeObj)
        m_CDPRequestCount = m_CDPRequestCount - 1
        If m_CDPRequestCount = 0 Then Erase m_CDPRequests _
        Else ReDim Preserve m_CDPRequests(0 To m_CDPRequestCount - 1)
        CallDevToolsProtocolMethod = hr
    End If
End Function

'=======================================================
' Function: Invoke_CDPMethodCompleted
' Purpose: Callback: a CDP method call has finished
'
' Description:
'   Finds the request by its fake object, frees that handler, removes
'   the request and raises CDPMethodCompleted with its id and name.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   errorCode - HRESULT of the operation; 0 on success.
'   resultPtr - LPCWSTR JSON result, or 0.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_CDPMethodCompleted( _
    ByVal pThis As LongPtr, _
    ByVal errorCode As Long, _
    ByVal resultPtr As LongPtr) As Long

    ' Find the request that pThis (= fakeObj) belongs to
    Dim i As Long, j As Long
    Dim methodName As String
    Dim requestId As Long
    Dim found As Boolean

    For i = 0 To m_CDPRequestCount - 1
        If m_CDPRequests(i).fakeObj = pThis Then
            methodName = m_CDPRequests(i).methodName
            requestId = m_CDPRequests(i).requestId

            ' Free the memory
            FreeHandlerMemory m_CDPRequests(i).vtblBlock, m_CDPRequests(i).fakeObj
            m_fakeObjToKey.Remove CStr(pThis)

            ' Close the gap in the array
            For j = i To m_CDPRequestCount - 2
                m_CDPRequests(j) = m_CDPRequests(j + 1)
            Next j
            m_CDPRequestCount = m_CDPRequestCount - 1
            If m_CDPRequestCount = 0 Then
                Erase m_CDPRequests
            Else
                ReDim Preserve m_CDPRequests(0 To m_CDPRequestCount - 1)
            End If
            found = True
            Exit For
        End If
    Next i

    Dim strResult As String
    If resultPtr <> 0 Then strResult = PtrToStrW(resultPtr)

    If found Then
        RaiseEvent CDPMethodCompleted(requestId, methodName, errorCode, strResult)
    Else
        'Debug.Print "CDPMethodCompleted: unknown request pThis=&H" & Hex(pThis)
    End If

    Invoke_CDPMethodCompleted = 0
End Function


' ==============================================
' Section 19: DevToolsProtocolEventReceiver (Index 42)
' ==============================================

'=======================================================
' Function: add_DevToolsProtocolEventReceived
' Purpose: Subscribe to a Chrome DevTools Protocol event
'
' Description:
'   Gets the event's receiver (ICoreWebView2 slot 42), registers
'   Invoke_DTPEventReceived on it (add_ slot 3, remove_ slot 4) under
'   the key "DTP." & eventName and keeps the receiver for release.
'   The event usually has to be enabled with its CDP domain's
'   enable method first.
'
' Parameters:
'   eventName - CDP event, e.g. "Network.requestWillBeSent". Required.
'
' Returns:
'   String - the key, or "" on failure or if already registered.
'
' Usage:
'   WV2.add_DevToolsProtocolEventReceived "Network.requestWillBeSent"
'=======================================================
Public Function add_DevToolsProtocolEventReceived(ByVal eventName As String) As String
    Dim Key As String: Key = "DTP." & eventName

    If m_handlers.Exists(Key) Then
        'Debug.Print "add_DevToolsProtocolEventReceived: already registered - " & eventName
        Exit Function
    End If

    ' 1. Get the receiver with GetDevToolsProtocolEventReceiver
    Dim receiverPtr As LongPtr
    Dim hr As Long
    hr = dcf(m_pWebView, 42, "GetDevToolsProtocolEventReceiver", _
        StrPtr(eventName), VarPtr(receiverPtr))
    If hr <> 0 Or receiverPtr = 0 Then Exit Function

    ' 2. Build the handler
    Dim vtbl As LongPtr: vtbl = CreateHandlerVTable("Invoke_DTPEventReceived")
    If vtbl = 0 Then
        dcf receiverPtr, 2, "Receiver.Release"
        Exit Function
    End If
    Dim fakeObj As LongPtr: fakeObj = AllocFakeObj(vtbl)
    If fakeObj = 0 Then
        VirtualFree vtbl, 0, MEM_RELEASE
        dcf receiverPtr, 2, "Receiver.Release"
        Exit Function
    End If

    ' 3. Call add_DevToolsProtocolEventReceived on the receiver (index 3)
    '    remove is index 4
    Dim token As LongPtr
    hr = dcf(receiverPtr, 3, "add_DevToolsProtocolEventReceived", fakeObj, VarPtr(token))
    If hr <> 0 Then
        FreeHandlerMemory vtbl, fakeObj
        dcf receiverPtr, 2, "Receiver.Release"
        Exit Function
    End If

    ' 4. Add the entry
    m_handlerCount = m_handlerCount + 1
    ReDim Preserve m_handlerData(0 To m_handlerCount - 1)
    Dim idx As Long: idx = m_handlerCount - 1

    With m_handlerData(idx)
        .Key = Key
        .vtblBlock = vtbl
        .fakeObj = fakeObj
        .isEvent = True
        .pInterface = receiverPtr  ' remove_ is called on the receiver
        .removeIndex = 4           ' remove_DevToolsProtocolEventReceived
        .token = token
        .pExtraRelease = receiverPtr  ' released in Finalize / RemoveEventHandler
        .active = True
    End With

    m_handlers(Key) = idx
    m_fakeObjToKey(CStr(fakeObj)) = Key

    'Debug.Print "DTP Event Registered: " & eventName
    add_DevToolsProtocolEventReceived = Key
End Function

'=======================================================
' Function: Invoke_DTPEventReceived
' Purpose: Callback: a subscribed CDP event arrived
'
' Description:
'   Recovers eventName from the handler key, reads the parameter
'   JSON (args slot 3) and raises DevToolsProtocolEventReceived.
'
' Parameters:
'   pThis - the fake handler object WebView2 called (supplied by the thunk).
'   sender - the ICoreWebView2 that raised the event.
'   args - ICoreWebView2DevToolsProtocolEventReceivedEventArgs.
'
' Returns:
'   Long - S_OK (0).
'
' Usage:
'   ' called by WebView2, not by VBA code
'=======================================================
Public Function Invoke_DTPEventReceived( _
    ByVal pThis As LongPtr, ByVal sender As LongPtr, ByVal args As LongPtr) As Long

    ' Look up the key from pThis (= fakeObj) -> eventName
    Dim Key As String: Key = LookupKeyByFakeObj(pThis)
    Dim eventName As String
    If Len(Key) > 4 Then eventName = Mid$(Key, 5)  ' strip the "DTP." prefix

    ' get_ParameterObjectAsJson (index 3 of args)
    Dim paramJson As String
    Dim pStr As LongPtr
    dcf args, 3, "get_ParameterObjectAsJson", VarPtr(pStr)
    If pStr <> 0 Then
        paramJson = PtrToStrW(pStr)
        CoTaskMemFree pStr
    End If

    RaiseEvent DevToolsProtocolEventReceived(eventName, paramJson)
    Invoke_DTPEventReceived = 0
End Function

'=======================================================
' Function: remove_DevToolsProtocolEventReceived
' Purpose: Unsubscribe from a CDP event
'
' Parameters:
'   eventName - the name it was subscribed with. Required.
'
' Returns:
'   Long - HRESULT from RemoveEventHandler (-1 if not registered).
'
' Usage:
'   WV2.remove_DevToolsProtocolEventReceived "Network.requestWillBeSent"
'=======================================================
Public Function remove_DevToolsProtocolEventReceived(ByVal eventName As String) As Long
    remove_DevToolsProtocolEventReceived = RemoveEventHandler("DTP." & eventName)
End Function


' ==============================================
' Section 20: Resize
' ==============================================

'=======================================================
' Sub: ResizeWebView
' Purpose: Fit the browser to the Frame's current inside size
'
' Description:
'   Converts the Frame's InsideWidth/InsideHeight from points to
'   pixels and calls put_Bounds. Does nothing before the controller
'   exists. Call it from the form's Resize event.
'
' Usage:
'   Private Sub UserForm_Resize(): WV2.ResizeWebView: End Sub
'=======================================================
Public Sub ResizeWebView()
    If m_pController = 0 Or m_targetFrame Is Nothing Then Exit Sub

    Dim L(3) As Long
    L(0) = 0: L(1) = 0
    L(2) = PtsToPx(m_targetFrame.InsideWidth, False)
    L(3) = PtsToPx(m_targetFrame.InsideHeight, True)
    dcf m_pController, 6, "put_Bounds", VarPtr(L(0))
End Sub


' ==============================================
' Section 21: Full cleanup (Finalize)
' ==============================================

'=======================================================
' Sub: Finalize
' Purpose: Release every handler, COM interface and block of memory
'
' Description:
'   Removes all handlers (calling remove_ for events), frees pending
'   CDP requests, releases Settings / WebView / Controller (after
'   Close) / Environment and any capture stream, frees the shared
'   stubs and clears all state. Safe to call twice. Must run before
'   the instance is dropped or the project is reset (see the banner).
'
' Usage:
'   WV2.Finalize: Set WV2 = Nothing
'=======================================================
Public Sub Finalize()

    If Not m_Initialized Then Exit Sub

    ' --- 1. Remove every handler ---
    Dim keys As Variant
    If m_handlers.Count > 0 Then
        keys = m_handlers.keys
        Dim i As Long
        For i = UBound(keys) To LBound(keys) Step -1
            Dim Key As String: Key = CStr(keys(i))
            ' __xxx one-shot callbacks (no add_/remove_) -> just free the memory
            Dim idx As Long
            If m_handlers.Exists(Key) Then
                idx = m_handlers(Key)
                If m_handlerData(idx).isEvent Then
                    RemoveEventHandler Key
                Else
                    ' Not an event handler: free the memory only
                    Dim fakeObjKey As String
                    fakeObjKey = CStr(m_handlerData(idx).fakeObj)
                    If m_fakeObjToKey.Exists(fakeObjKey) Then m_fakeObjToKey.Remove fakeObjKey
                    FreeHandlerMemory m_handlerData(idx).vtblBlock, m_handlerData(idx).fakeObj
                    m_handlerData(idx).active = False
                    m_handlers.Remove Key
                End If
            End If
        Next i
    End If

    ' --- 2. Free any CDP requests still pending ---
    For i = 0 To m_CDPRequestCount - 1
        FreeHandlerMemory m_CDPRequests(i).vtblBlock, m_CDPRequests(i).fakeObj
    Next i
    m_CDPRequestCount = 0
    Erase m_CDPRequests

    ' --- 3. Release the COM interfaces ---
    If m_pSettings <> 0 Then dcf m_pSettings, 2, "Settings.Release": m_pSettings = 0
    If m_pWebView <> 0 Then dcf m_pWebView, 2, "WebView.Release": m_pWebView = 0
    If m_pController <> 0 Then
        dcf m_pController, 24, "Controller.Close"
        dcf m_pController, 2, "Controller.Release"
        m_pController = 0
    End If
    If m_pEnv <> 0 Then dcf m_pEnv, 2, "Env.Release": m_pEnv = 0

    ' --- 4. CaptureStream ---
    If m_pCaptureStream <> 0 Then
        dcf m_pCaptureStream, 2, "CaptureStream.Release"
        m_pCaptureStream = 0
    End If

    ' --- 5. Free the shared stubs ---
    If m_pStubQI <> 0 Then VirtualFree m_pStubQI, 0, MEM_RELEASE: m_pStubQI = 0
    If m_pStubAddRefRelease <> 0 Then VirtualFree m_pStubAddRefRelease, 0, MEM_RELEASE: m_pStubAddRefRelease = 0

    ' --- 6. Clear the internal data ---
    m_handlerCount = 0
    Erase m_handlerData
    m_handlers.RemoveAll
    m_fakeObjToKey.RemoveAll
    m_ScriptCount = 0
    Erase m_Scripts
    m_CDPNextId = 0

    Set m_targetFrame = Nothing
    m_targetHWnd = 0

    m_Initialized = False
    'Debug.Print "WebView2 Finalized."
End Sub


' ==============================================
' Section 22: Utilities
' ==============================================

'=======================================================
' Function: PtrToStrW
' Purpose: Copy a null-terminated UTF-16 string (LPWSTR) into a VBA String
'
' Description:
'   Does not free the source.
'
' Parameters:
'   p - pointer to the string; 0 gives "". Required.
'
' Returns:
'   String - the copied text.
'
' Usage:
'   s = PtrToStrW(pStr): CoTaskMemFree pStr
'=======================================================
Private Function PtrToStrW(ByVal p As LongPtr) As String
    If p = 0 Then Exit Function
    Dim cch As Long: cch = lstrlenW(p)
    If cch = 0 Then Exit Function
    PtrToStrW = String$(cch, vbNullChar)
    RtlMoveMemory StrPtr(PtrToStrW), p, CLngPtr(cch * 2)
End Function

'=======================================================
' Function: PtsToPx
' Purpose: Convert points to pixels at the screen DPI
'
' Parameters:
'   pts - length in points. Required.
'   isVertical - True to use the vertical DPI, False the horizontal. Required.
'
' Returns:
'   Long - length in pixels.
'
' Usage:
'   w = PtsToPx(m_targetFrame.InsideWidth, False)
'=======================================================
Private Function PtsToPx(ByVal pts As Single, ByVal isVertical As Boolean) As Long
    Dim hdc As LongPtr: hdc = GetDC(0)
    Dim dpi As Long
    If isVertical Then dpi = GetDeviceCaps(hdc, LOGPIXELSY) _
    Else dpi = GetDeviceCaps(hdc, LOGPIXELSX)
    ReleaseDC 0, hdc
    PtsToPx = CLng(pts * dpi / 72)
End Function

'=======================================================
' Sub: CreateDeepFolder
' Purpose: Create a folder and any missing parent folders
'
' Parameters:
'   FolderPath - folder to create; a trailing "\" is ignored. Required.
'
' Usage:
'   CreateDeepFolder "C:\Temp\Shots\"
'=======================================================
Private Sub CreateDeepFolder(ByVal FolderPath As String)
    If FolderPath = "" Then Exit Sub
    If Right$(FolderPath, 1) = "\" Then FolderPath = Left$(FolderPath, Len(FolderPath) - 1)
    If Dir(FolderPath, vbDirectory) <> "" Then Exit Sub

    Dim parent As String
    Dim pos As Long: pos = InStrRev(FolderPath, "\")
    If pos > 0 Then
        parent = Left$(FolderPath, pos - 1)
        CreateDeepFolder parent
    End If
    MkDir FolderPath
End Sub

'=======================================================
' Sub: DumpHandlers
' Purpose: Debug listing of the registered handlers
'
' Description:
'   Every Debug.Print in it is commented out, so as it stands it
'   prints nothing.
'
' Usage:
'   WV2.DumpHandlers
'=======================================================
Public Sub DumpHandlers()
    'Debug.Print "=== Registered Handlers ==="
    'Debug.Print "Total entries: " & m_handlerCount

    Dim keys As Variant
    If m_handlers.Count = 0 Then
        'Debug.Print "(none)"
        Exit Sub
    End If

    keys = m_handlers.keys
    Dim i As Long
    For i = LBound(keys) To UBound(keys)
        Dim k As String: k = CStr(keys(i))
        Dim idx2 As Long: idx2 = m_handlers(k)
        With m_handlerData(idx2)
            'Debug.Print "  [" & idx2 & "] Key=" & .Key & _
                " isEvent=" & .isEvent & _
                " active=" & .active & _
                " iface=&H" & Hex(.pInterface) & _
                " rmIdx=" & .removeIndex
        End With
    Next i
    'Debug.Print "==========================="
End Sub

'=======================================================
' Sub: DumpCDPRequests
' Purpose: Debug listing of the pending CDP requests
'
' Description:
'   Every Debug.Print in it is commented out, so as it stands it
'   prints nothing.
'
' Usage:
'   WV2.DumpCDPRequests
'=======================================================
Public Sub DumpCDPRequests()
    'Debug.Print "=== Pending CDP Requests ==="
    'Debug.Print "Total: " & m_CDPRequestCount
    Dim i As Long
    For i = 0 To m_CDPRequestCount - 1
        'Debug.Print "  [" & i & "] id=" & m_CDPRequests(i).requestId & _
            " method=" & m_CDPRequests(i).methodName
    Next i
    'Debug.Print "============================="
End Sub


' ==============================================
' Section 23: COM call wrapper (dcf)
' ==============================================

'=======================================================
' Function: dcf
' Purpose: Call any method of a COM vtable through DispCallFunc
'
' Description:
'   Generic wrapper, Private to this class (it shadows
'   Tools_WebView2_Helper.dcf): reads slot vtblIndex from
'   pInterface's vtable and calls it (stdcall, Long return) with the
'   ParamArray arguments; upstream says up to 16. Arguments are
'   typed by VarType: Long -> VT_I4, LongLong/LongPtr -> VT_I8,
'   Double -> VT_R8, anything else -> VT_I8 (a pointer-sized value).
'   So pass strings as StrPtr and structures as VarPtr; a Double
'   goes as 8 bytes, the same size as a LongPtr on x64.
'
' Parameters:
'   pInterface - COM interface pointer (this); 0 returns E_POINTER. Required.
'   vtblIndex - zero-based vtable slot (0-2 are IUnknown). Required.
'   funcName - label for the (commented-out) failure Debug.Print. Required.
'   args - the method's arguments after 'this'. Optional.
'
' Returns:
'   Long - the method's HRESULT, or DispCallFunc's if the call failed.
'
' Usage:
'   hr = dcf(m_pWebView, 5, "Navigate", StrPtr(uri))
'=======================================================
Private Function dcf( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal funcName As String, _
    ParamArray args() As Variant) As Long

    If pInterface = 0 Then
        'Debug.Print "dcf: null interface - " & funcName
        dcf = &H80004003  ' E_POINTER
        Exit Function
    End If

    ' Read the method address from the vtable
    Dim pVTable As LongPtr
    CopyMemory pVTable, ByVal pInterface, LenB(pVTable)
    Dim pMethod As LongPtr
    CopyMemory pMethod, ByVal (pVTable + vtblIndex * LenB(pVTable)), LenB(pMethod)

    ' Unpack the arguments into arrays
    Dim argc As Long
    argc = UBound(args) - LBound(args) + 1
    If argc < 0 Then argc = 0  ' empty ParamArray

    Dim vt() As Integer
    Dim vp() As LongPtr
    Dim vals() As Variant

    If argc > 0 Then
        ReDim vt(0 To argc - 1)
        ReDim vp(0 To argc - 1)
        ReDim vals(0 To argc - 1)

        Dim i As Long
        For i = 0 To argc - 1
            vals(i) = args(LBound(args) + i)
            Select Case VarType(vals(i))
                Case vbLong:    vt(i) = vbLong
                Case vbLongPtr: vt(i) = vbLongPtr
                Case vbDouble:  vt(i) = vbDouble
                Case Else:      vt(i) = vbLongPtr
                    If VarType(vals(i)) = vbLong Then
                        vals(i) = CLngPtr(CLng(vals(i)))
                    End If
            End Select
            vp(i) = VarPtr(vals(i))
        Next i
    End If

    Dim res As Variant
    Dim hr As Long

    If argc > 0 Then
        hr = DispCallFunc(pInterface, CLngPtr(vtblIndex) * LenB(pVTable), _
            CC_STDCALL, vbLong, argc, vt(0), vp(0), res)
    Else
        hr = DispCallFunc(pInterface, CLngPtr(vtblIndex) * LenB(pVTable), _
            CC_STDCALL, vbLong, 0, 0, 0, res)
    End If

    If hr <> 0 Then
        If Len(funcName) > 0 Then
            'Debug.Print "dcf CALL failed: " & funcName & " hr=&H" & Hex(hr)
        End If
        dcf = hr
    Else
        Dim lres As Long: lres = CLng(res)
        If lres <> 0 And Len(funcName) > 0 Then
            'Debug.Print "dcf METHOD failed: " & funcName & " result=&H" & Hex(lres)
        End If
        dcf = lres
    End If
End Function

