VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ComCallbackHandler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: ComCallbackHandler
' Library: VBA-Utilities
' Purpose: The VBA side of one WebView2 COM callback handler (one instance per handler)
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.3
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   WebView2 reports results and events through COM handler objects
'   (IUnknown + Invoke). Tools_Wv2Thunks builds each one in executable
'   memory: a slot holding a small vtable and a thunk. AddRef, Release
'   and QueryInterface are answered by Tools_Wv2Thunks itself; Invoke
'   goes through the thunk to Handler_Invoke on the ComCallbackHandler
'   instance that owns the slot. One instance serves exactly one
'   handler: one completion (environment, controller, ExecuteScript,
'   response body) or one event subscription.
'
'   The thunk shifts the arguments one place right and puts the
'   instance's ObjPtr in front as Me. So Handler_Invoke's (this, arg1,
'   arg2) are WebView2's (C++ this, first argument, second argument):
'     - events, Invoke(sender, args): arg1 = sender (the ICoreWebView2),
'       arg2 = the event's args interface
'     - completions, Invoke(errorCode, result): arg1 = the HRESULT in
'       the low 32 bits (LongPtrLowDword), arg2 = the result pointer
'   Handler_Invoke dispatches on the kind given to Init and calls the
'   owner late-bound by name (m_owner is As Object), so every receiver
'   on the owner - OnEnvironmentCompleted, OnControllerCompleted,
'   OnExecuteScriptCompleted, OnResponseContentCompleted, View_On<Event>
'   for ICoreWebView2 events, View2_On<Event> for ICoreWebView2_2
'   events - must be a Public Sub.
'
'   Lifetime: the reference count starts at 0. WebView2 AddRefs the
'   handler when it is passed in and Releases it when done; when
'   Tools_Wv2Thunks' Release brings it to 0 it calls ClearOwner (to
'   break the owner <-> handler cycle), frees the slot and drops the
'   instance. ExecuteScript and response-body handlers may run several
'   at a time: the caller tells them apart by CallbackId.
'
'   Handler_Invoke prints a trace to the Immediate window for most
'   kinds. It deliberately prints nothing for WebResourceRequested,
'   WebResourceResponseReceived and ResponseGetContent: they fire dozens
'   to hundreds of times per page, and the runtime holds the network
'   request until Invoke returns, so a slow handler stalls the page.
'   The owner only records them and returns; it must not call EvalSync
'   from inside such a handler. The IStream handed to
'   OnResponseContentCompleted is valid only during Invoke: the owner
'   reads it synchronously before returning.
'
' WARNING - Handler_Invoke's place in the class is load-bearing:
'   Tools_Wv2Thunks reads Handler_Invoke's address from method-table
'   slot 7 of this class (GetClassMethodAddrAtFixedSlot(h, 7)) and
'   writes it into every thunk. VBA gives slot 7 to Handler_Invoke only
'   while it is the class's one and only Public member. So:
'     - never add a Public Sub, Function or Property, wherever placed
'       (Public members come first in the table)
'     - never add a Public variable (its hidden Property Get takes a
'       slot)
'     - never add or move a Private or Friend procedure above
'       Handler_Invoke
'   These follow from the rule measured for the same mechanism in SafeTimer (Word 16.0
'   x64, 26-10-24); for ComCallbackHandler they were not measured separately. A broken
'   copy still compiles: WebView2 then calls the wrong method, which can crash Office.
'
' Usage:
'   ' Never created directly: Tools_Wv2Thunks.AcquireHandlerFor builds,
'   ' registers and initialises one
'   Set h = AcquireHandlerFor(HK_ExecuteScriptCompleted, Me)
'   h.CallbackId = cbid                       ' tells concurrent calls apart
'   pVTableObj = h.Slot + VTABLE_OBJ_OFFSET   ' the pointer given to WebView2
'
' Module Variables:
'   m_kind       - the HandlerKind this instance serves (set by Init)
'   m_owner      - the object notified late-bound; Nothing after ClearOwner
'   m_pSlot      - address of the thunk slot in Tools_Wv2Thunks' pool
'   m_refCount   - the COM reference count, kept by Tools_Wv2Thunks
'   m_callbackId - caller's id for concurrent ExecuteScript / response-body
'                  calls; 0 for other kinds
'
' Dependencies:
'   - Tools_Wv2Thunks: HandlerKind and its HK_* members, Wv2PtrToString;
'     AcquireHandlerFor creates and drives the instances
'   - Optional: Wv2Environment (the owner of HK_EnvironmentCompleted
'     handlers; OnEnvironmentCompleted, called late-bound)
'   - Optional: Wv2Pane (the owner of every other kind; OnControllerCompleted,
'     OnExecuteScriptCompleted, OnResponseContentCompleted,
'     OnFaviconCompleted, View_On*, View2_On*, View15_On*, Ctrl_On*,
'     called late-bound; Wv2Pane 1.5 or later for the favicon kinds,
'     1.10 or later for HK_AcceleratorKeyPressed)
'   - Host: Any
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
'   v1.3 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.2 - 26-12-26
'       * Handler_Invoke: HK_AcceleratorKeyPressed ->
'         owner.Ctrl_OnAcceleratorKeyPressed.
'   v1.1 - 26-12-06
'       * Handler_Invoke: HK_FaviconChanged -> owner.View15_OnFaviconChanged,
'         HK_GetFaviconCompleted -> owner.OnFaviconCompleted (the stream is
'         valid only during the call).
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         ComCallbackHandler), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated.
'       * Uses Tools_Wv2Thunks' Public names as renamed there (Wv2 prefix;
'         see its Change Log).
'   Full wording and older entries: ChangeLogs/ComCallbackHandler.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This class requires 64-bit VBA (x64)."
#End If

Private m_kind     As HandlerKind
Private m_owner    As Object
Private m_pSlot    As LongPtr
Private m_refCount As Long

Private m_callbackId As Long

'=======================================================
' Sub: Init
' Purpose: Set the handler's kind, owner and slot; reference count to 0
'
' Description:
'   The count starts at 0 because VBA holds no COM reference: WebView2
'   AddRefs the handler itself when it receives it (seen on a real
'   machine: 0 -> 1 inside CreateCoreWebView2EnvironmentWithOptions)
'   and its last Release (-> 0) starts the automatic release.
'
' Parameters:
'   kind  - the HandlerKind this instance serves. Required.
'   owner - the object Handler_Invoke notifies late-bound; may be
'           Nothing. Required.
'   pSlot - address of the thunk slot Tools_Wv2Thunks assigned. Required.
'
' Usage:
'   h.Init kind, owner, pSlot   ' in Tools_Wv2Thunks.AcquireHandlerFor
'=======================================================
Friend Sub Init( _
    ByVal kind As HandlerKind, _
    ByVal owner As Object, _
    ByVal pSlot As LongPtr)

    m_kind = kind
    Set m_owner = owner
    m_pSlot = pSlot
    m_refCount = 0
End Sub

'=======================================================
' Property Get: RefCount
' Purpose: The handler's COM reference count
'
' Returns:
'   Long - the current count
'
' Usage:
'   n = m_handlers(idx).RefCount + 1   ' in Tools_Wv2Thunks' AddRef
'=======================================================
Friend Property Get RefCount() As Long
    RefCount = m_refCount
End Property

'=======================================================
' Property Let: RefCount
' Purpose: Store the handler's COM reference count
'
' Parameters:
'   v - the new count. Required.
'
' Usage:
'   m_handlers(idx).RefCount = n   ' in Tools_Wv2Thunks' AddRef / Release
'=======================================================
Friend Property Let RefCount(ByVal v As Long)
    m_refCount = v
End Property

'=======================================================
' Property Get: Slot
' Purpose: Address of this handler's thunk slot
'
' Description:
'   Not the pointer to give WebView2: that is Slot + VTABLE_OBJ_OFFSET.
'
' Returns:
'   LongPtr - the slot address set by Init
'
' Usage:
'   pVTableObj = h.Slot + VTABLE_OBJ_OFFSET
'=======================================================
Friend Property Get Slot() As LongPtr
    Slot = m_pSlot
End Property

'=======================================================
' Property Get: kind
' Purpose: The HandlerKind this instance serves
'
' Returns:
'   HandlerKind - the kind set by Init
'
' Usage:
'   If h.kind = HK_ExecuteScriptCompleted Then ...
'=======================================================
Friend Property Get kind() As HandlerKind
    kind = m_kind
End Property

'=======================================================
' Property Get: CallbackId
' Purpose: The caller's id for this call (concurrent one-shot handlers)
'
' Returns:
'   Long - the id set through Property Let; 0 when never set
'
' Usage:
'   id = h.CallbackId
'=======================================================
Friend Property Get callbackId() As Long
    callbackId = m_callbackId
End Property

'=======================================================
' Property Let: CallbackId
' Purpose: Tag this handler with the caller's id for the call
'
' Description:
'   ExecuteScript and response-body handlers can be in flight several
'   at a time and their Invoke carries no identifier. Wv2Pane numbers
'   each call, sets the number here straight after AcquireHandlerFor,
'   and Handler_Invoke passes it back to OnExecuteScriptCompleted /
'   OnResponseContentCompleted.
'
' Parameters:
'   v - the id. Required.
'
' Usage:
'   h.CallbackId = cbid   ' in Wv2Pane.View_ExecuteScript
'=======================================================
Friend Property Let callbackId(ByVal v As Long)
    m_callbackId = v
End Property

'=======================================================
' Sub: ClearOwner
' Purpose: Drop the reference to the owner, breaking the reference cycle
'
' Description:
'   Called by Tools_Wv2Thunks when the reference count reaches 0,
'   before it frees the slot, and when it tears the pool down.
'
' Usage:
'   h.ClearOwner   ' in Tools_Wv2Thunks' Release path
'=======================================================
Friend Sub ClearOwner()
    Set m_owner = Nothing
End Sub

'=======================================================
' Function: Handler_Invoke
' Purpose: The handler's Invoke: receive a WebView2 callback and notify the owner
'
' Description:
'   Must stay the class's only Public member, at method-table slot 7
'   (see WARNING in the banner). By kind:
'     - EnvironmentCompleted -> owner.OnEnvironmentCompleted
'       errorCode, pEnvironment
'     - ControllerCompleted -> owner.OnControllerCompleted errorCode,
'       pController
'     - NavigationStarting, NavigationCompleted, WebMessageReceived,
'       DocumentTitleChanged, NewWindowRequested, HistoryChanged,
'       WebResourceRequested -> owner.View_On<Event> sender, args
'     - DOMContentLoaded, WebResourceResponseReceived ->
'       owner.View2_On<Event> sender, args (ICoreWebView2_2 events)
'     - ResponseGetContent -> owner.OnResponseContentCompleted
'       CallbackId, errorCode, pStream (0 when the response has no
'       body; valid only during this call)
'     - FaviconChanged -> owner.View15_OnFaviconChanged sender, args
'       (ICoreWebView2_15)
'     - GetFaviconCompleted -> owner.OnFaviconCompleted errorCode,
'       pStream (valid only during this call)
'     - AcceleratorKeyPressed -> owner.Ctrl_OnAcceleratorKeyPressed
'       sender, args (an ICoreWebView2Controller event; no trace, as it
'       comes for every such key)
'     - ExecuteScriptCompleted -> owner.OnExecuteScriptCompleted
'       CallbackId, errorCode, result: the JSON result string is copied
'       with Wv2PtrToString first, because the LPCWSTR is valid only
'       during Invoke
'   DocumentTitleChanged and HistoryChanged args carry nothing: the
'   owner reads the title, source and back/forward state from sender.
'   Nothing is called when the owner has been cleared. Most kinds print
'   a trace to the Immediate window; the three high-volume network
'   kinds do not (see the banner).
'
' Parameters:
'   this - the handler object's address (WebView2's C++ this); unused.
'          Required.
'   arg1 - WebView2's first argument: the sender for an event, the
'          HRESULT (low 32 bits) for a completion. Required.
'   arg2 - WebView2's second argument: the event args, or the result
'          pointer. Required.
'
' Returns:
'   Long - 0 (S_OK), always
'
' Usage:
'   ' Called by WebView2 through the thunk Tools_Wv2Thunks built for
'   ' this instance; nothing in VBA calls it directly
'=======================================================
Public Function Handler_Invoke( _
    ByVal this As LongPtr, _
    ByVal arg1 As LongPtr, _
    ByVal arg2 As LongPtr) As Long

    Select Case m_kind
        Case HK_EnvironmentCompleted
            Dim errorCode As Long
            errorCode = LongPtrLowDword(arg1)
            Debug.Print "ComCallbackHandler.Invoke[HK_EnvironmentCompleted]"
            Debug.Print "  this        :", this
            Debug.Print "  errorCode   :", errorCode
            Debug.Print "  pEnvironment:", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.OnEnvironmentCompleted errorCode, arg2
            End If

        Case HK_ControllerCompleted
            Dim errorCode2 As Long
            errorCode2 = LongPtrLowDword(arg1)
            Debug.Print "ComCallbackHandler.Invoke[HK_ControllerCompleted]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  errorCode   :", errorCode2
            Debug.Print "  pController :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.OnControllerCompleted errorCode2, arg2
            End If

        Case HK_NavigationStarting
            Debug.Print "ComCallbackHandler.Invoke[HK_NavigationStarting]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnNavigationStarting arg1, arg2
            End If

        Case HK_NavigationCompleted
            Debug.Print "ComCallbackHandler.Invoke[HK_NavigationCompleted]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnNavigationCompleted arg1, arg2
            End If

        Case HK_WebMessageReceived
            Debug.Print "ComCallbackHandler.Invoke[HK_WebMessageReceived]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnWebMessageReceived arg1, arg2
            End If

        Case HK_DocumentTitleChanged
            Debug.Print "ComCallbackHandler.Invoke[HK_DocumentTitleChanged]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnDocumentTitleChanged arg1, arg2
            End If

        Case HK_NewWindowRequested
            Debug.Print "ComCallbackHandler.Invoke[HK_NewWindowRequested]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnNewWindowRequested arg1, arg2
            End If

        Case HK_HistoryChanged
            Debug.Print "ComCallbackHandler.Invoke[HK_HistoryChanged]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View_OnHistoryChanged arg1, arg2
            End If

        Case HK_DOMContentLoaded
            Debug.Print "ComCallbackHandler.Invoke[HK_DOMContentLoaded]"
            Debug.Print "  this        :", this
            Debug.Print "  arg1 (raw)  :", arg1
            Debug.Print "  arg2 (raw)  :", arg2
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.View2_OnDOMContentLoaded arg1, arg2
            End If

        Case HK_WebResourceRequested
            If Not (m_owner Is Nothing) Then
                m_owner.View_OnWebResourceRequested arg1, arg2
            End If

        Case HK_WebResourceResponseReceived
            If Not (m_owner Is Nothing) Then
                m_owner.View2_OnWebResourceResponseReceived arg1, arg2
            End If

        Case HK_ResponseGetContent
            Dim errorCode4 As Long
            errorCode4 = LongPtrLowDword(arg1)

            If Not (m_owner Is Nothing) Then
                m_owner.OnResponseContentCompleted m_callbackId, errorCode4, arg2
            End If

        Case HK_FaviconChanged
            Debug.Print "ComCallbackHandler.Invoke[HK_FaviconChanged]"
            If Not (m_owner Is Nothing) Then
                m_owner.View15_OnFaviconChanged arg1, arg2
            End If

        Case HK_GetFaviconCompleted
            Dim errorCode5 As Long
            errorCode5 = LongPtrLowDword(arg1)
            Debug.Print "ComCallbackHandler.Invoke[HK_GetFaviconCompleted] errorCode=" & errorCode5
            If Not (m_owner Is Nothing) Then
                m_owner.OnFaviconCompleted errorCode5, arg2
            End If

        Case HK_AcceleratorKeyPressed
            If Not (m_owner Is Nothing) Then
                m_owner.Ctrl_OnAcceleratorKeyPressed arg1, arg2
            End If

        Case HK_ExecuteScriptCompleted
            Dim errorCode3 As Long
            errorCode3 = LongPtrLowDword(arg1)
            Dim resultStr As String
            If arg2 <> 0 Then
                resultStr = Wv2PtrToString(arg2)
            End If

            Debug.Print "ComCallbackHandler.Invoke[HK_ExecuteScriptCompleted]"
            Debug.Print "  this        :", this
            Debug.Print "  callbackId  :", m_callbackId
            Debug.Print "  errorCode   :", errorCode3
            Debug.Print "  resultLen   :", Len(resultStr)
            Debug.Print "  m_refCount  :", m_refCount

            If Not (m_owner Is Nothing) Then
                m_owner.OnExecuteScriptCompleted m_callbackId, errorCode3, resultStr
            End If

        Case Else
            Debug.Print "ComCallbackHandler.Invoke[unknown kind=" & m_kind & "]"
    End Select

    Handler_Invoke = 0   ' S_OK
End Function

'=======================================================
' Function: LongPtrLowDword
' Purpose: The low 32 bits of a LongPtr as a signed Long
'
' Description:
'   A 32-bit argument such as an HRESULT arrives in a 64-bit register
'   whose upper half is undefined, and the thunk moves whole registers.
'   Takes the low 32 bits and folds values from &H80000000 up to
'   negative, by hand, since CLng would overflow.
'
' Parameters:
'   v - the 64-bit value. Required.
'
' Returns:
'   Long - the low 32 bits, signed
'
' Usage:
'   errorCode = LongPtrLowDword(arg1)
'=======================================================
Private Function LongPtrLowDword(ByVal v As LongPtr) As Long
    Dim u As LongLong
    u = v And &HFFFFFFFF^
    If u >= &H80000000^ Then
        LongPtrLowDword = CLng(u - &H100000000^)
    Else
        LongPtrLowDword = CLng(u)
    End If
End Function
