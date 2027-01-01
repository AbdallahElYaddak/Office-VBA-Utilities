Attribute VB_Name = "Tools_Wv2Thunks"
Option Explicit

'=======================================================
' Module: Tools_Wv2Thunks
' Library: VBA-Utilities
' Purpose: Machine-code thunks and fake COM objects that let WebView2 call back into VBA
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
'          PointerAccessor / SAFEARRAY logic (MemLongPtr, ReadLongPtr, WritePtrNatively):
'          Copyright (c) 2025 Cristian Buse, MIT License
'          (https://github.com/WNKLER/refTypes/discussions/3)
' Version: 1.4
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   WebView2 reports everything (environment and controller created,
'   navigation events, script results, ...) by calling Invoke on a COM
'   handler object the caller passes in. VBA cannot hand out such an object
'   itself, so this module builds them in memory: each handler is a slot in
'   one VirtualAlloc region (PAGE_EXECUTE_READWRITE) holding a fake COM
'   object, its vtable and a short x64 thunk that forwards the call to a VBA
'   method. The module refuses to compile in 32-bit VBA (#Error).
'
'   Region (REGION_SIZE = HEADER_SIZE 64 + SLOT_SIZE 224 x SLOT_COUNT 512
'   = 114,752 bytes):
'     +0            alive flag: the LongPtr at +0 is 1 while the region is
'                   live; the thunks test its low byte
'     +8..+63       reserved, zeroed
'     +64 + 224*i   slot i, i = 0..511
'   Slot (224 bytes):
'     +0..+95       copy of the first 96 bytes at AddressOf EntryPoint (VBA's
'                   91-byte stub, STUB_LEN). The 8 bytes at +55
'                   (LATE_BIND_OFFSET) hold the address the stub calls on to;
'                   they are overwritten with the address of this slot's thunk
'     +96..+169     thunk, 74 bytes (THUNK_OFFSET, THUNK_LEN; see
'                   WriteThunkMachineCode), written as 80 with zero padding
'     +176          vtableObj (VTABLE_OBJ_OFFSET): the COM object pointer
'                   handed to WebView2. Its first 8 bytes point at +184
'     +184..+215    its vtable: Handler_QueryInterface, Handler_AddRef,
'                   Handler_Release, Invoke = pSlot (the stub copy)
'     +216..+223    padding
'
'   The call path: WebView2 calls Invoke(this, arg1, arg2) on pSlot + 176
'   -> the stub copy at pSlot -> the thunk at pSlot + 96. The thunk returns
'   S_OK at once when the alive flag's low byte is not 1; otherwise it calls
'   ComCallbackHandler.Handler_Invoke(this, arg1, arg2) on the handler
'   object it was written for and returns that Function's Long to WebView2
'   as the HRESULT. The thunk holds the object's ObjPtr without a reference
'   of its own; m_handlers(idx) keeps the object alive. Handler_Invoke's
'   address is read from the class's method table at entry 7
'   (GetClassMethodAddrAtFixedSlot): entries 0-6 are IUnknown and
'   IDispatch, entry 7 is the class's first and only Public member.
'   ComCallbackHandler must keep it that way (see the WARNING in its banner).
'
'   QueryInterface, AddRef and Release need no thunk: the vtable points
'   straight at the Private Functions Handler_QueryInterface,
'   Handler_AddRef and Handler_Release (AddressOf). They find the slot index
'   from 'this' (SlotIndexFromVTableObjAddr) and act on m_handlers(idx).
'   The reference count is ComCallbackHandler.RefCount. When Release brings
'   it to 0, the handler's owner is cleared (breaking the handler <-> owner
'   cycle), the slot goes back on the free list and the module drops its
'   reference. QueryInterface answers S_OK only for IUnknown and for the
'   IID of the handler's own HandlerKind (m_iidTable); anything else gets
'   E_NOINTERFACE and is printed with riid.Data1. WebView2 asks only for
'   those two (tarboh's observation).
'
'   Lifetime: Thunks_Init (run by the first AcquireHandlerFor) allocates the
'   region once and fills every slot; only Thunks_Shutdown
'   (FinalizeWebView2Environment) frees it, after setting the alive flag
'   to 0. A VBA reset (Stop in the VBE, End) clears the module variables
'   but not the region, which WebView2 can still call into. The sentinel
'   covers that: the region's address is kept, in decimal, in a process
'   environment variable named for the project file (SentinelEnvName:
'   WV2_VBA_LastRegion|<full path>), so two projects in one host never
'   touch each other's region; the project's next Thunks_Init finds it,
'   checks with VirtualQuery that the memory is still committed, starts at
'   that address and is read/write, and only then clears the old alive
'   flag and frees the region. The check matters: reading freed memory
'   through ReadLongPtr is an access violation that On Error cannot catch,
'   and the host crashes.
'
'   Memory is read and written without CopyMemory: MemLongPtr and
'   ReadLongPtr aim a one-element SAFEARRAY descriptor at the address
'   (Cristian Buse's PointerAccessor). Wv2PtrToString is the exception
'   (RtlMoveMemory).
'
'   No machine code is written into VBA procedures; the thunks live in the
'   VirtualAlloc region. EntryPoint is load-bearing all the same: its
'   AddressOf stub is read as the template for every slot, with the length
'   (91) and offset (+55) tarboh measured. Keep EntryPoint as it is: empty,
'   Private, no parameters. WebView2 also calls Handler_QueryInterface,
'   Handler_AddRef and Handler_Release directly: keep their signatures.
'
'   The module also holds what the Wv2 classes share: Wv2Dcf (call any COM
'   vtable method through DispCallFunc), ComAddRef / ComRelease, the
'   Get*Property readers, Wv2PtrToString, Utf8BytesToString, FillGUID; the
'   Public Types WV2_RECT and WV2_GUID, the Public Enum HandlerKind, the Public
'   Declares CreateCoreWebView2EnvironmentWithOptions (WebView2Loader.dll,
'   loaded by name), GetClientRect, GetAncestor, GetWindowLongPtrW,
'   SetWindowLongPtrW, SetWindowPos, lstrlenW, CoTaskMemFree, RtlMoveMemory
'   and MultiByteToWideChar, and the constants VTABLE_OBJ_OFFSET, CP_UTF8,
'   GA_ROOT, WV2_GWL_STYLE, WV2_WS_THICKFRAME and SWP_*.
'
'   Diagnostics go to Debug.Print: every AddRef and Release, each rejected
'   QueryInterface, the sentinel's recovery and Thunks_Shutdown.
'
' Usage:
'   Set h = AcquireHandlerFor(HK_NavigationStarting, Me)   ' Me receives the event
'   pObj = h.Slot + VTABLE_OBJ_OFFSET                      ' the COM object for WebView2
'   hr = Wv2Dcf(m_pView, 7, "add_NavigationStarting", pObj, VarPtr(token))
'   url = Wv2GetStringProperty(pArgs, 3, "get_Uri")           ' LPWSTR getter, freed for you
'   FinalizeWebView2Environment                            ' at the very end: frees the region
'
' Module Variables:
'   m_pRegionBase      - address of the VirtualAlloc region; 0 = not initialised
'   m_handlers(0..511) - the ComCallbackHandler of each slot (the module's reference)
'   m_freeHead         - first free slot; -1 = none
'   m_freeNext()       - next free slot after slot i; -1 = end of list or slot in use
'   m_inUse            - number of slots in use (diagnostic only)
'   m_pHandler_QI / m_pHandler_AddRef / m_pHandler_Release - AddressOf the
'                        Handler_* functions, taken once by Thunks_Init
'   m_iidTable(HandlerKind), m_iidIUnknown - the IIDs QueryInterface accepts
'
' Dependencies:
'   - ComCallbackHandler: New, Init, Handler_Invoke (method-table entry 7), RefCount,
'     Slot, kind, ClearOwner
'   - Tools_FileFolder: GetProjectPath, GetProjectName (SentinelEnvName)
'   - Tools_Wv2Log: LogE
'   - Reference: none (WebView2Loader.dll, kernel32, user32, ole32 and oleaut32 by Declare)
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2026 tarboh (WebView2-For-Excel-VBA)
'   Copyright (c) 2025 Cristian Buse (memory access code)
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
'   v1.4 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.3 - 26-12-26
'       * HandlerKind: new HK_AcceleratorKeyPressed (persistent,
'         ICoreWebView2Controller vtable 19/20), with its IID.
'   v1.2 - 26-12-06
'       * HandlerKind: new HK_FaviconChanged (persistent, ICoreWebView2_15
'         vtable 109/110) and HK_GetFaviconCompleted (one-shot), with their
'         IIDs from WebView2.h (SDK 1.0.4370.26).
'   v1.1 - 26-12-03
'       * Logging audit row 29: Wv2Dcf's null interface and DispCallFunc
'         failure, and the sentinel's VirtualQuery and VirtualFree failures,
'         go to Tools_Wv2Log.LogE; they were Debug.Print only
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, module
'         Wv2Thunks), vendored as Tools_Wv2Thunks and documented in English;
'         the Japanese comments dropped and the Japanese text in code
'         translated. The five tarboh test procedures (Test_TwoHandlers_Mock,
'         Test_Environment_Real, Test_ResetSurvival_Manual,
'         Test_VirtualAllocFree_Roundtrip, Test_SentinelStatus) removed.
'       * Public names the library already has renamed, so a project can
'         hold this module with Tools_WebView2_Helper, Tools_WebView2_Api
'         and Tools_MonitorInfo: Wv2Dcf, Wv2PtrToString,
'         Wv2GetBoolProperty, Wv2GetLongProperty, Wv2GetStringProperty,
'         Types WV2_RECT and WV2_GUID
'         (tarboh: dcf, PtrToString, Get*Property, RECT, GUID).
'         Constants WV2_GWL_STYLE and WV2_WS_THICKFRAME, which UserFormStyler's
'         Public Enum McWindowStyle also defines (tarboh: GWL_STYLE, WS_THICKFRAME).
'         A bare use of a name two modules define does not compile.
'       * The sentinel variable is named per project file
'         (WV2_VBA_LastRegion|<path>, SentinelEnvName): with one name for
'         the whole host, a second project carrying this module freed the
'         first one's live region, and the next WebView2 call crashed the
'         host.
'   Full wording and older entries: ChangeLogs/Tools_Wv2Thunks.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
    Private Const NullPtr As LongLong = 0^
    Private Const PtrSize = 8
#Else
    #Error "This module requires 64-bit VBA (x64)."
#End If

Private Enum SAFEARRAY_FEATURES
    FADF_AUTO = &H1
    FADF_FIXEDSIZE = &H10
End Enum

Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type

Private Type SAFEARRAY_1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    rgsabound0 As SAFEARRAYBOUND
End Type

Private Type PointerAccessor
    arr() As LongPtr
    sa As SAFEARRAY_1D
End Type

Public Declare PtrSafe Function CreateCoreWebView2EnvironmentWithOptions Lib "WebView2Loader.dll" ( _
    ByVal browserExecutableFolder As LongPtr, _
    ByVal userDataFolder As LongPtr, _
    ByVal additionalBrowserArguments As LongPtr, _
    ByVal environmentCreatedHandler As LongPtr) As Long

Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal flAllocationType As Long, _
    ByVal flProtect As Long) As LongPtr

Private Declare PtrSafe Function VirtualFree Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByVal dwSize As LongPtr, _
    ByVal dwFreeType As Long) As Long

Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, _
    ByVal oVft As LongPtr, _
    ByVal cc As Long, _
    ByVal vtReturn As Integer, _
    ByVal cActuals As Long, _
    ByRef prgvt As Any, _
    ByRef prgpvarg As Any, _
    ByRef pvargResult As Any) As Long

Public Declare PtrSafe Function GetClientRect Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByRef lpRect As WV2_RECT) As Long

Public Declare PtrSafe Function GetAncestor Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal gaFlags As Long) As LongPtr

Public Declare PtrSafe Function GetWindowLongPtrW Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal nIndex As Long) As LongPtr

Public Declare PtrSafe Function SetWindowLongPtrW Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal nIndex As Long, _
    ByVal dwNewLong As LongPtr) As LongPtr

Public Declare PtrSafe Function SetWindowPos Lib "user32" ( _
    ByVal hwnd As LongPtr, _
    ByVal hWndInsertAfter As LongPtr, _
    ByVal X As Long, _
    ByVal y As Long, _
    ByVal cx As Long, _
    ByVal cy As Long, _
    ByVal uFlags As Long) As Long

Public Const GA_ROOT          As Long = 2
Public Const WV2_GWL_STYLE        As Long = -16
Public Const WV2_WS_THICKFRAME    As Long = &H40000
Public Const SWP_NOSIZE       As Long = &H1&
Public Const SWP_NOMOVE       As Long = &H2&
Public Const SWP_NOZORDER     As Long = &H4&
Public Const SWP_FRAMECHANGED As Long = &H20&

Public Declare PtrSafe Function lstrlenW Lib "kernel32" ( _
    ByVal lpString As LongPtr) As Long

Public Declare PtrSafe Sub CoTaskMemFree Lib "ole32" ( _
    ByVal pv As LongPtr)

Public Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" ( _
    ByVal destination As LongPtr, _
    ByVal source As LongPtr, _
    ByVal length As LongPtr)

Public Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" ( _
    ByVal codePage As Long, _
    ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, _
    ByVal cbMultiByte As Long, _
    ByVal lpWideCharStr As LongPtr, _
    ByVal cchWideChar As Long) As Long

Public Const CP_UTF8 As Long = 65001

Private Declare PtrSafe Function GetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, _
    ByVal lpBuffer As LongPtr, _
    ByVal nSize As Long) As Long

Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, _
    ByVal lpValue As LongPtr) As Long

Private Declare PtrSafe Function GetLastError Lib "kernel32" () As Long

Private Type MEMORY_BASIC_INFORMATION
    BaseAddress       As LongPtr
    AllocationBase    As LongPtr
    AllocationProtect As Long
    pad1              As Long
    RegionSize        As LongPtr
    state             As Long
    Protect           As Long
    Type_             As Long
    pad2              As Long
End Type

Private Declare PtrSafe Function VirtualQuery Lib "kernel32" ( _
    ByVal lpAddress As LongPtr, _
    ByRef lpBuffer As MEMORY_BASIC_INFORMATION, _
    ByVal dwLength As LongPtr) As LongPtr

Public Type WV2_RECT
    Left   As Long
    Top    As Long
    Right  As Long
    Bottom As Long
End Type

Private Const MEM_COMMIT             As Long = &H1000&
Private Const MEM_RESERVE            As Long = &H2000&
Private Const MEM_RELEASE            As Long = &H8000&   ' &H8000 without & is the Integer -32768
Private Const MEM_FREE               As Long = &H10000
Private Const PAGE_EXECUTE_READWRITE As Long = &H40&
Private Const PAGE_READWRITE         As Long = &H4&
Private Const S_OK                   As Long = 0
Private Const E_NOINTERFACE          As Long = &H80004002
Private Const CC_STDCALL             As Long = 4

Private Const SENTINEL_ENV_PREFIX  As String = "WV2_VBA_LastRegion|"   ' + project file (SentinelEnvName)
Private Const SENTINEL_BUFFER_SIZE As Long = 32

Private Const LATE_BIND_OFFSET As Long = 55   ' stub offset of the address the stub calls on to

Private Const STUB_LEN As Long = 91   ' bytes of stub code; 96 are copied

Private Const THUNK_LEN As Long = 74   ' 18-byte alive check + 56-byte call

Private Const THUNK_OFFSET   As Long = 96

Public Const VTABLE_OBJ_OFFSET As Long = 176   ' pSlot + this = the COM object WebView2 gets

Private Const SLOT_SIZE      As Long = 224

Private Const SLOT_COUNT     As Long = 512

Private Const HEADER_SIZE    As Long = 64   ' +0 alive flag, the rest reserved

Private Const REGION_SIZE    As Long = HEADER_SIZE + SLOT_SIZE * SLOT_COUNT

Public Type WV2_GUID
    data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Public Enum HandlerKind
    HK_None = 0
    HK_EnvironmentCompleted = 1
    HK_ControllerCompleted = 2
    HK_NavigationStarting = 3
    HK_NavigationCompleted = 4
    HK_WebMessageReceived = 5
    HK_DocumentTitleChanged = 6
    HK_NewWindowRequested = 7
    HK_ExecuteScriptCompleted = 8   ' one-shot; several may be pending at once
    HK_HistoryChanged = 9   ' persistent; ICoreWebView2 vtable 13/14 (add/remove)
    HK_DOMContentLoaded = 10   ' persistent; ICoreWebView2_2 vtable 64/65
    HK_WebResourceRequested = 11   ' persistent; ICoreWebView2 vtable 55/56
    HK_WebResourceResponseReceived = 12   ' persistent; ICoreWebView2_2 vtable 61/62
    HK_ResponseGetContent = 13   ' one-shot; several may be pending at once
    HK_FaviconChanged = 14   ' persistent; ICoreWebView2_15 vtable 109/110
    HK_GetFaviconCompleted = 15   ' one-shot; ICoreWebView2_15.GetFavicon (vtable 112)
    HK_AcceleratorKeyPressed = 16   ' persistent; ICoreWebView2Controller vtable 19/20
End Enum

Private m_pHandler_QI       As LongPtr
Private m_pHandler_AddRef   As LongPtr
Private m_pHandler_Release  As LongPtr

Private m_pRegionBase As LongPtr   ' base of the VirtualAlloc region; 0 = none
Private m_freeHead    As Long   ' first free slot; -1 = none
Private m_freeNext()  As Long   ' next free slot after slot i; -1 = end or in use
Private m_inUse       As Long   ' slots in use (diagnostic)

Private m_handlers(0 To SLOT_COUNT - 1) As ComCallbackHandler

Private m_iidTable(HK_None To HK_AcceleratorKeyPressed) As WV2_GUID

Private m_iidIUnknown As WV2_GUID

Private Const THUNK_BUF_SIZE As Long = 80   ' THUNK_LEN 74 rounded up to a multiple of 8

'=======================================================
' Sub: EntryPoint
' Purpose: Empty procedure whose AddressOf stub is the template copied into every slot
'
' Description:
'   LOAD-BEARING: keep it empty, Private, without parameters and in this
'   module. Thunks_Init calls it once, so that VBA has compiled it, then
'   copies the first 96 bytes at AddressOf EntryPoint into +0..+95 of
'   every slot; each copy's 8 bytes at +55 (LATE_BIND_OFFSET) are later
'   pointed at the slot's thunk. The stub length (91 bytes) and the offset
'   55 were measured by tarboh; nothing checks them at run time. Nothing is
'   written into this procedure: its stub is only read.
'
' Usage:
'   ' Called once by Thunks_Init; WebView2 runs copies of its stub, not EntryPoint
'=======================================================
Private Sub EntryPoint(): End Sub

'=======================================================
' Function: AcquireHandlerFor
' Purpose: Create a ComCallbackHandler with its own slot, ready to hand to WebView2
'
' Description:
'   Runs Thunks_Init when the region is not allocated yet, creates a
'   ComCallbackHandler, reads the address of its Handler_Invoke from
'   method-table entry 7, takes a slot (Thunks_AcquireSlot writes a thunk
'   that calls Handler_Invoke on this object) and calls h.Init kind, owner,
'   pSlot. The COM object to pass to WebView2 is h.Slot + VTABLE_OBJ_OFFSET.
'   The module keeps its own reference (m_handlers) until WebView2's last
'   Release brings the count to 0, or until Thunks_Shutdown.
'
' Parameters:
'   kind  - which callback this is; picks the IID QueryInterface accepts. Required.
'   owner - the object ComCallbackHandler passes the event to; may be Nothing. Required.
'
' Returns:
'   ComCallbackHandler - the initialised handler; Nothing when Thunks_Init fails, the
'                        method address reads 0 or all 512 slots are in use
'
' Usage:
'   Set h = AcquireHandlerFor(HK_NavigationStarting, Me)
'   If h Is Nothing Then Exit Function
'   hr = Wv2Dcf(m_pView, 7, "add_NavigationStarting", h.Slot + VTABLE_OBJ_OFFSET, VarPtr(token))
'=======================================================
Public Function AcquireHandlerFor( _
    ByVal kind As HandlerKind, _
    ByVal owner As Object) As ComCallbackHandler

    If m_pRegionBase = 0 Then
        If Not Thunks_Init() Then Exit Function
    End If

    Dim h As ComCallbackHandler
    Set h = New ComCallbackHandler

    Dim pHandlerInvoke As LongPtr
    pHandlerInvoke = GetClassMethodAddrAtFixedSlot(h, 7)   ' 0-6 IUnknown/IDispatch; 7 Handler_Invoke
    If pHandlerInvoke = 0 Then Exit Function

    Dim pSlot As LongPtr
    pSlot = Thunks_AcquireSlot(h, ObjPtr(h), pHandlerInvoke)
    If pSlot = 0 Then Exit Function

    h.Init kind, owner, pSlot

    Set AcquireHandlerFor = h
End Function

'=======================================================
' Sub: EnsureFolder
' Purpose: Create a folder, and its parent, when they do not exist
'
' Description:
'   Creates the parent of path (the part before the last backslash), then
'   path itself. Only one missing level above path is created: a deeper
'   missing tree makes MkDir raise error 76 (Path not found). "" does
'   nothing.
'
' Parameters:
'   path - full folder path. Required.
'
' Usage:
'   EnsureFolder userDataFolder    ' Wv2Environment.Init, before creating the environment
'=======================================================
Public Sub EnsureFolder(ByVal path As String)
    If LenB(path) = 0 Then Exit Sub

    Dim parentDir As String
    Dim slashPos As Long
    slashPos = InStrRev(path, "\")
    If slashPos > 0 Then
        parentDir = Left$(path, slashPos - 1)
        If LenB(parentDir) > 0 Then
            If Dir(parentDir, vbDirectory) = "" Then MkDir parentDir
        End If
    End If

    If Dir(path, vbDirectory) = "" Then MkDir path
End Sub

'=======================================================
' Sub: FinalizeWebView2Environment
' Purpose: Final clean-up: free the thunk region (calls Thunks_Shutdown)
'
' Description:
'   Call it only after every Wv2 object is closed and every WebView2
'   interface released: a handler WebView2 still holds points into the
'   freed region afterwards. No Wv2 class calls it; the host project
'   decides when.
'
' Usage:
'   FinalizeWebView2Environment    ' e.g. when the add-in unloads, after all browsers closed
'=======================================================
Public Sub FinalizeWebView2Environment()
    Thunks_Shutdown
End Sub

'=======================================================
' Function: Wv2Dcf
' Purpose: Call a method of a COM interface by its vtable index (DispCallFunc, stdcall)
'
' Description:
'   Each argument is passed according to its VarType: Long as a 4-byte
'   integer, LongLong / LongPtr as 8 bytes, Double as a double; any other
'   type is passed as an 8-byte integer read from the Variant. For an out
'   parameter pass VarPtr(variable). The return value is always taken as a
'   Long: an HRESULT, or the new count for AddRef / Release, so Wv2Dcf does not
'   judge success - the caller does. When DispCallFunc itself fails, its
'   HRESULT is returned and printed (unless funcName is "").
'
' Parameters:
'   pInterface - the interface pointer (this). Required; 0 returns E_POINTER.
'   vtblIndex  - the vtable entry: 0 QueryInterface, 1 AddRef, 2 Release, then the
'                interface's methods in declaration order. Required.
'   funcName   - name for the failure message; "" prints nothing. Required.
'   args       - the method's arguments after this. Optional (ParamArray).
'
' Returns:
'   Long - the method's return value; DispCallFunc's HRESULT when the call failed;
'          &H80004003 (E_POINTER, printed) when pInterface is 0
'
' Usage:
'   hr = Wv2Dcf(m_pView, 7, "View.add_NavigationStarting", pVTableObj, VarPtr(token))
'=======================================================
Public Function Wv2Dcf( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal funcName As String, _
    ParamArray args() As Variant) As Long

    If pInterface = 0 Then
        Tools_Wv2Log.LogE "Tools_Wv2Thunks.Wv2Dcf: dcf: null interface - " & funcName
        Wv2Dcf = &H80004003   ' E_POINTER
        Exit Function
    End If

    Dim argc As Long
    argc = UBound(args) - LBound(args) + 1
    If argc < 0 Then argc = 0

    Dim res As Variant
    Dim hr As Long

    If argc = 0 Then
        hr = DispCallFunc(pInterface, vtblIndex * PtrSize, _
                          CC_STDCALL, vbLong, _
                          0, ByVal 0&, ByVal 0&, res)
    Else
        Dim vt() As Integer
        Dim vp() As LongPtr
        Dim vals() As Variant
        ReDim vt(0 To argc - 1)
        ReDim vp(0 To argc - 1)
        ReDim vals(0 To argc - 1)

        Dim i As Long
        For i = 0 To argc - 1
            vals(i) = args(LBound(args) + i)
            Select Case VarType(vals(i))
                Case vbLong:     vt(i) = vbLong
                Case vbLongLong: vt(i) = vbLongLong   ' = vbLongPtr on Win64
                Case vbDouble:   vt(i) = vbDouble
                Case Else:       vt(i) = vbLongLong   ' fallback: passed as LongPtr
            End Select
            vp(i) = VarPtr(vals(i))
        Next i

        hr = DispCallFunc(pInterface, vtblIndex * PtrSize, _
                          CC_STDCALL, vbLong, _
                          argc, vt(0), vp(0), res)
    End If

    If hr <> 0 Then
        If LenB(funcName) > 0 Then _
            Tools_Wv2Log.LogE "Tools_Wv2Thunks.Wv2Dcf: dcf CALL failed: " & funcName & " hr=&H" & Hex(hr)
        Wv2Dcf = hr
    Else
        Wv2Dcf = CLng(res)
    End If
End Function

'=======================================================
' Function: ComRelease
' Purpose: Call IUnknown::Release on a COM interface pointer
'
' Parameters:
'   pInterface - the interface pointer; 0 does nothing. Required.
'
' Returns:
'   Long - the reference count Release reports; 0 for a 0 pointer
'
' Usage:
'   ComRelease m_pEnvironment: m_pEnvironment = 0
'=======================================================
Public Function ComRelease(ByVal pInterface As LongPtr) As Long
    If pInterface <> 0 Then ComRelease = Wv2Dcf(pInterface, 2, "Release")
End Function

'=======================================================
' Function: ComAddRef
' Purpose: Call IUnknown::AddRef on a COM interface pointer
'
' Description:
'   Needed when VBA keeps a pointer WebView2 passed in a callback: the
'   callback does not hand over a reference.
'
' Parameters:
'   pInterface - the interface pointer; 0 does nothing. Required.
'
' Returns:
'   Long - the reference count AddRef reports; 0 for a 0 pointer
'
' Usage:
'   m_pEnvironment = pEnv: ComAddRef m_pEnvironment
'=======================================================
Public Function ComAddRef(ByVal pInterface As LongPtr) As Long
    If pInterface <> 0 Then ComAddRef = Wv2Dcf(pInterface, 1, "AddRef")
End Function

'=======================================================
' Function: Wv2PtrToString
' Purpose: Copy a null-terminated UTF-16 string (LPWSTR) into a VBA String
'
' Description:
'   Measures it with lstrlenW and copies it with RtlMoveMemory. It does not
'   free p: a string a COM method returned through an out parameter must
'   still be freed with CoTaskMemFree (Wv2GetStringProperty does both).
'
' Parameters:
'   p - pointer to the string. Required.
'
' Returns:
'   String - the text; "" for 0 or an empty string
'
' Usage:
'   s = Wv2PtrToString(pName): CoTaskMemFree pName
'=======================================================
Public Function Wv2PtrToString(ByVal p As LongPtr) As String
    If p = 0 Then Exit Function
    Dim cch As Long
    cch = lstrlenW(p)
    If cch = 0 Then Exit Function
    Wv2PtrToString = String$(cch, vbNullChar)
    RtlMoveMemory StrPtr(Wv2PtrToString), p, CLngPtr(cch * 2)
End Function

'=======================================================
' Function: Utf8BytesToString
' Purpose: Decode UTF-8 bytes into a VBA String (MultiByteToWideChar, CP_UTF8)
'
' Description:
'   Converts cb bytes starting at LBound(b). Invalid sequences - such as a
'   character cut in half where a body was truncated - become U+FFFD
'   instead of failing the whole conversion (dwFlags = 0). StrConv(b,
'   vbUnicode) would decode in the project's ANSI code page instead.
'
' Parameters:
'   b  - the bytes. Required.
'   cb - how many bytes to convert; must not exceed the array's length. Required.
'
' Returns:
'   String - the decoded text; "" when cb <= 0 or the conversion fails
'
' Usage:
'   bodyText = Utf8BytesToString(buf, nBytes)
'=======================================================
Public Function Utf8BytesToString(ByRef b() As Byte, ByVal cb As Long) As String
    If cb <= 0 Then Exit Function

    Dim cch As Long
    cch = MultiByteToWideChar(CP_UTF8, 0, VarPtr(b(LBound(b))), cb, 0, 0)
    If cch <= 0 Then Exit Function

    Dim outStr As String
    outStr = String$(cch, vbNullChar)
    cch = MultiByteToWideChar(CP_UTF8, 0, VarPtr(b(LBound(b))), cb, StrPtr(outStr), cch)
    If cch <= 0 Then Exit Function

    Utf8BytesToString = Left$(outStr, cch)
End Function

'=======================================================
' Function: Wv2GetStringProperty
' Purpose: Read a string property, HRESULT get_X([out] LPWSTR*), of a COM object
'
' Description:
'   Calls the getter through Wv2Dcf, converts the returned LPWSTR
'   (Wv2PtrToString) and frees it (CoTaskMemFree).
'
' Parameters:
'   pInterface - the object. Required; 0 returns "".
'   vtblIndex  - the getter's vtable index. Required.
'   funcName   - name for Wv2Dcf's failure message. Optional, default "" (no message).
'
' Returns:
'   String - the value; "" when the call fails, returns a null pointer or an empty value
'
' Usage:
'   url = Wv2GetStringProperty(pArgs, 3, "NavStartingArgs.get_Uri")
'=======================================================
Public Function Wv2GetStringProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As String

    If pInterface = 0 Then Exit Function

    Dim pStr As LongPtr
    Dim hr As Long
    hr = Wv2Dcf(pInterface, vtblIndex, funcName, VarPtr(pStr))
    If hr = 0 And pStr <> 0 Then
        Wv2GetStringProperty = Wv2PtrToString(pStr)
        CoTaskMemFree pStr
    End If
End Function

'=======================================================
' Function: Wv2GetBoolProperty
' Purpose: Read a BOOL property, HRESULT get_X([out] BOOL*), of a COM object
'
' Description:
'   BOOL is a 4-byte integer; any value other than 0 is True.
'
' Parameters:
'   pInterface - the object. Required; 0 returns False.
'   vtblIndex  - the getter's vtable index. Required.
'   funcName   - name for Wv2Dcf's failure message. Optional, default "" (no message).
'
' Returns:
'   Boolean - the value; False when the call fails
'
' Usage:
'   isOk = Wv2GetBoolProperty(pArgs, 3, "NavCompletedArgs.get_IsSuccess")
'=======================================================
Public Function Wv2GetBoolProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As Boolean

    If pInterface = 0 Then Exit Function

    Dim value As Long
    Dim hr As Long
    hr = Wv2Dcf(pInterface, vtblIndex, funcName, VarPtr(value))
    If hr = 0 Then Wv2GetBoolProperty = (value <> 0)
End Function

'=======================================================
' Function: Wv2GetLongProperty
' Purpose: Read a 32-bit integer or enum property, HRESULT get_X([out] long*)
'
' Parameters:
'   pInterface - the object. Required; 0 returns 0.
'   vtblIndex  - the getter's vtable index. Required.
'   funcName   - name for Wv2Dcf's failure message. Optional, default "" (no message).
'
' Returns:
'   Long - the value; 0 when the call fails
'
' Usage:
'   webErr = Wv2GetLongProperty(pArgs, 4, "NavCompletedArgs.get_WebErrorStatus")
'=======================================================
Public Function Wv2GetLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As Long

    If pInterface = 0 Then Exit Function

    Dim value As Long
    Dim hr As Long
    hr = Wv2Dcf(pInterface, vtblIndex, funcName, VarPtr(value))
    If hr = 0 Then Wv2GetLongProperty = value
End Function

#If Win64 Then

'=======================================================
' Function: GetLongLongProperty
' Purpose: Read a 64-bit integer property, HRESULT get_X([out] UINT64*), of a COM object
'
' Description:
'   Compiled only under #If Win64 (LongLong). A UINT64 above
'   &H7FFFFFFFFFFFFFFF reads as a negative LongLong.
'
' Parameters:
'   pInterface - the object. Required; 0 returns 0.
'   vtblIndex  - the getter's vtable index. Required.
'   funcName   - name for Wv2Dcf's failure message. Optional, default "" (no message).
'
' Returns:
'   LongLong - the value; 0 when the call fails
'
' Usage:
'   navId = GetLongLongProperty(pArgs, 3, "DOMContentLoadedArgs.get_NavigationId")
'=======================================================
Public Function GetLongLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As LongLong

    If pInterface = 0 Then Exit Function

    Dim value As LongLong
    Dim hr As Long
    hr = Wv2Dcf(pInterface, vtblIndex, funcName, VarPtr(value))
    If hr = 0 Then GetLongLongProperty = value
End Function
#End If

'=======================================================
' Function: Sentinel_LoadPrevRegion
' Purpose: Read a region address left in the project's sentinel variable
'
' Description:
'   The variable holds the address in decimal (Sentinel_StorePrevRegion).
'   It is set from Thunks_Init until Thunks_Shutdown, so finding it while
'   m_pRegionBase is 0 means the module's variables were reset with a
'   region still allocated. The name carries the project file's path,
'   so each project reads only its own (SentinelEnvName).
'
' Returns:
'   LongPtr - the address; 0 when the variable is missing, 32 characters or
'             longer, or not a number
'
' Usage:
'   prevBase = Sentinel_LoadPrevRegion()
'=======================================================
Private Function Sentinel_LoadPrevRegion() As LongPtr
    Sentinel_LoadPrevRegion = 0^

    Dim buff As String
    buff = String$(SENTINEL_BUFFER_SIZE, vbNullChar)

    Dim n As Long
    Dim sentinelName As String
    sentinelName = SentinelEnvName()
    n = GetEnvironmentVariableW(StrPtr(sentinelName), StrPtr(buff), SENTINEL_BUFFER_SIZE)

    If n = 0 Then Exit Function

    If n >= SENTINEL_BUFFER_SIZE Then Exit Function

    Dim s As String
    s = Left$(buff, n)

    On Error Resume Next
    Sentinel_LoadPrevRegion = CLngLng(s)
    On Error GoTo 0
End Function

'=======================================================
' Sub: Sentinel_StorePrevRegion
' Purpose: Record the region address in the project's sentinel variable (SentinelEnvName)
'
' Parameters:
'   addr - the region's base address, stored in decimal. Required.
'
' Usage:
'   Sentinel_StorePrevRegion m_pRegionBase    ' Thunks_Init, right after VirtualAlloc
'=======================================================
Private Sub Sentinel_StorePrevRegion(ByVal addr As LongPtr)
    Dim s As String
    s = CStr(addr)
    Dim sentinelName As String
    sentinelName = SentinelEnvName()
    SetEnvironmentVariableW StrPtr(sentinelName), StrPtr(s)
End Sub

'=======================================================
' Sub: Sentinel_ClearPrevRegion
' Purpose: Delete the project's sentinel variable (SentinelEnvName)
'
' Description:
'   SetEnvironmentVariableW with a null value (0) deletes the variable.
'
' Usage:
'   Sentinel_ClearPrevRegion    ' Thunks_Shutdown and Sentinel_RecoverIfNeeded
'=======================================================
Private Sub Sentinel_ClearPrevRegion()
    Dim sentinelName As String
    sentinelName = SentinelEnvName()
    SetEnvironmentVariableW StrPtr(sentinelName), 0
End Sub

'=======================================================
' Function: SentinelEnvName
' Purpose: The sentinel's environment variable name, one per project file
'
' Description:
'   WV2_VBA_LastRegion| followed by the full path of the file holding this project
'   (Tools_FileFolder: GetProjectPath, GetProjectName), with "=" replaced by "_" (not
'   allowed in a name). The environment belongs to the process: with one shared name, a
'   second project carrying this module took the first one's live region for its own
'   leftover and freed it, and the first project's next WebView2 call crashed the host
'   (measured under the harness 26-10-25). The path survives a VBA reset, so a project
'   still finds its own leftover region. A file saved under a new name between
'   Thunks_Init and a reset leaves its old region unrecovered.
'
' Returns:
'   String - the variable name
'
' Usage:
'   sentinelName = SentinelEnvName()
'=======================================================
Private Function SentinelEnvName() As String
    SentinelEnvName = SENTINEL_ENV_PREFIX & Replace(GetProjectPath() & "\" & GetProjectName(), "=", "_")
End Function

'=======================================================
' Sub: Sentinel_RecoverIfNeeded
' Purpose: Free a region a VBA reset left behind (first step of Thunks_Init)
'
' Description:
'   Does nothing when the project's sentinel variable is not set. Otherwise it
'   VirtualQuerys the address and prints the result. Only when the memory
'   is committed (MEM_COMMIT), the allocation starts at that address and
'   the protection is read/write (IsProtectReadWritable) does it read and
'   print the old alive flag, set it to 0 (a call that arrives before the
'   free then returns S_OK without entering VBA), VirtualFree the region
'   and print the result. In every case the variable is cleared. The
'   check comes first because ReadLongPtr / MemLongPtr on freed memory is
'   an access violation On Error cannot catch: the host would crash.
'
' Usage:
'   Sentinel_RecoverIfNeeded    ' Thunks_Init, before VirtualAlloc
'=======================================================
Private Sub Sentinel_RecoverIfNeeded()
    Dim prevBase As LongPtr
    prevBase = Sentinel_LoadPrevRegion()
    If prevBase = 0 Then Exit Sub

    Debug.Print "Sentinel: detected previous region = " & prevBase & _
                " (decimal), recovering ..."

    Dim mbi As MEMORY_BASIC_INFORMATION
    Dim qSize As LongPtr
    Dim regionAlive As Boolean
    regionAlive = False

    qSize = VirtualQuery(prevBase, mbi, LenB(mbi))
    If qSize = 0 Then
        Tools_Wv2Log.LogE "Tools_Wv2Thunks.Sentinel_RecoverIfNeeded: Sentinel: VirtualQuery FAILED, LastError = " & GetLastError()
    Else
        Debug.Print "Sentinel: VirtualQuery result (" & qSize & " bytes copied):"
        Debug.Print "  BaseAddress       = " & mbi.BaseAddress
        Debug.Print "  AllocationBase    = " & mbi.AllocationBase & _
                    IIf(mbi.AllocationBase = prevBase, " (= prevBase, OK)", " (<> prevBase)")
        Debug.Print "  AllocationProtect = &H" & Hex$(mbi.AllocationProtect) & _
                    " (" & FormatMemProtect(mbi.AllocationProtect) & ")"
        Debug.Print "  RegionSize        = " & mbi.RegionSize
        Debug.Print "  State             = " & mbi.state & " (" & FormatMemState(mbi.state) & ")"
        Debug.Print "  Protect           = &H" & Hex$(mbi.Protect) & _
                    " (" & FormatMemProtect(mbi.Protect) & ")"
        Debug.Print "  Type              = &H" & Hex$(mbi.Type_)

        regionAlive = (mbi.state = MEM_COMMIT) _
                      And (mbi.AllocationBase = prevBase) _
                      And IsProtectReadWritable(mbi.Protect)
    End If

    If Not regionAlive Then
        Debug.Print "Sentinel: previous region is not intact -> skipped, not touched"
        Sentinel_ClearPrevRegion
        Exit Sub
    End If

    Dim headerByte As LongPtr
    headerByte = ReadLongPtr(prevBase)
    Debug.Print "Sentinel: header LongPtr before clear = " & headerByte & _
                " (alive flag = " & (headerByte And &HFF&) & ")"

    MemLongPtr(prevBase) = 0^

    Dim freeResult As Long
    Dim lastErr As Long
    freeResult = VirtualFree(prevBase, 0, MEM_RELEASE)
    lastErr = GetLastError()
    If freeResult <> 0 Then
        Debug.Print "Sentinel: VirtualFree succeeded for " & prevBase
    Else
        Tools_Wv2Log.LogE "Tools_Wv2Thunks.Sentinel_RecoverIfNeeded: Sentinel: VirtualFree returned 0, LastError = " & lastErr & _
                    " (" & VirtualFreeErrorName(lastErr) & ")"
    End If

    Sentinel_ClearPrevRegion
End Sub

'=======================================================
' Function: IsProtectReadWritable
' Purpose: Whether a page protection value is safe to read and write from VBA
'
' Description:
'   True for PAGE_READWRITE (&H4) or PAGE_EXECUTE_READWRITE (&H40), with
'   PAGE_NOCACHE / PAGE_WRITECOMBINE ignored. False whenever PAGE_GUARD
'   (&H100) is set: the first access would raise a guard-page exception.
'
' Parameters:
'   prot - MEMORY_BASIC_INFORMATION.Protect. Required.
'
' Returns:
'   Boolean - True when the page can be read and written
'
' Usage:
'   regionAlive = (mbi.state = MEM_COMMIT) And IsProtectReadWritable(mbi.Protect)
'=======================================================
Private Function IsProtectReadWritable(ByVal prot As Long) As Boolean
    If (prot And &H100&) <> 0 Then   ' PAGE_GUARD
        IsProtectReadWritable = False
        Exit Function
    End If
    Dim base As Long
    base = prot And Not &H100& And Not &H200& And Not &H400&   ' drop GUARD/NOCACHE/WRITECOMBINE
    Select Case base
        Case PAGE_READWRITE, PAGE_EXECUTE_READWRITE
            IsProtectReadWritable = True
        Case Else
            IsProtectReadWritable = False
    End Select
End Function

'=======================================================
' Function: VirtualFreeErrorName
' Purpose: Name a GetLastError code after VirtualFree, for the diagnostic output
'
' Parameters:
'   errCode - the GetLastError value. Required.
'
' Returns:
'   String - the Win32 name for 0, 5, 6, 8, 87, 170 or 487; "UNKNOWN" otherwise
'
' Usage:
'   Debug.Print VirtualFreeErrorName(lastErr)
'=======================================================
Private Function VirtualFreeErrorName(ByVal errCode As Long) As String
    Select Case errCode
        Case 0: VirtualFreeErrorName = "ERROR_SUCCESS (= did it actually succeed?)"
        Case 5: VirtualFreeErrorName = "ERROR_ACCESS_DENIED"
        Case 6: VirtualFreeErrorName = "ERROR_INVALID_HANDLE"
        Case 8: VirtualFreeErrorName = "ERROR_NOT_ENOUGH_MEMORY"
        Case 87: VirtualFreeErrorName = "ERROR_INVALID_PARAMETER"
        Case 170: VirtualFreeErrorName = "ERROR_BUSY (in use by another thread)"
        Case 487: VirtualFreeErrorName = "ERROR_INVALID_ADDRESS"
        Case Else: VirtualFreeErrorName = "UNKNOWN"
    End Select
End Function

'=======================================================
' Function: FormatMemState
' Purpose: Describe MEMORY_BASIC_INFORMATION.State, for the diagnostic output
'
' Parameters:
'   state - the State value. Required.
'
' Returns:
'   String - MEM_COMMIT / MEM_RESERVE / MEM_FREE with a short note, or "UNKNOWN(&H...)"
'
' Usage:
'   Debug.Print FormatMemState(mbi.state)
'=======================================================
Private Function FormatMemState(ByVal state As Long) As String
    Select Case state
        Case &H1000: FormatMemState = "MEM_COMMIT (region intact)"
        Case &H2000: FormatMemState = "MEM_RESERVE (reserved only, not committed)"
        Case &H10000: FormatMemState = "MEM_FREE (already freed)"
        Case Else: FormatMemState = "UNKNOWN(&H" & Hex$(state) & ")"
    End Select
End Function

'=======================================================
' Function: FormatMemProtect
' Purpose: Describe a page protection value, for the diagnostic output
'
' Description:
'   Names the base PAGE_* value in the low byte and appends |PAGE_GUARD,
'   |PAGE_NOCACHE and |PAGE_WRITECOMBINE for the modifier bits that are set.
'
' Parameters:
'   prot - Protect or AllocationProtect. Required.
'
' Returns:
'   String - e.g. "PAGE_EXECUTE_READWRITE"; "NONE ..." for 0
'
' Usage:
'   Debug.Print FormatMemProtect(mbi.Protect)
'=======================================================
Private Function FormatMemProtect(ByVal prot As Long) As String
    If prot = 0 Then
        FormatMemProtect = "NONE (= Protect is 0 for a freed region)"
        Exit Function
    End If

    Dim s As String

    Select Case prot And &HFF&
        Case &H1: s = "PAGE_NOACCESS"
        Case &H2: s = "PAGE_READONLY"
        Case &H4: s = "PAGE_READWRITE"
        Case &H8: s = "PAGE_WRITECOPY"
        Case &H10: s = "PAGE_EXECUTE"
        Case &H20: s = "PAGE_EXECUTE_READ"
        Case &H40: s = "PAGE_EXECUTE_READWRITE"
        Case &H80: s = "PAGE_EXECUTE_WRITECOPY"
        Case Else: s = "UNKNOWN(&H" & Hex$(prot And &HFF&) & ")"
    End Select

    If (prot And &H100&) <> 0 Then s = s & "|PAGE_GUARD"
    If (prot And &H200&) <> 0 Then s = s & "|PAGE_NOCACHE"
    If (prot And &H400&) <> 0 Then s = s & "|PAGE_WRITECOMBINE"

    FormatMemProtect = s
End Function

'=======================================================
' Function: Thunks_Init
' Purpose: Allocate and lay out the thunk region, once
'
' Description:
'   Returns True at once when the region exists. Otherwise:
'   1. Sentinel_RecoverIfNeeded frees a region a VBA reset left behind.
'   2. Calls EntryPoint, then takes AddressOf EntryPoint (the stub
'      template) and the addresses of Handler_QueryInterface,
'      Handler_AddRef and Handler_Release.
'   3. VirtualAllocs REGION_SIZE bytes (MEM_COMMIT | MEM_RESERVE,
'      PAGE_EXECUTE_READWRITE) and records the address at once
'      (Sentinel_StorePrevRegion), so a reset from here on still leaves a
'      trace.
'   4. Zeroes the 64-byte header and sets the alive flag (LongPtr at +0 = 1).
'   5. In each of the 512 slots: copies 96 bytes of the stub to +0 and
'      builds the vtableObj at +176 (pointer to +184, then QueryInterface,
'      AddRef, Release, pSlot). The thunk at +96 is written per handler by
'      Thunks_AcquireSlot.
'   6. Links every slot into the free list (0 -> 1 -> ... -> 511 -> -1),
'      clears m_handlers and fills the IID table (InitIIDTable).
'
' Returns:
'   Boolean - True when the region is ready; False when an address reads 0 or
'             VirtualAlloc fails
'
' Usage:
'   If Not Thunks_Init() Then Exit Function    ' AcquireHandlerFor does this
'=======================================================
Public Function Thunks_Init() As Boolean

    If m_pRegionBase <> 0 Then
        Thunks_Init = True
        Exit Function
    End If

    Sentinel_RecoverIfNeeded

    EntryPoint   ' makes VBA compile it before its stub is copied

    Dim pStubSrc As LongPtr
    pStubSrc = VBA.Int(AddressOf EntryPoint)
    If pStubSrc = 0 Then Exit Function

    m_pHandler_QI = GetAddr(AddressOf Handler_QueryInterface)
    m_pHandler_AddRef = GetAddr(AddressOf Handler_AddRef)
    m_pHandler_Release = GetAddr(AddressOf Handler_Release)
    If m_pHandler_QI = 0 Or m_pHandler_AddRef = 0 Or m_pHandler_Release = 0 Then
        Exit Function
    End If

    m_pRegionBase = VirtualAlloc(0, REGION_SIZE, MEM_COMMIT Or MEM_RESERVE, PAGE_EXECUTE_READWRITE)
    If m_pRegionBase = 0 Then Exit Function

    Sentinel_StorePrevRegion m_pRegionBase

    Dim k As Long
    For k = 0 To HEADER_SIZE - 1 Step 8
        MemLongPtr(m_pRegionBase + k) = 0^
    Next k

    MemLongPtr(m_pRegionBase) = 1^   ' alive flag: the thunks run only while its low byte is 1

    Dim i As Long, pSlot As LongPtr, pVTableObj As LongPtr, pFunctions As LongPtr
    For i = 0 To SLOT_COUNT - 1
        pSlot = SlotAddrAt(i)

        For k = 0 To 95 Step 8   ' 96 bytes: the 91-byte stub and 5 harmless bytes
            MemLongPtr(pSlot + k) = ReadLongPtr(pStubSrc + k)
        Next k

        pVTableObj = pSlot + VTABLE_OBJ_OFFSET
        pFunctions = pVTableObj + PtrSize   ' +8, right after pVTable

        MemLongPtr(pVTableObj) = pFunctions
        MemLongPtr(pFunctions + 0 * PtrSize) = m_pHandler_QI
        MemLongPtr(pFunctions + 1 * PtrSize) = m_pHandler_AddRef
        MemLongPtr(pFunctions + 2 * PtrSize) = m_pHandler_Release
        MemLongPtr(pFunctions + 3 * PtrSize) = pSlot
    Next i

    ReDim m_freeNext(0 To SLOT_COUNT - 1)
    For i = 0 To SLOT_COUNT - 2
        m_freeNext(i) = i + 1
    Next i
    m_freeNext(SLOT_COUNT - 1) = -1
    m_freeHead = 0
    m_inUse = 0

    For i = 0 To SLOT_COUNT - 1
        Set m_handlers(i) = Nothing
    Next i

    InitIIDTable

    Thunks_Init = True
End Function

'=======================================================
' Function: Thunks_AcquireSlot
' Purpose: Take a free slot and write its thunk for one handler object
'
' Description:
'   Pops the head of the free list, writes the thunk at pSlot + 96
'   (WriteThunkMachineCode), points the stub copy's 8 bytes at +55 at that
'   thunk and stores handler in m_handlers(idx), which is the reference that
'   keeps the object alive while the thunk holds its raw ObjPtr. Normally
'   called through AcquireHandlerFor.
'
' Parameters:
'   handler     - the ComCallbackHandler the slot belongs to. Required.
'   pSelfObj    - ObjPtr(handler): the object the thunk calls the method on. Required.
'   pTargetFunc - the method's address (Handler_Invoke, method-table entry 7). Required.
'
' Returns:
'   LongPtr - the slot's address (pSlot); 0 when the region is not allocated, every
'             slot is in use or handler is Nothing
'
' Usage:
'   pSlot = Thunks_AcquireSlot(h, ObjPtr(h), pHandlerInvoke)
'=======================================================
Public Function Thunks_AcquireSlot( _
    ByVal handler As ComCallbackHandler, _
    ByVal pSelfObj As LongPtr, _
    ByVal pTargetFunc As LongPtr) As LongPtr

    If m_pRegionBase = 0 Then Exit Function
    If m_freeHead < 0 Then Exit Function   ' pool exhausted
    If handler Is Nothing Then Exit Function

    Dim idx As Long
    idx = m_freeHead
    m_freeHead = m_freeNext(idx)
    m_freeNext(idx) = -1   ' -1 = in use

    Dim pSlot As LongPtr
    pSlot = SlotAddrAt(idx)

    WriteThunkMachineCode pSlot + THUNK_OFFSET, pSelfObj, pTargetFunc, m_pRegionBase

    MemLongPtr(pSlot + LATE_BIND_OFFSET) = pSlot + THUNK_OFFSET   ' stub copy -> this slot's thunk

    Set m_handlers(idx) = handler

    m_inUse = m_inUse + 1
    Thunks_AcquireSlot = pSlot
End Function

'=======================================================
' Sub: Thunks_ReleaseSlot
' Purpose: Return a slot to the free list and drop the module's reference to its handler
'
' Description:
'   Ignores 0, an address that is not the start of a slot and a slot that
'   is already free. The slot's code and vtable stay as they are; the next
'   Thunks_AcquireSlot overwrites the thunk.
'
' Parameters:
'   pSlot - the slot address (ComCallbackHandler.Slot), not the vtableObj. Required.
'
' Usage:
'   Thunks_ReleaseSlot pSlot    ' HandlerReleaseInternal, when the count reaches 0
'=======================================================
Public Sub Thunks_ReleaseSlot(ByVal pSlot As LongPtr)
    If m_pRegionBase = 0 Then Exit Sub
    If pSlot = 0 Then Exit Sub

    Dim idx As Long
    idx = SlotIndexFromAddr(pSlot)
    If idx < 0 Then Exit Sub
    If m_freeNext(idx) <> -1 Then Exit Sub   ' already free: double release

    Set m_handlers(idx) = Nothing

    m_freeNext(idx) = m_freeHead
    m_freeHead = idx

    m_inUse = m_inUse - 1
End Sub

'=======================================================
' Function: SlotIndexFromAddr
' Purpose: Slot index from a slot address
'
' Description:
'   (pSlot - (m_pRegionBase + 64)) / 224, accepted only when it divides
'   exactly and falls in 0..511.
'
' Parameters:
'   pSlot - the slot address. Required.
'
' Returns:
'   Long - the index; -1 when pSlot is not a slot start or the region is not allocated
'
' Usage:
'   idx = SlotIndexFromAddr(pSlot)
'=======================================================
Private Function SlotIndexFromAddr(ByVal pSlot As LongPtr) As Long
    SlotIndexFromAddr = -1
    If m_pRegionBase = 0 Then Exit Function

    Dim offset As LongPtr
    offset = pSlot - (m_pRegionBase + HEADER_SIZE)
    If offset < 0 Then Exit Function
    If (offset Mod SLOT_SIZE) <> 0 Then Exit Function

    Dim idx As Long
    idx = CLng(offset \ SLOT_SIZE)
    If idx < 0 Or idx >= SLOT_COUNT Then Exit Function

    SlotIndexFromAddr = idx
End Function

'=======================================================
' Function: SlotIndexFromVTableObjAddr
' Purpose: Slot index from a vtableObj address, the 'this' WebView2 passes
'
' Description:
'   (pVTableObj - (m_pRegionBase + 64 + 176)) / 224, accepted only when it
'   divides exactly and falls in 0..511.
'
' Parameters:
'   pVTableObj - pSlot + VTABLE_OBJ_OFFSET. Required.
'
' Returns:
'   Long - the index; -1 when the address is not a vtableObj or the region is not
'          allocated
'
' Usage:
'   idx = SlotIndexFromVTableObjAddr(this)
'=======================================================
Private Function SlotIndexFromVTableObjAddr(ByVal pVTableObj As LongPtr) As Long
    SlotIndexFromVTableObjAddr = -1
    If m_pRegionBase = 0 Then Exit Function

    Dim offset As LongPtr
    offset = pVTableObj - (m_pRegionBase + HEADER_SIZE + VTABLE_OBJ_OFFSET)
    If offset < 0 Then Exit Function
    If (offset Mod SLOT_SIZE) <> 0 Then Exit Function

    Dim idx As Long
    idx = CLng(offset \ SLOT_SIZE)
    If idx < 0 Or idx >= SLOT_COUNT Then Exit Function

    SlotIndexFromVTableObjAddr = idx
End Function

'=======================================================
' Sub: Thunks_Shutdown
' Purpose: Free the thunk region: alive flag off, handlers released, VirtualFree
'
' Description:
'   Sets the alive flag to 0 first (a call that still arrives before the
'   free returns S_OK without entering VBA), clears the owner of every
'   handler left in m_handlers and drops it, VirtualFrees the region
'   (result printed), resets the pool variables and deletes
'   the project's sentinel variable. A handler WebView2 still holds then points into
'   freed memory: call it only after every WebView2 object is released.
'   Does nothing when the region is not allocated.
'
' Usage:
'   Thunks_Shutdown    ' FinalizeWebView2Environment
'=======================================================
Public Sub Thunks_Shutdown()
    If m_pRegionBase = 0 Then Exit Sub

    MemLongPtr(m_pRegionBase) = 0^

    Dim i As Long
    For i = 0 To SLOT_COUNT - 1
        If Not (m_handlers(i) Is Nothing) Then
            m_handlers(i).ClearOwner
            Set m_handlers(i) = Nothing
        End If
    Next i

    Dim shutFreeResult As Long
    Dim shutFreeErr As Long
    shutFreeResult = VirtualFree(m_pRegionBase, 0, MEM_RELEASE)
    shutFreeErr = GetLastError()
    Debug.Print "Thunks_Shutdown: VirtualFree(" & m_pRegionBase & ") returned " & _
                shutFreeResult & ", LastError = " & shutFreeErr & _
                IIf(shutFreeResult <> 0, " [OK]", " [NG] (" & VirtualFreeErrorName(shutFreeErr) & ")")

    m_pRegionBase = 0
    m_freeHead = -1
    m_inUse = 0
    Erase m_freeNext

    Sentinel_ClearPrevRegion
End Sub

'=======================================================
' Function: SlotAddrAt
' Purpose: Slot address from a slot index
'
' Parameters:
'   idx - the slot index, 0..511 (not checked). Required.
'
' Returns:
'   LongPtr - m_pRegionBase + 64 + idx * 224
'
' Usage:
'   pSlot = SlotAddrAt(idx)
'=======================================================
Private Function SlotAddrAt(ByVal idx As Long) As LongPtr
    SlotAddrAt = m_pRegionBase + HEADER_SIZE + CLngLng(idx) * SLOT_SIZE
End Function

'=======================================================
' Sub: WriteThunkMachineCode
' Purpose: Write the 74-byte x64 thunk that forwards a COM call to a VBA method
'
' Description:
'   Builds the code in an 80-byte array and writes it to addr in 8-byte
'   steps (MemLongPtr); the last 6 bytes are 0 and land in the slot's
'   padding (+170..+175). Offsets from addr:
'     +0   48 B8 <imm64>     mov rax, pRegionBase
'     +10  80 38 01          cmp byte ptr [rax], 1    ; alive flag
'     +13  74 03             je +18
'     +15  33 C0             xor eax, eax             ; not alive: return S_OK
'     +17  C3                ret
'     +18  48 83 EC 38       sub rsp, 38h
'     +22  4D 89 C1          mov r9, r8               ; arg2
'     +25  49 89 D0          mov r8, rdx              ; arg1
'     +28  48 89 CA          mov rdx, rcx             ; this (the vtableObj)
'     +31  48 B9 <imm64>     mov rcx, pSelfObj        ; the VBA object
'     +41  48 8D 44 24 28    lea rax, [rsp+28h]
'     +46  48 89 44 24 20    mov [rsp+20h], rax       ; 5th argument: &return value
'     +51  48 B8 <imm64>     mov rax, pTargetFunc
'     +61  FF D0             call rax
'     +63  8B 44 24 28       mov eax, [rsp+28h]       ; the Function's Long
'     +67  48 83 C4 38       add rsp, 38h
'     +71  C3                ret
'     +72  CC CC             int3 padding
'   A VBA class method is called as a COM method: (object, arguments...,
'   pointer to the return value), returning an HRESULT. The thunk passes
'   this, arg1 and arg2 on to Handler_Invoke, drops a third argument (r9),
'   and returns Handler_Invoke's Long, not the call's HRESULT.
'
' Parameters:
'   addr        - where to write: pSlot + THUNK_OFFSET. Required.
'   pSelfObj    - ObjPtr of the handler object. Required.
'   pTargetFunc - address of the method to call (Handler_Invoke). Required.
'   pRegionBase - the region's base, which is the alive flag's address. Required.
'
' Usage:
'   WriteThunkMachineCode pSlot + THUNK_OFFSET, pSelfObj, pTargetFunc, m_pRegionBase
'=======================================================
Private Sub WriteThunkMachineCode( _
    ByVal addr As LongPtr, _
    ByVal pSelfObj As LongPtr, _
    ByVal pTargetFunc As LongPtr, _
    ByVal pRegionBase As LongPtr)

    Dim b(0 To THUNK_BUF_SIZE - 1) As Byte, i As Long
    i = 0

    b(i) = &H48: b(i + 1) = &HB8: i = i + 2
    MemLongPtr(VarPtr(b(i))) = pRegionBase: i = i + 8
    b(i) = &H80: b(i + 1) = &H38: b(i + 2) = &H1: i = i + 3
    b(i) = &H74: b(i + 1) = &H3: i = i + 2
    b(i) = &H33: b(i + 1) = &HC0: i = i + 2
    b(i) = &HC3: i = i + 1

    b(i) = &H48: b(i + 1) = &H83: b(i + 2) = &HEC: b(i + 3) = &H38: i = i + 4
    b(i) = &H4D: b(i + 1) = &H89: b(i + 2) = &HC1: i = i + 3
    b(i) = &H49: b(i + 1) = &H89: b(i + 2) = &HD0: i = i + 3
    b(i) = &H48: b(i + 1) = &H89: b(i + 2) = &HCA: i = i + 3
    b(i) = &H48: b(i + 1) = &HB9: i = i + 2
    MemLongPtr(VarPtr(b(i))) = pSelfObj: i = i + 8
    b(i) = &H48: b(i + 1) = &H8D: b(i + 2) = &H44: b(i + 3) = &H24: b(i + 4) = &H28: i = i + 5
    b(i) = &H48: b(i + 1) = &H89: b(i + 2) = &H44: b(i + 3) = &H24: b(i + 4) = &H20: i = i + 5
    b(i) = &H48: b(i + 1) = &HB8: i = i + 2
    MemLongPtr(VarPtr(b(i))) = pTargetFunc: i = i + 8
    b(i) = &HFF: b(i + 1) = &HD0: i = i + 2
    b(i) = &H8B: b(i + 1) = &H44: b(i + 2) = &H24: b(i + 3) = &H28: i = i + 4
    b(i) = &H48: b(i + 1) = &H83: b(i + 2) = &HC4: b(i + 3) = &H38: i = i + 4
    b(i) = &HC3: i = i + 1
    b(i) = &HCC: i = i + 1
    b(i) = &HCC: i = i + 1

    Dim k As Long
    For k = 0 To THUNK_BUF_SIZE - 1 Step 8
        MemLongPtr(addr + k) = ReadLongPtrFromBytes(b, k)
    Next k
End Sub

'=======================================================
' Function: ReadLongPtrFromBytes
' Purpose: Read 8 bytes of a byte array as a LongPtr
'
' Parameters:
'   b      - the array. Required.
'   offset - index of the first byte; offset + 7 must be in the array. Required.
'
' Returns:
'   LongPtr - the 8 bytes, little-endian
'
' Usage:
'   MemLongPtr(addr + k) = ReadLongPtrFromBytes(b, k)
'=======================================================
Private Function ReadLongPtrFromBytes(ByRef b() As Byte, ByVal offset As Long) As LongPtr
    ReadLongPtrFromBytes = ReadLongPtr(VarPtr(b(offset)))
End Function

'=======================================================
' Function: GetClassMethodAddrAtFixedSlot
' Purpose: Read a method's address from a VBA class object's method table
'
' Description:
'   Reads the object's vtable pointer (the first 8 bytes at ObjPtr) and
'   returns entry slotIndex. In a VBA class, entries 0-6 are IUnknown and
'   IDispatch, then come the Public members in declaration order;
'   AcquireHandlerFor reads entry 7, ComCallbackHandler.Handler_Invoke. Nothing
'   checks that the entry is the method expected.
'
' Parameters:
'   cls       - the object. Required.
'   slotIndex - the 0-based vtable entry. Required.
'
' Returns:
'   LongPtr - the address; 0 for Nothing or a null vtable pointer
'
' Usage:
'   pHandlerInvoke = GetClassMethodAddrAtFixedSlot(h, 7)
'=======================================================
Private Function GetClassMethodAddrAtFixedSlot( _
    ByVal cls As Object, ByVal slotIndex As Long) As LongPtr

    If cls Is Nothing Then Exit Function
    Dim pObj As LongPtr: pObj = ObjPtr(cls)
    If pObj = 0 Then Exit Function

    Dim pVTable As LongPtr
    pVTable = ReadLongPtr(pObj)
    If pVTable = 0 Then Exit Function

    GetClassMethodAddrAtFixedSlot = ReadLongPtr(pVTable + slotIndex * PtrSize)
End Function

'=======================================================
' Function: GetAddr
' Purpose: Return its argument, so that an AddressOf value can be assigned
'
' Description:
'   AddressOf is allowed only as an argument; passing it through here turns
'   it into a value.
'
' Parameters:
'   addr - the address. Required.
'
' Returns:
'   LongPtr - addr
'
' Usage:
'   m_pHandler_QI = GetAddr(AddressOf Handler_QueryInterface)
'=======================================================
Private Function GetAddr(ByVal addr As LongPtr) As LongPtr
    GetAddr = addr
End Function

'=======================================================
' Function: Handler_QueryInterface
' Purpose: IUnknown::QueryInterface of every handler object (vtable entry 0)
'
' Description:
'   WebView2 calls it directly (AddressOf, no thunk): keep the signature.
'   riid = 0 gives E_POINTER. A 'this' that is not a vtableObj, or a free
'   slot, gives E_NOINTERFACE. riid = IUnknown or the IID of the handler's
'   kind (m_iidTable) sets ppvObject = this, adds a reference and gives
'   S_OK. Anything else sets ppvObject = 0, prints riid.Data1 and gives
'   E_NOINTERFACE.
'
' Parameters:
'   this      - the vtableObj address (pSlot + VTABLE_OBJ_OFFSET). Required.
'   riid      - pointer to the requested IID. Required.
'   ppvObject - receives the interface pointer, or 0. Required.
'
' Returns:
'   Long - HRESULT: S_OK, E_NOINTERFACE or E_POINTER
'
' Usage:
'   ' Called by WebView2 through the slot's vtable (entry 0)
'=======================================================
Private Function Handler_QueryInterface( _
    ByVal this As LongPtr, _
    ByVal riid As LongPtr, _
    ByRef ppvObject As LongPtr) As Long

    If riid = 0 Then
        ppvObject = 0
        Handler_QueryInterface = &H80004003   ' E_POINTER
        Exit Function
    End If

    Dim idx As Long
    idx = SlotIndexFromVTableObjAddr(this)
    If idx < 0 Then
        ppvObject = 0
        Handler_QueryInterface = E_NOINTERFACE
        Exit Function
    End If
    If m_handlers(idx) Is Nothing Then
        ppvObject = 0
        Handler_QueryInterface = E_NOINTERFACE
        Exit Function
    End If

    If IsEqualGUIDInPlace(riid, m_iidIUnknown) Then
        ppvObject = this
        HandlerAddRefInternal this
        Handler_QueryInterface = S_OK
        Exit Function
    End If

    Dim kind As HandlerKind
    kind = m_handlers(idx).kind
    If IsEqualGUIDInPlace(riid, m_iidTable(kind)) Then
        ppvObject = this
        HandlerAddRefInternal this
        Handler_QueryInterface = S_OK
        Exit Function
    End If

    Dim data1 As Long
    data1 = LongPtrLowDword(ReadLongPtr(riid))
    Debug.Print "  QI rejected [idx=" & idx & " kind=" & kind & _
                "] riid.Data1=&H" & Hex(data1) & " -> E_NOINTERFACE"
    ppvObject = 0
    Handler_QueryInterface = E_NOINTERFACE
End Function

'=======================================================
' Function: Handler_AddRef
' Purpose: IUnknown::AddRef of every handler object (vtable entry 1)
'
' Description:
'   WebView2 calls it directly (AddressOf, no thunk): keep the signature.
'   Passes on to HandlerAddRefInternal.
'
' Parameters:
'   this - the vtableObj address. Required.
'
' Returns:
'   Long - the new count; 0 for an unknown or free slot
'
' Usage:
'   ' Called by WebView2 through the slot's vtable (entry 1)
'=======================================================
Private Function Handler_AddRef(ByVal this As LongPtr) As Long
    Handler_AddRef = HandlerAddRefInternal(this)
End Function

'=======================================================
' Function: Handler_Release
' Purpose: IUnknown::Release of every handler object (vtable entry 2)
'
' Description:
'   WebView2 calls it directly (AddressOf, no thunk): keep the signature.
'   Passes on to HandlerReleaseInternal, which frees the slot at 0.
'
' Parameters:
'   this - the vtableObj address. Required.
'
' Returns:
'   Long - the new count; 0 for an unknown or free slot
'
' Usage:
'   ' Called by WebView2 through the slot's vtable (entry 2)
'=======================================================
Private Function Handler_Release(ByVal this As LongPtr) As Long
    Handler_Release = HandlerReleaseInternal(this)
End Function

'=======================================================
' Function: IsEqualGUIDInPlace
' Purpose: Compare the 16-byte GUID at a pointer with a WV2_GUID variable
'
' Description:
'   Reads both as two LongPtrs (Data1 + Data2 + Data3, then Data4). The VBA
'   WV2_GUID Type is laid out like the Win32 GUID: 16 bytes, no padding.
'
' Parameters:
'   pRiid   - pointer to a GUID (the riid WebView2 passes). Required.
'   refGuid - the GUID to compare with. Required.
'
' Returns:
'   Boolean - True when all 16 bytes match
'
' Usage:
'   If IsEqualGUIDInPlace(riid, m_iidIUnknown) Then ...
'=======================================================
Private Function IsEqualGUIDInPlace(ByVal pRiid As LongPtr, ByRef refGuid As WV2_GUID) As Boolean
    Dim pRef As LongPtr
    pRef = VarPtr(refGuid)

    If ReadLongPtr(pRiid) <> ReadLongPtr(pRef) Then Exit Function
    If ReadLongPtr(pRiid + 8) <> ReadLongPtr(pRef + 8) Then Exit Function

    IsEqualGUIDInPlace = True
End Function

'=======================================================
' Function: LongPtrLowDword
' Purpose: The low 32 bits of a LongPtr, as a signed Long
'
' Parameters:
'   v - the value. Required.
'
' Returns:
'   Long - bits 0-31; values from &H80000000 come out negative
'
' Usage:
'   data1 = LongPtrLowDword(ReadLongPtr(riid))
'=======================================================
Private Function LongPtrLowDword(ByVal v As LongPtr) As Long
    Dim u As LongLong
    u = CLngLng(v) And &HFFFFFFFF^
    If u > &H7FFFFFFF^ Then
        LongPtrLowDword = CLng(u - &H100000000^)
    Else
        LongPtrLowDword = CLng(u)
    End If
End Function

'=======================================================
' Sub: InitIIDTable
' Purpose: Fill m_iidIUnknown and the IID of every HandlerKind in m_iidTable
'
' Description:
'   The IIDs are the handler interfaces' MIDL_INTERFACE values in
'   WebView2.h (WebView2 SDK). HK_None keeps an all-zero GUID. A new
'   HandlerKind needs its IID here, or QueryInterface rejects it.
'
' Usage:
'   InitIIDTable    ' last step of Thunks_Init
'=======================================================
Private Sub InitIIDTable()
    FillGUID m_iidIUnknown, "00000000-0000-0000-C000-000000000046"

    FillGUID m_iidTable(HK_EnvironmentCompleted), _
             "4e8a3389-c9d8-4bd2-b6b5-124fee6cc14d"

    FillGUID m_iidTable(HK_ControllerCompleted), _
             "6c4819f3-c9b7-4260-8127-c9f5bde7f68c"

    FillGUID m_iidTable(HK_NavigationStarting), _
             "9adbe429-f36d-432b-9ddc-f8881fbd76e3"

    FillGUID m_iidTable(HK_NavigationCompleted), _
             "d33a35bf-1c49-4f98-93ab-006e0533fe1c"

    FillGUID m_iidTable(HK_WebMessageReceived), _
             "57213f19-00e6-49fa-8e07-898ea01ecbd2"

    FillGUID m_iidTable(HK_DocumentTitleChanged), _
             "f5f2b923-953e-4042-9f95-f3a118e1afd4"

    FillGUID m_iidTable(HK_NewWindowRequested), _
             "d4c185fe-c81c-4989-97af-2d3fa7ab5651"

    FillGUID m_iidTable(HK_ExecuteScriptCompleted), _
             "49511172-cc67-4bca-9923-137112f4c4cc"

    FillGUID m_iidTable(HK_HistoryChanged), _
             "c79a420c-efd9-4058-9295-3e8b4bcab645"

    FillGUID m_iidTable(HK_DOMContentLoaded), _
             "4bac7e9c-199e-49ed-87ed-249303acf019"

    FillGUID m_iidTable(HK_WebResourceRequested), _
             "ab00b74c-15f1-4646-80e8-e76341d25d71"

    FillGUID m_iidTable(HK_WebResourceResponseReceived), _
             "7de9898a-24f5-40c3-a2de-d4f458e69828"

    FillGUID m_iidTable(HK_ResponseGetContent), _
             "875738e1-9fa2-40e3-8b74-2e8972dd6fe7"

    ' ICoreWebView2FaviconChangedEventHandler, ICoreWebView2GetFaviconCompletedHandler
    FillGUID m_iidTable(HK_FaviconChanged), _
             "2913da94-833d-4de0-8dca-900fc524a1a4"

    FillGUID m_iidTable(HK_GetFaviconCompleted), _
             "a2508329-7da8-49d7-8c05-fa125e4aee8d"

    ' ICoreWebView2AcceleratorKeyPressedEventHandler
    FillGUID m_iidTable(HK_AcceleratorKeyPressed), _
             "b29c7e28-fa79-41a8-8e44-65811c76dcb2"
End Sub

'=======================================================
' Sub: FillGUID
' Purpose: Fill a GUID from its text form, xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
'
' Description:
'   Parses the text (no braces, hex digits in either case) instead of hex
'   literals, which VBA can read as negative Integers. Data2 and Data3 are
'   signed: "c9d8" becomes a negative Integer with the right bits.
'
' Parameters:
'   g - the WV2_GUID to fill. Required.
'   s - the 36-character GUID text. Required.
'
' Usage:
'   FillGUID iidView2, "9E8F0CF8-E670-4B5E-B2BC-73E061E3184C"
'=======================================================
Public Sub FillGUID(ByRef g As WV2_GUID, ByVal s As String)
    g.data1 = HexStrToLong(Mid$(s, 1, 8))
    g.Data2 = HexStrToInt(Mid$(s, 10, 4))
    g.Data3 = HexStrToInt(Mid$(s, 15, 4))

    g.Data4(0) = CByte("&H" & Mid$(s, 20, 2))
    g.Data4(1) = CByte("&H" & Mid$(s, 22, 2))
    g.Data4(2) = CByte("&H" & Mid$(s, 25, 2))
    g.Data4(3) = CByte("&H" & Mid$(s, 27, 2))
    g.Data4(4) = CByte("&H" & Mid$(s, 29, 2))
    g.Data4(5) = CByte("&H" & Mid$(s, 31, 2))
    g.Data4(6) = CByte("&H" & Mid$(s, 33, 2))
    g.Data4(7) = CByte("&H" & Mid$(s, 35, 2))
End Sub

'=======================================================
' Function: HexStrToLong
' Purpose: Convert up to 8 hex digits to a Long, keeping the bits
'
' Description:
'   Reads the value as a LongLong and wraps values from &H80000000 to
'   negative, where CLng("&H...") would overflow.
'
' Parameters:
'   s - the hex digits, without "&H". Required.
'
' Returns:
'   Long - e.g. "d33a35bf" -> -751159873
'
' Usage:
'   g.data1 = HexStrToLong(Mid$(s, 1, 8))
'=======================================================
Private Function HexStrToLong(ByVal s As String) As Long
    Dim v As LongLong
    v = CLngLng("&H" & s)   ' 0..&HFFFFFFFF as a LongLong
    If v >= &H80000000^ Then
        HexStrToLong = CLng(v - &H100000000^)   ' wrap to the signed 32-bit value
    Else
        HexStrToLong = CLng(v)
    End If
End Function

'=======================================================
' Function: HexStrToInt
' Purpose: Convert up to 4 hex digits to an Integer, keeping the bits
'
' Description:
'   Reads the value as a Long and wraps values from &H8000 to negative,
'   where CInt would overflow.
'
' Parameters:
'   s - the hex digits, without "&H". Required.
'
' Returns:
'   Integer - e.g. "c9d8" -> -13864
'
' Usage:
'   g.Data2 = HexStrToInt(Mid$(s, 10, 4))
'=======================================================
Private Function HexStrToInt(ByVal s As String) As Integer
    Dim v As Long
    v = CLng("&H" & s)   ' 0..&HFFFF as a Long
    If v >= &H8000& Then
        HexStrToInt = CInt(v - &H10000)   ' wrap to the signed 16-bit value
    Else
        HexStrToInt = CInt(v)
    End If
End Function

'=======================================================
' Function: HandlerAddRefInternal
' Purpose: Add one to the reference count of the handler behind a vtableObj
'
' Description:
'   Increments m_handlers(idx).RefCount and prints the new count.
'
' Parameters:
'   this - the vtableObj address. Required.
'
' Returns:
'   Long - the new count; 0 when this is not a vtableObj or the slot is free
'
' Usage:
'   HandlerAddRefInternal this    ' Handler_AddRef, and Handler_QueryInterface on S_OK
'=======================================================
Private Function HandlerAddRefInternal(ByVal this As LongPtr) As Long
    Dim idx As Long
    idx = SlotIndexFromVTableObjAddr(this)
    If idx < 0 Then Exit Function
    If m_handlers(idx) Is Nothing Then Exit Function

    Dim n As Long
    n = m_handlers(idx).RefCount + 1
    m_handlers(idx).RefCount = n
    Debug.Print "  AddRef [idx=" & idx & "] -> refCount = " & n
    HandlerAddRefInternal = n
End Function

'=======================================================
' Function: HandlerReleaseInternal
' Purpose: Take one from the reference count; at 0 free the slot and the handler
'
' Description:
'   Decrements m_handlers(idx).RefCount (never below 0) and prints it. At
'   0, in this order: ClearOwner (breaks the handler <-> owner cycle),
'   m_handlers(idx) = Nothing, Thunks_ReleaseSlot, then the local
'   reference is dropped - the handler terminates unless its owner still
'   holds it.
'
' Parameters:
'   this - the vtableObj address. Required.
'
' Returns:
'   Long - the new count; 0 when this is not a vtableObj or the slot is free
'
' Usage:
'   Handler_Release = HandlerReleaseInternal(this)
'=======================================================
Private Function HandlerReleaseInternal(ByVal this As LongPtr) As Long
    Dim idx As Long
    idx = SlotIndexFromVTableObjAddr(this)
    If idx < 0 Then Exit Function
    If m_handlers(idx) Is Nothing Then Exit Function

    Dim n As Long
    n = m_handlers(idx).RefCount - 1
    If n < 0 Then n = 0   ' defensive; should not happen
    m_handlers(idx).RefCount = n
    Debug.Print "  Release [idx=" & idx & "] -> refCount = " & n

    If n = 0 Then

        Dim h As ComCallbackHandler
        Set h = m_handlers(idx)

        Dim pSlot As LongPtr
        pSlot = h.Slot

        h.ClearOwner

        Set m_handlers(idx) = Nothing

        Thunks_ReleaseSlot pSlot

        Set h = Nothing

        Debug.Print "  Release [idx=" & idx & "] -> refCount = 0 -> Slot " & idx & " auto-released"
    End If

    HandlerReleaseInternal = n
End Function

'=======================================================
' Property Let: MemLongPtr
' Purpose: Write 8 bytes to any address
'
' Description:
'   Fills the SAFEARRAY descriptor in a local PointerAccessor (1 dimension,
'   1 element of 8 bytes, pvData = addr, locked, fixed size), points the
'   accessor's arr() at it (WritePtrNatively) and assigns arr(0). It then
'   sets the element count and pvData back to 0 so that clearing the local
'   at exit does not touch the target. Writing to an address that is not
'   writable is an access violation On Error cannot catch.
'
' Parameters:
'   addr     - the target address. Required.
'   newValue - the 8 bytes to write. Required.
'
' Usage:
'   MemLongPtr(pSlot + LATE_BIND_OFFSET) = pSlot + THUNK_OFFSET
'=======================================================
Private Property Let MemLongPtr(ByVal addr As LongPtr, ByVal newValue As LongPtr)
    Dim pa(0 To 0) As PointerAccessor
    With pa(0)
        .sa.cDims = 1
        .sa.cLocks = 1
        .sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        .sa.cbElements = PtrSize
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        WritePtrNatively pa, VarPtr(.sa)
        .arr(0) = newValue
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Property

'=======================================================
' Function: ReadLongPtr
' Purpose: Read 8 bytes from any address
'
' Description:
'   Same technique as MemLongPtr, reading arr(0). Reading an address that
'   is not readable is an access violation On Error cannot catch.
'
' Parameters:
'   addr - the source address. Required.
'
' Returns:
'   LongPtr - the 8 bytes at addr
'
' Usage:
'   pVTable = ReadLongPtr(ObjPtr(obj))
'=======================================================
Private Function ReadLongPtr(ByVal addr As LongPtr) As LongPtr
    Dim pa(0 To 0) As PointerAccessor
    With pa(0)
        .sa.cDims = 1
        .sa.cLocks = 1
        .sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        .sa.cbElements = PtrSize
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        WritePtrNatively pa, VarPtr(.sa)
        ReadLongPtr = .arr(0)
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Function

'=======================================================
' Sub: WritePtrNatively
' Purpose: Point a PointerAccessor's arr() at a SAFEARRAY descriptor
'
' Description:
'   Receives the one-element PointerAccessor array; ptrs(0) is the first
'   8 bytes of pa(0), which is the arr() field, so assigning it makes arr()
'   use the descriptor at Ptr. The parameter is declared As LONG_PTR, a
'   type this project does not declare (Cristian Buse's technique; see
'   License).
'
' Parameters:
'   ptrs - the PointerAccessor array, pa. Required.
'   Ptr  - VarPtr(pa(0).sa), the descriptor's address. Required.
'
' Usage:
'   WritePtrNatively pa, VarPtr(.sa)
'=======================================================
Private Sub WritePtrNatively(ByRef ptrs() As LONG_PTR, ByVal Ptr As LongPtr)
    ptrs(0) = Ptr
End Sub
