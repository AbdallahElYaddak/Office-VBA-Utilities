Attribute VB_Name = "Tools_WebView2_Api"
Option Explicit

'=======================================================
' Module: Tools_WebView2_Api
' Library: VBA-Utilities
' Purpose: Constants, enums and struct definitions for the WebView2 wrapper
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.4
' Platforms: Windows (x64 only)
'
' Description:
'   Declarations-only module (no procedures) from tarboh's
'   WebView2-For-Excel-VBA, where it is named mWebView2Api; vendored
'   here as Tools_WebView2_Api. It holds the public types, enums and
'   constants shared by Tools_WebView2_Helper and the WebView2 class:
'     - GUID, and the x64 layouts of the COM TYPEATTR and FUNCDESC
'       structures (WebView2.BuildFuncPtrCache reads cFuncs, memid
'       and oVft from them)
'     - the COREWEBVIEW2_* enums and COREWEBVIEW2_PHYSICAL_KEY_STATUS
'     - HRESULT codes (S_OK, S_FALSE, E_FAIL, E_POINTER, ...)
'     - STGM, CRYPT_STRING_*, VirtualAlloc/VirtualFree (MEM_*, PAGE_*),
'       GetDeviceCaps (LOGPIXELS*; LOGPIXELSX Private) and DispCallFunc
'       (CC_*) constants
'   It declares no DLL functions itself; the constants are the values
'   the other two components pass to oleaut32, kernel32, crypt32 etc.
'
'   64-bit VBA only: under 32-bit VBA the #Error directive stops
'   compilation with "This module requires 64-bit VBA (x64).".
'
' Usage:
'   hr = dcf(pUnk, 2, "Release")        ' Tools_WebView2_Helper call
'   If hr = S_OK Then ...               ' test it against the HRESULTs here
'   Dim ta As TYPEATTR                  ' struct copied out of ITypeInfo
'   ctx = COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL  ' WebView2 enum values
'
' Dependencies:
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
'   v1.4 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.3 - 26-09-28
'       * LOGPIXELSX made Private (clashed with Tools_MonitorInfo's).
'   v1.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.1 - 26-09-25
'       * Author and License lines credit tarboh with the upstream
'         GitHub URL. No code changed.
'   v1.0 - 26-09-24
'       * Original code (tarboh, WebView2-For-Excel-VBA, mWebView2Api),
'         vendored and documented; comments translated to English.
'       * #Error message translated to English. No other code changed.
'   Full wording and older entries: ChangeLogs/Tools_WebView2_Api.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This module requires 64-bit VBA (x64)."
#End If

' ==============================================
' Section 1: GUID structure
' ==============================================

Public Type guid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
End Type


' ==============================================
' Section 2: TYPEATTR structure (for ITypeInfo)
' ==============================================

' x64 layout (96 bytes in total)
' BuildFuncPtrCache reads the cFuncs field.

Public Type TYPEATTR
    guid As guid           ' 0-15   (16 bytes)
    lcid As Long           ' 16-19
    dwReserved As Long     ' 20-23
    memidConstructor As Long ' 24-27
    memidDestructor As Long  ' 28-31
    lpstrSchema As LongPtr ' 32-39
    cbSizeInstance As Long  ' 40-43
    typekind As Long        ' 44-47
    cFuncs As Integer       ' 48-49  * number of methods
    cVars As Integer        ' 50-51
    cImplTypes As Integer   ' 52-53
    cbSizeVft As Integer    ' 54-55
    cbAlignment As Integer  ' 56-57
    wTypeFlags As Integer   ' 58-59
    wMajorVerNum As Integer ' 60-61
    wMinorVerNum As Integer ' 62-63
    tdescAlias As LongPtr   ' 64-71  (TYPEDESC)
    tdescAlias2 As LongPtr  ' 72-79
    idldescType As LongPtr  ' 80-87  (IDLDESC)
    idldescType2 As LongPtr ' 88-95
End Type


' ==============================================
' Section 3: FUNCDESC structure (for ITypeInfo)
' ==============================================

' x64 layout
' BuildFuncPtrCache reads memid and oVft.

Public Type FUNCDESC
    memid As Long              ' 0-3    MEMBERID
    padding1 As Long           ' 4-7    (alignment)
    lprgscode As LongPtr       ' 8-15
    lprgelemdescParam As LongPtr ' 16-23
    funckind As Long           ' 24-27
    invkind As Long            ' 28-31
    callconv As Long           ' 32-35
    cParams As Integer         ' 36-37
    cParamsOpt As Integer      ' 38-39
    oVft As Integer            ' 40-41  * vtable offset
    cScodes As Integer         ' 42-43
    elemdescFunc_tdesc As LongPtr  ' 44-51  (ELEMDESC.TYPEDESC)
    elemdescFunc_tdesc2 As LongPtr ' 52-59
    elemdescFunc_idldesc As LongPtr ' 60-67  (ELEMDESC.IDLDESC)
    elemdescFunc_idldesc2 As LongPtr ' 68-75
    wFuncFlags As Integer      ' 76-77
    padding2 As Integer        ' 78-79  (alignment)
    padding3 As Long           ' 80-83
End Type


' ==============================================
' Section 4: WebView2 enumerations
' ==============================================

' --- COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT ---
Public Enum COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT
    COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT_PNG = 0
    COREWEBVIEW2_CAPTURE_PREVIEW_IMAGE_FORMAT_JPEG = 1
End Enum

' --- COREWEBVIEW2_MOVE_FOCUS_REASON ---
Public Enum COREWEBVIEW2_MOVE_FOCUS_REASON
    COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC = 0
    COREWEBVIEW2_MOVE_FOCUS_REASON_NEXT = 1
    COREWEBVIEW2_MOVE_FOCUS_REASON_PREVIOUS = 2
End Enum

' --- COREWEBVIEW2_WEB_RESOURCE_CONTEXT ---
Public Enum COREWEBVIEW2_WEB_RESOURCE_CONTEXT
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_ALL = 0
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_DOCUMENT = 1
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_STYLESHEET = 2
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_IMAGE = 3
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_MEDIA = 4
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_FONT = 5
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_SCRIPT = 6
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_XML_HTTP_REQUEST = 7
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_FETCH = 8
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_TEXT_TRACK = 9
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_EVENT_SOURCE = 10
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_WEBSOCKET = 11
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_MANIFEST = 12
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_SIGNED_EXCHANGE = 13
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_PING = 14
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_CSP_VIOLATION_REPORT = 15
    COREWEBVIEW2_WEB_RESOURCE_CONTEXT_OTHER = 16
End Enum

' --- COREWEBVIEW2_KEY_EVENT_KIND ---
Public Enum COREWEBVIEW2_KEY_EVENT_KIND
    COREWEBVIEW2_KEY_EVENT_KIND_KEY_DOWN = 0
    COREWEBVIEW2_KEY_EVENT_KIND_KEY_UP = 1
    COREWEBVIEW2_KEY_EVENT_KIND_SYSTEM_KEY_DOWN = 2
    COREWEBVIEW2_KEY_EVENT_KIND_SYSTEM_KEY_UP = 3
End Enum

' --- COREWEBVIEW2_PERMISSION_KIND ---
Public Enum COREWEBVIEW2_PERMISSION_KIND
    COREWEBVIEW2_PERMISSION_KIND_UNKNOWN_PERMISSION = 0
    COREWEBVIEW2_PERMISSION_KIND_MICROPHONE = 1
    COREWEBVIEW2_PERMISSION_KIND_CAMERA = 2
    COREWEBVIEW2_PERMISSION_KIND_GEOLOCATION = 3
    COREWEBVIEW2_PERMISSION_KIND_NOTIFICATIONS = 4
    COREWEBVIEW2_PERMISSION_KIND_OTHER_SENSORS = 5
    COREWEBVIEW2_PERMISSION_KIND_CLIPBOARD_READ = 6
End Enum

' --- COREWEBVIEW2_PERMISSION_STATE ---
Public Enum COREWEBVIEW2_PERMISSION_STATE
    COREWEBVIEW2_PERMISSION_STATE_DEFAULT = 0
    COREWEBVIEW2_PERMISSION_STATE_ALLOW = 1
    COREWEBVIEW2_PERMISSION_STATE_DENY = 2
End Enum

' --- COREWEBVIEW2_PROCESS_FAILED_KIND ---
Public Enum COREWEBVIEW2_PROCESS_FAILED_KIND
    COREWEBVIEW2_PROCESS_FAILED_KIND_BROWSER_PROCESS_EXITED = 0
    COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_EXITED = 1
    COREWEBVIEW2_PROCESS_FAILED_KIND_RENDER_PROCESS_UNRESPONSIVE = 2
End Enum

' --- COREWEBVIEW2_SCRIPT_DIALOG_KIND ---
Public Enum COREWEBVIEW2_SCRIPT_DIALOG_KIND
    COREWEBVIEW2_SCRIPT_DIALOG_KIND_ALERT = 0
    COREWEBVIEW2_SCRIPT_DIALOG_KIND_CONFIRM = 1
    COREWEBVIEW2_SCRIPT_DIALOG_KIND_PROMPT = 2
    COREWEBVIEW2_SCRIPT_DIALOG_KIND_BEFOREUNLOAD = 3
End Enum

' --- COREWEBVIEW2_WEB_ERROR_STATUS ---
Public Enum COREWEBVIEW2_WEB_ERROR_STATUS
    COREWEBVIEW2_WEB_ERROR_STATUS_UNKNOWN = 0
    COREWEBVIEW2_WEB_ERROR_STATUS_CERTIFICATE_COMMON_NAME_IS_INCORRECT = 1
    COREWEBVIEW2_WEB_ERROR_STATUS_CERTIFICATE_EXPIRED = 2
    COREWEBVIEW2_WEB_ERROR_STATUS_CLIENT_CERTIFICATE_CONTAINS_ERRORS = 3
    COREWEBVIEW2_WEB_ERROR_STATUS_CERTIFICATE_REVOKED = 4
    COREWEBVIEW2_WEB_ERROR_STATUS_CERTIFICATE_IS_INVALID = 5
    COREWEBVIEW2_WEB_ERROR_STATUS_SERVER_UNREACHABLE = 6
    COREWEBVIEW2_WEB_ERROR_STATUS_TIMEOUT = 7
    COREWEBVIEW2_WEB_ERROR_STATUS_ERROR_HTTP_INVALID_SERVER_RESPONSE = 8
    COREWEBVIEW2_WEB_ERROR_STATUS_CONNECTION_ABORTED = 9
    COREWEBVIEW2_WEB_ERROR_STATUS_CONNECTION_RESET = 10
    COREWEBVIEW2_WEB_ERROR_STATUS_DISCONNECTED = 11
    COREWEBVIEW2_WEB_ERROR_STATUS_CANNOT_CONNECT = 12
    COREWEBVIEW2_WEB_ERROR_STATUS_HOST_NAME_NOT_RESOLVED = 13
    COREWEBVIEW2_WEB_ERROR_STATUS_OPERATION_CANCELED = 14
    COREWEBVIEW2_WEB_ERROR_STATUS_REDIRECT_FAILED = 15
    COREWEBVIEW2_WEB_ERROR_STATUS_UNEXPECTED_ERROR = 16
End Enum

' --- COREWEBVIEW2_PHYSICAL_KEY_STATUS ---
' Structure available from the AcceleratorKeyPressed event args
Public Type COREWEBVIEW2_PHYSICAL_KEY_STATUS
    RepeatCount As Long        ' 0-3
    ScanCode As Long           ' 4-7
    IsExtendedKey As Long      ' 8-11   (BOOL)
    IsMenuKeyDown As Long      ' 12-15  (BOOL)
    WasKeyDown As Long         ' 16-19  (BOOL)
    IsKeyReleased As Long      ' 20-23  (BOOL)
End Type


' ==============================================
' Section 5: HRESULT constants
' ==============================================

Public Const S_OK As Long = 0
Public Const S_FALSE As Long = 1
Public Const E_FAIL As Long = &H80004005
Public Const E_POINTER As Long = &H80004003
Public Const E_NOINTERFACE As Long = &H80004002
Public Const E_INVALIDARG As Long = &H80070057
Public Const E_PENDING As Long = &H8000000A
Public Const E_ABORT As Long = &H80004004
Public Const E_ACCESSDENIED As Long = &H80070005
Public Const E_OUTOFMEMORY As Long = &H8007000E
Public Const E_UNEXPECTED As Long = &H8000FFFF
Public Const E_NOTIMPL As Long = &H80004001
Public Const CLASS_E_NOAGGREGATION As Long = &H80040110

' WebView2-specific HRESULTs
Public Const HRESULT_FROM_WIN32_ERROR_FILE_NOT_FOUND As Long = &H80070002
Public Const HRESULT_FROM_WIN32_ERROR_FILE_EXISTS As Long = &H80070050


' ==============================================
' Section 6: Other constants
' ==============================================

' VarType extension
Public Const vbLongPtr As Integer = 20  ' VT_I8 on x64

' STGM flags (for IStream / SHCreateStreamOnFileW)
Public Const STGM_READ As Long = &H0
Public Const STGM_WRITE As Long = &H1
Public Const STGM_READWRITE As Long = &H2
Public Const STGM_CREATE As Long = &H1000
Public Const STGM_SHARE_DENY_NONE As Long = &H40
Public Const STGM_SHARE_DENY_READ As Long = &H30
Public Const STGM_SHARE_DENY_WRITE As Long = &H20
Public Const STGM_SHARE_EXCLUSIVE As Long = &H10

' CryptStringToBinary flags
Public Const CRYPT_STRING_BASE64 As Long = 1
Public Const CRYPT_STRING_HEX As Long = 4

' VirtualAlloc / VirtualFree
Public Const MEM_COMMIT As Long = &H1000
Public Const MEM_RESERVE As Long = &H2000
Public Const MEM_RELEASE As Long = &H8000
Public Const PAGE_EXECUTE_READWRITE As Long = &H40
Public Const PAGE_READWRITE As Long = &H4

' GetDeviceCaps
Private Const LOGPIXELSX As Long = 88
Public Const LOGPIXELSY As Long = 90

' DispCallFunc
Public Const CC_STDCALL As Long = 4
Public Const CC_CDECL As Long = 1

