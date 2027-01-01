Attribute VB_Name = "Tools_WebView2_Helper"
Option Explicit

'=======================================================
' Module: Tools_WebView2_Helper
' Library: VBA-Utilities
' Purpose: Low-level COM/vtable helper functions for the WebView2 wrapper class
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.5
' Platforms: Windows (x64 only; Win32 COM calls)
'
' Description:
'   Helper functions from tarboh's WebView2-For-Excel-VBA, where the
'   module is named mWebView2Helper; vendored here as
'   Tools_WebView2_Helper. The WebView2 class drives the WebView2 COM
'   interfaces through raw vtable calls, and this module supplies them:
'     - dcf: call any vtable method through oleaut32 DispCallFunc
'     - Get/Let helpers for Bool, Long, LongPtr and String properties
'     - PtrToString, SafeRelease / SafeAddRef (IUnknown slots 2 / 1)
'     - SUCCEEDED / FAILED (Private) / HResultToString
'     - Base64Decode (crypt32, Private), a minimal JSON value reader, and
'       HexDump / DumpVTable for debugging
'   The WebView2 class calls dcf, GetBoolProperty and LetBoolProperty.
'
'   DLL functions declared Private here: oleaut32 DispCallFunc;
'   kernel32 RtlMoveMemory (also aliased as CopyMemory) and lstrlenW;
'   ole32 CoTaskMemFree; crypt32 CryptStringToBinaryW and
'   CryptBinaryToStringW (the latter only for the commented-out
'   Base64Encode).
'
'   64-bit VBA only: under 32-bit VBA the #Error directive stops
'   compilation with "This module requires 64-bit VBA (x64).".
'
' Usage:
'   hr = dcf(m_pEnv, 3, "CreateCoreWebView2Controller", hWnd, fakeObj)
'   b = GetBoolProperty(m_pSettings, 3)     ' get_IsScriptEnabled
'   LetBoolProperty m_pController, 4, True  ' put_IsVisible
'   s = GetStringProperty(pObj, idx)        ' LPWSTR property, freed for you
'   SafeRelease pObj                        ' Release and zero the pointer
'
' Dependencies:
'   - Tools_WebView2_Api: S_OK, S_FALSE, E_* HRESULT constants,
'     CC_STDCALL, CRYPT_STRING_BASE64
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
'   v1.5 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.4 - 26-10-20
'       * Base64Decode made Private: WebHelpers has a Public Base64Decode
'         too. Nothing outside this module called it.
'   v1.3 - 26-09-28
'       * FAILED made Private: a Public FAILED in Tools_MonitorInfo made the
'         name ambiguous. Nothing outside this module called it.
'   v1.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.1 - 26-09-25
'       * Author and License lines credit tarboh with the upstream
'         GitHub URL. No code changed.
'   v1.0 - 26-09-24
'       * Original code (tarboh, WebView2-For-Excel-VBA, mWebView2Helper),
'         vendored and documented; comments translated to English, ASCII.
'       * #Error message translated to English. No other code changed.
'   Full wording and older entries: ChangeLogs/Tools_WebView2_Helper.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
#Else
    #Error "This module requires 64-bit VBA (x64)."
#End If

' --- API declarations (local to this module) ---

Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, _
    ByVal cc As Long, ByVal vtReturn As Integer, _
    ByVal cActuals As Long, ByRef prgvt As Any, _
    ByRef prgpvarg As Any, ByRef pvargResult As Any) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    ByRef Dest As Any, ByRef Src As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" ( _
    ByVal Dest As LongPtr, ByVal Src As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)


' ==============================================
' Section 10: Byte array <-> Base64 conversion
' ==============================================

Private Declare PtrSafe Function CryptStringToBinaryW Lib "crypt32" ( _
    ByVal pszString As LongPtr, ByVal cchString As Long, ByVal dwFlags As Long, _
    ByVal pbBinary As LongPtr, ByRef pcbBinary As Long, _
    ByRef pdwSkip As Long, ByRef pdwFlags As Long) As Long
Private Declare PtrSafe Function CryptBinaryToStringW Lib "crypt32" ( _
    ByVal pbBinary As LongPtr, ByVal cbBinary As Long, ByVal dwFlags As Long, _
    ByVal pszString As LongPtr, ByRef pcchString As Long) As Long

' ==============================================
' Section 1: DispCallFunc generic wrapper
' ==============================================

'=======================================================
' Function: dcf
' Purpose: Call any method of a COM vtable through DispCallFunc
'
' Description:
'   Generic wrapper: reads the vtable from pInterface and calls
'   slot vtblIndex (stdcall, Long return) with the ParamArray
'   arguments. Upstream says up to 16 parameters; the code sets
'   no limit. Every argument arrives as a Variant and is mapped by
'   VarType: Long -> VT_I4, LongLong (a LongPtr on x64) -> VT_I8,
'   Double -> VT_R8, Integer and Boolean -> widened to Long,
'   String -> StrPtr passed as VT_I8, anything else -> VT_I8
'   (assumed to be a pointer). Failures are Debug.Print-ed when
'   funcName is not empty.
'
' Parameters:
'   pInterface - COM interface pointer (this). Required;
'     0 returns E_POINTER.
'   vtblIndex - zero-based vtable slot (0-2 are IUnknown). Required.
'   funcName - name used in Debug.Print failure messages; ""
'     keeps it silent. Required.
'   args - the method's arguments after 'this'. Optional.
'
' Returns:
'   Long - the COM method's HRESULT, or DispCallFunc's own
'     HRESULT if the call itself failed.
'
' Usage:
'   hr = dcf(pEnv, 4, "CreateWebResourceResponse", pContent, _
'           StatusCode, StrPtr(reason), StrPtr(headers), VarPtr(pResp))
'=======================================================
Public Function dcf( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal funcName As String, _
    ParamArray args() As Variant) As Long

    If pInterface = 0 Then
        Debug.Print "dcf: null interface - " & funcName
        dcf = E_POINTER
        Exit Function
    End If

    Dim pVTable As LongPtr
    CopyMemory pVTable, ByVal pInterface, LenB(pVTable)

    Dim oVft As LongPtr
    oVft = CLngPtr(vtblIndex) * LenB(pVTable)

    ' -- Argument unpacking --
    Dim argc As Long
    If UBound(args) >= LBound(args) Then
        argc = UBound(args) - LBound(args) + 1
    Else
        argc = 0
    End If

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
                Case vbLong
                    vt(i) = vbLong
                Case vbLongLong   ' on x64 a LongPtr is vbLongLong (=20)
                    vt(i) = vbLongLong
                Case vbDouble
                    vt(i) = vbDouble
                Case vbInteger
                    vals(i) = CLng(CInt(vals(i)))
                    vt(i) = vbLong
                Case vbBoolean
                    vals(i) = CLng(IIf(CBool(vals(i)), 1, 0))
                    vt(i) = vbLong
                Case vbString
                    vals(i) = StrPtr(CStr(vals(i)))
                    vt(i) = vbLongLong
                Case Else
                    vt(i) = vbLongLong
            End Select
            vp(i) = VarPtr(vals(i))
        Next i
    End If

    Dim res As Variant
    Dim hr As Long

    If argc > 0 Then
        hr = DispCallFunc(pInterface, oVft, CC_STDCALL, vbLong, _
            argc, vt(0), vp(0), res)
    Else
        hr = DispCallFunc(pInterface, oVft, CC_STDCALL, vbLong, _
            0, 0, 0, res)
    End If

    If hr <> 0 Then
        If Len(funcName) > 0 Then
            Debug.Print "dcf CALL FAILED: " & funcName & " hr=&H" & Hex(hr)
        End If
        dcf = hr
    Else
        Dim lres As Long: lres = CLng(res)
        If lres <> 0 Then
            If Len(funcName) > 0 Then
                Debug.Print "dcf METHOD FAILED: " & funcName & " result=&H" & Hex(lres)
            End If
        End If
        dcf = lres
    End If
End Function


' ==============================================
' Section 2: Bool property helpers
' ==============================================

'=======================================================
' Function: GetBoolProperty
' Purpose: Call a COM get_Xxx BOOL property and return it as a Boolean
'
' Description:
'   vtable layout: HRESULT get_Xxx([out, retval] BOOL *value).
'   Returns False when the interface is 0 or the call fails.
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the get_ method. Required.
'
' Returns:
'   Boolean - the property value.
'
' Usage:
'   IsScriptEnabled = GetBoolProperty(m_pSettings, 3)
'=======================================================
Public Function GetBoolProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long) As Boolean

    If pInterface = 0 Then Exit Function

    Dim Value As Long
    Dim hr As Long
    hr = dcf(pInterface, vtblIndex, "", VarPtr(Value))
    If hr = S_OK Then
        GetBoolProperty = (Value <> 0)
    End If
End Function

'=======================================================
' Sub: LetBoolProperty
' Purpose: Call a COM put_Xxx BOOL property
'
' Description:
'   vtable layout: HRESULT put_Xxx([in] BOOL value). The value
'   is passed as a Long 1/0.
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the put_ method. Required.
'   Value - value to set. Required.
'
' Usage:
'   LetBoolProperty m_pController, 4, Value   ' put_IsVisible
'=======================================================
Public Sub LetBoolProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal Value As Boolean)

    If pInterface = 0 Then Exit Sub

    Dim boolVal As Long
    boolVal = IIf(Value, 1, 0)
    dcf pInterface, vtblIndex, "", boolVal
End Sub


' ==============================================
' Section 3: Long property helpers
' ==============================================

'=======================================================
' Function: GetLongProperty
' Purpose: Call a COM get_Xxx Long property and return its value
'
' Description:
'   Returns 0 when the interface is 0 or the call fails.
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the get_ method. Required.
'
' Returns:
'   Long - the property value.
'
' Usage:
'   n = GetLongProperty(pObj, idx)   ' idx = vtable slot of get_Xxx
'=======================================================
Public Function GetLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long) As Long

    If pInterface = 0 Then Exit Function

    Dim Value As Long
    Dim hr As Long
    hr = dcf(pInterface, vtblIndex, "", VarPtr(Value))
    If hr = S_OK Then GetLongProperty = Value
End Function

'=======================================================
' Sub: LetLongProperty
' Purpose: Call a COM put_Xxx Long property
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the put_ method. Required.
'   Value - value to set. Required.
'
' Usage:
'   LetLongProperty pObj, idx, 100   ' idx = vtable slot of put_Xxx
'=======================================================
Public Sub LetLongProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal Value As Long)

    If pInterface = 0 Then Exit Sub
    dcf pInterface, vtblIndex, "", Value
End Sub


' ==============================================
' Section 4: LongPtr (pointer) property helpers
' ==============================================

'=======================================================
' Function: GetPtrProperty
' Purpose: Call a COM get_Xxx pointer property and return the LongPtr
'
' Description:
'   The returned pointer is already AddRef-ed; the caller is
'   responsible for releasing it (SafeRelease).
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the get_ method. Required.
'
' Returns:
'   LongPtr - the interface pointer, or 0 on failure.
'
' Usage:
'   p = GetPtrProperty(pObj, idx): ...: SafeRelease p
'=======================================================
Public Function GetPtrProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long) As LongPtr

    If pInterface = 0 Then Exit Function

    Dim Value As LongPtr
    Dim hr As Long
    hr = dcf(pInterface, vtblIndex, "", VarPtr(Value))
    If hr = S_OK Then GetPtrProperty = Value
End Function


' ==============================================
' Section 5: String property helpers
' ==============================================

'=======================================================
' Function: GetStringProperty
' Purpose: Call a COM get_Xxx string property and return it as a String
'
' Description:
'   vtable layout: HRESULT get_Xxx([out, retval] LPWSTR *value).
'   The LPWSTR received is freed with CoTaskMemFree.
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the get_ method. Required.
'   funcName - name for dcf's failure message. Default: "".
'
' Returns:
'   String - the property value, or "" on failure.
'
' Usage:
'   s = GetStringProperty(pObj, idx, "get_Xxx")
'=======================================================
Public Function GetStringProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    Optional ByVal funcName As String = "") As String

    If pInterface = 0 Then Exit Function

    Dim pStr As LongPtr
    Dim hr As Long
    hr = dcf(pInterface, vtblIndex, funcName, VarPtr(pStr))
    If hr = S_OK And pStr <> 0 Then
        GetStringProperty = PtrToString(pStr)
        CoTaskMemFree pStr
    End If
End Function

'=======================================================
' Sub: LetStringProperty
' Purpose: Call a COM put_Xxx string property
'
' Description:
'   vtable layout: HRESULT put_Xxx([in] LPCWSTR value). The
'   string is passed by StrPtr.
'
' Parameters:
'   pInterface - COM interface pointer; 0 is ignored. Required.
'   vtblIndex - vtable index of the put_ method. Required.
'   Value - string to set. Required.
'   funcName - name for dcf's failure message. Default: "".
'
' Usage:
'   LetStringProperty pObj, idx, "text", "put_Xxx"
'=======================================================
Public Sub LetStringProperty( _
    ByVal pInterface As LongPtr, _
    ByVal vtblIndex As Long, _
    ByVal Value As String, _
    Optional ByVal funcName As String = "")

    If pInterface = 0 Then Exit Sub
    dcf pInterface, vtblIndex, funcName, StrPtr(Value)
End Sub


' ==============================================
' Section 6: Pointer <-> string conversion
' ==============================================

'=======================================================
' Function: PtrToString
' Purpose: Convert an LPWSTR (null-terminated Unicode string) to a VBA String
'
' Description:
'   Copies the characters; it does not free the source buffer.
'
' Parameters:
'   p - pointer to the null-terminated UTF-16 string; 0 returns "". Required.
'
' Returns:
'   String - the copied text.
'
' Usage:
'   s = PtrToString(pStr): CoTaskMemFree pStr
'=======================================================
Public Function PtrToString(ByVal p As LongPtr) As String
    If p = 0 Then Exit Function
    Dim cch As Long: cch = lstrlenW(p)
    If cch = 0 Then Exit Function
    PtrToString = String$(cch, vbNullChar)
    RtlMoveMemory StrPtr(PtrToString), p, CLngPtr(cch * 2)
End Function


' ==============================================
' Section 7: COM Release helpers
' ==============================================

'=======================================================
' Sub: SafeRelease
' Purpose: Release a COM interface pointer safely and zero it
'
' Description:
'   Calls IUnknown::Release (vtable slot 2) when the pointer is
'   not 0; afterwards the ByRef pointer is reset to 0.
'
' Parameters:
'   pInterface - interface pointer, ByRef; set to 0. Required.
'
' Usage:
'   SafeRelease pObj   ' pObj is 0 afterwards
'=======================================================
Public Sub SafeRelease(ByRef pInterface As LongPtr)
    If pInterface = 0 Then Exit Sub
    dcf pInterface, 2, ""
    pInterface = 0
End Sub

'=======================================================
' Sub: SafeAddRef
' Purpose: AddRef a COM interface pointer safely
'
' Description:
'   Calls IUnknown::AddRef (vtable slot 1) when the pointer is not 0.
'
' Parameters:
'   pInterface - interface pointer; 0 is ignored. Required.
'
' Usage:
'   SafeAddRef pObj
'=======================================================
Public Sub SafeAddRef(ByVal pInterface As LongPtr)
    If pInterface = 0 Then Exit Sub
    dcf pInterface, 1, ""
End Sub


' ==============================================
' Section 8: HRESULT utilities
' ==============================================

'=======================================================
' Function: SUCCEEDED
' Purpose: Tell whether an HRESULT indicates success
'
' Parameters:
'   hr - the HRESULT. Required.
'
' Returns:
'   Boolean - True when hr >= 0.
'
' Usage:
'   If SUCCEEDED(hr) Then ...
'=======================================================
Public Function SUCCEEDED(ByVal hr As Long) As Boolean
    SUCCEEDED = (hr >= 0)
End Function

'=======================================================
' Function: FAILED
' Purpose: Tell whether an HRESULT indicates failure
'
' Parameters:
'   hr - the HRESULT. Required.
'
' Returns:
'   Boolean - True when hr < 0.
'
' Usage:
'   If FAILED(hr) Then Exit Sub
'=======================================================
Private Function FAILED(ByVal hr As Long) As Boolean
    FAILED = (hr < 0)
End Function

'=======================================================
' Function: HResultToString
' Purpose: Convert an HRESULT to a human-readable string
'
' Parameters:
'   hr - the HRESULT. Required.
'
' Returns:
'   String - the constant name ("S_OK", "E_FAIL", ...) or
'     "&H" & Hex(hr) for codes it does not know.
'
' Usage:
'   Debug.Print HResultToString(hr)
'=======================================================
Public Function HResultToString(ByVal hr As Long) As String
    Select Case hr
        Case S_OK:              HResultToString = "S_OK"
        Case S_FALSE:           HResultToString = "S_FALSE"
        Case E_FAIL:            HResultToString = "E_FAIL"
        Case E_POINTER:         HResultToString = "E_POINTER"
        Case E_NOINTERFACE:     HResultToString = "E_NOINTERFACE"
        Case E_INVALIDARG:      HResultToString = "E_INVALIDARG"
        Case E_PENDING:         HResultToString = "E_PENDING"
        Case E_ABORT:           HResultToString = "E_ABORT"
        Case E_ACCESSDENIED:    HResultToString = "E_ACCESSDENIED"
        Case E_OUTOFMEMORY:     HResultToString = "E_OUTOFMEMORY"
        Case E_UNEXPECTED:      HResultToString = "E_UNEXPECTED"
        Case E_NOTIMPL:         HResultToString = "E_NOTIMPL"
        Case Else:              HResultToString = "&H" & Hex(hr)
    End Select
End Function


' ==============================================
' Section 9: Variant array utilities
' ==============================================

''' <summary>
''' Returns whether a Variant array has been allocated.
''' Safe to use even when a ParamArray is empty.
''' </summary>
'Public Function IsArrayAllocated(ByRef arr As Variant) As Boolean
'    On Error GoTo NotAllocated
'    Dim lb As Long: lb = LBound(arr)
'    Dim ub As Long: ub = UBound(arr)
'    IsArrayAllocated = (ub >= lb)
'    Exit Function
'NotAllocated:
'    IsArrayAllocated = False
'End Function



'=======================================================
' Function: Base64Decode
' Purpose: Decode a Base64 string into a byte array
'
' Description:
'   Two calls to crypt32 CryptStringToBinaryW: the first gets
'   the size, the second decodes.
'
' Parameters:
'   base64 - the Base64 text. Required.
'
' Returns:
'   Byte() - the decoded bytes; an unallocated array if the
'     size call fails.
'
' Usage:
'   b = Base64Decode("SGVsbG8=")
'=======================================================
Private Function Base64Decode(ByVal base64 As String) As Byte()
    Dim cbBinary As Long
    Dim dwSkip As Long, dwFlags As Long

    ' 1st call: get the required size
    If CryptStringToBinaryW(StrPtr(base64), Len(base64), _
        CRYPT_STRING_BASE64, 0, cbBinary, dwSkip, dwFlags) = 0 Then
        Exit Function
    End If

    Dim buf() As Byte
    ReDim buf(0 To cbBinary - 1)

    ' 2nd call: decode
    CryptStringToBinaryW StrPtr(base64), Len(base64), _
        CRYPT_STRING_BASE64, VarPtr(buf(0)), cbBinary, dwSkip, dwFlags

    Base64Decode = buf
End Function

'''' <summary>Encodes a byte array into a Base64 string</summary>
'Public Function Base64Encode(ByRef data() As Byte) As String
'    Dim cbData As Long: cbData = UBound(data) - LBound(data) + 1
'    Dim cchString As Long
'
'    ' 1st call: get the required size
'    If CryptBinaryToStringW(VarPtr(data(LBound(data))), cbData, _
'        CRYPT_STRING_BASE64, 0, cchString) = 0 Then
'        Exit Function
'    End If
'
'    Base64Encode = String$(cchString, vbNullChar)
'
'    ' 2nd call: encode
'    CryptBinaryToStringW VarPtr(data(LBound(data))), cbData, _
'        CRYPT_STRING_BASE64, StrPtr(Base64Encode), cchString
'
'    ' Strip the trailing CRLF
'    Base64Encode = Replace(Base64Encode, vbCrLf, "")
'    Base64Encode = Replace(Base64Encode, vbNullChar, "")
'End Function


' ==============================================
' Section 11: Minimal JSON parser
' ==============================================

'=======================================================
' Function: JsonGetString
' Purpose: Extract the value of a key from a JSON string (simplified)
'
' Description:
'   Finds the first "key": (case-insensitive) and returns a
'   string value up to the next quote, or a number / true /
'   false / null up to the next , } ] or space. Nested JSON and
'   escape sequences are not supported.
'
' Parameters:
'   JSON - the JSON text. Required.
'   Key - the key name, without quotes. Required.
'
' Returns:
'   String - the raw value, or "" when the key is not found.
'
' Usage:
'   s = JsonGetString("{""name"":""hello""}", "name")  ' -> "hello"
'=======================================================
Public Function JsonGetString(ByVal JSON As String, ByVal Key As String) As String
    Dim searchKey As String
    searchKey = """" & Key & """:"

    Dim pos As Long: pos = InStr(1, JSON, searchKey, vbTextCompare)
    If pos = 0 Then Exit Function
    pos = pos + Len(searchKey)

    ' Skip spaces
    Do While pos <= Len(JSON) And Mid$(JSON, pos, 1) = " "
        pos = pos + 1
    Loop
    If pos > Len(JSON) Then Exit Function

    Dim ch As String: ch = Mid$(JSON, pos, 1)

    If ch = """" Then
        ' String value
        pos = pos + 1
        Dim endPos As Long: endPos = InStr(pos, JSON, """")
        If endPos = 0 Then Exit Function
        JsonGetString = Mid$(JSON, pos, endPos - pos)
    Else
        ' Number, true, false or null
        Dim endPos2 As Long
        endPos2 = pos
        Do While endPos2 <= Len(JSON)
            ch = Mid$(JSON, endPos2, 1)
            If ch = "," Or ch = "}" Or ch = "]" Or ch = " " Then Exit Do
            endPos2 = endPos2 + 1
        Loop
        JsonGetString = Mid$(JSON, pos, endPos2 - pos)
    End If
End Function

'=======================================================
' Function: JsonGetLong
' Purpose: Extract a Long value of a key from a JSON string (simplified)
'
' Parameters:
'   JSON - the JSON text. Required.
'   Key - the key name, without quotes. Required.
'
' Returns:
'   Long - the value, or 0 when missing or not numeric.
'
' Usage:
'   id = JsonGetLong(msg, "id")
'=======================================================
Public Function JsonGetLong(ByVal JSON As String, ByVal Key As String) As Long
    Dim s As String: s = JsonGetString(JSON, Key)
    If Len(s) > 0 And IsNumeric(s) Then JsonGetLong = CLng(s)
End Function

'=======================================================
' Function: JsonGetBool
' Purpose: Extract a Boolean value of a key from a JSON string (simplified)
'
' Parameters:
'   JSON - the JSON text. Required.
'   Key - the key name, without quotes. Required.
'
' Returns:
'   Boolean - True when the value is true or 1.
'
' Usage:
'   If JsonGetBool(msg, "ok") Then ...
'=======================================================
Public Function JsonGetBool(ByVal JSON As String, ByVal Key As String) As Boolean
    Dim s As String: s = LCase$(JsonGetString(JSON, Key))
    JsonGetBool = (s = "true" Or s = "1")
End Function


' ==============================================
' Section 12: Debugging aids
' ==============================================

'=======================================================
' Function: HexDump
' Purpose: Dump the bytes at an address as a hex string (debugging)
'
' Description:
'   16 bytes per line, separated by CRLF.
'
' Parameters:
'   p - address to read; 0 returns "(null)". Required.
'   byteCount - number of bytes to dump. Required.
'
' Returns:
'   String - the hex dump.
'
' Usage:
'   Debug.Print HexDump(VarPtr(g), 16)
'=======================================================
Public Function HexDump(ByVal p As LongPtr, ByVal byteCount As Long) As String
    If p = 0 Then HexDump = "(null)": Exit Function

    Dim buf() As Byte
    ReDim buf(0 To byteCount - 1)
    RtlMoveMemory VarPtr(buf(0)), p, CLngPtr(byteCount)

    Dim sb As String
    Dim i As Long
    For i = 0 To byteCount - 1
        If i > 0 And i Mod 16 = 0 Then sb = sb & vbCrLf
        sb = sb & Right$("0" & Hex(buf(i)), 2) & " "
    Next i
    HexDump = sb
End Function

'=======================================================
' Sub: DumpVTable
' Purpose: Print the first numEntries vtable addresses of a COM interface
'
' Description:
'   Writes the interface, vtable and entry addresses to the
'   Immediate window (debugging).
'
' Parameters:
'   pInterface - COM interface pointer. Required.
'   numEntries - number of vtable slots to print. Default: 10.
'   label - heading printed first when not empty. Default: "".
'
' Usage:
'   DumpVTable m_pController, 20, "Controller"
'=======================================================
Public Sub DumpVTable(ByVal pInterface As LongPtr, _
    Optional ByVal numEntries As Long = 10, _
    Optional ByVal label As String = "")

    If pInterface = 0 Then
        Debug.Print "DumpVTable: null"
        Exit Sub
    End If

    Dim pVTable As LongPtr
    CopyMemory pVTable, ByVal pInterface, LenB(pVTable)

    If Len(label) > 0 Then Debug.Print "=== VTable: " & label & " ==="
    Debug.Print "  Interface: &H" & Hex(pInterface)
    Debug.Print "  VTable:    &H" & Hex(pVTable)

    Dim i As Long
    For i = 0 To numEntries - 1
        Dim pEntry As LongPtr
        CopyMemory pEntry, ByVal (pVTable + i * LenB(pVTable)), LenB(pEntry)
        Debug.Print "  [" & Format(i, "00") & "] &H" & Hex(pEntry)
    Next i
End Sub


