Attribute VB_Name = "Tools_Encryption"
Option Explicit
'=======================================================
' Module: Tools_Encryption
' Library: VBA-Utilities
' Purpose: Local cryptography for the add-in's stored secrets
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.5
' Platforms: Windows (crypt32 DPAPI, bcrypt CNG and kernel32 API;
'            MSXML2.DOMDocument late-bound for Base64)
'
' Description:
'   Wraps the Windows crypto the add-in needs, so that no secret is
'   written to the registry in the clear and nothing in the project has
'   to hand-roll an algorithm.
'
'   DPAPI (crypt32) protects stored credentials under the logged-on
'   user's own account, so a registry hive copied to another machine is
'   worthless. CNG (bcrypt) supplies SHA-256 and cryptographically
'   secure random bytes for the Dashboard sign-in exchange.
'
' Usage:
'   Dim Blob() As Byte
'   Blob = DPAPI_Encrypt("secret")       ' protect for this user only
'   Debug.Print DPAPI_Decrypt(Blob)   ' and back again
'
'   Dim Stored As String              ' round trip through text, as stored
'   Stored = BytesToBase64(DPAPI_Encrypt("SensitiveData_999"))
'   Blob = Base64ToBytes(Stored)
'   Debug.Print DPAPI_Decrypt(Blob) = "SensitiveData_999"   ' True
'
'   Dim Verifier As String            ' one PKCE pair
'   Verifier = BytesToBase64Url(CryptoRandomBytes(32))
'   Debug.Print BytesToBase64Url(Sha256OfAscii(Verifier))
'
' Error Numbers (Err.Raise, Source "DPAPI" or "CNG"):
'   vbObjectError + 101 - DPAPI_Encrypt: encryption failed (API error)
'   vbObjectError + 102 - DPAPI_Encrypt: "Nothing to encrypt"
'   vbObjectError + 103 - DPAPI_Decrypt: "Nothing to decrypt"
'   vbObjectError + 104 - DPAPI_Decrypt: "Decryption Failed" (API error)
'   vbObjectError + 3 .. + 10 - the CNG functions (CryptoRandomBytes,
'   Sha256Bytes, Sha256OfAscii), Source "CNG". The two ranges do not
'   overlap, so the number alone says which error it is.
'
' Dependencies:
'   - Reference: none - Win32 API only (crypt32.dll DPAPI, bcrypt.dll CNG,
'     kernel32.dll LocalFree / RtlMoveMemory); MSXML2.DOMDocument is
'     late-bound (CreateObject) for Base64
'   - Host: Any
'
' Change Log:
'   v1.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.4 - 26-10-10
'       * DPAPI_Encrypt / DPAPI_Decrypt handle a byte array not based at 0
'         (they read from LBound, not element 0).
'       * BytesToBase64 removes vbCr as well as vbLf.
'       * DPAPI error numbers changed (messages unchanged): encryption
'         failed vbObjectError + 101 (was + 1), "Nothing to encrypt"
'         + 102 (was + 2), "Nothing to decrypt" + 103 and "Decryption
'         Failed" + 104 (both were + 2). Callers testing them must change.
'   v1.3 - 26-10-08
'       * Docs: house banner (Library, Platforms, Dependencies) and a
'         comment block for every procedure.
'       * Declares switch on #If VBA7, not #If Win64 (32-bit Office 2010+
'         failed to compile); DATA_BLOB declared per branch.
'       * DPAPI_Encrypt raises "Nothing to encrypt" for an empty string,
'         DPAPI_Decrypt "Nothing to decrypt" for an empty array, instead
'         of subscript out of range.
'       * DPAPI_FullTest removed; a stray comment removed.
'   v1.2 - Sep 2026
'       * CNG constants and Declares moved into the declarations section;
'         v1.1 left them below procedures, a compile error. No code
'         changed.
'   v1.1 - Sep 2026
'       * Added SHA-256, secure random bytes and Base64URL encoding (for
'         PKCE sign-in), through CNG (bcrypt.dll); needs Windows 8+.
'       * Added this header
'   v1.0 - Original version (Nov 2025)
'       * DPAPI encrypt / decrypt and Base64 conversion helpers
'   Full wording and older entries: ChangeLogs/Tools_Encryption.txt (VBA-Utilities repo)
'=======================================================


#If VBA7 Then
Private Type DATA_BLOB
    cbData As Long
    pbData As LongPtr
End Type
#Else
Private Type DATA_BLOB
    cbData As Long
    pbData As Long
End Type
#End If
#If VBA7 Then
    ' Function for encryption
    Private Declare PtrSafe Function CryptProtectData Lib "crypt32.dll" ( _
        ByRef pDataIn As DATA_BLOB, _
        ByVal szDataDescr As LongPtr, _
        ByRef pOptionalEntropy As DATA_BLOB, _
        ByVal pvReserved As LongPtr, _
        ByVal pPromptStruct As LongPtr, _
        ByVal dwFlags As Long, _
        ByRef pDataOut As DATA_BLOB) As Long
    
    ' Function for decryption
    Private Declare PtrSafe Function CryptUnprotectData Lib "crypt32.dll" ( _
        ByRef pDataIn As DATA_BLOB, _
        ByVal ppszDataDescr As LongPtr, _
        ByRef pOptionalEntropy As DATA_BLOB, _
        ByVal pvReserved As LongPtr, _
        ByVal pPromptStruct As LongPtr, _
        ByVal dwFlags As Long, _
        ByRef pDataOut As DATA_BLOB) As Long
    
    ' Helper functions for memory management
    Private Declare PtrSafe Function LocalFree Lib "kernel32.dll" (ByVal hMem As LongPtr) As LongPtr
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
#Else
    ' Function for encryption
    Private Declare Function CryptProtectData Lib "crypt32.dll" ( _
        ByRef pDataIn As DATA_BLOB, _
        ByVal szDataDescr As Long, _
        ByRef pOptionalEntropy As DATA_BLOB, _
        ByVal pvReserved As Long, _
        ByVal pPromptStruct As Long, _
        ByVal dwFlags As Long, _
        ByRef pDataOut As DATA_BLOB) As Long
    
    ' Function for decryption
    Private Declare Function CryptUnprotectData Lib "crypt32.dll" ( _
        ByRef pDataIn As DATA_BLOB, _
        ByVal ppszDataDescr As Long, _
        ByRef pOptionalEntropy As DATA_BLOB, _
        ByVal pvReserved As Long, _
        ByVal pPromptStruct As Long, _
        ByVal dwFlags As Long, _
        ByRef pDataOut As DATA_BLOB) As Long
    
    ' Helper functions for memory management
    Private Declare Function LocalFree Lib "kernel32.dll" (ByVal hMem As Long) As Long
    Private Declare Sub CopyMemory Lib "kernel32.dll" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
#End If
'=======================================================
' CNG (bcrypt.dll) - SHA-256 and secure random bytes
'
' pszAlgId is an LPCWSTR, so it is declared as a pointer and called with
' StrPtr() - a VBA string is already the UTF-16 the API wants.
'
' BCryptCreateHash is passed a null hash object and a zero length, which
' asks CNG to allocate and free the object itself. That form needs
' Windows 8 or later.
'=======================================================
#If VBA7 Then
    Private Declare PtrSafe Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" ( _
        ByRef phAlgorithm As LongPtr, _
        ByVal pszAlgId As LongPtr, _
        ByVal pszImplementation As LongPtr, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As LongPtr, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function BCryptCreateHash Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As LongPtr, _
        ByRef phHash As LongPtr, _
        ByVal pbHashObject As LongPtr, _
        ByVal cbHashObject As Long, _
        ByVal pbSecret As LongPtr, _
        ByVal cbSecret As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function BCryptHashData Lib "bcrypt.dll" ( _
        ByVal hHash As LongPtr, _
        ByRef pbInput As Byte, _
        ByVal cbInput As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function BCryptFinishHash Lib "bcrypt.dll" ( _
        ByVal hHash As LongPtr, _
        ByRef pbOutput As Byte, _
        ByVal cbOutput As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare PtrSafe Function BCryptDestroyHash Lib "bcrypt.dll" ( _
        ByVal hHash As LongPtr) As Long

    Private Declare PtrSafe Function BCryptGenRandom Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As LongPtr, _
        ByRef pbBuffer As Byte, _
        ByVal cbBuffer As Long, _
        ByVal dwFlags As Long) As Long
#Else
    Private Declare Function BCryptOpenAlgorithmProvider Lib "bcrypt.dll" ( _
        ByRef phAlgorithm As Long, _
        ByVal pszAlgId As Long, _
        ByVal pszImplementation As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function BCryptCloseAlgorithmProvider Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function BCryptCreateHash Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As Long, _
        ByRef phHash As Long, _
        ByVal pbHashObject As Long, _
        ByVal cbHashObject As Long, _
        ByVal pbSecret As Long, _
        ByVal cbSecret As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function BCryptHashData Lib "bcrypt.dll" ( _
        ByVal hHash As Long, _
        ByRef pbInput As Byte, _
        ByVal cbInput As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function BCryptFinishHash Lib "bcrypt.dll" ( _
        ByVal hHash As Long, _
        ByRef pbOutput As Byte, _
        ByVal cbOutput As Long, _
        ByVal dwFlags As Long) As Long

    Private Declare Function BCryptDestroyHash Lib "bcrypt.dll" ( _
        ByVal hHash As Long) As Long

    Private Declare Function BCryptGenRandom Lib "bcrypt.dll" ( _
        ByVal hAlgorithm As Long, _
        ByRef pbBuffer As Byte, _
        ByVal cbBuffer As Long, _
        ByVal dwFlags As Long) As Long
#End If
Private Const CRYPTPROTECT_UI_FORBIDDEN As Long = &H1
Private Const BCRYPT_SHA256_ALG As String = "SHA256"
Private Const BCRYPT_USE_SYSTEM_PREFERRED_RNG As Long = &H2
Private Const SHA256_LEN As Long = 32



'=======================================================
' Function: DPAPI_Encrypt
' Purpose: Encrypt a string for the logged-on Windows user (DPAPI)
'
' Description:
'   Passes the string's UTF-16 bytes to CryptProtectData with no entropy
'   and UI forbidden. Only the same Windows user (on the same machine,
'   for a local account) can decrypt the result. Raises
'   vbObjectError + 102 ("Nothing to encrypt") for an empty string and
'   vbObjectError + 101 when the API fails.
'
' Parameters:
'   PlainText - the text to protect; must not be empty. Required.
'
' Returns: the encrypted bytes
'
' Usage:
'   Dim Blob() As Byte
'   Blob = DPAPI_Encrypt("secret")
'=======================================================
Public Function DPAPI_Encrypt(ByVal PlainText As String) As Byte()
    Dim BinIn() As Byte
    Dim Cin As DATA_BLOB
    Dim Cout As DATA_BLOB
    Dim Res() As Byte
    Dim Entropy As DATA_BLOB ' Empty in this basic example
    
    If LenB(PlainText) = 0 Then Err.Raise vbObjectError + 102, "DPAPI", "Nothing to encrypt"
    
    ' 1. Convert String to UTF-16 Byte Array
    BinIn = PlainText
    
    ' 2. Setup Input DATA_BLOB
    Cin.cbData = UBound(BinIn) - LBound(BinIn) + 1
    Cin.pbData = VarPtr(BinIn(LBound(BinIn)))
    
    ' 3. Call CryptProtectData
    ' We use UI_FORBIDDEN so no Windows dialogs pop up
    If CryptProtectData(Cin, 0, Entropy, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, Cout) <> 0 Then
        ' 4. Initialize result array and copy memory from the pointer returned by Windows
        ReDim Res(0 To Cout.cbData - 1)
        CopyMemory Res(0), ByVal Cout.pbData, Cout.cbData
        
        ' 5. IMPORTANT: Free the memory allocated by Windows
        LocalFree Cout.pbData
        
        DPAPI_Encrypt = Res
    Else
        Err.Raise vbObjectError + 101, "DPAPI", "Encryption Failed. Error Code: " & Err.LastDllError
    End If
End Function

'=======================================================
' Function: DPAPI_Decrypt
' Purpose: Decrypt bytes made by DPAPI_Encrypt back into the string
'
' Description:
'   Passes the bytes to CryptUnprotectData under the logged-on user's
'   credentials and converts the result back to a VBA string. Raises
'   vbObjectError + 103 ("Nothing to decrypt") for an empty or
'   unallocated array, and vbObjectError + 104 ("Decryption Failed") when
'   the API fails (wrong user, damaged data).
'
' Parameters:
'   EncryptedBytes - bytes returned by DPAPI_Encrypt; must not be empty.
'                    Required.
'
' Returns: the original string
'
' Usage:
'   Debug.Print DPAPI_Decrypt(Blob)
'=======================================================
Public Function DPAPI_Decrypt(ByRef EncryptedBytes() As Byte) As String
    Dim Cin As DATA_BLOB
    Dim Cout As DATA_BLOB
    Dim Entropy As DATA_BLOB
    Dim Res() As Byte
    
    Dim ByteCount As Long
    
    ' An unallocated array raises on UBound and leaves ByteCount at 0
    On Error Resume Next
    ByteCount = UBound(EncryptedBytes) - LBound(EncryptedBytes) + 1
    On Error GoTo 0
    If ByteCount < 1 Then Err.Raise vbObjectError + 103, "DPAPI", "Nothing to decrypt"
    
    ' 1. Setup Input DATA_BLOB from the encrypted byte array
    Cin.cbData = ByteCount
    Cin.pbData = VarPtr(EncryptedBytes(LBound(EncryptedBytes)))
    
    ' 2. Call CryptUnprotectData
    ' Windows uses the logged-on user's credentials to decrypt
    If CryptUnprotectData(Cin, 0, Entropy, 0, 0, CRYPTPROTECT_UI_FORBIDDEN, Cout) <> 0 Then
        
        ' 3. Prepare a buffer and copy the decrypted bytes
        ReDim Res(0 To Cout.cbData - 1)
        CopyMemory Res(0), ByVal Cout.pbData, Cout.cbData
        
        ' 4. Free the memory allocated by Windows
        LocalFree Cout.pbData
        
        ' 5. Convert the byte array back into a VBA String
        DPAPI_Decrypt = Res
    Else
        Err.Raise vbObjectError + 104, "DPAPI", "Decryption Failed. (Error Code: " & Err.LastDllError & ")"
    End If
End Function

'=======================================================
' Function: BytesToBase64
' Purpose: Convert a byte array to a Base64 string
'
' Description:
'   Uses a late-bound MSXML2.DOMDocument element of type bin.base64 and
'   removes the line breaks MSXML inserts (vbCr and vbLf).
'
' Parameters:
'   ArrBytes - the bytes to encode. Required.
'
' Returns: the Base64 string
'
' Usage:
'   Stored = BytesToBase64(DPAPI_Encrypt("secret"))
'=======================================================
Public Function BytesToBase64(ByRef ArrBytes() As Byte) As String
    Dim XmlDoc As Object, XmlNode As Object
    Set XmlDoc = CreateObject("MSXML2.DOMDocument")
    Set XmlNode = XmlDoc.createElement("b64")
    XmlNode.DataType = "bin.base64"
    XmlNode.nodeTypedValue = ArrBytes
    BytesToBase64 = Replace(Replace(XmlNode.Text, vbCr, ""), vbLf, "") ' Remove line breaks
End Function

'=======================================================
' Function: Base64ToBytes
' Purpose: Convert a Base64 string back to a byte array
'
' Description:
'   Uses a late-bound MSXML2.DOMDocument element of type bin.base64.
'
' Parameters:
'   Base64Str - the Base64 text. Required.
'
' Returns: the decoded bytes
'
' Usage:
'   Dim Blob() As Byte
'   Blob = Base64ToBytes(Stored)
'=======================================================
Public Function Base64ToBytes(ByVal Base64Str As String) As Byte()
    Dim XmlDoc As Object, XmlNode As Object
    Set XmlDoc = CreateObject("MSXML2.DOMDocument")
    Set XmlNode = XmlDoc.createElement("b64")
    XmlNode.DataType = "bin.base64"
    XmlNode.Text = Base64Str
    Base64ToBytes = XmlNode.nodeTypedValue
End Function

'=======================================================
' Function: CryptoRandomBytes
' Purpose: Unpredictable bytes from the operating system's RNG
'
' Description:
'   Rnd is seeded from the clock and is trivially predictable, so it must
'   never produce anything that stands in for a secret. This asks the
'   system-preferred RNG instead, which is what a PKCE verifier and a
'   sign-in nonce are drawn from.
'
' Parameters:
'   Count - how many bytes to return. Required; no default, ask for what
'           is needed.
'
' Returns: a Byte array of Count bytes
'
' Usage:
'   Dim B() As Byte
'   B = CryptoRandomBytes(32)
'=======================================================
Public Function CryptoRandomBytes(ByVal Count As Long) As Byte()
    Dim Buffer() As Byte
    Dim Status As Long

    If Count < 1 Then
        Err.Raise vbObjectError + 3, "CNG", "CryptoRandomBytes needs a positive count."
    End If

    ReDim Buffer(0 To Count - 1)
    Status = BCryptGenRandom(0, Buffer(0), Count, _
                             BCRYPT_USE_SYSTEM_PREFERRED_RNG)
    If Status <> 0 Then
        Err.Raise vbObjectError + 4, "CNG", _
            "BCryptGenRandom failed (0x" & Hex$(Status) & ")."
    End If

    CryptoRandomBytes = Buffer
End Function

'=======================================================
' Function: Sha256Bytes
' Purpose: SHA-256 digest of a byte array
'
' Parameters:
'   Data - the bytes to hash. Must hold at least one byte. Required.
'
' Returns: the 32-byte digest
'
' Usage:
'   Dim Digest() As Byte
'   Digest = Sha256Bytes(SomeBytes)
'=======================================================
Public Function Sha256Bytes(ByRef Data() As Byte) As Byte()
    #If Win64 Then
        Dim HAlg As LongPtr, hHash As LongPtr
    #Else
        Dim HAlg As Long, hHash As Long
    #End If
    Dim Digest(0 To SHA256_LEN - 1) As Byte
    Dim Status As Long

    Status = BCryptOpenAlgorithmProvider(HAlg, StrPtr(BCRYPT_SHA256_ALG), 0, 0)
    If Status <> 0 Then
        Err.Raise vbObjectError + 5, "CNG", _
            "BCryptOpenAlgorithmProvider failed (0x" & Hex$(Status) & ")."
    End If

    On Error GoTo CleanUp

    ' Null object with zero length: CNG allocates and frees it itself.
    Status = BCryptCreateHash(HAlg, hHash, 0, 0, 0, 0, 0)
    If Status <> 0 Then
        Err.Raise vbObjectError + 6, "CNG", _
            "BCryptCreateHash failed (0x" & Hex$(Status) & ")."
    End If

    Status = BCryptHashData(hHash, Data(LBound(Data)), _
                            UBound(Data) - LBound(Data) + 1, 0)
    If Status <> 0 Then
        Err.Raise vbObjectError + 7, "CNG", _
            "BCryptHashData failed (0x" & Hex$(Status) & ")."
    End If

    Status = BCryptFinishHash(hHash, Digest(0), SHA256_LEN, 0)
    If Status <> 0 Then
        Err.Raise vbObjectError + 8, "CNG", _
            "BCryptFinishHash failed (0x" & Hex$(Status) & ")."
    End If

    Sha256Bytes = Digest

CleanUp:
    If hHash <> 0 Then BCryptDestroyHash hHash
    If HAlg <> 0 Then BCryptCloseAlgorithmProvider HAlg, 0
    If Err.Number <> 0 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

'=======================================================
' Function: Sha256OfAscii
' Purpose: SHA-256 digest of an ASCII string
'
' Description:
'   StrConv drops each UTF-16 character to one byte in the system ANSI
'   codepage, which matches UTF-8 only while every character is ASCII.
'   That holds for what this hashes - a Base64URL PKCE verifier - and the
'   function rejects anything else rather than hash the wrong bytes and
'   fail later as a mismatched challenge.
'
' Parameters:
'   Text - the string to hash. ASCII only; anything above 127 raises.
'
' Returns: the 32-byte digest
'
' Usage:
'   Dim Challenge As String
'   Challenge = BytesToBase64Url(Sha256OfAscii(Verifier))
'=======================================================
Public Function Sha256OfAscii(ByVal Text As String) As Byte()
    Dim i As Long

    If Len(Text) = 0 Then
        Err.Raise vbObjectError + 9, "CNG", "Sha256OfAscii was given nothing."
    End If

    For i = 1 To Len(Text)
        If AscW(Mid$(Text, i, 1)) > 127 Then
            Err.Raise vbObjectError + 10, "CNG", _
                "Sha256OfAscii takes ASCII only; got a wider character."
        End If
    Next i

    Sha256OfAscii = Sha256Bytes(StrConv(Text, vbFromUnicode))
End Function

'=======================================================
' Function: BytesToBase64Url
' Purpose: Base64URL encoding, the form that survives a query string
'
' Description:
'   Standard Base64 spends + / and = on characters that have their own
'   meaning in a URL. Base64URL swaps the first two and drops the padding,
'   which is what RFC 7636 expects of a PKCE verifier and challenge.
'
' Parameters:
'   ArrBytes - the bytes to encode. Required.
'
' Returns: the encoded string, unpadded
'
' Usage:
'   Nonce = BytesToBase64Url(CryptoRandomBytes(16))
'=======================================================
Public Function BytesToBase64Url(ByRef ArrBytes() As Byte) As String
    Dim Encoded As String

    Encoded = BytesToBase64(ArrBytes)
    Encoded = Replace(Encoded, vbCr, vbNullString)
    Encoded = Replace(Encoded, "+", "-")
    Encoded = Replace(Encoded, "/", "_")
    BytesToBase64Url = Replace(Encoded, "=", vbNullString)
End Function
