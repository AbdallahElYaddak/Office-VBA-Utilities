Attribute VB_Name = "WebHelpers"
Option Explicit

'=======================================================
' Module: WebHelpers
' Library: VBA-Utilities
' Purpose: VBA-Web general-purpose helpers: logging, converters, url handling, crypto, JSON, UTC, proxy
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Version: 4.1.13
' Platforms: Windows (Mac branches exist, as upstream VBA-Web, but do not
'             compile in this copy: executeInShell became a Sub)
'
' Description:
'   The helper module of Tim Hall's VBA-Web v4.1.6 (WebUserAgent below
'   still reports that version). Used throughout VBA-Web by WebClient,
'   WebRequest, WebResponse and the authenticators. Sections:
'     1. Logging              - LogDebug / LogWarning / LogError,
'                               LogRequest / LogResponse, Obfuscate
'     2. Converters, encoding - Json / url-encoded / XML (stub) / custom,
'                               UrlEncode / UrlDecode, Base64
'     3. Url handling         - JoinUrl, GetUrlParts
'     4. Object helpers       - clone Dictionary / Collection, KeyValues
'     5. Request preparation  - FormatToMediaType, MethodToName
'     6. Timing               - async timeout callback
'     7. Mac                  - shell helpers
'     8. Cryptography         - HMAC-SHA1 / HMAC-SHA256 / MD5, nonce
'     9. Converters           - embedded VBA-JSON and VBA-UTC
'     10. Proxy lookup        - GetAutoProxy (Windows only)
'
'   Embedded upstream libraries (their notices are kept in place above
'   each section further down):
'     - VBA-JSON v2.3.1, Tim Hall (https://github.com/VBA-tools/VBA-JSON),
'       MIT; based on vba-json / JSONLib by Ryo Yokoyama (c) 2013, BSD
'       license - full text kept above the VBA-JSON section.
'     - VBA-UTC v1.0.6, Tim Hall (https://github.com/VBA-tools/VBA-UTC), MIT.
'
'   Local additions not in upstream VBA-Web: ConvertFileToBase64,
'   ConvertBase64ToFile and the code of GetAutoProxy. Local differences from upstream: LogWarning and
'   LogError print only while EnableLogging is on; ExecuteInShell became
'   the Sub executeInShell (see its block); Application.Run was written
'   Application.Application.Run (fixed in v4.1.8).
'
'   Windows COM objects are all late-bound through CreateObject, so no
'   project reference is needed: MSXML2.DOMDocument / Microsoft.XMLDOM
'   (Base64), ADODB.Stream and Scripting.FileSystemObject (file Base64),
'   htmlfile (GetUrlParts), System.Security.Cryptography.* (HMAC / MD5,
'   needs .NET Framework 3.5). Windows API: kernel32, oleaut32 and
'   WinHTTP.dll; Mac: libc (popen, fread, feof, pclose).
'
'   Compiler flag: EnableCustomFormatting (True). Custom formatting uses
'   Application.Run, which some Office hosts lack (e.g. Word 2011 for
'   Mac); set it to False if ParseByFormat / ConvertToFormat will not
'   compile.
'
'   Errors:
'     10001 - JSON parse error (VBA-JSON)
'     10011 - UTC parsing error (VBA-UTC)
'     10012 - UTC conversion error
'     10013 - ISO 8601 parsing error
'     10014 - ISO 8601 conversion error
'     10015 - Mac 'date' command failed
'     10020-10025 - proxy lookup errors (listed at proxy_RaiseFailure)
'     11000 - Error during parsing
'     11001 - Error during conversion
'     11002 - No matching converter has been registered
'     11003 - Error while getting url parts
'     11099 - XML format is not currently supported
'
' Usage:
'   WebHelpers.EnableLogging = True                 ' log requests/responses
'   Set Data = WebHelpers.ParseJson(Response.Content)
'   Body = WebHelpers.ConvertToJson(Data)
'   Url = WebHelpers.UrlEncode("a b", EncodingMode:=FormUrlEncoding)
'   Sig = WebHelpers.HMACSHA256(Text, Secret, "Base64")
'   Stamp = WebHelpers.ConvertToIso(Now)            ' UTC, ISO 8601
'
' Module Variables:
'   EnableLogging        - Public; True logs requests, responses and
'                          internal messages to the Immediate window
'                          (ctrl+g). Default False. First step when
'                          debugging VBA-Web.
'   AsyncRequests        - Public Dictionary of running async requests
'   JsonOptions          - Public json_Options: UseDoubleForLargeNumbers,
'                          AllowUnquotedKeys, EscapeSolidus
'   WebUserAgent         - Public Const, the default User-Agent header
'   web_pDocumentHelper  - cached htmlfile document for GetUrlParts
'   web_pElHelper        - cached <a> element for GetUrlParts
'   web_pConverters      - registered custom converters, by name
'
' Dependencies:
'   - Dictionary: Dictionary class (New, Add, Exists, Item, Keys)
'   - WebClient: GetFullUrl (LogRequest)
'   - WebRequest: Method, Headers, Cookies, Body (LogRequest)
'   - WebResponse: StatusCode, StatusDescription, Headers, Cookies, Content (LogResponse)
'   - Tools_FileFolder: GetFileName (ConvertFileToBase64)
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2016-2019 Tim Hall (VBA-Web)
'   Copyright (c) 2016-2019 Tim Hall (VBA-JSON)
'   Copyright (c) 2017-2019 Tim Hall (VBA-UtcConverter)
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
'   v4.1.13 - 27-01-01
'       * GetAutoProxy rewritten from Microsoft's documentation; same
'         parameters and error numbers.
'       * Fixed: reading a proxy server or bypass list could crash 64-bit
'         Office.
'       * Fixed: no error any more when the lookup fails but the settings
'         name a fixed proxy server; that server is returned.
'       * Fixed: a setup script's "connect directly" is kept, instead of
'         the fixed proxy server.
'   v4.1.12 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v4.1.11 - 26-12-26
'       * UrlEncode: 45, 46 and 95 taken out of the Case for "#", "/" and
'         the like; the Case above already had them. Same output.
'   v4.1.10 - 26-10-20
'       * Types spelled out: the AUTOPROXY_* and stream Consts As Long, the
'         ADODB.Stream / XMLDOM variables of ConvertFileToBase64 and
'         ConvertBase64ToFile As Object, and web_AnsiBytesToBase64,
'         web_AnsiBytesToHex and json_ParseErrorMessage return As String.
'   v4.1.9 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v4.1.8 - 26-09-25
'       * Fixed: Application.Application.Run is Application.Run again in
'         ParseByFormat (twice), ConvertToFormat and a comment.
'   v4.1.7 - 26-09-25
'       * Docs: banner and procedure blocks, upstream @param/@return
'         comments folded in.
'       * Fixed: the eight Mac libc Declares pointed at
'         "/LoginEmailStr/lib/libc.dylib"; restored "/usr/lib/libc.dylib".
'   v4.1.6 - Original version (VBA-Web v4.1.6, Tim Hall)
'   Full wording and older entries: ChangeLogs/WebHelpers.txt (VBA-Utilities repo)
'=======================================================


' Contents:
' 1. Logging
' 2. Converters and encoding
' 3. Url handling
' 4. Object/Dictionary/Collection/Array helpers
' 5. Request preparation / handling
' 6. Timing
' 7. Mac
' 8. Cryptography
' 9. Converters
' VBA-JSON
' VBA-UTC
' 10. Proxy lookup
' --------------------------------------------- '

' Custom formatting uses the standard version of Application.Run,
' which is incompatible with some Office applications (e.g. Word 2011 for Mac)
'
' If you have compilation errors in ParseByFormat or ConvertToFormat,
' you can disable custom formatting by setting the following compiler flag to False
#Const EnableCustomFormatting = True

' === Proxy lookup Headers
' Written from Microsoft Learn's WinHTTP pages (GetAutoProxy's block has the links).
' proxy_UserSettings  = WINHTTP_CURRENT_USER_IE_PROXY_CONFIG
' proxy_LookupOptions = WINHTTP_AUTOPROXY_OPTIONS
' proxy_LookupAnswer  = WINHTTP_PROXY_INFO
#If Mac Then
#ElseIf VBA7 Then
Private Type proxy_UserSettings
    proxy_AutoDetect As Long
    proxy_ScriptUrl As LongPtr
    proxy_Server As LongPtr
    proxy_Bypass As LongPtr
End Type
Private Type proxy_LookupOptions
    proxy_Ways As Long
    proxy_DetectWays As Long
    proxy_ScriptUrl As LongPtr
    proxy_Reserved1 As LongPtr
    proxy_Reserved2 As Long
    proxy_SendLogon As Long
End Type
Private Type proxy_LookupAnswer
    proxy_AccessType As Long
    proxy_Server As LongPtr
    proxy_Bypass As LongPtr
End Type
Private Declare PtrSafe Function proxy_ReadUserSettings Lib "winhttp.dll" Alias "WinHttpGetIEProxyConfigForCurrentUser" _
    (ByRef proxy_Settings As proxy_UserSettings) As Long
Private Declare PtrSafe Function proxy_OpenSession Lib "winhttp.dll" Alias "WinHttpOpen" _
    (ByVal proxy_Agent As LongPtr, ByVal proxy_AccessType As Long, ByVal proxy_Server As LongPtr, _
    ByVal proxy_Bypass As LongPtr, ByVal proxy_Flags As Long) As LongPtr
Private Declare PtrSafe Function proxy_FindForUrl Lib "winhttp.dll" Alias "WinHttpGetProxyForUrl" _
    (ByVal proxy_Session As LongPtr, ByVal proxy_Url As LongPtr, _
    ByRef proxy_Options As proxy_LookupOptions, ByRef proxy_Answer As proxy_LookupAnswer) As Long
Private Declare PtrSafe Function proxy_CloseSession Lib "winhttp.dll" Alias "WinHttpCloseHandle" _
    (ByVal proxy_Session As LongPtr) As Long
Private Declare PtrSafe Function proxy_TextLength Lib "kernel32" Alias "lstrlenW" _
    (ByVal proxy_Text As LongPtr) As Long
Private Declare PtrSafe Sub proxy_CopyBytes Lib "kernel32" Alias "RtlMoveMemory" _
    (ByVal proxy_Target As LongPtr, ByVal proxy_Source As LongPtr, ByVal proxy_Count As LongPtr)
Private Declare PtrSafe Function proxy_FreeText Lib "kernel32" Alias "GlobalFree" _
    (ByVal proxy_Text As LongPtr) As LongPtr
#Else
Private Type proxy_UserSettings
    proxy_AutoDetect As Long
    proxy_ScriptUrl As Long
    proxy_Server As Long
    proxy_Bypass As Long
End Type
Private Type proxy_LookupOptions
    proxy_Ways As Long
    proxy_DetectWays As Long
    proxy_ScriptUrl As Long
    proxy_Reserved1 As Long
    proxy_Reserved2 As Long
    proxy_SendLogon As Long
End Type
Private Type proxy_LookupAnswer
    proxy_AccessType As Long
    proxy_Server As Long
    proxy_Bypass As Long
End Type
Private Declare Function proxy_ReadUserSettings Lib "winhttp.dll" Alias "WinHttpGetIEProxyConfigForCurrentUser" _
    (ByRef proxy_Settings As proxy_UserSettings) As Long
Private Declare Function proxy_OpenSession Lib "winhttp.dll" Alias "WinHttpOpen" _
    (ByVal proxy_Agent As Long, ByVal proxy_AccessType As Long, ByVal proxy_Server As Long, _
    ByVal proxy_Bypass As Long, ByVal proxy_Flags As Long) As Long
Private Declare Function proxy_FindForUrl Lib "winhttp.dll" Alias "WinHttpGetProxyForUrl" _
    (ByVal proxy_Session As Long, ByVal proxy_Url As Long, _
    ByRef proxy_Options As proxy_LookupOptions, ByRef proxy_Answer As proxy_LookupAnswer) As Long
Private Declare Function proxy_CloseSession Lib "winhttp.dll" Alias "WinHttpCloseHandle" _
    (ByVal proxy_Session As Long) As Long
Private Declare Function proxy_TextLength Lib "kernel32" Alias "lstrlenW" _
    (ByVal proxy_Text As Long) As Long
Private Declare Sub proxy_CopyBytes Lib "kernel32" Alias "RtlMoveMemory" _
    (ByVal proxy_Target As Long, ByVal proxy_Source As Long, ByVal proxy_Count As Long)
Private Declare Function proxy_FreeText Lib "kernel32" Alias "GlobalFree" _
    (ByVal proxy_Text As Long) As Long
#End If

#If Mac Then
#Else
Private Const WINHTTP_ACCESS_TYPE_NO_PROXY As Long = 1
Private Const WINHTTP_AUTOPROXY_AUTO_DETECT As Long = 1
Private Const WINHTTP_AUTOPROXY_CONFIG_URL As Long = 2
Private Const WINHTTP_AUTO_DETECT_TYPE_DHCP As Long = 1
Private Const WINHTTP_AUTO_DETECT_TYPE_DNS_A As Long = 2
Private Const ERROR_WINHTTP_INVALID_URL As Long = 12005
Private Const ERROR_WINHTTP_UNRECOGNIZED_SCHEME As Long = 12006
Private Const ERROR_WINHTTP_BAD_AUTO_PROXY_SCRIPT As Long = 12166
Private Const ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT As Long = 12167
Private Const ERROR_WINHTTP_AUTO_PROXY_SERVICE_ERROR As Long = 12178
Private Const ERROR_WINHTTP_AUTODETECTION_FAILED As Long = 12180
#End If
' === End Proxy lookup

' === VBA-JSON Headers
' === VBA-UTC Headers
#If Mac Then
#If VBA7 Then
' 64-bit Mac (2016)
Private Declare PtrSafe Function utc_popen Lib "/usr/lib/libc.dylib" Alias "popen" _
    (ByVal utc_Command As String, ByVal utc_Mode As String) As LongPtr
Private Declare PtrSafe Function utc_pclose Lib "/usr/lib/libc.dylib" Alias "pclose" _
    (ByVal utc_File As LongPtr) As LongPtr
Private Declare PtrSafe Function utc_fread Lib "/usr/lib/libc.dylib" Alias "fread" _
    (ByVal utc_Buffer As String, ByVal utc_Size As LongPtr, ByVal utc_Number As LongPtr, ByVal utc_File As LongPtr) As LongPtr
Private Declare PtrSafe Function utc_feof Lib "/usr/lib/libc.dylib" Alias "feof" _
    (ByVal utc_File As LongPtr) As LongPtr
#Else
' 32-bit Mac
Private Declare Function utc_popen Lib "libc.dylib" Alias "popen" _
    (ByVal utc_Command As String, ByVal utc_Mode As String) As Long
Private Declare Function utc_pclose Lib "libc.dylib" Alias "pclose" _
    (ByVal utc_File As Long) As Long
Private Declare Function utc_fread Lib "libc.dylib" Alias "fread" _
    (ByVal utc_Buffer As String, ByVal utc_Size As Long, ByVal utc_Number As Long, ByVal utc_File As Long) As Long
Private Declare Function utc_feof Lib "libc.dylib" Alias "feof" _
    (ByVal utc_File As Long) As Long
#End If
#ElseIf VBA7 Then
' http://msdn.microsoft.com/en-us/library/windows/desktop/ms724421.aspx
' http://msdn.microsoft.com/en-us/library/windows/desktop/ms724949.aspx
' http://msdn.microsoft.com/en-us/library/windows/desktop/ms725485.aspx
Private Declare PtrSafe Function utc_GetTimeZoneInformation Lib "kernel32" Alias "GetTimeZoneInformation" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION) As Long
Private Declare PtrSafe Function utc_SystemTimeToTzSpecificLocalTime Lib "kernel32" Alias "SystemTimeToTzSpecificLocalTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpUniversalTime As utc_SYSTEMTIME, utc_lpLocalTime As utc_SYSTEMTIME) As Long
Private Declare PtrSafe Function utc_TzSpecificLocalTimeToSystemTime Lib "kernel32" Alias "TzSpecificLocalTimeToSystemTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpLocalTime As utc_SYSTEMTIME, utc_lpUniversalTime As utc_SYSTEMTIME) As Long
#Else
Private Declare Function utc_GetTimeZoneInformation Lib "kernel32" Alias "GetTimeZoneInformation" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION) As Long
Private Declare Function utc_SystemTimeToTzSpecificLocalTime Lib "kernel32" Alias "SystemTimeToTzSpecificLocalTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpUniversalTime As utc_SYSTEMTIME, utc_lpLocalTime As utc_SYSTEMTIME) As Long
Private Declare Function utc_TzSpecificLocalTimeToSystemTime Lib "kernel32" Alias "TzSpecificLocalTimeToSystemTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpLocalTime As utc_SYSTEMTIME, utc_lpUniversalTime As utc_SYSTEMTIME) As Long
#End If

#If Mac Then
#If VBA7 Then
Private Type utc_ShellResult
    utc_Output As String
    utc_ExitCode As LongPtr
End Type
#Else
Private Type utc_ShellResult
    utc_Output As String
    utc_ExitCode As Long
End Type
#End If
#Else

Private Type utc_SYSTEMTIME
    utc_wYear As Integer
    utc_wMonth As Integer
    utc_wDayOfWeek As Integer
    utc_wDay As Integer
    utc_wHour As Integer
    utc_wMinute As Integer
    utc_wSecond As Integer
    utc_wMilliseconds As Integer
End Type

Private Type utc_TIME_ZONE_INFORMATION
    utc_Bias As Long
    utc_StandardName(0 To 31) As Integer
    utc_StandardDate As utc_SYSTEMTIME
    utc_StandardBias As Long
    utc_DaylightName(0 To 31) As Integer
    utc_DaylightDate As utc_SYSTEMTIME
    utc_DaylightBias As Long
End Type

#End If
' === End VBA-UTC

Private Type json_Options
    ' VBA only stores 15 significant digits, so any numbers larger than that are truncated
    ' This can lead to issues when BIGINT's are used (e.g. for Ids or Credit Cards), as they will be invalid above 15 digits
    ' See: http://support.microsoft.com/kb/269370
    '
    ' By default, VBA-JSON will use String for numbers longer than 15 characters that contain only digits
    ' to override set `JsonConverter.JsonOptions.UseDoubleForLargeNumbers = True`
    UseDoubleForLargeNumbers As Boolean

    ' The JSON standard requires object keys to be quoted (" or '), use this option to allow unquoted keys
    AllowUnquotedKeys As Boolean

    ' The solidus (/) is not required to be escaped, use this option to escape them as \/ in ConvertToJson
    EscapeSolidus As Boolean
End Type
Public JsonOptions As json_Options
' === End VBA-JSON

#If Mac Then
#If VBA7 Then
Private Declare PtrSafe Function web_popen Lib "/usr/lib/libc.dylib" Alias "popen" (ByVal web_Command As String, ByVal web_Mode As String) As LongPtr
Private Declare PtrSafe Function web_pclose Lib "/usr/lib/libc.dylib" Alias "pclose" (ByVal web_File As LongPtr) As LongPtr
Private Declare PtrSafe Function web_fread Lib "/usr/lib/libc.dylib" Alias "fread" (ByVal web_OutStr As String, ByVal web_Size As LongPtr, ByVal web_Items As LongPtr, ByVal web_Stream As LongPtr) As LongPtr
Private Declare PtrSafe Function web_feof Lib "/usr/lib/libc.dylib" Alias "feof" (ByVal web_File As LongPtr) As LongPtr
#Else
Private Declare Function web_popen Lib "libc.dylib" Alias "popen" (ByVal web_Command As String, ByVal web_Mode As String) As Long
Private Declare Function web_pclose Lib "libc.dylib" Alias "pclose" (ByVal web_File As Long) As Long
Private Declare Function web_fread Lib "libc.dylib" Alias "fread" (ByVal web_OutStr As String, ByVal web_Size As Long, ByVal web_Items As Long, ByVal web_Stream As Long) As Long
Private Declare Function web_feof Lib "libc.dylib" Alias "feof" (ByVal web_File As Long) As Long
#End If
#End If

Public Const WebUserAgent As String = "VBA-Web v4.1.6 (https://github.com/VBA-tools/VBA-Web)"

' @internal
Public Type ShellResult
    Output As String
    ExitCode As Long
End Type

Private web_pDocumentHelper As Object
Private web_pElHelper As Object
Private web_pConverters As Dictionary

' --------------------------------------------- '
' Types and Properties
' --------------------------------------------- '

''
' Helper for common http status codes. (Use underlying status code for any codes not listed)
'
' @example
' ```VB.net
' Dim Response As WebResponse
'
' If Response.StatusCode = WebStatusCode.Ok Then
'   ' Ok
' ElseIf Response.StatusCode = 418 Then
'   ' I'm a teapot
' End If
' ```
'
' @property WebStatusCode
' @param Ok `200`
' @param Created `201`
' @param NoContent `204`
' @param NotModified `304`
' @param BadRequest `400`
' @param Unauthorized `401`
' @param Forbidden `403`
' @param NotFound `404`
' @param RequestTimeout `408`
' @param UnsupportedMediaType `415`
' @param InternalServerError `500`
' @param BadGateway `502`
' @param ServiceUnavailable `503`
' @param GatewayTimeout `504`
''
Public Enum WebStatusCode
    OK = 200
    Created = 201
    NoContent = 204
    NotModified = 304
    BadRequest = 400
    Unauthorized = 401
    Forbidden = 403
    NotFound = 404
    RequestTimeout = 408
    UnsupportedMediaType = 415
    InternalServerError = 500
    BadGateway = 502
    ServiceUnavailable = 503
    GatewayTimeout = 504
End Enum

''
' @property WebMethod
' @param HttpGet
' @param HttpPost
' @param HttpGet
' @param HttpGet
' @param HttpGet
' @default HttpGet
''
Public Enum WebMethod
    HttpGet = 0
    HttpPost = 1
    HttpPut = 2
    HttpDelete = 3
    HttpPatch = 4
    HttpHead = 5
End Enum

''
' @property WebFormat
' @param PlainText
' @param Json
' @param FormUrlEncoded
' @param Xml
' @param Custom
' @default PlainText
''
Public Enum WebFormat
    PlainText = 0
    JSON = 1
    FormUrlEncoded = 2
    XML = 3
    CUSTOM = 9
End Enum

''
' @property UrlEncodingMode
' @param StrictUrlEncoding RFC 3986, ALPHA / DIGIT / "-" / "." / "_" / "~"
' @param FormUrlEncoding ALPHA / DIGIT / "-" / "." / "_" / "*", (space) -> "+", &...; UTF-8 encoding
' @param QueryUrlEncoding Subset of strict and form that should be suitable for non-form-urlencoded query strings
'   ALPHA / DIGIT / "-" / "." / "_"
' @param CookieUrlEncoding strict / "!" / "#" / "$" / "&" / "'" / "(" / ")" / "*" / "+" /
'   "/" / ":" / "<" / "=" / ">" / "?" / "@" / "[" / "]" / "^" / "`" / "{" / "|" / "}"
' @param PathUrlEncoding strict / "!" / "$" / "&" / "'" / "(" / ")" / "*" / "+" / "," / ";" / "=" / ":" / "@"
''
Public Enum UrlEncodingMode
    StrictUrlEncoding
    FormUrlEncoding
    QueryUrlEncoding
    CookieUrlEncoding
    PathUrlEncoding
End Enum

''
' Enable logging of requests and responses and other internal messages from VBA-Web.
' Should be the first step in debugging VBA-Web if something isn't working as expected.
' (Logs display in Immediate Window (`View > Immediate Window` or `ctrl+g`)
'
' @example
' ```VB.net
' Dim Client As New WebClient
' Client.BaseUrl = "https://api.example.com/v1/"
'
' Dim RequestWithTypo As New WebRequest
' RequestWithTypo.Resource = "peeple/{id}"
' RequestWithType.AddUrlSegment "idd", 123
'
' ' Enable logging before the request is executed
' WebHelpers.EnableLogging = True
'
' Dim Response As WebResponse
' Set Response = Client.Execute(Request)
'
' ' Immediate window:
' ' --> Request - (Time)
' ' GET https://api.example.com/v1/peeple/{id}
' ' Headers...
' '
' ' <-- Response - (Time)
' ' 404 ...
' ```
'
' @property EnableLogging
' @type Boolean
' @default False
''
Public EnableLogging As Boolean

''
' Store currently running async requests
'
' @property AsyncRequests
' @type Dictionary
''
Public AsyncRequests As Dictionary

' ============================================= '
' 1. Logging
' ============================================= '

'=======================================================
' Sub: LogDebug
' Purpose: Print a debug message to the Immediate window when logging is on
'
' Description:
'   Prints "From: Message" only while EnableLogging is True, so it costs
'   nothing in normal use. Useful when writing extensions to VBA-Web
'   (like an IWebAuthenticator).
'
' Parameters:
'   Message - the text to log. Required.
'   From    - where the message comes from, e.g. "Module.Function".
'             Default "VBA-Web".
'
' Usage:
'   LogDebug "Executing request..."
'   ' -> VBA-Web: Executing request...
'   LogDebug "Executing request...", "Module.Function"
'   ' -> Module.Function: Executing request...
'=======================================================
Public Sub LogDebug(Message As String, Optional From As String = "VBA-Web")
    '@Ignore UnassignedVariableUsage
    If EnableLogging Then
        Debug.Print From & ": " & Message
    End If
End Sub

'=======================================================
' Sub: LogWarning
' Purpose: Print a warning to the Immediate window
'
' Description:
'   Prints "WARNING - From: Message". Upstream VBA-Web documents this as
'   logging even when EnableLogging is off; in this copy the Debug.Print
'   is gated on EnableLogging, so warnings appear only while logging is on.
'   Useful when writing extensions to VBA-Web (like an IWebAuthenticator).
'
' Parameters:
'   Message - the warning text. Required.
'   From    - where the message comes from, e.g. "Module.Function".
'             Default "VBA-Web".
'
' Usage:
'   WebHelpers.LogWarning "Something could go wrong"
'   ' -> WARNING - VBA-Web: Something could go wrong
'   WebHelpers.LogWarning "Something could go wrong", "Module.Function"
'   ' -> WARNING - Module.Function: Something could go wrong
'=======================================================
Public Sub LogWarning(Message As String, Optional From As String = "VBA-Web")
    If EnableLogging Then Debug.Print "WARNING - " & From & ": " & Message
End Sub

'=======================================================
' Sub: LogError
' Purpose: Print an error, with its number, to the Immediate window
'
' Description:
'   Prints "ERROR - From: ErrNumber, Message". A negative (vbObjectError
'   based) number is also shown as its offset from vbObjectError and in
'   lower-case hex. Upstream VBA-Web documents this as logging even when
'   EnableLogging is off; in this copy the Debug.Print is gated on
'   EnableLogging, so errors appear only while logging is on.
'   Useful when writing extensions to VBA-Web (like an IWebAuthenticator).
'
' Parameters:
'   Message   - the error text. Required.
'   From      - where the message comes from, e.g. "Module.Function".
'               Default "VBA-Web".
'   ErrNumber - the error number to show; 0 shows none. Default 0.
'
' Usage:
'   WebHelpers.LogError "Something went wrong"
'   ' -> ERROR - VBA-Web: Something went wrong
'   WebHelpers.LogError "Something went wrong", "Module.Function", 100
'   ' -> ERROR - Module.Function: 100, Something went wrong
'=======================================================
Public Sub LogError(Message As String, Optional From As String = "VBA-Web", Optional ErrNumber As Long = 0)
    Dim web_ErrorValue As String
    If ErrNumber <> 0 Then
        web_ErrorValue = ErrNumber

        If ErrNumber < 0 Then
            web_ErrorValue = web_ErrorValue & " (" & (ErrNumber - vbObjectError) & " / " & VBA.LCase$(VBA.Hex$(ErrNumber)) & ")"
        End If

        web_ErrorValue = web_ErrorValue & ", "
    End If

    If EnableLogging Then Debug.Print "ERROR - " & From & ": " & web_ErrorValue & Message
End Sub

'=======================================================
' Sub: LogRequest
' Purpose: Log the details of a request (method, url, headers, cookies, body)
'
' Description:
'   Only while EnableLogging is True. Prints "--> Request - <time>", the
'   method and full url, one line per header and cookie, then the body.
'
' Parameters:
'   Client  - the WebClient executing the request (supplies the full url).
'             Required.
'   Request - the WebRequest being sent. Required.
'
' Usage:
'   WebHelpers.LogRequest Client, Request
'=======================================================
Public Sub LogRequest(Client As WebClient, Request As WebRequest)
    '@Ignore UnassignedVariableUsage
    If EnableLogging Then
        Debug.Print "--> Request - " & Format$(Now, "Long Time")
        Debug.Print MethodToName(Request.Method) & " " & Client.GetFullUrl(Request)

        Dim web_KeyValue As Dictionary
        For Each web_KeyValue In Request.headers
            Debug.Print web_KeyValue("Key") & ": " & web_KeyValue("Value")
        Next web_KeyValue

        For Each web_KeyValue In Request.Cookies
            Debug.Print "Cookie: " & web_KeyValue("Key") & "=" & web_KeyValue("Value")
        Next web_KeyValue

        If Not IsEmpty(Request.Body) Then
            Debug.Print vbNewLine & CStr(Request.Body)
        End If

        Debug.Print
    End If
End Sub

'=======================================================
' Sub: LogResponse
' Purpose: Log the details of a response (status, headers, cookies, content)
'
' Description:
'   Only while EnableLogging is True. Prints "<-- Response - <time>", the
'   status code and description, one line per header and cookie, then
'   the content.
'
' Parameters:
'   Client   - the WebClient that executed the request. Required (unused
'              by the current code, kept for the upstream signature).
'   Request  - the WebRequest that was sent. Required (unused, as above).
'   Response - the WebResponse received. Required.
'
' Usage:
'   WebHelpers.LogResponse Client, Request, Response
'=======================================================
Public Sub LogResponse(Client As WebClient, Request As WebRequest, Response As WebResponse)
    '@Ignore UnassignedVariableUsage
    If EnableLogging Then
        Dim web_KeyValue As Dictionary

        Debug.Print "<-- Response - " & Format$(Now, "Long Time")
        Debug.Print Response.StatusCode & " " & Response.StatusDescription

        For Each web_KeyValue In Response.headers
            Debug.Print web_KeyValue("Key") & ": " & web_KeyValue("Value")
        Next web_KeyValue

        For Each web_KeyValue In Response.Cookies
            Debug.Print "Cookie: " & web_KeyValue("Key") & "=" & web_KeyValue("Value")
        Next web_KeyValue

        Debug.Print vbNewLine & Response.Content & vbNewLine
    End If
End Sub

'=======================================================
' Function: Obfuscate
' Purpose: Mask secure information before it is logged
'
' Parameters:
'   Secure    - the text to obfuscate. Required.
'   Character - the character to mask with. Default "*".
'
' Returns:
'   String - Character repeated Len(Secure) times
'
' Usage:
'   WebHelpers.LogDebug "Password = " & WebHelpers.Obfuscate("Secret")
'   ' -> Password = ******
'=======================================================
Public Function Obfuscate(Secure As String, Optional Character As String = "*") As String
    Obfuscate = VBA.String$(VBA.Len(Secure), Character)
End Function

' ============================================= '
' 2. Converters and encoding
' ============================================= '

'
' Parse JSON value to `Dictionary` if it's an object or `Collection` if it's an array.
'
' @method ParseJson
' @param {String} Json JSON value to parse
' @return {Dictionary|Collection}
'
' (Implemented in VBA-JSON embedded below)

'
' Convert `Dictionary`, `Collection`, or `Array` to JSON string.
'
' @method ConvertToJson
' @param {Dictionary|Collection|Array} Obj
' @return {String}
'
' (Implemented in VBA-JSON embedded below)

'=======================================================
' Function: ParseUrlEncoded
' Purpose: Parse a url-encoded string (a=1&b=2) into a Dictionary
'
' Description:
'   Splits on "&" then "=", url-decodes key and value, and skips any pair
'   without an "=". Every value is a String (numbers, arrays and objects
'   are not interpreted - upstream TODO).
'
' Parameters:
'   Encoded - the url-encoded value to parse. Required.
'
' Returns:
'   Dictionary - key -> decoded value
'
' Usage:
'   Set Parsed = WebHelpers.ParseUrlEncoded("a=123&b=hello%20world")
'   Debug.Print Parsed("b")             ' -> hello world
'=======================================================
Public Function ParseUrlEncoded(Encoded As String) As Dictionary
    Dim web_Items As Variant
    Dim web_i As Integer
    Dim web_Parts As Variant
    Dim web_Key As String
    Dim web_Value As Variant
    Dim web_Parsed As New Dictionary

    web_Items = VBA.Split(Encoded, "&")
    For web_i = LBound(web_Items) To UBound(web_Items)
        web_Parts = VBA.Split(web_Items(web_i), "=")

        If UBound(web_Parts) - LBound(web_Parts) >= 1 Then
            ' TODO: Handle numbers, arrays, and object better here
            web_Key = UrlDecode(VBA.CStr(web_Parts(LBound(web_Parts))))
            web_Value = UrlDecode(VBA.CStr(web_Parts(LBound(web_Parts) + 1)))

            web_Parsed(web_Key) = web_Value
        End If
    Next web_i

    Set ParseUrlEncoded = web_Parsed
End Function

'=======================================================
' Function: ConvertToUrlEncoded
' Purpose: Convert a Dictionary or a Collection of KeyValues to a url-encoded string
'
' Description:
'   A Collection is read as KeyValue Dictionaries ("Key"/"Value"); anything
'   else is read through its Keys. Booleans become true/false, dates
'   ISO 8601, and decimals always use "." (see web_GetUrlEncodedKeyValue).
'
' Parameters:
'   Obj          - Dictionary, or Collection of KeyValue, to convert.
'                  Required.
'   EncodingMode - UrlEncodingMode used for keys and values.
'                  Default FormUrlEncoding.
'
' Returns:
'   String - url-encoded string, e.g. "a=123&b=456"
'
' Usage:
'   Body = WebHelpers.ConvertToUrlEncoded(Params)
'=======================================================
Public Function ConvertToUrlEncoded(Obj As Variant, Optional EncodingMode As UrlEncodingMode = UrlEncodingMode.FormUrlEncoding) As String
    Dim web_Encoded As String

    If TypeOf Obj Is Collection Then
        Dim web_KeyValue As Dictionary

        For Each web_KeyValue In Obj
            If VBA.Len(web_Encoded) > 0 Then: web_Encoded = web_Encoded & "&"
            web_Encoded = web_Encoded & web_GetUrlEncodedKeyValue(web_KeyValue("Key"), web_KeyValue("Value"), EncodingMode)
        Next web_KeyValue
    Else
        Dim web_Key As Variant

        For Each web_Key In Obj.keys()
            If Len(web_Encoded) > 0 Then: web_Encoded = web_Encoded & "&"
            web_Encoded = web_Encoded & web_GetUrlEncodedKeyValue(web_Key, Obj(web_Key), EncodingMode)
        Next web_Key
    End If

    ConvertToUrlEncoded = web_Encoded
End Function

'=======================================================
' Function: ParseXml
' Purpose: Placeholder for XML parsing - always raises 11099
'
' Description:
'   XML is not supported since VBA-Web 4.0.0 because of missing Mac
'   support. An updated parser was planned; to avoid future breaking
'   changes ParseXml and ConvertToXml exist but are not implemented. See
'   https://github.com/VBA-tools/VBA-Web/wiki/XML-Support-in-4.0 for how to
'   use XML on Windows in the meantime.
'   Raises 11099 - XML format is not currently supported.
'
' Parameters:
'   Encoded - the XML value to parse. Required (ignored).
'
' Returns:
'   Object - never returns normally (would be Dictionary/Object)
'
' Usage:
'   Set Parsed = WebHelpers.ParseXml(Text)   ' raises 11099
'=======================================================
Public Function ParseXml(Encoded As String) As Object
    Dim web_ErrorMsg As String
    Set ParseXml = Nothing
    web_ErrorMsg = "XML is not currently supported (An updated parser is being created that supports Mac and Windows)." & vbNewLine & _
        "To use XML parsing for Windows currently, use the instructions found here:" & vbNewLine & _
        vbNewLine & _
        "https://github.com/VBA-tools/VBA-Web/wiki/XML-Support-in-4.0"

    LogError web_ErrorMsg, "WebHelpers.ParseXml", 11099
    Err.Raise 11099, "WebHeleprs.ParseXml", web_ErrorMsg
End Function

'=======================================================
' Function: ConvertToXML
' Purpose: Placeholder for XML conversion - always raises 11099 + vbObjectError
'
' Description:
'   Not implemented, for the same reason as ParseXml (see there and
'   https://github.com/VBA-tools/VBA-Web/wiki/XML-Support-in-4.0).
'   Raises 11099 + vbObjectError (80042b5b / -2147210405) - XML format is
'   not currently supported.
'
' Parameters:
'   Obj - the Dictionary/value to convert. Required (ignored).
'
' Returns:
'   Variant - never returns normally (would be the XML string)
'
' Usage:
'   Body = WebHelpers.ConvertToXML(Obj)       ' raises 11099 + vbObjectError
'=======================================================
Public Function ConvertToXML(Obj As Variant) As Variant
    Dim web_ErrorMsg As String
    ConvertToXML = Empty
    web_ErrorMsg = "XML is not currently supported (An updated parser is being created that supports Mac and Windows)." & vbNewLine & _
        "To use XML parsing for Windows currently, use the instructions found here:" & vbNewLine & _
        vbNewLine & _
        "https://github.com/VBA-tools/VBA-Web/wiki/XML-Support-in-4.0"

    LogError web_ErrorMsg, "WebHelpers.ParseXml", 11099 + vbObjectError
    Err.Raise 11099 + vbObjectError, "WebHeleprs.ParseXml", web_ErrorMsg
End Function

'=======================================================
' Function: ParseByFormat
' Purpose: Parse a value according to a WebFormat or a registered custom format
'
' Description:
'   Json -> ParseJson, FormUrlEncoded -> ParseUrlEncoded, Xml -> ParseXml,
'   Custom -> the ParseCallback registered with RegisterConverter (through
'   CallByName on the instance, or Application.Run for a global function;
'   with ParseType "Binary" the callback receives Bytes instead of Value).
'   A blank Value with no custom format returns Nothing. Custom formatting
'   can be compiled out with the EnableCustomFormatting flag.
'   Raises 11000 - Error during parsing.
'
' Parameters:
'   Value        - the text to parse. Required.
'   Format       - WebFormat of Value. Required.
'   CustomFormat - name of a registered custom converter, needed when
'                  Format = Custom. Default vbNullString.
'   bytes        - raw bytes for a custom converter whose ParseType is
'                  "Binary". Optional, default missing.
'
' Returns:
'   Object - Dictionary, Collection or custom-converter Object
'
' Usage:
'   Set Data = WebHelpers.ParseByFormat(Response.Content, WebFormat.Json)
'=======================================================
Public Function ParseByFormat(Value As String, Format As WebFormat, _
    Optional CustomFormat As String = vbNullString, Optional bytes As Variant) As Object

    On Error GoTo web_ErrorHandling

    ' Don't attempt to parse blank values
    If Value = vbNullString And CustomFormat = vbNullString Then
        Exit Function
    End If

    Select Case Format
        Case WebFormat.JSON
            Set ParseByFormat = ParseJson(Value)
        Case WebFormat.FormUrlEncoded
            Set ParseByFormat = ParseUrlEncoded(Value)
        Case WebFormat.XML
            Set ParseByFormat = ParseXml(Value)
        Case WebFormat.CUSTOM
            #If EnableCustomFormatting Then
            Dim web_Converter As Dictionary
            Dim web_Callback As String

            Set web_Converter = web_GetConverter(CustomFormat)
            web_Callback = web_Converter("ParseCallback")

            If web_Converter.Exists("Instance") Then
                Dim web_Instance As Object
                Set web_Instance = web_Converter("Instance")

                If web_Converter("ParseType") = "Binary" Then
                    Set ParseByFormat = VBA.CallByName(web_Instance, web_Callback, VBA.vbMethod, bytes)
                Else
                    Set ParseByFormat = VBA.CallByName(web_Instance, web_Callback, VBA.vbMethod, Value)
                End If
            Else
                If web_Converter("ParseType") = "Binary" Then
                    Set ParseByFormat = Application.Run(web_Callback, bytes)
                Else
                    Set ParseByFormat = Application.Run(web_Callback, Value)
                End If
            End If
            #Else
            LogWarning "Custom formatting is disabled. To use WebFormat.Custom, enable custom formatting with the EnableCustomFormatting flag in WebHelpers"
            #End If
    End Select
    Exit Function

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred during parsing" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    LogError web_ErrorDescription, "WebHelpers.ParseByFormat", 11000
    Err.Raise 11000, "WebHelpers.ParseByFormat", web_ErrorDescription
End Function

'=======================================================
' Function: ConvertToFormat
' Purpose: Convert a value to a string according to a WebFormat or custom format
'
' Description:
'   Json -> ConvertToJson, FormUrlEncoded -> ConvertToUrlEncoded,
'   Xml -> ConvertToXML, Custom -> the ConvertCallback registered with
'   RegisterConverter. Any other format passes a String through unchanged.
'   Only some converters handle a Collection or an Array.
'   Raises 11001 - Error during conversion.
'
' Parameters:
'   Obj          - Dictionary, Collection or value to convert. Required.
'   Format       - WebFormat to convert to. Required.
'   CustomFormat - name of a registered custom converter, needed when
'                  Format = Custom. Default vbNullString.
'
' Returns:
'   Variant - the converted value (normally a String)
'
' Usage:
'   Body = WebHelpers.ConvertToFormat(Data, WebFormat.Json)
'=======================================================
Public Function ConvertToFormat(Obj As Variant, Format As WebFormat, Optional CustomFormat As String = vbNullString) As Variant
    On Error GoTo web_ErrorHandling

    Select Case Format
        Case WebFormat.JSON
            ConvertToFormat = ConvertToJson(Obj)
        Case WebFormat.FormUrlEncoded
            ConvertToFormat = ConvertToUrlEncoded(Obj)
        Case WebFormat.XML
            ConvertToFormat = ConvertToXML(Obj)
        Case WebFormat.CUSTOM
            #If EnableCustomFormatting Then
            Dim web_Converter As Dictionary
            Dim web_Callback As String

            Set web_Converter = web_GetConverter(CustomFormat)
            web_Callback = web_Converter("ConvertCallback")

            If web_Converter.Exists("Instance") Then
                Dim web_Instance As Object
                Set web_Instance = web_Converter("Instance")
                ConvertToFormat = VBA.CallByName(web_Instance, web_Callback, VBA.vbMethod, Obj)
            Else
                ConvertToFormat = Application.Run(web_Callback, Obj)
            End If
            #Else
            LogWarning "Custom formatting is disabled. To use WebFormat.Custom, enable custom formatting with the EnableCustomFormatting flag in WebHelpers"
            #End If
        Case Else
            If VBA.VarType(Obj) = vbString Then
                ' Plain text
                ConvertToFormat = Obj
            End If
    End Select
    Exit Function

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred during conversion" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    LogError web_ErrorDescription, "WebHelpers.ConvertToFormat", 11001
    Err.Raise 11001, "WebHelpers.ConvertToFormat", web_ErrorDescription
End Function

'=======================================================
' Function: UrlEncode
' Purpose: Percent-encode text for use in a url
'
' Description:
'   Encodes per the chosen UrlEncodingMode - see the UrlEncodingMode enum
'   and https://github.com/VBA-tools/VBA-Web/wiki/Url-Encoding.
'   References: RFC 3986 (https://tools.ietf.org/html/rfc3986); the
'   form-urlencoded algorithm (https://www.w3.org/TR/html5/forms.html#
'   application/x-www-form-urlencoded-encoding-algorithm); RFC 6265 for
'   cookies (https://tools.ietf.org/html/rfc6265) - "%" is allowed there
'   but is excluded because of parsing issues.
'   Non-ASCII characters are not UTF-8 encoded (upstream TODO).
'
' Parameters:
'   Text         - the text to encode. Required.
'   SpaceAsPlus  - True for "+", False for "%20". Default False.
'                  DEPRECATED - use EncodingMode:=FormUrlEncoding.
'   EncodeUnsafe - encode characters that could be misunderstood in urls
'                  (SPACE, ", <, >, #, %, {, }, |, \, ^, ~, `, [, ]).
'                  Default True. DEPRECATED - based on an outdated URI
'                  spec and no longer used; EncodingMode:=CookieUrlEncoding
'                  is the closest approximation.
'   EncodingMode - UrlEncodingMode to apply. Default StrictUrlEncoding.
'
' Returns:
'   String - the encoded string ("" for empty Text)
'
' Usage:
'   Debug.Print WebHelpers.UrlEncode("a b&c")                    ' -> a%20b%26c
'   Debug.Print WebHelpers.UrlEncode("a b", EncodingMode:=FormUrlEncoding) ' -> a+b
'=======================================================
Public Function UrlEncode(Text As Variant, _
    Optional SpaceAsPlus As Boolean = False, Optional EncodeUnsafe As Boolean = True, _
    Optional EncodingMode As UrlEncodingMode = UrlEncodingMode.StrictUrlEncoding) As String

    If SpaceAsPlus = True Then
        LogWarning "SpaceAsPlus is deprecated and will be removed in VBA-Web v5. " & _
            "Use EncodingMode:=FormUrlEncoding instead", "WebHelpers.UrlEncode"
    End If
    If EncodeUnsafe = False Then
        LogWarning "EncodeUnsafe has been removed as it was based on an outdated url encoding specification. " & _
            "Use EncodingMode:=CookieUrlEncoding to approximate this behavior", "WebHelpers.UrlEncode"
    End If

    Dim web_UrlVal As String
    Dim web_StringLen As Long

    web_UrlVal = VBA.CStr(Text)
    web_StringLen = VBA.Len(web_UrlVal)

    If web_StringLen > 0 Then
        Dim web_Result() As String
        Dim web_i As Long
        Dim web_CharCode As Integer
        Dim web_Char As String
        Dim web_Space As String
        ReDim web_Result(web_StringLen)
        
        ' StrictUrlEncoding - ALPHA / DIGIT / "-" / "." / "_" / "~"
        ' FormUrlEncoding   - ALPHA / DIGIT / "-" / "." / "_" / "*" / (space) -> "+"
        ' QueryUrlEncoding  - ALPHA / DIGIT / "-" / "." / "_"
        ' CookieUrlEncoding - strict / "!" / "#" / "$" / "&" / "'" / "(" / ")" / "*" / "+" /
        '   "/" / ":" / "<" / "=" / ">" / "?" / "@" / "[" / "]" / "^" / "`" / "{" / "|" / "}"
        ' PathUrlEncoding   - strict / "!" / "$" / "&" / "'" / "(" / ")" / "*" / "+" / "," / ";" / "=" / ":" / "@"

        ' Set space value
        If SpaceAsPlus Or EncodingMode = UrlEncodingMode.FormUrlEncoding Then
            web_Space = "+"
        Else
            web_Space = "%20"
        End If

        ' Loop through string characters
        For web_i = 1 To web_StringLen
            ' Get character and ascii code
            web_Char = VBA.Mid$(web_UrlVal, web_i, 1)
            web_CharCode = VBA.Asc(web_Char)

            Select Case web_CharCode
                Case 65 To 90, 97 To 122
                    ' ALPHA
                    web_Result(web_i) = web_Char
                Case 48 To 57
                    ' DIGIT
                    web_Result(web_i) = web_Char
                Case 45, 46, 95
                    ' "-" / "." / "_"
                    web_Result(web_i) = web_Char

                Case 32
                    ' (space)
                    ' FormUrlEncoding -> "+"
                    ' Else -> "%20"
                    web_Result(web_i) = web_Space

                Case 33, 36, 38, 39, 40, 41, 43, 58, 61, 64
                    ' "!" / "$" / "&" / "'" / "(" / ")" / "+" / ":" / "=" / "@"
                    ' PathUrlEncoding, CookieUrlEncoding -> Unencoded
                    ' Else -> Percent-encoded
                    If EncodingMode = UrlEncodingMode.PathUrlEncoding Or EncodingMode = UrlEncodingMode.CookieUrlEncoding Then
                        web_Result(web_i) = web_Char
                    Else
                        web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)
                    End If

                Case 35, 47, 60, 62, 63, 91, 93, 94, 96, 123, 124, 125
                    ' "#" / "/" / "<" / ">" / "?" / "[" / "]" / "^" / "`" / "{" / "|" / "}"
                    ' CookieUrlEncoding -> Unencoded
                    ' Else -> Percent-encoded
                    If EncodingMode = UrlEncodingMode.CookieUrlEncoding Then
                        web_Result(web_i) = web_Char
                    Else
                        web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)
                    End If

                Case 42
                    ' "*"
                    ' FormUrlEncoding, PathUrlEncoding, CookieUrlEncoding -> "*"
                    ' Else -> "%2A"
                    If EncodingMode = UrlEncodingMode.FormUrlEncoding _
                        Or EncodingMode = UrlEncodingMode.PathUrlEncoding _
                        Or EncodingMode = UrlEncodingMode.CookieUrlEncoding Then

                        web_Result(web_i) = web_Char
                    Else
                        web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)
                    End If

                Case 44, 59
                    ' "," / ";"
                    ' PathUrlEncoding -> Unencoded
                    ' Else -> Percent-encoded
                    If EncodingMode = UrlEncodingMode.PathUrlEncoding Then
                        web_Result(web_i) = web_Char
                    Else
                        web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)
                    End If

                Case 126
                    ' "~"
                    ' FormUrlEncoding, QueryUrlEncoding -> "%7E"
                    ' Else -> "~"
                    If EncodingMode = UrlEncodingMode.FormUrlEncoding Or EncodingMode = UrlEncodingMode.QueryUrlEncoding Then
                        web_Result(web_i) = "%7E"
                    Else
                        web_Result(web_i) = web_Char
                    End If

                Case 0 To 15
                    web_Result(web_i) = "%0" & VBA.Hex$(web_CharCode)
                Case Else
                    web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)

                    ' TODO For non-ASCII characters,
                    '
                    ' FormUrlEncoded:
                    '
                    ' Replace the character by a string consisting of a U+0026 AMPERSAND character (&), a "#" (U+0023) character,
                    ' one or more ASCII digits representing the Unicode code point of the character in base ten, and finally a ";" (U+003B) character.
                    '
                    ' Else:
                    '
                    ' Encode to sequence of 2 or 3 bytes in UTF-8, then percent encode
                    ' Reference Implementation: https://www.w3.org/International/URLUTF8Encoder.java
            End Select
        Next web_i
        UrlEncode = VBA.Join$(web_Result, vbNullString)
    End If
End Function

'=======================================================
' Function: UrlDecode
' Purpose: Decode a url-encoded string
'
' Description:
'   Turns "%XX" into the character and, where asked, "+" into a space.
'   Non-ASCII characters are not handled (upstream TODO).
'
' Parameters:
'   Encoded      - the text to decode. Required.
'   PlusAsSpace  - decode "+" as a space. Default True.
'                  DEPRECATED - use EncodingMode:=FormUrlEncoding or
'                  QueryUrlEncoding.
'   EncodingMode - UrlEncodingMode of Encoded. Default StrictUrlEncoding.
'
' Returns:
'   String - the decoded string
'
' Usage:
'   Debug.Print WebHelpers.UrlDecode("a%20b+c")                  ' -> a b c
'=======================================================
Public Function UrlDecode(Encoded As String, _
    Optional PlusAsSpace As Boolean = True, _
    Optional EncodingMode As UrlEncodingMode = UrlEncodingMode.StrictUrlEncoding) As String

    Dim web_StringLen As Long
    web_StringLen = VBA.Len(Encoded)

    If web_StringLen > 0 Then
        Dim web_i As Long
        Dim web_Result As String
        Dim web_Temp As String

        For web_i = 1 To web_StringLen
            web_Temp = VBA.Mid$(Encoded, web_i, 1)

            If web_Temp = "+" And _
                (PlusAsSpace _
                Or EncodingMode = UrlEncodingMode.FormUrlEncoding _
                Or EncodingMode = UrlEncodingMode.QueryUrlEncoding) Then

                web_Temp = " "
            ElseIf web_Temp = "%" And web_StringLen >= web_i + 2 Then
                web_Temp = VBA.Mid$(Encoded, web_i + 1, 2)
                web_Temp = VBA.Chr$(VBA.CInt("&H" & web_Temp))

                web_i = web_i + 2
            End If

            ' TODO Handle non-ASCII characters

            web_Result = web_Result & web_Temp
        Next web_i

        UrlDecode = web_Result
    End If
End Function

'=======================================================
' Function: Base64Encode
' Purpose: Base64-encode text
'
' Description:
'   Windows: ANSI bytes through MSXML's bin.base64 node. Mac: printf |
'   openssl base64 in the shell. Line feeds are removed from the result.
'
' Parameters:
'   Text - the text to encode. Required.
'
' Returns:
'   String - the Base64 string
'
' Usage:
'   Auth = "Basic " & WebHelpers.Base64Encode(User & ":" & Pass)
'=======================================================
Public Function Base64Encode(Text As String) As String
    #If Mac Then
    Dim web_Command As String
    web_Command = "printf " & PrepareTextForPrintf(Text) & " | openssl base64"
    Base64Encode = executeInShell(web_Command).Output
    #Else
    Dim web_Bytes() As Byte

    web_Bytes = VBA.StrConv(Text, vbFromUnicode)
    Base64Encode = web_AnsiBytesToBase64(web_Bytes)
    #End If

    Base64Encode = VBA.Replace$(Base64Encode, vbLf, vbNullString)
End Function

'=======================================================
' Function: Base64Decode
' Purpose: Decode Base64-encoded text
'
' Description:
'   Adds missing "=" padding first (this writes back to the caller's
'   variable, since Encoded is ByRef). Windows: MSXML's bin.base64 node,
'   bytes read back as ANSI text. Mac: echo | openssl base64 -d.
'
' Parameters:
'   Encoded - the Base64 text to decode. Required.
'
' Returns:
'   String - the decoded text
'
' Usage:
'   Debug.Print WebHelpers.Base64Decode("SGVsbG8=")              ' -> Hello
'=======================================================
'@EntryPoint
Public Function Base64Decode(Encoded As Variant) As String
    ' Add trailing padding, if necessary
    If (VBA.Len(Encoded) Mod 4 > 0) Then
        Encoded = Encoded & VBA.Left$("====", 4 - (VBA.Len(Encoded) Mod 4))
    End If

    #If Mac Then
    Dim web_Command As String
    web_Command = "echo " & PrepareTextForShell(Encoded) & " | openssl base64 -d"
    Base64Decode = executeInShell(web_Command).Output
    #Else
    Dim web_XmlObj As Object
    Dim web_Node As Object

    Set web_XmlObj = CreateObject("MSXML2.DOMDocument")
    Set web_Node = web_XmlObj.createElement("b64")

    web_Node.DataType = "bin.base64"
    web_Node.Text = Encoded
    Base64Decode = VBA.StrConv(web_Node.nodeTypedValue, vbUnicode)

    Set web_Node = Nothing
    Set web_XmlObj = Nothing
    #End If
End Function

'=======================================================
' Function: ConvertFileToBase64
' Purpose: Read a file from disk and return its contents Base64-encoded
'
' Description:
'   Not part of upstream VBA-Web - a local addition. Loads the file with
'   ADODB.Stream (binary) and encodes it through a Microsoft.XMLDOM
'   bin.base64 element; line feeds are removed. If the load fails with
'   error 3002 (typically a file locked by another process), the file is
'   copied to %TEMP% under the same name and loaded from there; an
'   existing file of that name in %TEMP% is reused, not refreshed.
'   Runs under On Error Resume Next, so other failures return "" or a
'   partial result without raising. Windows only.
'
' Parameters:
'   strFilePath - full path of the file to encode. Required.
'
' Returns:
'   String - the file's bytes as one Base64 line
'
' Usage:
'   Payload("file") = WebHelpers.ConvertFileToBase64("C:\Docs\scan.pdf")
'=======================================================
Public Function ConvertFileToBase64(strFilePath As String) As String

    Const UseBinaryStreamType As Long = 1
    Dim NFName As String
    Dim streamInput As Object: Set streamInput = CreateObject("ADODB.Stream")
    Dim xmlDoc As Object: Set xmlDoc = CreateObject("Microsoft.XMLDOM")
    Dim xmlElem As Object: Set xmlElem = xmlDoc.createElement("tmp")
    On Error Resume Next
    streamInput.Open
    streamInput.Type = 1 'UseBinaryStreamType
    streamInput.OpenOptions = 4
    streamInput.LoadFromFile strFilePath
    If Err.Number = 3002 Then
        Dim FSO As Object
        Set FSO = VBA.CreateObject("Scripting.FileSystemObject")
        NFName = Environ("Temp") & "\" & GetFileName(strFilePath)
        If Not FSO.FileExists(NFName) Then FSO.CopyFile strFilePath, NFName
        Err.Clear
        streamInput.LoadFromFile NFName
    End If
    xmlElem.DataType = "bin.base64"
    xmlElem.nodeTypedValue = streamInput.Read
    ConvertFileToBase64 = Replace(xmlElem.Text, vbLf, "")
    
    Set streamInput = Nothing
    Set xmlDoc = Nothing
    Set xmlElem = Nothing
    
End Function

'=======================================================
' Sub: ConvertBase64ToFile
' Purpose: Decode a Base64 string and write the bytes to a file
'
' Description:
'   Not part of upstream VBA-Web - a local addition. Decodes through a
'   Microsoft.XMLDOM bin.base64 element and saves with ADODB.Stream,
'   creating or overwriting strFilePath. Windows only. Errors are not
'   trapped.
'
' Parameters:
'   strFilePath - full path of the file to write. Required.
'   strBase64   - the Base64 content. Required.
'
' Usage:
'   WebHelpers.ConvertBase64ToFile "C:\Docs\download.pdf", Response.Data("content")
'=======================================================
Public Sub ConvertBase64ToFile(strFilePath As String, strBase64 As String)

    Const UseBinaryStreamType As Long = 1
    Const SaveWillCreateOrOverwrite As Long = 2

    Dim streamOutput As Object: Set streamOutput = CreateObject("ADODB.Stream")
    Dim xmlDoc As Object: Set xmlDoc = CreateObject("Microsoft.XMLDOM")
    Dim xmlElem As Object: Set xmlElem = xmlDoc.createElement("tmp")
    
    xmlElem.DataType = "bin.base64"
    xmlElem.Text = strBase64
    streamOutput.Open
    streamOutput.Type = UseBinaryStreamType
    streamOutput.Write = xmlElem.nodeTypedValue
    streamOutput.SaveToFile strFilePath, SaveWillCreateOrOverwrite
    
    Set streamOutput = Nothing
    Set xmlDoc = Nothing
    Set xmlElem = Nothing
    
End Sub

'=======================================================
' Sub: RegisterConverter
' Purpose: Register a custom converter for request Body / response Content
'
' Description:
'   The converter is then used through WebFormat.Custom with
'   CustomRequestFormat / CustomResponseFormat. If the callbacks are
'   object methods, pass the object as Instance. If ParseCallback needs the
'   raw binary response (e.g. a file download) set ParseType = "Binary".
'   Callback signatures:
'     ConvertCallback: Function ...(Value As Variant) As String
'     ParseCallback:   Function ...(Value As String) As Object
'                      (or (Bytes As Variant) As Object for "Binary")
'
' Parameters:
'   Name            - converter name used as CustomRequestFormat /
'                     CustomResponseFormat. Required.
'   MediaType       - media type for the Content-Type and Accept headers.
'                     Required.
'   ConvertCallback - global or instance function name for converting.
'                     Required.
'   ParseCallback   - global or instance function name for parsing.
'                     Required.
'   Instance        - object whose methods are the callbacks.
'                     Default Nothing (callbacks are global functions).
'   ParseType       - "String" or "Binary" (pass the raw bytes to
'                     ParseCallback). Default "String".
'
' Usage:
'   ' 1. Global module functions (module CSVConverter)
'   WebHelpers.RegisterConverter "csv", "text/csv", _
'       "CSVConverter.ConvertToCSV", "CSVConverter.ParseCSV"
'   ' 2. Object instance functions
'   Dim Converter As New CSVConverterClass
'   WebHelpers.RegisterConverter "csv", "text/csv", _
'       "ConvertToCSV", "ParseCSV", Instance:=Converter
'   ' 3. Raw binary value to ParseCallback (module ImageConverter)
'   WebHelpers.RegisterConverter "image", "image/jpeg", _
'       "ImageConverter.ConvertToImage", "ImageConverter.ParseImage", _
'       ParseType:="Binary"
'=======================================================
'@EntryPoint
Public Sub RegisterConverter( _
    Name As String, MediaType As String, ConvertCallback As String, ParseCallback As String, _
    Optional Instance As Object, Optional ParseType As String = "String")

    Dim web_Converter As New Dictionary
    web_Converter("MediaType") = MediaType
    web_Converter("ConvertCallback") = ConvertCallback
    web_Converter("ParseCallback") = ParseCallback
    web_Converter("ParseType") = ParseType

    If Not Instance Is Nothing Then
        Set web_Converter("Instance") = Instance
    End If

    If web_pConverters Is Nothing Then: Set web_pConverters = New Dictionary
    Set web_pConverters(Name) = web_Converter
End Sub

'=======================================================
' Function: web_GetConverter
' Purpose: Look up a registered custom converter by name
'
' Description:
'   Raises 11002 - No matching converter has been registered. (If no
'   converter was ever registered, web_pConverters is Nothing and the
'   lookup raises error 91 instead.)
'
' Parameters:
'   web_CustomFormat - the converter name given to RegisterConverter.
'                      Required.
'
' Returns:
'   Dictionary - MediaType, ConvertCallback, ParseCallback, ParseType and
'                optionally Instance
'
' Usage:
'   Set web_Converter = web_GetConverter(CustomFormat)
'=======================================================
Private Function web_GetConverter(web_CustomFormat As String) As Dictionary
    If web_pConverters.Exists(web_CustomFormat) Then
        Set web_GetConverter = web_pConverters(web_CustomFormat)
    Else
        LogError "No matching converter has been registered for custom format: " & web_CustomFormat, _
            "WebHelpers.web_GetConverter", 11002
        Err.Raise 11002, "WebHelpers.web_GetConverter", _
            "No matching converter has been registered for custom format: " & web_CustomFormat
    End If
End Function

' ============================================= '
' 3. Url handling
' ============================================= '

'=======================================================
' Function: JoinUrl
' Purpose: Join two url parts with exactly one "/"
'
' Description:
'   Strips one leading "/" from RightSide and one trailing "/" from
'   LeftSide (writing back to the caller's variables, as they are ByRef),
'   then joins with "/" unless either side is empty.
'
' Parameters:
'   LeftSide  - the left part, e.g. the base url. Required.
'   RightSide - the right part, e.g. the resource. Required.
'
' Returns:
'   String - the joined url
'
' Usage:
'   Debug.Print WebHelpers.JoinUrl("a/", "/b")                   ' -> a/b
'   Debug.Print WebHelpers.JoinUrl("a", "b")                     ' -> a/b
'   Debug.Print WebHelpers.JoinUrl("a/", "b")                    ' -> a/b
'   Debug.Print WebHelpers.JoinUrl("a", "/b")                    ' -> a/b
'=======================================================
Public Function JoinUrl(LeftSide As String, RightSide As String) As String
    If Left$(RightSide, 1) = "/" Then
        RightSide = Right$(RightSide, Len(RightSide) - 1)
    End If
    If Right$(LeftSide, 1) = "/" Then
        LeftSide = Left$(LeftSide, Len(LeftSide) - 1)
    End If

    If LeftSide <> vbNullString And RightSide <> vbNullString Then
        JoinUrl = LeftSide & "/" & RightSide
    Else
        JoinUrl = LeftSide & RightSide
    End If
End Function

'=======================================================
' Function: GetUrlParts
' Purpose: Split a url into Protocol, Host, Port, Path, Querystring and Hash
'
' Description:
'   Windows: a cached htmlfile <a> element parses the url. Mac: a perl
'   URI::URL one-liner in the shell. "localhost:port/..." without a
'   protocol is handled specially, and Path always starts with "/".
'   Raises 11003 - Error while getting url parts.
'
' Parameters:
'   URL - the url to split. Required (on Mac a missing protocol is added
'         to the caller's variable, as it is ByRef).
'
' Returns:
'   Dictionary - Protocol, Host, Port, Path, Querystring, Hash
'
' Usage:
'   Set Parts = WebHelpers.GetUrlParts("https://www.google.com/a/b/c.html?a=1&b=2#hash")
'   ' -> Protocol "https", Host "www.google.com", Port "443",
'   '    Path "/a/b/c.html", Querystring "a=1&b=2", Hash "hash"
'   Set Parts = WebHelpers.GetUrlParts("localhost:3000/a/b/c")
'   ' -> Protocol "", Host "localhost", Port "3000", Path "/a/b/c",
'   '    Querystring "", Hash ""
'=======================================================
Public Function GetUrlParts(URL As String) As Dictionary
    Dim web_Parts As New Dictionary

    On Error GoTo web_ErrorHandling

    #If Mac Then
    ' Application.run perl script to parse url

    Dim web_AddedProtocol As Boolean
    Dim web_Command As String
    Dim web_Results As Variant
    Dim web_ResultPart As Variant
    Dim web_EqualsIndex As Long
    Dim web_Key As String
    Dim web_Value As String

    ' Add Protocol if missing
    If InStr(1, URL, "://") <= 0 Then
        web_AddedProtocol = True
        If InStr(1, URL, "//") = 1 Then
            URL = "http" & URL
        Else
            URL = "http://" & URL
        End If
    End If

    web_Command = "perl -e '{use URI::URL;" & vbNewLine & _
        "$url = new URI::URL """ & URL & """;" & vbNewLine & _
        "print ""Protocol="" . $url->scheme;" & vbNewLine & _
        "print "" | Host="" . $url->host;" & vbNewLine & _
        "print "" | Port="" . $url->port;" & vbNewLine & _
        "print "" | FullPath="" . $url->full_Path;" & vbNewLine & _
        "print "" | Hash="" . $url->frag;" & vbNewLine & _
        "}'"

    web_Results = Split(executeInShell(web_Command).Output, " | ")
    For Each web_ResultPart In web_Results
        web_EqualsIndex = InStr(1, web_ResultPart, "=")
        web_Key = Trim(VBA.Mid$(web_ResultPart, 1, web_EqualsIndex - 1))
        web_Value = Trim(VBA.Mid$(web_ResultPart, web_EqualsIndex + 1))

        If web_Key = "FullPath" Then
            ' For properly escaped Path and querystring, need to use full_Path
            ' But, need to split FullPath into Path...?Querystring
            Dim QueryIndex As Integer

            QueryIndex = InStr(1, web_Value, "?")
            If QueryIndex > 0 Then
                web_Parts.Add "Path", Mid$(web_Value, 1, QueryIndex - 1)
                web_Parts.Add "Querystring", Mid$(web_Value, QueryIndex + 1)
            Else
                web_Parts.Add "Path", web_Value
                web_Parts.Add "Querystring", vbNullString
            End If
        Else
            web_Parts.Add web_Key, web_Value
        End If
    Next web_ResultPart

    If web_AddedProtocol And web_Parts.Exists("Protocol") Then
        web_Parts("Protocol") = vbNullString
    End If
    #Else
    ' Create document/element is expensive, cache after creation
    If web_pDocumentHelper Is Nothing Or web_pElHelper Is Nothing Then
        Set web_pDocumentHelper = CreateObject("htmlfile")
        Set web_pElHelper = web_pDocumentHelper.createElement("a")
    End If

    web_pElHelper.href = URL
    web_Parts.Add "Protocol", Replace(web_pElHelper.protocol, ":", vbNullString, Count:=1)
    web_Parts.Add "Host", web_pElHelper.hostname
    web_Parts.Add "Port", web_pElHelper.port
    web_Parts.Add "Path", web_pElHelper.pathname
    web_Parts.Add "Querystring", Replace(web_pElHelper.Search, "?", vbNullString, Count:=1)
    web_Parts.Add "Hash", Replace(web_pElHelper.Hash, "#", vbNullString, Count:=1)
    #End If

    If web_Parts("Protocol") = "localhost" Then
        ' localhost:port/... was passed in without protocol
        Dim PathParts As Variant
        PathParts = Split(web_Parts("Path"), "/")

        web_Parts("Port") = PathParts(0)
        web_Parts("Protocol") = vbNullString
        web_Parts("Host") = "localhost"
        web_Parts("Path") = Replace(web_Parts("Path"), web_Parts("Port"), vbNullString, Count:=1)
    End If
    If Left$(web_Parts("Path"), 1) <> "/" Then
        web_Parts("Path") = "/" & web_Parts("Path")
    End If

    Set GetUrlParts = web_Parts
    Exit Function

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred while getting url parts" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    LogError web_ErrorDescription, "WebHelpers.GetUrlParts", 11003
    Err.Raise 11003, "WebHelpers.GetUrlParts", web_ErrorDescription
End Function

' ============================================= '
' 4. Object/Dictionary/Collection/Array helpers
' ============================================= '

'=======================================================
' Function: CloneDictionary
' Purpose: Make a shallow copy of a Dictionary
'
' Description:
'   Not a deep copy: child objects are copied by reference. Keys are
'   converted to String.
'
' Parameters:
'   Original - the Dictionary to copy. Required.
'
' Returns:
'   Dictionary - the clone
'
' Usage:
'   Set Copy = WebHelpers.CloneDictionary(Original)
'=======================================================
Public Function CloneDictionary(Original As Dictionary) As Dictionary
    Dim web_Key As Variant

    Set CloneDictionary = New Dictionary
    For Each web_Key In Original.keys
        CloneDictionary.Add VBA.CStr(web_Key), Original(web_Key)
    Next web_Key
End Function

'=======================================================
' Function: CloneCollection
' Purpose: Make a shallow copy of a Collection
'
' Description:
'   Not a deep copy: child objects are copied by reference. Keys are not
'   transferred to the clone.
'
' Parameters:
'   Original - the Collection to copy. Required.
'
' Returns:
'   Collection - the clone
'
' Usage:
'   Set Copy = WebHelpers.CloneCollection(Original)
'=======================================================
Public Function CloneCollection(Original As Collection) As Collection
    Dim web_Item As Variant

    Set CloneCollection = New Collection
    For Each web_Item In Original
        CloneCollection.Add web_Item
    Next web_Item
End Function

'=======================================================
' Function: CreateKeyValue
' Purpose: Create a Key-Value pair as a Dictionary
'
' Description:
'   Used for the Cookies, Headers and QuerystringParams collections of
'   WebRequest / WebResponse.
'
' Parameters:
'   Key   - the key. Required.
'   Value - the value. Required.
'
' Returns:
'   Dictionary - {"Key": Key, "Value": Value}
'
' Usage:
'   KeyValues.Add WebHelpers.CreateKeyValue("abc", 123)
'   ' -> {"Key": "abc", "Value": 123}
'=======================================================
Public Function CreateKeyValue(Key As String, Value As Variant) As Dictionary
    Dim web_KeyValue As Dictionary
    Set web_KeyValue = New Dictionary
    web_KeyValue.Add "Key", Key
    web_KeyValue.Add "Value", Value
    '    web_KeyValue("Key") = Key
    '    web_KeyValue("Value") = Value
    Set CreateKeyValue = web_KeyValue
End Function

'=======================================================
' Function: FindInKeyValues
' Purpose: Get the value for a key from a Collection of KeyValues
'
' Parameters:
'   KeyValues - Collection of KeyValue Dictionaries. Required.
'   Key       - the key to find. Required.
'
' Returns:
'   Variant - the value of the first matching KeyValue, or Empty if none
'
' Usage:
'   KeyValues.Add WebHelpers.CreateKeyValue("abc", 123)
'   Debug.Print WebHelpers.FindInKeyValues(KeyValues, "abc")     ' -> 123
'   Debug.Print IsEmpty(WebHelpers.FindInKeyValues(KeyValues, "x")) ' -> True
'=======================================================
'@EntryPoint
Public Function FindInKeyValues(KeyValues As Collection, Key As Variant) As Variant
    Dim web_KeyValue As Dictionary

    For Each web_KeyValue In KeyValues
        If web_KeyValue("Key") = Key Then
            FindInKeyValues = web_KeyValue("Value")
            Exit Function
        End If
    Next web_KeyValue
End Function

'=======================================================
' Sub: AddOrReplaceInKeyValues
' Purpose: Add a KeyValue to a Collection, or replace it in place if the key exists
'
' Description:
'   A found key is replaced at the same position; a new key is appended.
'   (Upstream documented a Variant return; it is a Sub and returns
'   nothing.)
'
' Parameters:
'   KeyValues - Collection of KeyValue Dictionaries. Required.
'   Key       - the key to add or replace. Required.
'   Value     - the new value. Required.
'
' Usage:
'   KeyValues.Add WebHelpers.CreateKeyValue("a", 123)
'   KeyValues.Add WebHelpers.CreateKeyValue("b", 456)
'   WebHelpers.AddOrReplaceInKeyValues KeyValues, "b", "abc"   ' replaced
'   WebHelpers.AddOrReplaceInKeyValues KeyValues, "d", "def"   ' appended
'   ' -> [{"Key":"a","Value":123},{"Key":"b","Value":"abc"},{"Key":"d","Value":"def"}]
'=======================================================
Public Sub AddOrReplaceInKeyValues(KeyValues As Collection, Key As Variant, Value As Variant)
    Dim web_KeyValue As Dictionary
    Dim web_Index As Long
    Dim web_NewKeyValue As Dictionary

    Set web_NewKeyValue = CreateKeyValue(CStr(Key), Value)

    web_Index = 1
    For Each web_KeyValue In KeyValues
        If web_KeyValue("Key") = Key Then
            ' Replace existing
            KeyValues.Remove web_Index

            If KeyValues.Count = 0 Then
                KeyValues.Add web_NewKeyValue
            ElseIf web_Index > KeyValues.Count Then
                KeyValues.Add web_NewKeyValue, After:=web_Index - 1
            Else
                KeyValues.Add web_NewKeyValue, Before:=web_Index
            End If
            Exit Sub
        End If

        web_Index = web_Index + 1
    Next web_KeyValue

    ' Add
    KeyValues.Add web_NewKeyValue
End Sub

' ============================================= '
' 5. Request preparation / handling
' ============================================= '

'=======================================================
' Function: FormatToMediaType
' Purpose: Get the media type for a WebFormat or custom format
'
' Parameters:
'   Format       - the WebFormat. Required.
'   CustomFormat - name of a registered converter, needed when
'                  Format = Custom. Default "".
'
' Returns:
'   String - e.g. "application/json", "application/xml",
'            "application/x-www-form-urlencoded;charset=UTF-8",
'            the converter's MediaType, or "text/plain"
'
' Usage:
'   Request.ContentType = WebHelpers.FormatToMediaType(WebFormat.Json)
'=======================================================
Public Function FormatToMediaType(Format As WebFormat, Optional CustomFormat As String) As String
    Select Case Format
        Case WebFormat.FormUrlEncoded
            FormatToMediaType = "application/x-www-form-urlencoded;charset=UTF-8"
        Case WebFormat.JSON
            FormatToMediaType = "application/json"
        Case WebFormat.XML
            FormatToMediaType = "application/xml"
        Case WebFormat.CUSTOM
            FormatToMediaType = web_GetConverter(CustomFormat)("MediaType")
        Case Else
            FormatToMediaType = "text/plain"
    End Select
End Function

'=======================================================
' Function: MethodToName
' Purpose: Get the HTTP method name for a WebMethod
'
' Parameters:
'   Method - the WebMethod. Required.
'
' Returns:
'   String - "GET", "POST", "PUT", "DELETE", "PATCH" or "HEAD"
'
' Usage:
'   Debug.Print WebHelpers.MethodToName(WebMethod.HttpPost)      ' -> POST
'=======================================================
Public Function MethodToName(Method As WebMethod) As String
    Select Case Method
        Case WebMethod.HttpDelete
            MethodToName = "DELETE"
        Case WebMethod.HttpPut
            MethodToName = "PUT"
        Case WebMethod.HttpPatch
            MethodToName = "PATCH"
        Case WebMethod.HttpPost
            MethodToName = "POST"
        Case WebMethod.HttpGet
            MethodToName = "GET"
        Case WebMethod.HttpHead
            MethodToName = "HEAD"
    End Select
End Function

' ============================================= '
' 6. Timing
' ============================================= '

'=======================================================
' Sub: OnTimeoutTimerExpired
' Purpose: Internal - handle an async request's timeout timer expiring
'
' Description:
'   Called by the async timeout timer (Application.OnTime). Looks the
'   request up in AsyncRequests and calls TimedOut on its async wrapper
'   (late-bound; WebAsyncWrapper is not in this project).
'
' Parameters:
'   web_RequestId - id of the request in AsyncRequests. Required.
'
' Usage:
'   WebHelpers.OnTimeoutTimerExpired RequestId
'=======================================================
'@EntryPoint
Public Sub OnTimeoutTimerExpired(web_RequestId As String)
    '@Ignore UnassignedVariableUsage
    If Not AsyncRequests Is Nothing Then
        '@Ignore UnassignedVariableUsage
        If AsyncRequests.Exists(web_RequestId) Then
            Dim web_AsyncWrapper As Object
            '@Ignore UnassignedVariableUsage
            Set web_AsyncWrapper = AsyncRequests(web_RequestId)
            web_AsyncWrapper.TimedOut
        End If
    End If
End Sub

' ============================================= '
' 7. Mac
' ============================================= '

'=======================================================
' Sub: executeInShell
' Purpose: Internal, Mac only - run a shell command and capture its output
'
' Description:
'   Upstream this is Function ExecuteInShell(...) As ShellResult, reading
'   the command's output through popen/fread and its exit code through
'   pclose. In this copy it has been turned into a Sub while its Mac body
'   still assigns executeInShell.Output / .ExitCode and uses Exit
'   Function, so the Mac branch cannot compile; on Windows the body is
'   compiled out and the Sub does nothing. Every caller sits in a
'   #If Mac branch.
'
' Parameters:
'   web_Command - the shell command to run. Required.
'
' Usage:
'   ' (Mac, upstream form) Output = ExecuteInShell("openssl version").Output
'=======================================================
'@EntryPoint
Public Sub executeInShell(web_Command As String)
    #If Mac Then
    #If VBA7 Then
    Dim web_File As LongPtr
    #Else
    Dim web_File As Long
    #End If

    Dim web_Chunk As String
    Dim web_Read As Long

    On Error GoTo web_Cleanup

    web_File = web_popen(web_Command, "r")

    If web_File = 0 Then
        ' TODO Investigate why this could happen and what should be done if it happens
        Exit Function
    End If

    Do While web_feof(web_File) = 0
        web_Chunk = VBA.Space$(50)
        web_Read = CLng(web_fread(web_Chunk, 1, Len(web_Chunk) - 1, web_File))
        If web_Read > 0 Then
            web_Chunk = VBA.Left$(web_Chunk, web_Read)
            executeInShell.Output = executeInShell.Output & web_Chunk
        End If
    Loop

web_Cleanup:

    executeInShell.ExitCode = CLng(web_pclose(web_File))
    #End If
End Sub

'=======================================================
' Function: PrepareTextForShell
' Purpose: Internal - quote and escape text for a bash command line
'
' Description:
'   Escapes \, `, $, % and ", wraps the text in "...", and replaces ! with
'   '!' (reserved in bash), guarding a ! at the start or end.
'
' Parameters:
'   web_Text - the text to prepare. Required.
'
' Returns:
'   String - the quoted, escaped text
'
' Usage:
'   Cmd = "echo " & WebHelpers.PrepareTextForShell(Text) & " | openssl base64 -d"
'=======================================================
Public Function PrepareTextForShell(ByVal web_Text As String) As String
    ' Escape special characters (except for !)
    web_Text = VBA.Replace(web_Text, "\", "\\")
    web_Text = VBA.Replace(web_Text, "`", "\`")
    web_Text = VBA.Replace(web_Text, "$", "\$")
    web_Text = VBA.Replace(web_Text, "%", "\%")
    web_Text = VBA.Replace(web_Text, """", "\""")

    ' Wrap in quotes
    web_Text = """" & web_Text & """"

    ' Escape !
    web_Text = VBA.Replace(web_Text, "!", """'!'""")

    ' Guard for ! at beginning or end (""'!'"..." or "..."'!'"" -> '!'"..." or "..."'!')
    If VBA.Left$(web_Text, 3) = """""'" Then
        web_Text = VBA.Right$(web_Text, VBA.Len(web_Text) - 2)
    End If
    If VBA.Right$(web_Text, 3) = "'""""" Then
        web_Text = VBA.Left$(web_Text, VBA.Len(web_Text) - 2)
    End If

    PrepareTextForShell = web_Text
End Function

'=======================================================
' Function: PrepareTextForPrintf
' Purpose: Internal - quote and escape text for use with printf
'
' Description:
'   As PrepareTextForShell, but % becomes %% (the printf argument marker)
'   instead of \%.
'
' Parameters:
'   web_Text - the text to prepare. Required.
'
' Returns:
'   String - the quoted, escaped text
'
' Usage:
'   Cmd = "printf " & WebHelpers.PrepareTextForPrintf(Text) & " | openssl base64"
'=======================================================
'@EntryPoint
Public Function PrepareTextForPrintf(ByVal web_Text As String) As String
    ' Escape special characters (except for !)
    web_Text = VBA.Replace(web_Text, "\", "\\")
    web_Text = VBA.Replace(web_Text, "`", "\`")
    web_Text = VBA.Replace(web_Text, "$", "\$")
    web_Text = VBA.Replace(web_Text, "%", "%%")
    web_Text = VBA.Replace(web_Text, """", "\""")

    ' Wrap in quotes
    web_Text = """" & web_Text & """"

    ' Escape !
    web_Text = VBA.Replace(web_Text, "!", """'!'""")

    ' Guard for ! at beginning or end (""'!'"..." or "..."'!'"" -> '!'"..." or "..."'!')
    If VBA.Left$(web_Text, 3) = """""'" Then
        web_Text = VBA.Right$(web_Text, VBA.Len(web_Text) - 2)
    End If
    If VBA.Right$(web_Text, 3) = "'""""" Then
        web_Text = VBA.Left$(web_Text, VBA.Len(web_Text) - 2)
    End If

    PrepareTextForPrintf = web_Text
End Function

' ============================================= '
' 8. Cryptography
' ============================================= '

'=======================================================
' Function: HMACSHA1
' Purpose: Compute the HMAC of text with a secret using SHA-1
'
' Description:
'   Windows: late-bound System.Security.Cryptography.HMACSHA1 (.NET
'   Framework). Mac: openssl dgst -sha1 -hmac. Text and secret are taken
'   as ANSI bytes.
'   Reference: http://stackoverflow.com/questions/8246340/does-vba-have-a-hash-hmac
'
' Parameters:
'   Text   - the text to sign. Required.
'   Secret - the key. Required.
'   Format - "Hex" or "Base64" encoding of the result. Default "Hex".
'
' Returns:
'   String - the HMAC-SHA1
'
' Usage:
'   Debug.Print WebHelpers.HMACSHA1("Howdy!", "Secret")
'   ' -> c8fdf74a9d62aa41ac8136a1af471cec028fb157
'=======================================================
'@EntryPoint
Public Function HMACSHA1(Text As String, Secret As String, Optional Format As String = "Hex") As String
    #If Mac Then
    Dim web_Command As String
    web_Command = "printf " & PrepareTextForPrintf(Text) & " | openssl dgst -sha1 -hmac " & PrepareTextForShell(Secret)

    If Format = "Base64" Then
        web_Command = web_Command & " -binary | openssl enc -base64"
    End If

    HMACSHA1 = VBA.Replace(executeInShell(web_Command).Output, vbLf, vbNullString)
    #Else
    Dim web_Crypto As Object
    Dim web_TextBytes() As Byte
    Dim web_SecretBytes() As Byte
    Dim web_Bytes() As Byte

    web_TextBytes = VBA.StrConv(Text, vbFromUnicode)
    web_SecretBytes = VBA.StrConv(Secret, vbFromUnicode)

    Set web_Crypto = CreateObject("System.Security.Cryptography.HMACSHA1")
    web_Crypto.Key = web_SecretBytes
    web_Bytes = web_Crypto.ComputeHash_2(web_TextBytes)

    Select Case Format
        Case "Base64"
            HMACSHA1 = web_AnsiBytesToBase64(web_Bytes)
        Case Else
            HMACSHA1 = web_AnsiBytesToHex(web_Bytes)
    End Select
    #End If
End Function

'=======================================================
' Function: HMACSHA256
' Purpose: Compute the HMAC of text with a secret using SHA-256
'
' Description:
'   Windows: late-bound System.Security.Cryptography.HMACSHA256 (.NET
'   Framework). Mac: openssl dgst -sha256 -hmac. Text and secret are taken
'   as ANSI bytes.
'
' Parameters:
'   Text   - the text to sign. Required.
'   Secret - the key. Required.
'   Format - "Hex" or "Base64" encoding of the result. Default "Hex".
'
' Returns:
'   String - the HMAC-SHA256
'
' Usage:
'   Debug.Print WebHelpers.HMACSHA256("Howdy!", "Secret")        ' -> fb5d65...
'=======================================================
'@EntryPoint
Public Function HMACSHA256(Text As String, Secret As String, Optional Format As String = "Hex") As String
    #If Mac Then
    Dim web_Command As String
    web_Command = "printf " & PrepareTextForPrintf(Text) & " | openssl dgst -sha256 -hmac " & PrepareTextForShell(Secret)

    If Format = "Base64" Then
        web_Command = web_Command & " -binary | openssl enc -base64"
    End If

    HMACSHA256 = VBA.Replace(executeInShell(web_Command).Output, vbLf, vbNullString)
    #Else
    Dim web_Crypto As Object
    Dim web_TextBytes() As Byte
    Dim web_SecretBytes() As Byte
    Dim web_Bytes() As Byte

    web_TextBytes = VBA.StrConv(Text, vbFromUnicode)
    web_SecretBytes = VBA.StrConv(Secret, vbFromUnicode)

    Set web_Crypto = CreateObject("System.Security.Cryptography.HMACSHA256")
    web_Crypto.Key = web_SecretBytes
    web_Bytes = web_Crypto.ComputeHash_2(web_TextBytes)

    Select Case Format
        Case "Base64"
            HMACSHA256 = web_AnsiBytesToBase64(web_Bytes)
        Case Else
            HMACSHA256 = web_AnsiBytesToHex(web_Bytes)
    End Select
    #End If
End Function

'=======================================================
' Function: MD5
' Purpose: Compute the MD5 hash of text
'
' Description:
'   Windows: late-bound System.Security.Cryptography.MD5CryptoServiceProvider
'   (.NET Framework). Mac: openssl dgst -md5. Text is taken as ANSI bytes.
'   Reference: http://www.di-mgt.com.au/src/basMD5.bas.html
'
' Parameters:
'   Text   - the text to hash. Required.
'   Format - "Hex" or "Base64" encoding of the result. Default "Hex".
'
' Returns:
'   String - the MD5 hash
'
' Usage:
'   Debug.Print WebHelpers.MD5("Howdy!")
'   ' -> 7105f32280940271293ee00ac97da5a7
'=======================================================
'@EntryPoint
Public Function MD5(Text As String, Optional Format As String = "Hex") As String
    #If Mac Then
    Dim web_Command As String
    web_Command = "printf " & PrepareTextForPrintf(Text) & " | openssl dgst -md5"

    If Format = "Base64" Then
        web_Command = web_Command & " -binary | openssl enc -base64"
    End If

    MD5 = VBA.Replace(executeInShell(web_Command).Output, vbLf, vbNullString)
    #Else
    Dim web_Crypto As Object
    Dim web_TextBytes() As Byte
    Dim web_Bytes() As Byte

    web_TextBytes = VBA.StrConv(Text, vbFromUnicode)

    Set web_Crypto = CreateObject("System.Security.Cryptography.MD5CryptoServiceProvider")
    web_Bytes = web_Crypto.ComputeHash_2(web_TextBytes)

    Select Case Format
        Case "Base64"
            MD5 = web_AnsiBytesToBase64(web_Bytes)
        Case Else
            MD5 = web_AnsiBytesToHex(web_Bytes)
    End Select
    #End If
End Function

'=======================================================
' Function: CreateNonce
' Purpose: Create a random alphanumeric nonce (0-9a-zA-Z)
'
' Description:
'   Uses VBA.Rnd after Randomize, so it is not cryptographically strong.
'   (The character set contains "I" twice and the last character "Z" is
'   never picked - upstream quirks.)
'
' Parameters:
'   NonceLength - number of characters. Default 32.
'
' Returns:
'   String - the randomly generated nonce
'
' Usage:
'   Nonce = WebHelpers.CreateNonce()          ' 32 characters
'   Nonce = WebHelpers.CreateNonce(16)
'=======================================================
Public Function CreateNonce(Optional NonceLength As Integer = 32) As String
    Dim web_Str As String
    Dim web_Count As Integer
    Dim web_Result As String
    Dim web_Random As Integer

    web_Str = "0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUIVWXYZ"
    web_Result = vbNullString

    VBA.Randomize
    For web_Count = 1 To NonceLength
        web_Random = VBA.Int(((VBA.Len(web_Str) - 1) * VBA.Rnd) + 1)
        web_Result = web_Result & VBA.Mid$(web_Str, web_Random, 1)
    Next
    CreateNonce = web_Result
End Function

'=======================================================
' Function: StringToAnsiBytes
' Purpose: Internal - convert a string to ANSI bytes
'
' Description:
'   Takes the low byte of each UTF-16 character, so characters above 255
'   are truncated. An empty string gives an uninitialised array.
'
' Parameters:
'   web_Text - the text to convert. Required.
'
' Returns:
'   Byte() - one byte per character
'
' Usage:
'   Bytes = WebHelpers.StringToAnsiBytes("abc")
'=======================================================
Public Function StringToAnsiBytes(web_Text As String) As Byte()
    Dim web_Bytes() As Byte
    Dim web_AnsiBytes() As Byte
    Dim web_ByteIndex As Long
    Dim web_AnsiIndex As Long

    If VBA.Len(web_Text) > 0 Then
        ' Take first byte from unicode bytes
        ' VBA.Int is used for floor instead of round
        web_Bytes = web_Text
        ReDim web_AnsiBytes(VBA.Int(UBound(web_Bytes) / 2))

        web_AnsiIndex = LBound(web_Bytes)
        For web_ByteIndex = LBound(web_Bytes) To UBound(web_Bytes) Step 2
            web_AnsiBytes(web_AnsiIndex) = web_Bytes(web_ByteIndex)
            web_AnsiIndex = web_AnsiIndex + 1
        Next web_ByteIndex
    End If

    StringToAnsiBytes = web_AnsiBytes
End Function

#If Mac Then
#Else
'=======================================================
' Function: web_AnsiBytesToBase64
' Purpose: Base64-encode a byte array (Windows only)
'
' Description:
'   Uses an MSXML2.DOMDocument bin.base64 node. MSXML wraps long output
'   with line feeds; callers remove them where it matters.
'
' Parameters:
'   web_Bytes - the bytes to encode. Required.
'
' Returns:
'   Variant (String) - the Base64 text
'
' Usage:
'   Base64Encode = web_AnsiBytesToBase64(web_Bytes)
'=======================================================
Private Function web_AnsiBytesToBase64(web_Bytes() As Byte) As String
    ' Use XML to convert to Base64
    Dim web_XmlObj As Object
    Dim web_Node As Object

    Set web_XmlObj = CreateObject("MSXML2.DOMDocument")
    Set web_Node = web_XmlObj.createElement("b64")

    web_Node.DataType = "bin.base64"
    web_Node.nodeTypedValue = web_Bytes
    web_AnsiBytesToBase64 = web_Node.Text

    Set web_Node = Nothing
    Set web_XmlObj = Nothing
End Function

'=======================================================
' Function: web_AnsiBytesToHex
' Purpose: Convert a byte array to lower-case hex (Windows only)
'
' Parameters:
'   web_Bytes - the bytes to convert. Required.
'
' Returns:
'   Variant (String) - two hex digits per byte
'
' Usage:
'   HMACSHA1 = web_AnsiBytesToHex(web_Bytes)
'=======================================================
Private Function web_AnsiBytesToHex(web_Bytes() As Byte) As String
    Dim web_i As Long
    For web_i = LBound(web_Bytes) To UBound(web_Bytes)
        web_AnsiBytesToHex = web_AnsiBytesToHex & VBA.LCase$(VBA.Right$("0" & VBA.Hex$(web_Bytes(web_i)), 2))
    Next web_i
End Function
#End If

' ============================================= '
' 9. Converters
' ============================================= '

'=======================================================
' Function: web_GetUrlEncodedKeyValue
' Purpose: Build one url-encoded key=value pair
'
' Description:
'   Booleans become lower-case true/false, dates ISO 8601 (ConvertToIso),
'   and decimals use "." whatever the regional settings; then key and
'   value are url-encoded.
'
' Parameters:
'   Key          - the key. Required.
'   Value        - the value (converted in place, as it is ByRef).
'                  Required.
'   EncodingMode - UrlEncodingMode to apply. Default FormUrlEncoding.
'
' Returns:
'   String - "key=value", encoded
'
' Usage:
'   Pair = web_GetUrlEncodedKeyValue("a", True)                 ' -> a=true
'=======================================================
Private Function web_GetUrlEncodedKeyValue(Key As Variant, Value As Variant, Optional EncodingMode As UrlEncodingMode = UrlEncodingMode.FormUrlEncoding) As String
    Select Case VBA.VarType(Value)
        Case VBA.vbBoolean
            ' Convert boolean to lowercase
            If Value Then
                Value = "true"
            Else
                Value = "false"
            End If
        Case VBA.vbDate
            ' Use region invariant date (ISO-8601)
            Value = WebHelpers.ConvertToIso(CDate(Value))
        Case VBA.vbDecimal, VBA.vbSingle, VBA.vbDouble, VBA.vbCurrency
            ' Use region invariant number encoding ("." for decimal separator)
            Value = VBA.Replace(VBA.CStr(Value), ",", ".")
    End Select

    ' Url encode key and value (using + for spaces)
    web_GetUrlEncodedKeyValue = UrlEncode(Key, EncodingMode:=EncodingMode) & "=" & UrlEncode(Value, EncodingMode:=EncodingMode)
End Function

''
' VBA-JSON v2.3.1
'
' JSON Converter for VBA
'
' Errors:
' 10001 - JSON parse error
'
' @class JsonConverter
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
'
' Based originally on vba-json (with extensive changes)
' BSD license included below
'
' JSONLib, http://code.google.com/p/vba-json/
'
' Copyright (c) 2013, Ryo Yokoyama
' All rights reserved.
'
' Redistribution and use in source and binary forms, with or without
' modification, are permitted provided that the following conditions are met:
'     * Redistributions of source code must retain the above copyright
'       notice, this list of conditions and the following disclaimer.
'     * Redistributions in binary form must reproduce the above copyright
'       notice, this list of conditions and the following disclaimer in the
'       documentation and/or other materials provided with the distribution.
'     * Neither the name of the <organization> nor the
'       names of its contributors may be used to endorse or promote products
'       derived from this software without specific prior written permission.
'
' THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
' ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
' WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
' DISCLAIMED. IN NO EVENT SHALL <COPYRIGHT HOLDER> BE LIABLE FOR ANY
' DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
' (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
' LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
' ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
' (INCLUDING NEGLIGENCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
' SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

' (Declarations moved to top)

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Function: ParseJson
' Purpose: Parse a JSON string to a Dictionary (object) or Collection (array)
'
' Description:
'   VBA-JSON. vbCr, vbLf and vbTab are removed before parsing - also from
'   inside string values. Behaviour is tuned by JsonOptions
'   (UseDoubleForLargeNumbers, AllowUnquotedKeys).
'   Raises 10001 - JSON parse error, with a message pointing at the
'   position of the problem.
'
' Parameters:
'   jsonString - the JSON text to parse. Required.
'
' Returns:
'   Object - Dictionary or Collection
'
' Usage:
'   Set Data = WebHelpers.ParseJson("{""a"":1,""b"":[1,2]}")
'   Debug.Print Data("b")(2)                                     ' -> 2
'=======================================================
Public Function ParseJson(ByVal jsonString As String) As Object
    Dim json_Index As Long
    json_Index = 1

    ' Remove vbCr, vbLf, and vbTab from json_String
    jsonString = VBA.Replace(VBA.Replace(VBA.Replace(jsonString, VBA.vbCr, vbNullString), VBA.vbLf, vbNullString), VBA.vbTab, vbNullString)

    json_SkipSpaces jsonString, json_Index
    Select Case VBA.Mid$(jsonString, json_Index, 1)
        Case "{"
            Set ParseJson = json_ParseObject(jsonString, json_Index)
        Case "["
            Set ParseJson = json_ParseArray(jsonString, json_Index)
        Case Else
            ' Error: Invalid JSON string
            Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(jsonString, json_Index, "Expecting '{' or '['")
    End Select
End Function

'=======================================================
' Function: ConvertToJson
' Purpose: Convert a Dictionary, Collection, Array or value to a JSON string
'
' Description:
'   VBA-JSON. Dates become ISO 8601 strings, Null becomes null, 1D and
'   2D arrays become (nested) arrays. Inside objects, Empty/Nothing values
'   are left out; inside arrays/collections they become null. Strings
'   that look like numbers longer than 15 digits are written as numbers
'   unless JsonOptions.UseDoubleForLargeNumbers is set.
'
' Parameters:
'   JsonValue               - Dictionary, Collection, Array or value.
'                             Required.
'   Whitespace              - "pretty" print: the number of spaces per
'                             indentation (Integer) or the string to
'                             indent with. Default missing (compact).
'   json_CurrentIndentation - internal: current indentation depth during
'                             recursion. Default 0.
'
' Returns:
'   String - the JSON text
'
' Usage:
'   Body = WebHelpers.ConvertToJson(Data)
'   Debug.Print WebHelpers.ConvertToJson(Data, Whitespace:=2)   ' pretty
'=======================================================
Public Function ConvertToJson(ByVal JsonValue As Variant, Optional ByVal Whitespace As Variant, Optional ByVal json_CurrentIndentation As Long = 0) As String
    Dim json_Buffer As String
    Dim json_BufferPosition As Long
    Dim json_BufferLength As Long
    Dim json_Index As Long
    Dim json_LBound As Long
    Dim json_UBound As Long
    Dim json_IsFirstItem As Boolean
    Dim json_Index2D As Long
    Dim json_LBound2D As Long
    Dim json_UBound2D As Long
    Dim json_IsFirstItem2D As Boolean
    Dim json_Key As Variant
    Dim json_Value As Variant
    Dim json_DateStr As String
    Dim json_Converted As String
    Dim json_SkipItem As Boolean
    Dim json_PrettyPrint As Boolean
    Dim json_Indentation As String
    Dim json_InnerIndentation As String

    json_LBound = -1
    json_UBound = -1
    json_IsFirstItem = True
    json_LBound2D = -1
    json_UBound2D = -1
    json_IsFirstItem2D = True
    json_PrettyPrint = Not IsMissing(Whitespace)

    Select Case VBA.VarType(JsonValue)
        Case VBA.vbNull
            ConvertToJson = "null"
        Case VBA.vbDate
            ' Date
            json_DateStr = ConvertToIso(VBA.CDate(JsonValue))

            ConvertToJson = """" & json_DateStr & """"
        Case VBA.vbString
            ' String (or large number encoded as string)
            If Not JsonOptions.UseDoubleForLargeNumbers And json_StringIsLargeNumber(JsonValue) Then
                ConvertToJson = JsonValue
            Else
                ConvertToJson = """" & json_Encode(JsonValue) & """"
            End If
        Case VBA.vbBoolean
            If JsonValue Then
                ConvertToJson = "true"
            Else
                ConvertToJson = "false"
            End If
        Case VBA.vbArray To VBA.vbArray + VBA.vbByte
            If json_PrettyPrint Then
                If VBA.VarType(Whitespace) = VBA.vbString Then
                    json_Indentation = VBA.String$(json_CurrentIndentation + 1, Whitespace)
                    json_InnerIndentation = VBA.String$(json_CurrentIndentation + 2, Whitespace)
                Else
                    json_Indentation = VBA.Space$((json_CurrentIndentation + 1) * Whitespace)
                    json_InnerIndentation = VBA.Space$((json_CurrentIndentation + 2) * Whitespace)
                End If
            End If

            ' Array
            json_BufferAppend json_Buffer, "[", json_BufferPosition, json_BufferLength

            On Error Resume Next

            json_LBound = LBound(JsonValue, 1)
            json_UBound = UBound(JsonValue, 1)
            json_LBound2D = LBound(JsonValue, 2)
            json_UBound2D = UBound(JsonValue, 2)

            If json_LBound >= 0 And json_UBound >= 0 Then
                For json_Index = json_LBound To json_UBound
                    If json_IsFirstItem Then
                        json_IsFirstItem = False
                    Else
                        ' Append comma to previous line
                        json_BufferAppend json_Buffer, ",", json_BufferPosition, json_BufferLength
                    End If

                    If json_LBound2D >= 0 And json_UBound2D >= 0 Then
                        ' 2D Array
                        If json_PrettyPrint Then
                            json_BufferAppend json_Buffer, vbNewLine, json_BufferPosition, json_BufferLength
                        End If
                        json_BufferAppend json_Buffer, json_Indentation & "[", json_BufferPosition, json_BufferLength

                        For json_Index2D = json_LBound2D To json_UBound2D
                            If json_IsFirstItem2D Then
                                json_IsFirstItem2D = False
                            Else
                                json_BufferAppend json_Buffer, ",", json_BufferPosition, json_BufferLength
                            End If

                            json_Converted = ConvertToJson(JsonValue(json_Index, json_Index2D), Whitespace, json_CurrentIndentation + 2)

                            ' For Arrays/Collections, undefined (Empty/Nothing) is treated as null
                            If json_Converted = vbNullString Then
                                ' (nest to only check if converted = vbnullstring)
                                If json_IsUndefined(JsonValue(json_Index, json_Index2D)) Then
                                    json_Converted = "null"
                                End If
                            End If

                            If json_PrettyPrint Then
                                json_Converted = vbNewLine & json_InnerIndentation & json_Converted
                            End If

                            json_BufferAppend json_Buffer, json_Converted, json_BufferPosition, json_BufferLength
                        Next json_Index2D

                        If json_PrettyPrint Then
                            json_BufferAppend json_Buffer, vbNewLine, json_BufferPosition, json_BufferLength
                        End If

                        json_BufferAppend json_Buffer, json_Indentation & "]", json_BufferPosition, json_BufferLength
                        json_IsFirstItem2D = True
                    Else
                        ' 1D Array
                        json_Converted = ConvertToJson(JsonValue(json_Index), Whitespace, json_CurrentIndentation + 1)

                        ' For Arrays/Collections, undefined (Empty/Nothing) is treated as null
                        If json_Converted = vbNullString Then
                            ' (nest to only check if converted = vbnullstring)
                            If json_IsUndefined(JsonValue(json_Index)) Then
                                json_Converted = "null"
                            End If
                        End If

                        If json_PrettyPrint Then
                            json_Converted = vbNewLine & json_Indentation & json_Converted
                        End If

                        json_BufferAppend json_Buffer, json_Converted, json_BufferPosition, json_BufferLength
                    End If
                Next json_Index
            End If

            On Error GoTo 0

            If json_PrettyPrint Then
                json_BufferAppend json_Buffer, vbNewLine, json_BufferPosition, json_BufferLength

                If VBA.VarType(Whitespace) = VBA.vbString Then
                    json_Indentation = VBA.String$(json_CurrentIndentation, Whitespace)
                Else
                    json_Indentation = VBA.Space$(json_CurrentIndentation * Whitespace)
                End If
            End If

            json_BufferAppend json_Buffer, json_Indentation & "]", json_BufferPosition, json_BufferLength

            ConvertToJson = json_BufferToString(json_Buffer, json_BufferPosition)

            ' Dictionary or Collection
        Case VBA.vbObject
            If json_PrettyPrint Then
                If VBA.VarType(Whitespace) = VBA.vbString Then
                    json_Indentation = VBA.String$(json_CurrentIndentation + 1, Whitespace)
                Else
                    json_Indentation = VBA.Space$((json_CurrentIndentation + 1) * Whitespace)
                End If
            End If

            ' Dictionary
            If VBA.TypeName(JsonValue) = "Dictionary" Then
                json_BufferAppend json_Buffer, "{", json_BufferPosition, json_BufferLength
                For Each json_Key In JsonValue.keys
                    ' For Objects, undefined (Empty/Nothing) is not added to object
                    json_Converted = ConvertToJson(JsonValue(json_Key), Whitespace, json_CurrentIndentation + 1)
                    If json_Converted = vbNullString Then
                        json_SkipItem = json_IsUndefined(JsonValue(json_Key))
                    Else
                        json_SkipItem = False
                    End If

                    If Not json_SkipItem Then
                        If json_IsFirstItem Then
                            json_IsFirstItem = False
                        Else
                            json_BufferAppend json_Buffer, ",", json_BufferPosition, json_BufferLength
                        End If

                        If json_PrettyPrint Then
                            json_Converted = vbNewLine & json_Indentation & """" & json_Key & """: " & json_Converted
                        Else
                            json_Converted = """" & json_Key & """:" & json_Converted
                        End If

                        json_BufferAppend json_Buffer, json_Converted, json_BufferPosition, json_BufferLength
                    End If
                Next json_Key

                If json_PrettyPrint Then
                    json_BufferAppend json_Buffer, vbNewLine, json_BufferPosition, json_BufferLength

                    If VBA.VarType(Whitespace) = VBA.vbString Then
                        json_Indentation = VBA.String$(json_CurrentIndentation, Whitespace)
                    Else
                        json_Indentation = VBA.Space$(json_CurrentIndentation * Whitespace)
                    End If
                End If

                json_BufferAppend json_Buffer, json_Indentation & "}", json_BufferPosition, json_BufferLength

                ' Collection
            ElseIf VBA.TypeName(JsonValue) = "Collection" Then
                json_BufferAppend json_Buffer, "[", json_BufferPosition, json_BufferLength
                For Each json_Value In JsonValue
                    If json_IsFirstItem Then
                        json_IsFirstItem = False
                    Else
                        json_BufferAppend json_Buffer, ",", json_BufferPosition, json_BufferLength
                    End If

                    json_Converted = ConvertToJson(json_Value, Whitespace, json_CurrentIndentation + 1)

                    ' For Arrays/Collections, undefined (Empty/Nothing) is treated as null
                    If json_Converted = vbNullString Then
                        ' (nest to only check if converted = vbnullstring)
                        If json_IsUndefined(json_Value) Then
                            json_Converted = "null"
                        End If
                    End If

                    If json_PrettyPrint Then
                        json_Converted = vbNewLine & json_Indentation & json_Converted
                    End If

                    json_BufferAppend json_Buffer, json_Converted, json_BufferPosition, json_BufferLength
                Next json_Value

                If json_PrettyPrint Then
                    json_BufferAppend json_Buffer, vbNewLine, json_BufferPosition, json_BufferLength

                    If VBA.VarType(Whitespace) = VBA.vbString Then
                        json_Indentation = VBA.String$(json_CurrentIndentation, Whitespace)
                    Else
                        json_Indentation = VBA.Space$(json_CurrentIndentation * Whitespace)
                    End If
                End If

                json_BufferAppend json_Buffer, json_Indentation & "]", json_BufferPosition, json_BufferLength
            End If

            ConvertToJson = json_BufferToString(json_Buffer, json_BufferPosition)
        Case VBA.vbInteger, VBA.vbLong, VBA.vbSingle, VBA.vbDouble, VBA.vbCurrency, VBA.vbDecimal
            ' Number (use decimals for numbers)
            ConvertToJson = VBA.Replace(JsonValue, ",", ".")
        Case Else
            ' vbEmpty, vbError, vbDataObject, vbByte, vbUserDefinedType
            ' Use VBA's built-in to-string
            On Error Resume Next
            ConvertToJson = JsonValue
            On Error GoTo 0
    End Select
End Function

' ============================================= '
' Private Functions
' ============================================= '

'=======================================================
' Function: json_ParseObject
' Purpose: Parse a JSON object at json_Index into a Dictionary
'
' Description:
'   Raises 10001 when the text at json_Index is not "{".
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; moved past the closing "}". Required.
'
' Returns:
'   Dictionary - the parsed object
'
' Usage:
'   Set Obj = json_ParseObject(json_String, json_Index)
'=======================================================
Private Function json_ParseObject(json_String As String, ByRef json_Index As Long) As Dictionary
    Dim json_Key As String
    Dim json_NextChar As String

    Set json_ParseObject = New Dictionary
    json_SkipSpaces json_String, json_Index
    If VBA.Mid$(json_String, json_Index, 1) <> "{" Then
        Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting '{'")
    Else
        json_Index = json_Index + 1

        Do
            json_SkipSpaces json_String, json_Index
            If VBA.Mid$(json_String, json_Index, 1) = "}" Then
                json_Index = json_Index + 1
                Exit Function
            ElseIf VBA.Mid$(json_String, json_Index, 1) = "," Then
                json_Index = json_Index + 1
                json_SkipSpaces json_String, json_Index
            End If

            json_Key = json_ParseKey(json_String, json_Index)
            json_NextChar = json_Peek(json_String, json_Index)
            If json_NextChar = "[" Or json_NextChar = "{" Then
                Set json_ParseObject.Item(json_Key) = json_ParseValue(json_String, json_Index)
            Else
                json_ParseObject.Item(json_Key) = json_ParseValue(json_String, json_Index)
            End If
        Loop
    End If
End Function

'=======================================================
' Function: json_ParseArray
' Purpose: Parse a JSON array at json_Index into a Collection
'
' Description:
'   Raises 10001 when the text at json_Index is not "[".
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; moved past the closing "]". Required.
'
' Returns:
'   Collection - the parsed items
'
' Usage:
'   Set Items = json_ParseArray(json_String, json_Index)
'=======================================================
Private Function json_ParseArray(json_String As String, ByRef json_Index As Long) As Collection
    Set json_ParseArray = New Collection

    json_SkipSpaces json_String, json_Index
    If VBA.Mid$(json_String, json_Index, 1) <> "[" Then
        Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting '['")
    Else
        json_Index = json_Index + 1

        Do
            json_SkipSpaces json_String, json_Index
            If VBA.Mid$(json_String, json_Index, 1) = "]" Then
                json_Index = json_Index + 1
                Exit Function
            ElseIf VBA.Mid$(json_String, json_Index, 1) = "," Then
                json_Index = json_Index + 1
                json_SkipSpaces json_String, json_Index
            End If

            json_ParseArray.Add json_ParseValue(json_String, json_Index)
        Loop
    End If
End Function

'=======================================================
' Function: json_ParseValue
' Purpose: Parse any JSON value at json_Index
'
' Description:
'   Dispatches to object, array, string or number parsing, and handles
'   true, false and null. Raises 10001 on anything else.
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; moved past the value. Required.
'
' Returns:
'   Variant - Dictionary, Collection, String, number, Boolean or Null
'
' Usage:
'   Value = json_ParseValue(json_String, json_Index)
'=======================================================
Private Function json_ParseValue(json_String As String, ByRef json_Index As Long) As Variant
    json_SkipSpaces json_String, json_Index
    Select Case VBA.Mid$(json_String, json_Index, 1)
        Case "{"
            Set json_ParseValue = json_ParseObject(json_String, json_Index)
        Case "["
            Set json_ParseValue = json_ParseArray(json_String, json_Index)
        Case """", "'"
            json_ParseValue = json_ParseString(json_String, json_Index)
        Case Else
            If VBA.Mid$(json_String, json_Index, 4) = "true" Then
                json_ParseValue = True
                json_Index = json_Index + 4
            ElseIf VBA.Mid$(json_String, json_Index, 5) = "false" Then
                json_ParseValue = False
                json_Index = json_Index + 5
            ElseIf VBA.Mid$(json_String, json_Index, 4) = "null" Then
                json_ParseValue = Null
                json_Index = json_Index + 4
            ElseIf VBA.InStr("+-0123456789", VBA.Mid$(json_String, json_Index, 1)) Then
                json_ParseValue = json_ParseNumber(json_String, json_Index)
            Else
                Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting 'STRING', 'NUMBER', null, true, false, '{', or '['")
            End If
    End Select
End Function

'=======================================================
' Function: json_ParseString
' Purpose: Parse a quoted JSON string at json_Index
'
' Description:
'   Accepts " or ' quotes and handles the escapes \" \\ \/ \' \b \f \n
'   \r \t and \uXXXX. \n becomes vbCrLf.
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position (the opening quote); moved past the
'                 closing quote. Required.
'
' Returns:
'   String - the unescaped string
'
' Usage:
'   Text = json_ParseString(json_String, json_Index)
'=======================================================
Private Function json_ParseString(json_String As String, ByRef json_Index As Long) As String
    Dim json_Quote As String
    Dim json_Char As String
    Dim json_Code As String
    Dim json_Buffer As String
    Dim json_BufferPosition As Long
    Dim json_BufferLength As Long

    json_SkipSpaces json_String, json_Index

    ' Store opening quote to look for matching closing quote
    json_Quote = VBA.Mid$(json_String, json_Index, 1)
    json_Index = json_Index + 1

    Do While json_Index > 0 And json_Index <= Len(json_String)
        json_Char = VBA.Mid$(json_String, json_Index, 1)

        Select Case json_Char
            Case "\"
                ' Escaped string, \\, or \/
                json_Index = json_Index + 1
                json_Char = VBA.Mid$(json_String, json_Index, 1)

                Select Case json_Char
                    Case """", "\", "/", "'"
                        json_BufferAppend json_Buffer, json_Char, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "b"
                        json_BufferAppend json_Buffer, vbBack, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "f"
                        json_BufferAppend json_Buffer, vbFormFeed, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "n"
                        json_BufferAppend json_Buffer, vbCrLf, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "r"
                        json_BufferAppend json_Buffer, vbCr, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "t"
                        json_BufferAppend json_Buffer, vbTab, json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 1
                    Case "u"
                        ' Unicode character escape (e.g. \u00a9 = Copyright)
                        json_Index = json_Index + 1
                        json_Code = VBA.Mid$(json_String, json_Index, 4)
                        json_BufferAppend json_Buffer, VBA.ChrW$(VBA.Val("&h" + json_Code)), json_BufferPosition, json_BufferLength
                        json_Index = json_Index + 4
                End Select
            Case json_Quote
                json_ParseString = json_BufferToString(json_Buffer, json_BufferPosition)
                json_Index = json_Index + 1
                Exit Function
            Case Else
                json_BufferAppend json_Buffer, json_Char, json_BufferPosition, json_BufferLength
                json_Index = json_Index + 1
        End Select
    Loop
End Function

'=======================================================
' Function: json_ParseNumber
' Purpose: Parse a JSON number at json_Index
'
' Description:
'   VBA keeps only 15 significant digits, so large numbers (BIGINT ids,
'   card numbers) would be truncated (http://support.microsoft.com/kb/269370).
'   A number of 16+ characters (17+ with a decimal point) is therefore
'   returned as a String unless JsonOptions.UseDoubleForLargeNumbers is
'   set. Otherwise VBA.Val converts it, independent of regional settings.
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; moved past the number. Required.
'
' Returns:
'   Variant - Double, or String for a large number
'
' Usage:
'   Value = json_ParseNumber(json_String, json_Index)
'=======================================================
Private Function json_ParseNumber(json_String As String, ByRef json_Index As Long) As Variant
    Dim json_Char As String
    Dim json_Value As String
    Dim json_IsLargeNumber As Boolean

    json_SkipSpaces json_String, json_Index

    Do While json_Index > 0 And json_Index <= Len(json_String)
        json_Char = VBA.Mid$(json_String, json_Index, 1)

        If VBA.InStr("+-0123456789.eE", json_Char) Then
            ' Unlikely to have massive number, so use simple append rather than buffer here
            json_Value = json_Value & json_Char
            json_Index = json_Index + 1
        Else
            ' Excel only stores 15 significant digits, so any numbers larger than that are truncated
            ' This can lead to issues when BIGINT's are used (e.g. for Ids or Credit Cards), as they will be invalid above 15 digits
            ' See: http://support.microsoft.com/kb/269370
            '
            ' Fix: Parse -> String, Convert -> String longer than 15/16 characters containing only numbers and decimal points -> Number
            ' (decimal doesn't factor into significant digit count, so if present check for 15 digits + decimal = 16)
            json_IsLargeNumber = IIf(InStr(json_Value, "."), Len(json_Value) >= 17, Len(json_Value) >= 16)
            If Not JsonOptions.UseDoubleForLargeNumbers And json_IsLargeNumber Then
                json_ParseNumber = json_Value
            Else
                ' VBA.Val does not use regional settings, so guard for comma is not needed
                json_ParseNumber = VBA.Val(json_Value)
            End If
            Exit Function
        End If
    Loop
End Function

'=======================================================
' Function: json_ParseKey
' Purpose: Parse an object key and the colon after it
'
' Description:
'   Keys may be single- or double-quoted, or unquoted when
'   JsonOptions.AllowUnquotedKeys is set. Raises 10001 for a bad key or a
'   missing ":".
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; moved past the ":". Required.
'
' Returns:
'   String - the key
'
' Usage:
'   Key = json_ParseKey(json_String, json_Index)
'=======================================================
Private Function json_ParseKey(json_String As String, ByRef json_Index As Long) As String
    ' Parse key with single or double quotes
    If VBA.Mid$(json_String, json_Index, 1) = """" Or VBA.Mid$(json_String, json_Index, 1) = "'" Then
        json_ParseKey = json_ParseString(json_String, json_Index)
    ElseIf JsonOptions.AllowUnquotedKeys Then
        Dim json_Char As String
        Do While json_Index > 0 And json_Index <= Len(json_String)
            json_Char = VBA.Mid$(json_String, json_Index, 1)
            If (json_Char <> " ") And (json_Char <> ":") Then
                json_ParseKey = json_ParseKey & json_Char
                json_Index = json_Index + 1
            Else
                Exit Do
            End If
        Loop
    Else
        Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting '""' or '''")
    End If

    ' Check for colon and skip if present or throw if not present
    json_SkipSpaces json_String, json_Index
    If VBA.Mid$(json_String, json_Index, 1) <> ":" Then
        Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting ':'")
    Else
        json_Index = json_Index + 1
    End If
End Function

'=======================================================
' Function: json_IsUndefined
' Purpose: Tell whether a value counts as undefined (Empty or Nothing)
'
' Parameters:
'   json_Value - the value to test. Required.
'
' Returns:
'   Boolean - True for Empty or Nothing
'
' Usage:
'   If json_IsUndefined(Value) Then json_Converted = "null"
'=======================================================
Private Function json_IsUndefined(ByVal json_Value As Variant) As Boolean
    ' Empty / Nothing -> undefined
    Select Case VBA.VarType(json_Value)
        Case VBA.vbEmpty
            json_IsUndefined = True
        Case VBA.vbObject
            Select Case VBA.TypeName(json_Value)
                Case "Empty", "Nothing"
                    json_IsUndefined = True
            End Select
    End Select
End Function

'=======================================================
' Function: json_Encode
' Purpose: Escape text for a JSON string literal
'
' Description:
'   Escapes " and \, control characters (\b \f \n \r \t or \u00XX), and
'   every character from 127 up as \uXXXX; "/" only when
'   JsonOptions.EscapeSolidus is set.
'   Reference: http://www.ietf.org/rfc/rfc4627.txt
'
' Parameters:
'   json_Text - the text to escape. Required.
'
' Returns:
'   String - the escaped text, without surrounding quotes
'
' Usage:
'   Out = """" & json_Encode(Text) & """"
'=======================================================
Private Function json_Encode(ByVal json_Text As Variant) As String
    ' Reference: http://www.ietf.org/rfc/rfc4627.txt
    ' Escape: ", \, /, backspace, form feed, line feed, carriage return, tab
    Dim json_Index As Long
    Dim json_Char As String
    Dim json_AscCode As Long
    Dim json_Buffer As String
    Dim json_BufferPosition As Long
    Dim json_BufferLength As Long

    For json_Index = 1 To VBA.Len(json_Text)
        json_Char = VBA.Mid$(json_Text, json_Index, 1)
        json_AscCode = VBA.AscW(json_Char)

        ' When AscW returns a negative number, it returns the twos complement form of that number.
        ' To convert the twos complement notation into normal binary notation, add 0xFFF to the return result.
        ' https://support.microsoft.com/en-us/kb/272138
        If json_AscCode < 0 Then
            json_AscCode = json_AscCode + 65536
        End If

        ' From spec, ", \, and control characters must be escaped (solidus is optional)

        Select Case json_AscCode
            Case 34
                ' " -> 34 -> \"
                json_Char = "\"""
            Case 92
                ' \ -> 92 -> \\
                json_Char = "\\"
            Case 47
                ' / -> 47 -> \/ (optional)
                If JsonOptions.EscapeSolidus Then
                    json_Char = "\/"
                End If
            Case 8
                ' backspace -> 8 -> \b
                json_Char = "\b"
            Case 12
                ' form feed -> 12 -> \f
                json_Char = "\f"
            Case 10
                ' line feed -> 10 -> \n
                json_Char = "\n"
            Case 13
                ' carriage return -> 13 -> \r
                json_Char = "\r"
            Case 9
                ' tab -> 9 -> \t
                json_Char = "\t"
            Case 0 To 31, 127 To 65535
                ' Non-ascii characters -> convert to 4-digit hex
                json_Char = "\u" & VBA.Right$("0000" & VBA.Hex$(json_AscCode), 4)
        End Select

        json_BufferAppend json_Buffer, json_Char, json_BufferPosition, json_BufferLength
    Next json_Index

    json_Encode = json_BufferToString(json_Buffer, json_BufferPosition)
End Function

'=======================================================
' Function: json_Peek
' Purpose: Look at the next characters without moving the caller's index
'
' Description:
'   Skips spaces first; json_Index is ByVal, so the caller's position is
'   unchanged.
'
' Parameters:
'   json_String             - the whole JSON text. Required.
'   json_Index              - position to look from. Required.
'   json_NumberOfCharacters - how many characters to return. Default 1.
'
' Returns:
'   String - the next character(s)
'
' Usage:
'   If json_Peek(json_String, json_Index) = "{" Then ...
'=======================================================
Private Function json_Peek(json_String As String, ByVal json_Index As Long, Optional json_NumberOfCharacters As Long = 1) As String
    ' "Peek" at the next number of characters without incrementing json_Index (ByVal instead of ByRef)
    json_SkipSpaces json_String, json_Index
    json_Peek = VBA.Mid$(json_String, json_Index, json_NumberOfCharacters)
End Function

'=======================================================
' Sub: json_SkipSpaces
' Purpose: Move json_Index past any spaces
'
' Parameters:
'   json_String - the whole JSON text. Required.
'   json_Index  - current position; advanced past spaces. Required.
'
' Usage:
'   json_SkipSpaces json_String, json_Index
'=======================================================
Private Sub json_SkipSpaces(json_String As String, ByRef json_Index As Long)
    ' Increment index to skip over spaces
    Do While json_Index > 0 And json_Index <= VBA.Len(json_String) And VBA.Mid$(json_String, json_Index, 1) = " "
        json_Index = json_Index + 1
    Loop
End Sub

'=======================================================
' Function: json_StringIsLargeNumber
' Purpose: Tell whether a string is a "large number" (see json_ParseNumber)
'
' Description:
'   True for 16 to 100 characters made only of digits, "." and E/e.
'
' Parameters:
'   json_String - the string to test. Required.
'
' Returns:
'   Boolean - True if it should be written to JSON as a number
'
' Usage:
'   If json_StringIsLargeNumber(Value) Then ConvertToJson = Value
'=======================================================
Private Function json_StringIsLargeNumber(json_String As Variant) As Boolean
    ' Check if the given string is considered a "large number"
    ' (See json_ParseNumber)

    Dim json_Length As Long
    Dim json_CharIndex As Long
    json_Length = VBA.Len(json_String)

    ' Length with be at least 16 characters and assume will be less than 100 characters
    If json_Length >= 16 And json_Length <= 100 Then
        Dim json_CharCode As String

        json_StringIsLargeNumber = True

        For json_CharIndex = 1 To json_Length
            json_CharCode = VBA.Asc(VBA.Mid$(json_String, json_CharIndex, 1))
            Select Case json_CharCode
                ' Look for .|0-9|E|e
                Case 46, 48 To 57, 69, 101
                    ' Continue through characters
                Case Else
                    json_StringIsLargeNumber = False
                    Exit Function
            End Select
        Next json_CharIndex
    End If
End Function

'=======================================================
' Function: json_ParseErrorMessage
' Purpose: Build a parse-error message showing where the error occurred
'
' Description:
'   Shows up to 10 characters either side of the position and a "^"
'   under it, e.g.
'     Error parsing JSON:
'     {"abcde":True}
'              ^
'     Expecting 'STRING', 'NUMBER', null, true, false, '{', or '['
'
' Parameters:
'   json_String  - the whole JSON text. Required.
'   json_Index   - position of the error. Required.
'   ErrorMessage - what was expected. Required.
'
' Returns:
'   Variant (String) - the message
'
' Usage:
'   Err.Raise 10001, "JSONConverter", json_ParseErrorMessage(json_String, json_Index, "Expecting ':'")
'=======================================================
Private Function json_ParseErrorMessage(json_String As String, ByRef json_Index As Long, ErrorMessage As String) As String
    ' Provide detailed parse error message, including details of where and what occurred
    '
    ' Example:
    ' Error parsing JSON:
    ' {"abcde":True}
    '          ^
    ' Expecting 'STRING', 'NUMBER', null, true, false, '{', or '['

    Dim json_StartIndex As Long
    Dim json_StopIndex As Long

    ' Include 10 characters before and after error (if possible)
    json_StartIndex = json_Index - 10
    json_StopIndex = json_Index + 10
    If json_StartIndex <= 0 Then
        json_StartIndex = 1
    End If
    If json_StopIndex > VBA.Len(json_String) Then
        json_StopIndex = VBA.Len(json_String)
    End If

    json_ParseErrorMessage = "Error parsing JSON:" & VBA.vbNewLine & _
        VBA.Mid$(json_String, json_StartIndex, json_StopIndex - json_StartIndex + 1) & VBA.vbNewLine & _
        VBA.Space$(json_Index - json_StartIndex) & "^" & VBA.vbNewLine & _
        ErrorMessage
End Function

'=======================================================
' Sub: json_BufferAppend
' Purpose: Append text to a pre-allocated string buffer
'
' Description:
'   VBA is slow at repeated string concatenation, so the buffer is a
'   large blank string and text is copied in at the current position with
'   Mid$. When it would overflow, the buffer grows by its own length or by
'   the append length, whichever is bigger. Based on cStringBuilder from
'   vbAccelerator and clsStringAppend from Philip Swannell
'   (https://github.com/VBA-tools/VBA-JSON/pull/82).
'   (VBA.Mid$ cannot be used here: namespacing the Mid statement gives a
'   compile error.)
'
' Parameters:
'   json_Buffer         - the buffer. Required.
'   json_Append         - the text to append. Required.
'   json_BufferPosition - characters used so far; advanced. Required.
'   json_BufferLength   - allocated length; grown as needed. Required.
'
' Usage:
'   json_BufferAppend json_Buffer, "[", json_BufferPosition, json_BufferLength
'=======================================================
Private Sub json_BufferAppend(ByRef json_Buffer As String, _
    ByRef json_Append As Variant, _
    ByRef json_BufferPosition As Long, _
    ByRef json_BufferLength As Long)
    ' VBA can be slow to append strings due to allocating a new string for each append
    ' Instead of using the traditional append, allocate a large empty string and then copy string at append position
    '
    ' Example:
    ' Buffer: "abc  "
    ' Append: "def"
    ' Buffer Position: 3
    ' Buffer Length: 5
    '
    ' Buffer position + Append length > Buffer length -> Append chunk of blank space to buffer
    ' Buffer: "abc       "
    ' Buffer Length: 10
    '
    ' Put "def" into buffer at position 3 (0-based)
    ' Buffer: "abcdef    "
    '
    ' Approach based on cStringBuilder from vbAccelerator
    ' http://www.vbaccelerator.com/home/VB/Code/Techniques/RunTime_Debug_Tracing/VB6_Tracer_Utility_zip_cStringBuilder_cls.asp
    '
    ' and clsStringAppend from Philip Swannell
    ' https://github.com/VBA-tools/VBA-JSON/pull/82

    Dim json_AppendLength As Long
    Dim json_LengthPlusPosition As Long

    json_AppendLength = VBA.Len(json_Append)
    json_LengthPlusPosition = json_AppendLength + json_BufferPosition

    If json_LengthPlusPosition > json_BufferLength Then
        ' Appending would overflow buffer, add chunk
        ' (double buffer length or append length, whichever is bigger)
        Dim json_AddedLength As Long
        json_AddedLength = IIf(json_AppendLength > json_BufferLength, json_AppendLength, json_BufferLength)

        json_Buffer = json_Buffer & VBA.Space$(json_AddedLength)
        json_BufferLength = json_BufferLength + json_AddedLength
    End If

    ' Note: Namespacing with VBA.Mid$ doesn't work properly here, throwing compile error:
    ' Function on left-hand side of assignment must return Variant or Object
    Mid$(json_Buffer, json_BufferPosition + 1, json_AppendLength) = CStr(json_Append)
    json_BufferPosition = json_BufferPosition + json_AppendLength
End Sub

'=======================================================
' Function: json_BufferToString
' Purpose: Return the used part of a string buffer
'
' Parameters:
'   json_Buffer         - the buffer. Required.
'   json_BufferPosition - characters used. Required.
'
' Returns:
'   String - the buffer's content ("" when empty)
'
' Usage:
'   ConvertToJson = json_BufferToString(json_Buffer, json_BufferPosition)
'=======================================================
Private Function json_BufferToString(ByRef json_Buffer As String, ByVal json_BufferPosition As Long) As String
    If json_BufferPosition > 0 Then
        json_BufferToString = VBA.Left$(json_Buffer, json_BufferPosition)
    End If
End Function

''
' VBA-UTC v1.0.6
'
' UTC/ISO 8601 Converter for VBA
'
' Errors:
' 10011 - UTC parsing error
' 10012 - UTC conversion error
' 10013 - ISO 8601 parsing error
' 10014 - ISO 8601 conversion error
'
' @module UtcConverter
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

' (Declarations moved to top)

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Function: ParseUtc
' Purpose: Convert a UTC date to local time
'
' Description:
'   VBA-UTC. Windows: SystemTimeToTzSpecificLocalTime with the current
'   time-zone information. Mac: the date command in the shell.
'   Raises 10011 - UTC parsing error.
'
' Parameters:
'   utc_UtcDate - the UTC date. Required.
'
' Returns:
'   Date - the local date
'
' Usage:
'   LocalTime = WebHelpers.ParseUtc(UtcTime)
'=======================================================
Public Function ParseUtc(utc_UtcDate As Date) As Date
    On Error GoTo utc_ErrorHandling

    #If Mac Then
    ParseUtc = utc_ConvertDate(utc_UtcDate)
    #Else
    Dim utc_TimeZoneInfo As utc_TIME_ZONE_INFORMATION
    Dim utc_LocalDate As utc_SYSTEMTIME

    utc_GetTimeZoneInformation utc_TimeZoneInfo
    utc_SystemTimeToTzSpecificLocalTime utc_TimeZoneInfo, utc_DateToSystemTime(utc_UtcDate), utc_LocalDate

    ParseUtc = utc_SystemTimeToDate(utc_LocalDate)
    #End If

    Exit Function

utc_ErrorHandling:
    Err.Raise 10011, "UtcConverter.ParseUtc", "UTC parsing error: " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: ConvertToUtc
' Purpose: Convert a local date to UTC
'
' Description:
'   VBA-UTC. Windows: TzSpecificLocalTimeToSystemTime. Mac: the date
'   command in the shell.
'   Raises 10012 - UTC conversion error.
'
' Parameters:
'   utc_LocalDate - the local date. Required.
'
' Returns:
'   Date - the UTC date
'
' Usage:
'   UtcTime = WebHelpers.ConvertToUtc(Now)
'=======================================================
Public Function ConvertToUtc(utc_LocalDate As Date) As Date
    On Error GoTo utc_ErrorHandling

    #If Mac Then
    ConvertToUtc = utc_ConvertDate(utc_LocalDate, utc_ConvertToUtc:=True)
    #Else
    Dim utc_TimeZoneInfo As utc_TIME_ZONE_INFORMATION
    Dim utc_UtcDate As utc_SYSTEMTIME

    utc_GetTimeZoneInformation utc_TimeZoneInfo
    utc_TzSpecificLocalTimeToSystemTime utc_TimeZoneInfo, utc_DateToSystemTime(utc_LocalDate), utc_UtcDate

    ConvertToUtc = utc_SystemTimeToDate(utc_UtcDate)
    #End If

    Exit Function

utc_ErrorHandling:
    Err.Raise 10012, "UtcConverter.ConvertToUtc", "UTC conversion error: " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: ParseIso
' Purpose: Parse an ISO 8601 date string to a local date
'
' Description:
'   VBA-UTC. Accepts "yyyy-mm-dd" and "yyyy-mm-ddTHH[:mm[:ss]]" with "Z"
'   or a +/- offset. With a time part, the result is converted from UTC
'   to local time and the offset applied; a date alone is returned as is.
'   Fractional seconds are dropped.
'   Raises 10013 - ISO 8601 parsing error.
'
' Parameters:
'   utc_IsoString - the ISO 8601 string. Required.
'
' Returns:
'   Date - the local date
'
' Usage:
'   Created = WebHelpers.ParseIso("2026-09-24T08:30:00.000Z")
'=======================================================
'@EntryPoint
Public Function ParseIso(utc_IsoString As String) As Date
    On Error GoTo utc_ErrorHandling

    Dim utc_Parts() As String
    Dim utc_DateParts() As String
    Dim utc_TimeParts() As String
    Dim utc_OffsetIndex As Long
    Dim utc_HasOffset As Boolean
    Dim utc_NegativeOffset As Boolean
    Dim utc_OffsetParts() As String
    Dim utc_Offset As Date

    utc_Parts = VBA.Split(utc_IsoString, "T")
    utc_DateParts = VBA.Split(utc_Parts(0), "-")
    ParseIso = VBA.DateSerial(VBA.CInt(utc_DateParts(0)), VBA.CInt(utc_DateParts(1)), VBA.CInt(utc_DateParts(2)))

    If UBound(utc_Parts) > 0 Then
        If VBA.InStr(utc_Parts(1), "Z") Then
            utc_TimeParts = VBA.Split(VBA.Replace(utc_Parts(1), "Z", vbNullString), ":")
        Else
            utc_OffsetIndex = VBA.InStr(1, utc_Parts(1), "+")
            If utc_OffsetIndex = 0 Then
                utc_NegativeOffset = True
                utc_OffsetIndex = VBA.InStr(1, utc_Parts(1), "-")
            End If

            If utc_OffsetIndex > 0 Then
                utc_HasOffset = True
                utc_TimeParts = VBA.Split(VBA.Left$(utc_Parts(1), utc_OffsetIndex - 1), ":")
                utc_OffsetParts = VBA.Split(VBA.Right$(utc_Parts(1), Len(utc_Parts(1)) - utc_OffsetIndex), ":")

                Select Case UBound(utc_OffsetParts)
                    Case 0
                        utc_Offset = TimeSerial(VBA.CInt(utc_OffsetParts(0)), 0, 0)
                    Case 1
                        utc_Offset = TimeSerial(VBA.CInt(utc_OffsetParts(0)), VBA.CInt(utc_OffsetParts(1)), 0)
                    Case 2
                        ' VBA.Val does not use regional settings, use for seconds to avoid decimal/comma issues
                        utc_Offset = TimeSerial(VBA.CInt(utc_OffsetParts(0)), VBA.CInt(utc_OffsetParts(1)), Int(VBA.Val(utc_OffsetParts(2))))
                End Select

                If utc_NegativeOffset Then: utc_Offset = -utc_Offset
            Else
                utc_TimeParts = VBA.Split(utc_Parts(1), ":")
            End If
        End If

        Select Case UBound(utc_TimeParts)
            Case 0
                ParseIso = ParseIso + VBA.TimeSerial(VBA.CInt(utc_TimeParts(0)), 0, 0)
            Case 1
                ParseIso = ParseIso + VBA.TimeSerial(VBA.CInt(utc_TimeParts(0)), VBA.CInt(utc_TimeParts(1)), 0)
            Case 2
                ' VBA.Val does not use regional settings, use for seconds to avoid decimal/comma issues
                ParseIso = ParseIso + VBA.TimeSerial(VBA.CInt(utc_TimeParts(0)), VBA.CInt(utc_TimeParts(1)), Int(VBA.Val(utc_TimeParts(2))))
        End Select

        ParseIso = ParseUtc(ParseIso)

        If utc_HasOffset Then
            ParseIso = ParseIso - utc_Offset
        End If
    End If

    Exit Function

utc_ErrorHandling:
    Err.Raise 10013, "UtcConverter.ParseIso", "ISO 8601 parsing error for " & utc_IsoString & ": " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: ConvertToIso
' Purpose: Convert a local date to an ISO 8601 UTC string
'
' Description:
'   VBA-UTC. Format "yyyy-mm-ddTHH:mm:ss.000Z" (milliseconds always 000).
'   Raises 10014 - ISO 8601 conversion error.
'
' Parameters:
'   utc_LocalDate - the local date. Required.
'
' Returns:
'   String - the ISO 8601 string (upstream documented Date)
'
' Usage:
'   Debug.Print WebHelpers.ConvertToIso(Now)   ' -> 2026-09-24T08:30:00.000Z
'=======================================================
Public Function ConvertToIso(utc_LocalDate As Date) As String
    On Error GoTo utc_ErrorHandling

    ConvertToIso = VBA.Format$(ConvertToUtc(utc_LocalDate), "yyyy-mm-ddTHH:mm:ss.000Z")

    Exit Function

utc_ErrorHandling:
    Err.Raise 10014, "UtcConverter.ConvertToIso", "ISO 8601 conversion error: " & Err.Number & " - " & Err.Description
End Function

' ============================================= '
' Private Functions
' ============================================= '

#If Mac Then

'=======================================================
' Function: utc_ConvertDate
' Purpose: Mac only - convert a date between local time and UTC with the date command
'
' Description:
'   Raises 10015 when the date command gives no output.
'
' Parameters:
'   utc_Value        - the date to convert. Required.
'   utc_ConvertToUtc - True for local -> UTC, False for UTC -> local.
'                      Default False.
'
' Returns:
'   Date - the converted date
'
' Usage:
'   ParseUtc = utc_ConvertDate(utc_UtcDate)
'=======================================================
Private Function utc_ConvertDate(utc_Value As Date, Optional utc_ConvertToUtc As Boolean = False) As Date
    Dim utc_ShellCommand As String
    Dim utc_Result As utc_ShellResult
    Dim utc_Parts() As String
    Dim utc_DateParts() As String
    Dim utc_TimeParts() As String

    If utc_ConvertToUtc Then
        utc_ShellCommand = "date -ur `date -jf '%Y-%m-%d %H:%M:%S' " & _
            "'" & VBA.Format$(utc_Value, "yyyy-mm-dd HH:mm:ss") & "' " & _
            " +'%s'` +'%Y-%m-%d %H:%M:%S'"
    Else
        utc_ShellCommand = "date -jf '%Y-%m-%d %H:%M:%S %z' " & _
            "'" & VBA.Format$(utc_Value, "yyyy-mm-dd HH:mm:ss") & " +0000' " & _
            "+'%Y-%m-%d %H:%M:%S'"
    End If

    utc_Result = utc_ExecuteInShell(utc_ShellCommand)

    If utc_Result.utc_Output = vbNullString Then
        Err.Raise 10015, "UtcConverter.utc_ConvertDate", "'date' command failed"
    Else
        utc_Parts = Split(utc_Result.utc_Output, " ")
        utc_DateParts = Split(utc_Parts(0), "-")
        utc_TimeParts = Split(utc_Parts(1), ":")

        utc_ConvertDate = DateSerial(utc_DateParts(0), utc_DateParts(1), utc_DateParts(2)) + _
            TimeSerial(utc_TimeParts(0), utc_TimeParts(1), utc_TimeParts(2))
    End If
End Function

'=======================================================
' Function: utc_ExecuteInShell
' Purpose: Mac only - run a shell command and capture its output and exit code
'
' Parameters:
'   utc_ShellCommand - the command to run. Required.
'
' Returns:
'   utc_ShellResult - utc_Output and utc_ExitCode
'
' Usage:
'   utc_Result = utc_ExecuteInShell("date +'%Y-%m-%d'")
'=======================================================
Private Function utc_ExecuteInShell(utc_ShellCommand As String) As utc_ShellResult
    #If VBA7 Then
    Dim utc_File As LongPtr
    Dim utc_Read As LongPtr
    #Else
    Dim utc_File As Long
    Dim utc_Read As Long
    #End If

    Dim utc_Chunk As String

    On Error GoTo utc_ErrorHandling
    utc_File = utc_popen(utc_ShellCommand, "r")

    If utc_File = 0 Then: Exit Function

    Do While utc_feof(utc_File) = 0
        utc_Chunk = VBA.Space$(50)
        utc_Read = CLng(utc_fread(utc_Chunk, 1, Len(utc_Chunk) - 1, utc_File))
        If utc_Read > 0 Then
            utc_Chunk = VBA.Left$(utc_Chunk, CLng(utc_Read))
            utc_ExecuteInShell.utc_Output = utc_ExecuteInShell.utc_Output & utc_Chunk
        End If
    Loop

utc_ErrorHandling:
    utc_ExecuteInShell.utc_ExitCode = CLng(utc_pclose(utc_File))
End Function

#Else

'=======================================================
' Function: utc_DateToSystemTime
' Purpose: Windows only - convert a VBA Date to a SYSTEMTIME structure
'
' Parameters:
'   utc_Value - the date. Required.
'
' Returns:
'   utc_SYSTEMTIME - the same moment, milliseconds 0
'
' Usage:
'   utc_SystemTime = utc_DateToSystemTime(Now)
'=======================================================
Private Function utc_DateToSystemTime(utc_Value As Date) As utc_SYSTEMTIME
    utc_DateToSystemTime.utc_wYear = VBA.Year(utc_Value)
    utc_DateToSystemTime.utc_wMonth = VBA.Month(utc_Value)
    utc_DateToSystemTime.utc_wDay = VBA.Day(utc_Value)
    utc_DateToSystemTime.utc_wHour = VBA.Hour(utc_Value)
    utc_DateToSystemTime.utc_wMinute = VBA.Minute(utc_Value)
    utc_DateToSystemTime.utc_wSecond = VBA.Second(utc_Value)
    utc_DateToSystemTime.utc_wMilliseconds = 0
End Function

'=======================================================
' Function: utc_SystemTimeToDate
' Purpose: Windows only - convert a SYSTEMTIME structure to a VBA Date
'
' Parameters:
'   utc_Value - the SYSTEMTIME. Required.
'
' Returns:
'   Date - the same moment, to the second
'
' Usage:
'   ParseUtc = utc_SystemTimeToDate(utc_LocalDate)
'=======================================================
Private Function utc_SystemTimeToDate(utc_Value As utc_SYSTEMTIME) As Date
    utc_SystemTimeToDate = DateSerial(utc_Value.utc_wYear, utc_Value.utc_wMonth, utc_Value.utc_wDay) + _
        TimeSerial(utc_Value.utc_wHour, utc_Value.utc_wMinute, utc_Value.utc_wSecond)
End Function

#End If

' === Proxy lookup (Windows only)

'=======================================================
' Sub: GetAutoProxy
' Purpose: Get the proxy server and bypass list that Windows uses for a url
'
' Description:
'   Windows only; does nothing on Mac. Reads the user's proxy settings
'   (Settings > Proxy). When they ask for automatic detection or name a
'   setup script, Windows is asked for this url's proxy, and its answer
'   counts, "connect directly" included. When that lookup fails, or none
'   is set, the fixed proxy server of the settings is returned.
'   Written from Microsoft Learn:
'     https://learn.microsoft.com/windows/win32/winhttp/winhttp-autoproxy-api
'     https://learn.microsoft.com/windows/win32/api/winhttp/nf-winhttp-winhttpgetproxyforurl
'     https://learn.microsoft.com/windows/win32/api/winhttp/nf-winhttp-winhttpgetieproxyconfigforcurrentuser
'   Raises 10020-10025 (see proxy_RaiseFailure) when the lookup fails and
'   the settings hold no fixed proxy server.
'
' Parameters:
'   URL         - the url to find a proxy for, http or https. Required.
'   ProxyServer - [out] receives the proxy server, "" for none. Required.
'   ProxyBypass - [out] receives the settings' bypass list, "" for none.
'                 Required.
'
' Usage:
'   Dim Server As String, Bypass As String
'   WebHelpers.GetAutoProxy "https://api.example.com", Server, Bypass
'=======================================================
Public Sub GetAutoProxy(ByVal URL As String, ByRef ProxyServer As String, ByRef ProxyBypass As String)
    #If Mac Then
    #Else
    Dim proxy_Settings As proxy_UserSettings
    Dim proxy_Script As String
    Dim proxy_FixedServer As String
    Dim proxy_Detect As Boolean
    Dim proxy_Failure As Long

    ProxyServer = vbNullString
    ProxyBypass = vbNullString

    If proxy_ReadUserSettings(proxy_Settings) <> 0 Then
        proxy_Detect = (proxy_Settings.proxy_AutoDetect <> 0)
        proxy_Script = proxy_TakeText(proxy_Settings.proxy_ScriptUrl)
        proxy_FixedServer = proxy_TakeText(proxy_Settings.proxy_Server)
        ProxyBypass = proxy_TakeText(proxy_Settings.proxy_Bypass)
    Else
        ' No settings to read: detection is all that is left
        proxy_Detect = True
    End If

    If proxy_Detect Or Len(proxy_Script) > 0 Then
        proxy_Failure = proxy_AskWindows(URL, proxy_Detect, proxy_Script, ProxyServer)
        If proxy_Failure = 0 Then Exit Sub
    End If

    ProxyServer = proxy_FixedServer
    If proxy_Failure <> 0 And Len(ProxyServer) = 0 Then proxy_RaiseFailure proxy_Failure
    #End If
End Sub

#If Mac Then
#Else
'=======================================================
' Function: proxy_AskWindows
' Purpose: Ask WinHTTP which proxy a url goes through
'
' Description:
'   With both ways on, Windows tries detection first and the script's
'   address second.
'
' Parameters:
'   proxy_Url    - the url to find a proxy for. Required.
'   proxy_Detect - True to detect the setup script (DHCP, then DNS). Required.
'   proxy_Script - the setup script's address, "" for none. Required.
'   proxy_Server - [out] receives the proxy server, "" for a direct
'                  connection; left alone on failure. Required.
'
' Returns:
'   Long - 0 on success, otherwise the Windows error number
'
' Usage:
'   Failure = proxy_AskWindows(URL, True, vbNullString, Server)
'=======================================================
Private Function proxy_AskWindows(ByVal proxy_Url As String, ByVal proxy_Detect As Boolean, _
        ByVal proxy_Script As String, ByRef proxy_Server As String) As Long
    Dim proxy_Options As proxy_LookupOptions
    Dim proxy_Answer As proxy_LookupAnswer
    #If VBA7 Then
    Dim proxy_Session As LongPtr
    #Else
    Dim proxy_Session As Long
    #End If

    If Len(Trim$(proxy_Url)) = 0 Then
        proxy_AskWindows = ERROR_WINHTTP_INVALID_URL
        Exit Function
    End If

    If proxy_Detect Then
        proxy_Options.proxy_Ways = WINHTTP_AUTOPROXY_AUTO_DETECT
        proxy_Options.proxy_DetectWays = WINHTTP_AUTO_DETECT_TYPE_DHCP Or WINHTTP_AUTO_DETECT_TYPE_DNS_A
    End If
    If Len(proxy_Script) > 0 Then
        proxy_Options.proxy_Ways = proxy_Options.proxy_Ways Or WINHTTP_AUTOPROXY_CONFIG_URL
        proxy_Options.proxy_ScriptUrl = StrPtr(proxy_Script)
    End If
    ' The server holding the script may ask who the user is
    proxy_Options.proxy_SendLogon = 1

    proxy_Session = proxy_OpenSession(0, WINHTTP_ACCESS_TYPE_NO_PROXY, 0, 0, 0)
    If proxy_Session = 0 Then
        proxy_AskWindows = proxy_LastError(Err.LastDllError)
        Exit Function
    End If

    If proxy_FindForUrl(proxy_Session, StrPtr(proxy_Url), proxy_Options, proxy_Answer) <> 0 Then
        proxy_Server = proxy_TakeText(proxy_Answer.proxy_Server)
        ' Windows' own copy of the bypass list is not used, only freed
        proxy_TakeText proxy_Answer.proxy_Bypass
    Else
        proxy_AskWindows = proxy_LastError(Err.LastDllError)
    End If

    proxy_CloseSession proxy_Session
End Function

'=======================================================
' Function: proxy_LastError
' Purpose: Make sure a failed call never reads as a success
'
' Parameters:
'   proxy_Number - Err.LastDllError, read right after the call. Required.
'
' Returns:
'   Long - the number itself, or -1 when Windows gave none
'
' Usage:
'   proxy_AskWindows = proxy_LastError(Err.LastDllError)
'=======================================================
Private Function proxy_LastError(ByVal proxy_Number As Long) As Long
    If proxy_Number = 0 Then proxy_Number = -1
    proxy_LastError = proxy_Number
End Function

'=======================================================
' Function: proxy_TakeText
' Purpose: Copy a text WinHTTP returned, and free WinHTTP's copy
'
' Parameters:
'   proxy_Pointer - the text's address, 0 for none; set to 0. Required.
'
' Returns:
'   String - the text, "" for none
'
' Usage:
'   Server = proxy_TakeText(Answer.proxy_Server)
'=======================================================
#If VBA7 Then
Private Function proxy_TakeText(ByRef proxy_Pointer As LongPtr) As String
#Else
Private Function proxy_TakeText(ByRef proxy_Pointer As Long) As String
#End If
    Dim proxy_Length As Long
    Dim proxy_Text As String

    If proxy_Pointer = 0 Then Exit Function

    proxy_Length = proxy_TextLength(proxy_Pointer)
    If proxy_Length > 0 Then
        proxy_Text = String$(proxy_Length, vbNullChar)
        ' Two bytes a character
        proxy_CopyBytes StrPtr(proxy_Text), proxy_Pointer, proxy_Length * 2
    End If

    proxy_FreeText proxy_Pointer
    proxy_Pointer = 0
    proxy_TakeText = proxy_Text
End Function

'=======================================================
' Sub: proxy_RaiseFailure
' Purpose: Raise the error that fits a failed proxy lookup
'
' Description:
'   10020 - any other Windows error (its number is in the text)
'   10021 - automatic detection found no setup script
'   10022 - the setup script could not be downloaded
'   10023 - the setup script failed
'   10024 - no proxy was found for the url
'   10025 - the url is not valid, or not http or https
'
' Parameters:
'   proxy_Number - the Windows error number. Required.
'
' Usage:
'   proxy_RaiseFailure Failure
'=======================================================
Private Sub proxy_RaiseFailure(ByVal proxy_Number As Long)
    Dim proxy_Code As Long
    Dim proxy_Text As String

    Select Case proxy_Number
        Case ERROR_WINHTTP_AUTODETECTION_FAILED
            proxy_Code = 10021
            proxy_Text = "Automatic detection found no proxy setup script"
        Case ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT
            proxy_Code = 10022
            proxy_Text = "The proxy setup script could not be downloaded"
        Case ERROR_WINHTTP_BAD_AUTO_PROXY_SCRIPT
            proxy_Code = 10023
            proxy_Text = "The proxy setup script failed"
        Case ERROR_WINHTTP_AUTO_PROXY_SERVICE_ERROR
            proxy_Code = 10024
            proxy_Text = "No proxy was found for this url"
        Case ERROR_WINHTTP_INVALID_URL, ERROR_WINHTTP_UNRECOGNIZED_SCHEME
            proxy_Code = 10025
            proxy_Text = "The url is not valid for a proxy lookup"
        Case Else
            proxy_Code = 10020
            proxy_Text = "The proxy lookup failed, Windows error " & proxy_Number
    End Select

    Err.Raise proxy_Code, "AutoProxy", proxy_Text
End Sub
#End If
