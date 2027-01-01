VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebClient"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'=======================================================
' Module: WebClient
' Library: VBA-Utilities
' Purpose: Execute WebRequests and hold the settings shared between them
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Upstream: https://github.com/VBA-tools/VBA-Web
' Version: 4.1.11
' Platforms: Windows (the Mac branch runs cURL through
'             WebHelpers.executeInShell, which does not compile in this copy)
'
' Description:
'   WebClient v4.1.6 upstream. `WebClient` executes requests and handles
'   the response, and is responsible for functionality shared between
'   requests, such as authentication, proxy configuration, and security.
'   On Windows a request goes through a late-bound
'   WinHttp.WinHttpRequest.5.1 (CreateObject, no project reference); on
'   Mac it is sent as a cURL command through WebHelpers.executeInShell.
'
'   Errors:
'     11010 / 80042b02 / -2147210494 - cURL error in Execute (Mac)
'     11011 / 80042b03 / -2147210493 - Error in Execute (logged only; see
'       Execute - the raise is commented out in this copy)
'     11012 / 80042b04 / -2147210492 - Error preparing http request (raise
'       commented out in this copy)
'     11013 / 80042b05 / -2147210491 - Error preparing cURL request
'     Timeouts, name-not-resolved and cannot-connect (12002, 12007, 12029)
'     come back as a 408 Request Timeout response, not an error.
'
' Usage:
'   Dim Client As New WebClient
'   Client.BaseUrl = "https://www.example.com/api/"
'
'   Dim Auth As New HttpBasicAuthenticator
'   Auth.Setup LoginEmail, Password
'   Set Client.Authenticator = Auth
'
'   Dim Request As New WebRequest
'   Dim Response As WebResponse
'   ' Setup WebRequest...
'
'   Set Response = Client.Execute(Request)
'   ' -> Uses Http Basic authentication and appends Request.Resource to BaseUrl
'
' Module Variables:
'   BaseURL - (public) base url shared by all requests; Resource is appended
'   Authenticator - (public) IWebAuthenticator used for every request
'   TimeoutMs - (public) timeout per request phase (resolve, connect, send,
'     receive) in ms. Default: 5000
'   ProxyBypassList - (public) comma-separated domains that bypass the proxy
'   ProxyUsername - (public) login for the proxy
'   ProxyPassword - (public) password for the proxy
'   EnableAutoProxy - (public) load proxy server and bypass list
'     automatically. Default: False
'   Insecure - (public) turn off SSL validation (self-signed certificates,
'     trusted servers only). Default: False
'   FollowRedirects - (public) follow 301/302/307 via Location. Default: True
'   web_pProxyServer - backing field of the ProxyServer property
'   web_pAutoProxyDomain - domain the cached auto-proxy was loaded for
'
' Dependencies:
'   - WebRequest: Resource, Method, Format, Body, Headers, Cookies,
'     FormattedResource, CreateFromOptions, Prepare
'   - WebResponse: CreateFromHttp, CreateFromCurl, StatusCode,
'     StatusDescription, Content
'   - IWebAuthenticator: BeforeExecute, AfterExecute, PrepareHttp, PrepareCurl
'   - Dictionary: Options parameters, KeyValue items, GetUrlParts results
'   - WebHelpers: LogRequest, LogResponse, LogDebug, LogWarning, LogError,
'     Obfuscate, JoinUrl, GetUrlParts, MethodToName, GetAutoProxy,
'     executeInShell and ShellResult (Mac only), WebStatusCode, WebFormat,
'     WebMethod
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2016-2019 Tim Hall (VBA-Web)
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
'   v4.1.11 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v4.1.10 - 26-12-22
'       * Execute sleeps 1 ms on every pass while it waits for the answer.
'         WaitForResponse(0.025) does not wait (WinHttp rounds it to 0), so
'         a request kept a CPU core busy until it was answered.
'   v4.1.9 - 26-10-20
'       * The WinHttpRequest SetCredentials / ProxySetting Consts As Long.
'   v4.1.8 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v4.1.7 - 26-09-24
'       * Docs only: house banner and a comment block on every procedure,
'         upstream @param/@return/@example notes folded in. No code changed.
'   v4.1.6 - Upstream VBA-Web WebClient v4.1.6 (Tim Hall), vendored
'       * Local edits relative to upstream master (undated, before this
'         pass): Execute returns a 500 response and logs instead of
'         raising 11011; PrepareHttpRequest no longer raises 11012;
'         Insecure mode logs a warning; cURL arguments single-quoted and
'         escaped (web_EscapeSingleQuoted); --compressed / AcceptEncoding
'         removed; SetProxy's Username parameter renamed LoginEmail;
'         auto-proxy guard #If Win32 Or VBA7; "" written as vbNullString.
'   Full wording and older entries: ChangeLogs/WebClient.txt (VBA-Utilities repo)
'=======================================================

' --------------------------------------------- '
' Constants and Private Variables
' --------------------------------------------- '

#If Mac Then
#ElseIf VBA7 Then
Private Declare PtrSafe Sub web_Sleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#Else
Private Declare Sub web_Sleep Lib "kernel32" Alias "Sleep" (ByVal dwMilliseconds As Long)
#End If

' Sleep per pass of Execute's wait for the answer
Private Const web_WaitPauseMs As Long = 1
Private Const web_DefaultTimeoutMs As Long = 5000

Private Const web_HttpRequest_SetCredentials_ForServer As Long = 0
Private Const web_HttpRequest_SetCredentials_ForProxy As Long = 1

Private Const web_HttpRequest_ProxySetting_Default As Long = 0
Private Const web_HttpRequest_ProxySetting_PreConfig As Long = 0
Private Const web_HttpRequest_ProxySetting_Direct As Long = 1
Private Const web_HttpRequest_ProxySetting_Proxy As Long = 2

Private Enum web_WinHttpRequestOption
    web_WinHttpRequestOption_UserAgentString = 0
    web_WinHttpRequestOption_URL = 1
    web_WinHttpRequestOption_URLCodePage = 2
    web_WinHttpRequestOption_EscapePercentInURL = 3
    web_WinHttpRequestOption_SslErrorIgnoreFlags = 4
    web_WinHttpRequestOption_SelectCertificate = 5
    web_WinHttpRequestOption_EnableRedirects = 6
    web_WinHttpRequestOption_UrlEscapeDisable = 7
    web_WinHttpRequestOption_UrlEscapeDisableQuery = 8
    web_WinHttpRequestOption_SecureProtocols = 9
    web_WinHttpRequestOption_EnableTracing = 10
    web_WinHttpRequestOption_RevertImpersonationOverSsl = 11
    web_WinHttpRequestOption_EnableHttpsToHttpRedirects = 12
    web_WinHttpRequestOption_EnablePassportAuthentication = 13
    web_WinHttpRequestOption_MaxAutomaticRedirects = 14
    web_WinHttpRequestOption_MaxResponseHeaderSize = 15
    web_WinHttpRequestOption_MaxResponseDrainSize = 16
    web_WinHttpRequestOption_EnableHttp1_1 = 17
    web_WinHttpRequestOption_EnableCertificateRevocationCheck = 18
End Enum

Private web_pProxyServer As String
Private web_pAutoProxyDomain As String

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

''
' Set the base url that is shared by all requests
' and that the request `Resource` is appended to.
'
' @example
' ```VB.net
' ' Desired URLs
' ' https://api.example.com/v1/messages
' ' https://api.example.com/v1/users/id
' '                BaseUrl <- ^ -> Resource
'
' Dim Client As New WebClient
' Client.BaseUrl = "https://api.example.com/v1/"
'
' Dim Request As New WebRequest
' Request.Resource = "messages"
' Request.Resource = "users/{id}"
' ```
'
' @property BaseUrl
' @type String
''
Public BaseURL As String

''
' Attach an authenticator to the client for authentication requests.
'
' @example
' ```VB.net
' Dim Client As New WebClient
' Dim Auth As New OAuth1Authenticator
' Auth.Setup ...
'
' Set Client.Authenticator = Auth
' ' -> All requests use Auth to add "Authorization" header
' ```
'
' @property Authenticator
' @type IWebAuthenticator
''
Public Authenticator As IWebAuthenticator

''
' Timeout (in milliseconds) to wait for timeout in each request phase
' (Resolve, Connect, Send, Receive).

'
' @property TimeoutMs
' @type Long
' @default 5000
''
Public TimeoutMs As Long

''
' Comma separated list of domains to bypass the proxy.
'
' @property ProxyBypassList
' @type String
''
Public ProxyBypassList As String

''
' LoginEmail for proxy.
'
' @property ProxyUsername
' @type String
''
Public ProxyUsername As String

''
' Password for proxy.
'
' @property ProxyPassword
' @type String
''
Public ProxyPassword As String

''
' Load proxy server and bypass list automatically (`False` by default).
'
' @property EnableAutoProxy
' @type Boolean
' @default False
''
Public EnableAutoProxy As Boolean

''
' Turn off SSL validation (`False` by default).
' Useful for self-signed certificates and should only be used with trusted servers.
'
' @property Insecure
' @type Boolean
' @default False
''
Public Insecure As Boolean

''
' Follow redirects (301, 302, 307) using Location header
'
' @property FollowRedirects
' @type Boolean
' @default True
''
Public FollowRedirects As Boolean

'=======================================================
' Property Get: ProxyServer
' Purpose: Proxy server that requests pass through
'
' Description:
'   Every request except those matching ProxyBypassList goes through it.
'
' Returns:
'   String - the proxy server, e.g. "proxy_server:80"
'
' Usage:
'   Debug.Print Client.ProxyServer
'=======================================================
Public Property Get ProxyServer() As String
    ProxyServer = web_pProxyServer
End Property
'=======================================================
' Property Let: ProxyServer
' Purpose: Set the proxy server and turn EnableAutoProxy off
'
' Parameters:
'   Value - proxy server, e.g. "proxy_server:80". Required.
'
' Usage:
'   Client.ProxyServer = "proxy_server:80"
'=======================================================
Public Property Let ProxyServer(Value As String)
    Me.EnableAutoProxy = False
    web_pProxyServer = Value
End Property

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Function: Execute
' Purpose: Execute the given request and return the response
'
' Description:
'   Appends the request's FormattedResource to BaseUrl. Windows:
'   prepares a WinHttpRequest and waits for it with DoEvents. Mac:
'   runs a cURL command and maps cURL exit codes to WinHttp error
'   numbers, raising 11010 / 80042b02 / -2147210494 for unknown ones.
'   Calls Authenticator.AfterExecute when an authenticator is set.
'   Errors 12002/12007/12029 become a 408 Request Timeout response. Any
'   other error becomes a 500 InternalServerError response whose
'   StatusDescription and Content start "Error: "; it is logged as
'   11011 / 80042b03 / -2147210493 but no longer raised in this copy.
'
' Parameters:
'   Request - the WebRequest to execute. Required.
'
' Returns:
'   WebResponse - wrapper of the server response for the request
'
' Usage:
'   Dim Client As New WebClient
'   Client.BaseUrl = "https://api.example.com/v1/"
'
'   Dim Request As New WebRequest
'   Request.Resource = "messages/{id}"
'   Request.AddUrlSegment "id", 123
'
'   ' Add querystring, body, headers, cookies, etc. for request
'
'   Dim Response As WebResponse
'   Set Response = Client.Execute(Request)
'
'   ' -> GET https://api.example/com/v1/messages/123
'   '    headers, cookies, and body...
'=======================================================
Public Function Execute(Request As WebRequest) As WebResponse
    Dim web_Http As Object
    Dim web_Response As New WebResponse

    On Error GoTo web_ErrorHandling

    #If Mac Then
    Dim web_Curl As String
    Dim web_Result As ShellResult

    web_Curl = Me.PrepareCurlRequest(Request)
    web_Result = WebHelpers.executeInShell(web_Curl)

    ' Handle cURL errors
    '
    ' Map to WinHttp error number, as possible
    ' https://msdn.microsoft.com/en-us/library/aa383770(VS.85).aspx
    If web_Result.ExitCode > 0 Then
        Dim web_ErrorNumber As Long
        Dim web_ErrorMessage As String
        Dim web_ErrorDetails As String
        web_ErrorNumber = web_Result.ExitCode / 256

        Select Case web_ErrorNumber
            Case 1
                ' 1 = CURLE_UNSUPPORTED_PROTOCOL
                ' 12006 = ERROR_WINHTTP_UNRECOGNIZED_SCHEME
                Err.Raise 12006 + &H30000 + vbObjectError, "The URL does not use a recognized protocol (1: CURLE_UNSUPPORTED_PROTOCOL)" & vbNewLine & _
                    "URL: " & Me.GetFullUrl(Request) & vbNewLine & _
                    "Protocol: " & WebHelpers.GetUrlParts(Me.GetFullUrl(Request))("Protocol")
            Case 3
                ' 3 = CURLE_URL_MALFORMAT
                ' 12005 = ERROR_WINHTTP_INVALID_URL
                Err.Raise 12005 + &H30000 + vbObjectError, "The URL is invalid (3: CURLE_URL_MALFORMAT)" & _
                    "URL: " & Me.GetFullUrl(Request)
            Case 5, 6
                ' 5 = CURLE_COULDNT_RESOLVE_PROXY
                ' 6 = CURLE_COULDNT_RESOLVE_HOST
                ' 12007 = ERROR_WINHTTP_NAME_NOT_RESOLVED
                If web_ErrorNumber = 5 Then
                    web_ErrorDetails = "(5: CURLE_COULDNT_RESOLVE_PROXY)"
                Else
                    web_ErrorDetails = "(6: CURLE_COULDNT_RESOLVE_HOST)"
                End If

                Err.Raise 12007 + &H30000 + vbObjectError, "WebClient.Execute", "The server name or address could not be resolved " & web_ErrorDetails
            Case 7
                ' 7 = CURLE_COULDNT_CONNECT
                ' 12029 = ERROR_WINHTTP_CANNOT_CONNECT
                Err.Raise 12029 + &H30000 + vbObjectError, "WebClient.Execute", "A connection with the server could not be established (7: CURLE_COULDNT_CONNECT)"
            Case 12, 28
                ' 12 = CURLE_FTP_ACCEPT_TIMEOUT
                ' 28 = CURLE_OPERATION_TIMEDOUT
                ' 12002 = ERROR_WINHTTP_TIMEOUT
                If web_ErrorNumber = 12 Then
                    web_ErrorDetails = "(12: CURLE_FTP_ACCEPT_TIMEOUT)"
                Else
                    web_ErrorDetails = "(28: CURLE_OPERATION_TIMEDOUT)"
                End If

                Err.Raise 12002 + &H30000 + vbObjectError, "WebClient.Execute", "The operation timed out " & web_ErrorDetails
            Case 47
                ' 47 = CURLE_TOO_MANY_REDIRECTS
                ' 12156 = ERROR_WINHTTP_REDIRECT_FAILED
                Err.Raise 12156 + &H30000 + vbObjectError, "WebClient.Execute", "Too many redirects (47: CURLE_TOO_MANY_REDIRECTS)"
            Case Else
                Err.Raise 11010 + vbObjectError, "WebClient.Execute", "An unknown cURL error occured, #" & web_ErrorNumber & vbNewLine & _
                    "Find details at http://curl.haxx.se/libcurl/c/libcurl-errors.html"
        End Select
    End If

    web_Response.CreateFromCurl Me, Request, web_Result.Output

    #Else
    Set web_Http = Me.PrepareHttpRequest(Request)

    web_Http.send Request.Body
    ' WinHttp counts whole seconds here, so 0 only asks; the Sleep is the wait
    Do While Not web_Http.WaitForResponse(0)
        VBA.DoEvents
        web_Sleep web_WaitPauseMs
    Loop

    web_Response.CreateFromHttp Me, Request, web_Http

    #End If

    WebHelpers.LogResponse Me, Request, web_Response

    If Not Me.Authenticator Is Nothing Then
        Me.Authenticator.AfterExecute Me, Request, web_Response
    End If

    Set web_Http = Nothing
    Set Execute = web_Response
    Exit Function

web_ErrorHandling:

    Set web_Http = Nothing
    Dim web_ErrorDescription As String

    ' Check lower 16 bits from error
    ' (e.g. 80072EE2 -> 2EE2 -> 12002)
    Select Case Err.Number And 65535
        Case 12002, 12007, 12029
            ' Treat timeout-related errors as 408: timeout, name not resolved, cannot connect
            web_Response.StatusCode = WebStatusCode.RequestTimeout
            web_Response.StatusDescription = "Request Timeout: " & Err.Description

            WebHelpers.LogResponse Me, Request, web_Response
            Set Execute = web_Response
            Err.Clear
        Case Else
            ' Error
            ' Resume
            web_ErrorDescription = "An error occurred during execute" & vbNewLine & _
                Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description
            web_Response.StatusCode = WebStatusCode.InternalServerError
            web_Response.StatusDescription = "Error: " & web_ErrorDescription
            web_Response.Content = "Error: " & web_ErrorDescription
            WebHelpers.LogResponse Me, Request, web_Response
            Set Execute = web_Response

            WebHelpers.LogError web_ErrorDescription, "WebClient.Execute", 11011 + vbObjectError
            '            Err.Raise 11011 + vbObjectError, "WebClient.Execute", web_ErrorDescription
    End Select
End Function

'=======================================================
' Function: GetJson
' Purpose: GET JSON from the given URL
'
' Description:
'   With options for Headers, Cookies, QuerystringParams, and
'   UrlSegments. Options keys:
'     Headers - Collection of KeyValue
'     Cookies - Collection of KeyValue
'     QuerystringParams - Collection of KeyValue
'     UrlSegments - Dictionary
'
' Parameters:
'   URL - url, appended to BaseUrl if set. Required.
'   Options - Dictionary of request options (see Description).
'     Default: Nothing
'
' Returns:
'   WebResponse - the response
'
' Usage:
'   Dim Client As New WebClient
'   Dim Url As String
'   Url = "https://api.example.com/v1/messages/1"
'
'   Dim Response As WebResponse
'   Set Response = Client.GetJson(Url)
'
'   Dim Headers As New Collection
'   Headers.Add WebHelpers.CreateKeyValue("Authorization", "Bearer ...")
'
'   Dim Options As New Dictionary
'   Options.Add "Headers", Headers
'
'   Set Response = Client.GetJson(Url, Options)
'=======================================================
Public Function GetJson(URL As String, Optional Options As Dictionary) As WebResponse
    Dim web_Request As New WebRequest
    web_Request.CreateFromOptions Options
    web_Request.Resource = URL
    web_Request.Format = WebFormat.JSON
    web_Request.Method = WebMethod.HttpGet

    Set GetJson = Me.Execute(web_Request)
End Function

'=======================================================
' Function: PostJson
' Purpose: POST a JSON Body to the given URL
'
' Description:
'   Body may be an Array, Collection or Dictionary. With options for
'   Headers, Cookies, QuerystringParams, and UrlSegments (the same
'   Options keys as GetJson).
'
' Parameters:
'   URL - url, appended to BaseUrl if set. Required.
'   Body - Array, Collection, Dictionary or value to send. Required.
'   Options - Dictionary of request options (Headers, Cookies,
'     QuerystringParams, UrlSegments). Default: Nothing
'
' Returns:
'   WebResponse - the response
'
' Usage:
'   Dim Client As New WebClient
'   Dim Url As String
'   Url = "https://api.example.com/v1/messages/1"
'
'   ' Body
'   ' Array, Collection, or Dictionary
'   Dim Body As New Dictionary
'   Body.Add "message", "Howdy!"
'
'   Dim Response As WebResponse
'   Set Response = Client.PostJson(Url, Body)
'
'   Dim Headers As New Collection
'   Headers.Add WebHelpers.CreateKeyValue("Authorization", "Bearer ...")
'
'   Dim Options As New Dictionary
'   Options.Add "Headers", Headers
'
'   Set Response = Client.PostJson(Url, Body, Options)
'=======================================================
Public Function PostJson(URL As String, Body As Variant, Optional Options As Dictionary) As WebResponse
    Dim web_Request As New WebRequest
    web_Request.CreateFromOptions Options
    web_Request.Resource = URL
    web_Request.Format = WebFormat.JSON
    web_Request.Method = WebMethod.HttpPost
    If VBA.IsObject(Body) Then
        Set web_Request.Body = Body
    Else
        web_Request.Body = Body
    End If

    Set PostJson = Me.Execute(web_Request)
End Function

'=======================================================
' Sub: SetProxy
' Purpose: Set the proxy for all requests
'
' Parameters:
'   ProxyServer - proxy server to pass requests through. Required.
'   LoginEmail - login for the proxy. Default: vbNullString
'   Password - password for the proxy. Default: vbNullString
'   BypassList - comma-separated list of servers that should bypass the
'     proxy. Default: vbNullString
'
' Usage:
'   Dim Client As New WebClient
'
'   ' Just Server
'   Client.SetProxy "proxy_server:80"
'
'   ' Server + LoginEmail and Password
'   Client.SetProxy "proxy_server:80", "XYZ", "Password"
'
'   ' Server + LoginEmail and Password + BypassList
'   Client.SetProxy "proxy_server:80", "XYZ", "Password", "<local>,*.bypass.com"
'=======================================================
Public Sub SetProxy(ProxyServer As String, _
    Optional LoginEmail As String = vbNullString, Optional Password As String = vbNullString, Optional BypassList As String = vbNullString)

    Me.ProxyServer = ProxyServer
    Me.ProxyUsername = LoginEmail
    Me.ProxyPassword = Password
    Me.ProxyBypassList = BypassList
End Sub

'=======================================================
' Function: GetFullUrl
' Purpose: Join the request's FormattedResource onto BaseUrl
'
' Parameters:
'   Request - the WebRequest whose FormattedResource is appended. Required.
'
' Returns:
'   String - the full url
'
' Usage:
'   Debug.Print Client.GetFullUrl(Request)
'=======================================================
Public Function GetFullUrl(Request As WebRequest) As String
    GetFullUrl = WebHelpers.JoinUrl(Me.BaseURL, Request.FormattedResource)
End Function

'=======================================================
' Function: PrepareHttpRequest
' Purpose: Build the WinHttpRequest for the given WebRequest
'
' Description:
'   Internal (upstream @internal). Runs the authenticator's
'   BeforeExecute and Request.Prepare, opens the request, then applies
'   timeouts, auto-proxy / proxy and proxy credentials, SSL options
'   (Insecure off: revocation check on, no SSL errors ignored, no
'   https-to-http redirects; on: the reverse, with a logged warning),
'   redirects, headers and cookies, and the authenticator's
'   PrepareHttp. Upstream raises 11012 / 80042b04 / -2147210492 on
'   error; in this copy the raise is commented out and the function
'   returns Nothing instead.
'
' Parameters:
'   Request - the WebRequest to prepare. Required.
'   Async - open the WinHttpRequest asynchronously. Default: True
'
' Returns:
'   Object - the prepared WinHttp.WinHttpRequest.5.1, or Nothing on error
'
' Usage:
'   Set Http = Client.PrepareHttpRequest(Request)
'   Http.send Request.Body
'=======================================================
Public Function PrepareHttpRequest(Request As WebRequest, Optional Async As Boolean = True) As Object
    Dim web_Http As Object
    Dim web_KeyValue As Dictionary

    On Error GoTo web_ErrorHandling

    Set web_Http = CreateObject("WinHttp.WinHttpRequest.5.1")

    ' Prepare request (before open)
    web_BeforeExecute Request

    ' Open http request
    web_Http.Open WebHelpers.MethodToName(Request.Method), Me.GetFullUrl(Request), Async

    ' Set timeouts
    web_Http.SetTimeouts Me.TimeoutMs, Me.TimeoutMs, Me.TimeoutMs, Me.TimeoutMs

    ' Load auto-proxy (if needed)
    If Me.EnableAutoProxy Then
        web_LoadAutoProxy Request
    End If

    ' Setup proxy
    ' See http://msdn.microsoft.com/en-us/library/windows/desktop/aa384059(v=vs.85).aspx for details
    If Me.ProxyServer <> vbNullString Then
        WebHelpers.LogDebug "SetProxy: " & Me.ProxyServer, "WebClient.PrepareHttpRequest"
        web_Http.SetProxy web_HttpRequest_ProxySetting_Proxy, Me.ProxyServer, Me.ProxyBypassList

        If Me.ProxyUsername <> vbNullString Then
            WebHelpers.LogDebug "SetProxyCredentials: " & Me.ProxyUsername & ", " & WebHelpers.Obfuscate(Me.ProxyPassword), "WebClient.PrepareHttpRequest"
            web_Http.SetCredentials Me.ProxyUsername, Me.ProxyPassword, web_HttpRequest_SetCredentials_ForProxy
        End If
    Else
        ' Attempt to get proxy setup with Proxycfg.exe, otherwise direct
        web_Http.SetProxy web_HttpRequest_ProxySetting_PreConfig
    End If

    ' Setup security
    If Me.Insecure Then
        WebHelpers.LogWarning "Insecure mode is ON - SSL certificate validation is disabled " & _
            "(revocation checks off, all SSL errors ignored, https-to-http redirects enabled). " & _
            "This should never be left enabled in production.", "WebClient.PrepareHttpRequest"
        ' - Disable certifcate revocation check
        ' - Ignore all SSL errors
        '   Unknown certification authority (CA) or untrusted root, 0x0100
        '   Wrong usage, 0x0200
        '   Invalid common name (CN), 0x1000
        '   Invalid date or certificate expired, 0x2000
        '   = 0x3300 = 13056
        ' - Enable https-to-http redirects
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_EnableCertificateRevocationCheck) = False
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_SslErrorIgnoreFlags) = 13056
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_EnableHttpsToHttpRedirects) = True
    Else
        ' By default:
        ' - Enable certificate revocation check (especially useful after HeartBleed)
        ' - Ignore no SLL erros
        ' - Disable https-to-http redirects
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_EnableCertificateRevocationCheck) = True
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_SslErrorIgnoreFlags) = 0
        web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_EnableHttpsToHttpRedirects) = False
    End If

    ' Setup redirects
    web_Http.Option(web_WinHttpRequestOption.web_WinHttpRequestOption_EnableRedirects) = Me.FollowRedirects

    ' Set headers on http request (after open)
    For Each web_KeyValue In Request.headers
        web_Http.setRequestHeader web_KeyValue("Key"), web_KeyValue("Value")
    Next web_KeyValue

    For Each web_KeyValue In Request.Cookies
        web_Http.setRequestHeader "Cookie", web_KeyValue("Key") & "=" & web_KeyValue("Value")
    Next web_KeyValue

    ' Give authenticator opportunity to update Http
    If Not Me.Authenticator Is Nothing Then
        Me.Authenticator.PrepareHttp Me, Request, web_Http
    End If

    ' Log request and return
    WebHelpers.LogRequest Me, Request
    Set PrepareHttpRequest = web_Http
    Exit Function

web_ErrorHandling:
    'Resume
    Set web_Http = Nothing
    'Err.Raise 11012 + vbObjectError, "WebClient.PrepareHttpRequest", _
     "An error occurred while preparing http request" & vbNewLine & _
     Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description
End Function

'=======================================================
' Function: PrepareCurlRequest
' Purpose: Build the cURL command line for the given WebRequest
'
' Description:
'   Internal (upstream @internal); used on Mac. Adds timeouts (max time
'   = 3 x TimeoutMs), proxy, --insecure, --location, headers, cookies,
'   method, body and url, then the authenticator's PrepareCurl. Every
'   interpolated value is single-quoted and escaped with
'   web_EscapeSingleQuoted so it cannot break out of its argument.
'   Raises 11013 / 80042b05 / -2147210491 on error.
'
' Parameters:
'   Request - the WebRequest to prepare. Required.
'
' Returns:
'   String - the cURL command
'
' Usage:
'   Debug.Print Client.PrepareCurlRequest(Request)
'=======================================================
Public Function PrepareCurlRequest(Request As WebRequest) As String
    Dim web_Curl As String
    Dim web_KeyValue As Dictionary
    Dim web_CookieString As String

    On Error GoTo web_ErrorHandling

    web_Curl = "curl -i"

    ' Setup authenticator
    web_BeforeExecute Request

    ' Set timeouts
    ' (max time = resolve + sent + receive)
    web_Curl = web_Curl & " --connect-timeout " & Me.TimeoutMs / 1000
    web_Curl = web_Curl & " --max-time " & 3 * Me.TimeoutMs / 1000

    ' Setup proxy
    ' Values are wrapped in single quotes and escaped so that credentials or
    ' hostnames containing spaces, semicolons, or quotes cannot break out of
    ' the argument or inject additional shell commands.
    If Me.ProxyServer <> vbNullString Then
        web_Curl = web_Curl & " --proxy '" & web_EscapeSingleQuoted(Me.ProxyServer) & "'"

        If Me.ProxyBypassList <> vbNullString Then
            web_Curl = web_Curl & " --noproxy '" & web_EscapeSingleQuoted(Me.ProxyBypassList) & "'"
        End If
        If Me.ProxyUsername <> vbNullString Then
            web_Curl = web_Curl & " --proxy-user '" & _
                web_EscapeSingleQuoted(Me.ProxyUsername & ":" & Me.ProxyPassword) & "'"
        End If
    End If

    ' Setup security
    If Me.Insecure Then
        web_Curl = web_Curl & " --insecure"
    End If

    ' Setup redirects
    If Me.FollowRedirects Then
        web_Curl = web_Curl & " --location"
    End If

    ' Set headers and cookies
    For Each web_KeyValue In Request.headers
        web_Curl = web_Curl & " -H '" & web_EscapeSingleQuoted(web_KeyValue("Key") & ": " & web_KeyValue("Value")) & "'"
    Next web_KeyValue

    For Each web_KeyValue In Request.Cookies
        web_CookieString = web_CookieString & web_KeyValue("Key") & "=" & web_KeyValue("Value") & ";"
    Next web_KeyValue
    If web_CookieString <> vbNullString Then
        web_Curl = web_Curl & " --cookie '" & web_EscapeSingleQuoted(web_CookieString) & "'"
    End If

    ' Add method, data, and url
    web_Curl = web_Curl & " -X " & WebHelpers.MethodToName(Request.Method)
    web_Curl = web_Curl & " -d '" & web_EscapeSingleQuoted(Request.Body) & "'"
    web_Curl = web_Curl & " '" & web_EscapeSingleQuoted(Me.GetFullUrl(Request)) & "'"

    ' Give authenticator opportunity to update cURL
    If Not Me.Authenticator Is Nothing Then
        Me.Authenticator.PrepareCurl Me, Request, web_Curl
    End If

    ' Log request and return
    WebHelpers.LogRequest Me, Request
    PrepareCurlRequest = web_Curl
    Exit Function

web_ErrorHandling:

    Err.Raise 11013 + vbObjectError, "WebClient.PrepareCURLRequest", _
        "An error occurred while preparing cURL request" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description
End Function

'=======================================================
' Function: Clone
' Purpose: Return a copy of this client
'
' Description:
'   Internal (upstream @internal). Copies BaseURL, proxy settings,
'   EnableAutoProxy, TimeoutMs, Insecure and the Authenticator
'   reference (not FollowRedirects).
'
' Returns:
'   WebClient - the new client
'
' Usage:
'   Set TokenClient = Client.Clone
'=======================================================
Public Function Clone() As WebClient
    Set Clone = New WebClient
    Clone.BaseURL = Me.BaseURL
    Clone.ProxyServer = Me.ProxyServer
    Clone.ProxyBypassList = Me.ProxyBypassList
    Clone.ProxyUsername = Me.ProxyUsername
    Clone.ProxyPassword = Me.ProxyPassword
    Clone.EnableAutoProxy = Me.EnableAutoProxy
    Clone.TimeoutMs = Me.TimeoutMs
    Clone.Insecure = Me.Insecure
    Set Clone.Authenticator = Me.Authenticator
End Function

' ============================================= '
' Private Methods
' ============================================= '

'=======================================================
' Function: web_EscapeSingleQuoted
' Purpose: Escape a value for a single-quoted POSIX shell argument
'
' Description:
'   Internal. A literal single quote cannot appear inside a
'   single-quoted string, so it is closed, an escaped quote is emitted,
'   and quoting is reopened:  '  ->  '\''
'   This prevents credentials, request bodies, headers, or URLs
'   containing quotes from breaking out of their argument or injecting
'   shell commands.
'
' Parameters:
'   web_Value - text to escape. Required.
'
' Returns:
'   String - the escaped text, to be wrapped in single quotes
'
' Usage:
'   web_Curl = web_Curl & " '" & web_EscapeSingleQuoted(Me.GetFullUrl(Request)) & "'"
'=======================================================
Private Function web_EscapeSingleQuoted(ByVal web_Value As String) As String
    web_EscapeSingleQuoted = VBA.Replace(web_Value, "'", "'\''")
End Function

'=======================================================
' Sub: web_BeforeExecute
' Purpose: Run the authenticator's BeforeExecute, then Prepare the request
'
' Description:
'   Prepare adds the general headers, so it runs after BeforeExecute
'   in case the authenticator changed them.
'
' Parameters:
'   web_Request - the WebRequest about to be sent. Required.
'
' Usage:
'   web_BeforeExecute Request
'=======================================================
Private Sub web_BeforeExecute(web_Request As WebRequest)
    If Not Me.Authenticator Is Nothing Then
        Me.Authenticator.BeforeExecute Me, web_Request
    End If

    ' Preparing request includes adding headers
    ' -> Needs to happen after BeforeExecute in case headers were changed
    web_Request.Prepare
End Sub

'=======================================================
' Sub: web_LoadAutoProxy
' Purpose: Load the system proxy for the request's domain (Windows only)
'
' Description:
'   Looks up the proxy with WebHelpers.GetAutoProxy and caches it per
'   protocol://host:port domain; the cache is stored first so an error
'   counts as no proxy. Writes web_pProxyServer directly so
'   EnableAutoProxy stays on. Errors are logged, not raised. The body
'   compiles only under #If Win32 Or VBA7.
'
' Parameters:
'   web_Request - the WebRequest whose url picks the domain. Required.
'
' Usage:
'   If Me.EnableAutoProxy Then web_LoadAutoProxy Request
'=======================================================
Private Sub web_LoadAutoProxy(web_Request As WebRequest)
    #If Win32 Or VBA7 Then
    On Error GoTo web_ErrorHandling

    Dim web_Parts As Dictionary
    Dim web_Domain As String
    Dim web_ProxyServer As String
    Dim web_ProxyBypassList As String

    Set web_Parts = WebHelpers.GetUrlParts(Me.GetFullUrl(web_Request))
    web_Domain = VBA.IIf(web_Parts("Protocol") <> vbNullString, web_Parts("Protocol") & "://", vbNullString) & _
        web_Parts("Host") & ":" & web_Parts("Port")

    ' Cache auto-proxy by domain
    If web_Domain <> web_pAutoProxyDomain Then
        ' Cache first to store error as no proxy
        web_pAutoProxyDomain = web_Domain

        WebHelpers.GetAutoProxy web_Domain, web_ProxyServer, web_ProxyBypassList

        WebHelpers.LogDebug "Loaded auto-proxy for " & web_Domain & ":" & vbNewLine & _
            "Server = " & web_ProxyServer & vbNewLine & _
            "Bypass List = " & web_ProxyBypassList

        ' Store proxy server in underlying to avoid turning off auto-proxy
        web_pProxyServer = web_ProxyServer
        Me.ProxyBypassList = web_ProxyBypassList
    End If

    Exit Sub

web_ErrorHandling:

    WebHelpers.LogError "An error occurred while loading auto-proxy" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description, _
        "WebClient.LoadAutoProxy", Err.Number
    #End If
End Sub

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the client defaults
'
' Description:
'   TimeoutMs = 5000, EnableAutoProxy = False, Insecure = False,
'   FollowRedirects = True.
'
' Usage:
'   Dim Client As New WebClient
'=======================================================
Private Sub Class_Initialize()
    Me.TimeoutMs = web_DefaultTimeoutMs
    Me.EnableAutoProxy = False
    Me.Insecure = False
    Me.FollowRedirects = True
End Sub

