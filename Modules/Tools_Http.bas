Attribute VB_Name = "Tools_Http"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Http
' Library: VBA-Utilities
' Purpose: Send one HTTP request through VBA-Web, with a 401 retry
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.4
' Platforms: Windows, Mac (untested)
'
' Description:
'   HttpRequest sends a request to "<BaseURL>/<Resource>" with Basic or
'   Bearer authorization, extra headers and a timeout, logs the status,
'   and returns VBA-Web's WebResponse. It knows no particular API:
'   Tools_Plone builds Plone's paths on top of it, and any other REST
'   API (Zoom, an OAuth token endpoint) can call it directly.
'
'   Credentials come from the caller. A caller may also pass an
'   IHttpAuth: its Resolve fills in what the caller left blank before
'   the request, Responded hears every status, and after a 401 Renew
'   may supply a new password, and the request is sent once more.
'   A GET that got no usable answer (the server closed the connection
'   as the request arrived) is sent once more too, with or without an
'   IHttpAuth; no other method is, as it may have been carried out.
'   Nothing is registered here: a request without an IHttpAuth carries
'   only what its caller gave.
'
'   The HTTP_* constants are public for callers testing
'   Response.StatusCode; this module tests against VBA-Web's
'   WebStatusCode.
'
' Usage:
'   Set Resp = HttpRequest(Nothing, HttpGet, "users/me", _
'       "https://api.example.com/v2/", Password:=Token, AuthType:="Bearer")
'   If Resp.StatusCode = HTTP_OK Then Debug.Print Resp.Data("id")
'
'   ' With the project's credential hooks:
'   Set Resp = HttpRequest(Body, HttpPost, "notes", Auth:=MyAuth)
'
' Dependencies:
'   - WebClient: Execute, BaseURL, TimeoutMs, Insecure
'   - WebRequest: the request
'   - WebResponse: the result
'   - WebHelpers: WebMethod, WebFormat, WebStatusCode, Base64Encode
'   - Dictionary: request bodies and headers
'   - IHttpAuth: the caller's credential hooks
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
'                     Conditional Compilation Arguments.
'
' Change Log:
'   v1.4 - 26-12-31
'       * Any other request that fails without an answer (a reset
'         connection, say) is logged with its own error too. "Server Error
'         (500)" is now only a 500 the server sent
'       * An address that is not found, a refused connection and a timeout
'         are logged by their own reason. "Request Timeout (408)" is now
'         only a 408 the server sent
'   v1.3 - 26-12-31
'       * HttpRequest: a GET that fails with WinHTTP error 12152 (invalid or
'         unrecognized response) is sent once more. Requests that save are
'         never sent again
'       * That error is logged by its own name, not as "Server Error (500)"
'   v1.2 - 26-12-24
'       * HttpRequest: new optional ExpectedStatus, a status that is an
'         ordinary answer to this request: it is logged as INFO, not as an
'         ERROR. Every other status is logged as before
'   v1.1 - 26-11-24
'       * A 304 (Not Modified) is logged as INFO, "Not Modified (304) -
'         nothing changed". It fell to Case Else and was logged as an ERROR
'         on every tooltip and dictionary check.
'   v1.0 - 26-10-24
'       * Original version: the HTTP half of Tools_Plone 1.0's
'         PloneRequest (request, authorization header, status log, the
'         401 retry) and its HTTP_* constants
'   Full wording and older entries: ChangeLogs/Tools_Http.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Http"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' HTTP status codes, for callers testing Response.StatusCode
' Reference: https://developer.mozilla.org/en-US/docs/Web/HTTP/Status
Public Const HTTP_OK As Long = 200
Public Const HTTP_CREATED As Long = 201
Public Const HTTP_ACCEPTED As Long = 202
Public Const HTTP_NO_CONTENT As Long = 204
Public Const HTTP_MOVED_PERMANENTLY As Long = 301
Public Const HTTP_FOUND As Long = 302
Public Const HTTP_NOT_MODIFIED As Long = 304
Public Const HTTP_BAD_REQUEST As Long = 400
Public Const HTTP_UNAUTHORIZED As Long = 401
Public Const HTTP_FORBIDDEN As Long = 403
Public Const HTTP_NOT_FOUND As Long = 404
Public Const HTTP_METHOD_NOT_ALLOWED As Long = 405
Public Const HTTP_TIMEOUT As Long = 408
Public Const HTTP_CONFLICT As Long = 409
Public Const HTTP_GONE As Long = 410
Public Const HTTP_UNPROCESSABLE_ENTITY As Long = 422
Public Const HTTP_TOO_MANY_REQUESTS As Long = 429
Public Const HTTP_SERVER_ERROR As Long = 500
Public Const HTTP_NOT_IMPLEMENTED As Long = 501
Public Const HTTP_BAD_GATEWAY As Long = 502
Public Const HTTP_SERVICE_UNAVAILABLE As Long = 503
Public Const HTTP_GATEWAY_TIMEOUT As Long = 504

' WinHTTP error 12152 (&H80072F78), "The server returned an invalid or
' unrecognized response", and how WebClient.Execute begins the response it
' makes up for an error
Private Const ERR_INVALID_RESPONSE As Long = -2147012744
Private Const EXECUTE_ERROR_TEXT As String = "Error: An error occurred during execute"

' How WebClient.Execute begins the StatusDescription of the 408 it makes up
' when the server was not reached or did not answer in time
Private Const EXECUTE_TIMEOUT_TEXT As String = "Request Timeout: "

' Request timeout when the caller gives none, milliseconds
Private Const HTTP_TIMEOUT_MS As Long = 2000

'=======================================================
' Function: HttpRequest
' Purpose: Send one HTTP request
'
' Description:
'   With an Auth, asks it to fill in what is blank (Resolve), and tells
'   it every status (Responded); after a 401 asks it once for new
'   credentials (Renew), and when it gives them sends the request again.
'   A GET that got no usable answer (HasNoUsableAnswer) is sent once more.
'   The site URL is taken out of Resource, so Resource may be a full URL
'   under BaseURL. Backslashes become slashes; doubled and trailing
'   slashes go.
'
' Parameters:
'   Body         - request body, Nothing for none
'   Method       - HttpGet, HttpPost, HttpPatch, HttpDelete, ...
'   Resource     - the path under BaseURL, or a full URL under it.
'                  Default "".
'   BaseURL      - the site or API URL. Default "": from Auth.
'   User         - user name or email. Default "": from Auth.
'   Password     - password or token. Default "": from Auth.
'   Timeout      - milliseconds. Default 0: 2000.
'   BodyFormat   - body format. Default JSON.
'   AuthType     - "Basic" or "Bearer" (Password is the token).
'                  Default "Basic".
'   Accept       - response format. Default JSON.
'   UseHTTP      - True to allow an insecure (http or unverified)
'                  connection. Default False.
'   Silent       - True for no prompts (passed to Auth). Default False.
'   ExtraHeaders - more request headers, name -> value. Default Nothing.
'   Auth         - the caller's credential hooks. Default Nothing: the
'                  request carries only what the caller gave.
'   ExpectedStatus - a status that is an ordinary answer here (404 for
'                  "none yet", say): logged as INFO, not as an ERROR.
'                  Only the log changes. Default 0: none.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = HttpRequest(Nothing, HttpGet, "meetings/123", ZoomURL, _
'       Password:=Token, AuthType:="Bearer")
'=======================================================
Public Function HttpRequest(ByVal Body As Dictionary, _
    ByVal Method As WebMethod, _
    Optional ByVal Resource As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString, _
    Optional ByVal Timeout As Long = 0, _
    Optional ByVal BodyFormat As WebFormat = WebFormat.JSON, _
    Optional ByVal AuthType As String = "Basic", _
    Optional ByVal Accept As WebFormat = WebFormat.JSON, _
    Optional ByVal UseHTTP As Boolean = False, _
    Optional ByVal Silent As Boolean = False, _
    Optional ByVal ExtraHeaders As Dictionary = Nothing, _
    Optional ByVal Auth As IHttpAuth = Nothing, _
    Optional ByVal ExpectedStatus As Long = 0) As WebResponse

    Const PROC_NAME As String = "HttpRequest"
    Dim Client As WebClient
    Dim Request As WebRequest
    Dim Context As Variant
    Dim Retried As Boolean
    Dim Resent As Boolean

    On Error GoTo ErrorHandler

    ' Credentials and URL the caller left blank
    If Not Auth Is Nothing Then
        If Not Auth.Resolve(BaseURL, User, Password, AuthType, ExtraHeaders, _
            Resource, Silent, Context) Then
            LogIt LOG_WARNING, PROC_NAME, "No credentials found for " & BaseURL
        End If
    End If

    If Len(Trim$(BaseURL)) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "URL validation failed: No URL provided"
        Set HttpRequest = Nothing
        Exit Function
    End If

    Resource = CleanResource(Resource, BaseURL)
    LogIt LOG_INFO, PROC_NAME, "Request: " & Resource

    If Timeout = 0 Then Timeout = HTTP_TIMEOUT_MS

    Set Client = New WebClient
    Client.BaseURL = BaseURL
    Client.TimeoutMs = Timeout
    Client.Insecure = UseHTTP

RetryRequest:
    Set Request = BuildRequest(Resource, Method, BodyFormat, Accept, Body, AuthType, _
        User, Password, ExtraHeaders)

    Set HttpRequest = Client.Execute(Request)

    If HttpRequest Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Response is Nothing: " & Request.Resource
    Else
        ' Only a GET: anything else may have been carried out already
        If Method = WebMethod.HttpGet And Not Resent Then
            If HasNoUsableAnswer(HttpRequest) Then
                Resent = True
                LogIt LOG_WARNING, PROC_NAME, _
                    "No usable answer from the server (12152); sending the request once more"
                GoTo RetryRequest
            End If
        End If

        LogResponse HttpRequest, ExpectedStatus

        If Not Auth Is Nothing Then
            Auth.Responded BaseURL, HttpRequest.StatusCode, Retried, Context

            ' A 401: the token expired or was revoked. The caller's Auth
            ' may renew it once; the request then goes again.
            If HttpRequest.StatusCode = WebStatusCode.Unauthorized And Not Retried Then
                Retried = True
                If Auth.Renew(BaseURL, User, Password, Silent, Context) Then
                    LogIt LOG_WARNING, PROC_NAME, _
                        "Credentials renewed; sending the request again"
                    GoTo RetryRequest
                End If
            End If
        End If
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " (Resource: " & Resource & ")"
    Set HttpRequest = Nothing
End Function

'=======================================================
' Function: HasNoUsableAnswer
' Purpose: Whether a response stands for WinHTTP error 12152
'
' Description:
'   A 500 the server itself sent does not count.
'
' Parameters:
'   Response - the response of WebClient.Execute
'
' Returns:
'   Boolean - True for error 12152
'
' Usage:
'   If HasNoUsableAnswer(Resp) Then ...
'=======================================================
Private Function HasNoUsableAnswer(ByVal Response As WebResponse) As Boolean
    HasNoUsableAnswer = (InStr(ExecuteErrorText(Response), CStr(ERR_INVALID_RESPONSE)) > 0)
End Function

'=======================================================
' Function: ExecuteErrorText
' Purpose: The error behind a made-up 500
'
' Description:
'   WebClient.Execute raises nothing: it returns a made-up 500 whose
'   Content names the error. A 500 the server itself sent gives "".
'
' Parameters:
'   Response - the response of WebClient.Execute
'
' Returns:
'   String - the error's number and description on one line, or ""
'
' Usage:
'   ErrorText = ExecuteErrorText(Resp)
'=======================================================
Private Function ExecuteErrorText(ByVal Response As WebResponse) As String
    Dim Text As String

    If Response.StatusCode <> WebStatusCode.InternalServerError Then Exit Function
    If Left$(Response.Content, Len(EXECUTE_ERROR_TEXT)) <> EXECUTE_ERROR_TEXT Then Exit Function

    Text = Mid$(Response.Content, Len(EXECUTE_ERROR_TEXT) + 1)
    ExecuteErrorText = Trim$(Replace(Replace(Text, vbCr, " "), vbLf, " "))
End Function

'=======================================================
' Function: CleanResource
' Purpose: The resource path under the base URL
'
' Description:
'   The base URL is taken out wherever it appears; backslashes become
'   slashes; trailing and doubled slashes go.
'
' Parameters:
'   Resource - the path, or a full URL under BaseURL
'   BaseURL  - the site or API URL
'
' Returns:
'   String - the path ("" on error)
'
' Usage:
'   Res = CleanResource("https://site/docs/a", "https://site/")
'=======================================================
Private Function CleanResource(ByVal Resource As String, _
    ByVal BaseURL As String) As String

    Const PROC_NAME As String = "CleanResource"

    On Error GoTo ErrorHandler

    Resource = Replace(Resource, BaseURL, vbNullString)
    Resource = Replace(Resource, "\", "/")

    Do While Right$(Resource, 1) = "/"
        Resource = Left$(Resource, Len(Resource) - 1)
    Loop

    Do While InStr(Resource, "//") > 0
        Resource = Replace(Resource, "//", "/")
    Loop

    CleanResource = Resource
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    CleanResource = vbNullString
End Function

'=======================================================
' Function: BuildRequest
' Purpose: Build a WebRequest with its body and headers
'
' Parameters:
'   Resource     - the resource path
'   Method       - the HTTP method
'   BodyFormat   - the body format
'   Accept       - the response format
'   Body         - the body, or Nothing
'   AuthType     - "Basic" or "Bearer"
'   User         - the user
'   Password     - the password or token
'   ExtraHeaders - more headers, or Nothing
'
' Returns:
'   WebRequest - the request, or Nothing on error
'
' Usage:
'   Set Request = BuildRequest(Res, HttpGet, JSON, JSON, Nothing, "Basic", U, P)
'=======================================================
Private Function BuildRequest(ByVal Resource As String, _
    ByVal Method As WebMethod, _
    ByVal BodyFormat As WebFormat, _
    ByVal Accept As WebFormat, _
    ByVal Body As Dictionary, _
    ByVal AuthType As String, _
    ByVal User As String, _
    ByVal Password As String, _
    Optional ByVal ExtraHeaders As Dictionary = Nothing) As WebRequest

    Const PROC_NAME As String = "BuildRequest"
    Dim Request As WebRequest
    Dim HeaderKey As Variant

    On Error GoTo ErrorHandler

    Set Request = New WebRequest

    Request.Resource = Resource
    Request.Method = Method
    Request.Format = BodyFormat
    Request.ResponseFormat = Accept

    If Not Body Is Nothing Then Set Request.Body = Body

    Request.AddHeader "Authorization", AuthorizationHeader(AuthType, User, Password)

    ' Anything the caller needs on top - If-None-Match for a conditional
    ' GET, say
    If Not ExtraHeaders Is Nothing Then
        For Each HeaderKey In ExtraHeaders.Keys
            Request.AddHeader CStr(HeaderKey), CStr(ExtraHeaders(HeaderKey))
        Next HeaderKey
    End If

    Set BuildRequest = Request
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set BuildRequest = Nothing
End Function

'=======================================================
' Function: AuthorizationHeader
' Purpose: The Authorization header value
'
' Parameters:
'   AuthType - "Bearer" for a token; anything else is Basic
'   User     - the user (Basic only)
'   Password - the password, or the token for Bearer
'
' Returns:
'   String - "Bearer <token>" or "Basic <base64 user:password>"
'
' Usage:
'   Request.AddHeader "Authorization", AuthorizationHeader("Basic", U, P)
'=======================================================
Private Function AuthorizationHeader(ByVal AuthType As String, _
    ByVal User As String, _
    ByVal Password As String) As String

    Const PROC_NAME As String = "AuthorizationHeader"

    On Error GoTo ErrorHandler

    If AuthType = "Bearer" Then
        AuthorizationHeader = "Bearer " & Password
    Else
        AuthorizationHeader = "Basic " & Base64Encode(User & ":" & Password)
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    AuthorizationHeader = vbNullString
End Function

'=======================================================
' Sub: LogResponse
' Purpose: Log a response's status
'
' Parameters:
'   Response       - the response
'   ExpectedStatus - the status logged as INFO, whatever it is; 0 for none
'
' Usage:
'   LogResponse Resp, HTTP_NOT_FOUND
'=======================================================
Private Sub LogResponse(ByVal Response As WebResponse, _
    ByVal ExpectedStatus As Long)

    Const PROC_NAME As String = "HttpRequest"
    Dim ErrorText As String

    On Error Resume Next

    ' The caller knows this one and says itself what it means
    If ExpectedStatus <> 0 Then
        If Response.StatusCode = ExpectedStatus Then
            LogIt LOG_INFO, PROC_NAME, "Status " & ExpectedStatus & _
                " - handled by the caller"
            Exit Sub
        End If
    End If

    Select Case Response.StatusCode
        Case WebStatusCode.OK, WebStatusCode.Created, WebStatusCode.NoContent
            LogIt LOG_INFO, PROC_NAME, Response.StatusDescription
        Case 304
            ' Not Modified: the copy the caller already has is current
            LogIt LOG_INFO, PROC_NAME, "Not Modified (304) - nothing changed"
        Case WebStatusCode.Unauthorized
            LogIt LOG_ERROR, PROC_NAME, "Unauthorized (401)"
        Case WebStatusCode.Forbidden
            LogIt LOG_ERROR, PROC_NAME, "Forbidden (403) - User may not have permission"
        Case WebStatusCode.NotFound
            LogIt LOG_ERROR, PROC_NAME, "Not Found (404) - Resource does not exist"
        Case WebStatusCode.RequestTimeout
            If Left$(Response.StatusDescription, Len(EXECUTE_TIMEOUT_TEXT)) = EXECUTE_TIMEOUT_TEXT Then
                ErrorText = Mid$(Response.StatusDescription, Len(EXECUTE_TIMEOUT_TEXT) + 1)
                ErrorText = Trim$(Replace(Replace(ErrorText, vbCr, " "), vbLf, " "))
                LogIt LOG_ERROR, PROC_NAME, "Request failed without an answer: " & ErrorText
            Else
                LogIt LOG_ERROR, PROC_NAME, _
                    "Request Timeout (408) - Server took too long to respond"
            End If
        Case WebStatusCode.InternalServerError
            ErrorText = ExecuteErrorText(Response)
            If HasNoUsableAnswer(Response) Then
                LogIt LOG_ERROR, PROC_NAME, "No usable answer from the server (12152)"
            ElseIf Len(ErrorText) > 0 Then
                LogIt LOG_ERROR, PROC_NAME, "Request failed without an answer: error " & ErrorText
            Else
                LogIt LOG_ERROR, PROC_NAME, "Server Error (500) - Internal server error"
            End If
        Case Else
            LogIt LOG_ERROR, PROC_NAME, _
                "Status " & Response.StatusCode & ": " & Response.Content
    End Select
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log, or to the Immediate window
'
' Description:
'   With NO_TOOLS_LOG = 1 the line goes to the Immediate window;
'   otherwise to Tools_Log's WriteLog, marked as a library source.
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    Dim LevelName As String

    Select Case Level
    Case LOG_INFO: LevelName = "INFO"
    Case LOG_WARNING: LevelName = "WARNING"
    Case Else: LevelName = "ERROR"
    End Select
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub

'=======================================================
' END OF MODULE
'=======================================================
