Attribute VB_Name = "Tools_Plone"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Plone
' Library: VBA-Utilities
' Purpose: Client for the Plone 6 REST API (plone.restapi)
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.7
' Platforms: Windows (ADODB.Stream for downloads; Tools_PloneTus)
'
' Description:
'   Requests to a Plone site: content read, create, update and delete,
'   folders and catalog search, file upload (base64 JSON, or
'   Tools_PloneTus from 10 MB) and download, workflow transitions,
'   password reset. PloneRequest is the core every other call goes
'   through; it builds "<site>/++api++/<path>/<endpoint>" (or the plain
'   path for a resource marked "/noapi/") and sends it through
'   Tools_Http's HttpRequest.
'
'   Credentials: every call takes an optional site URL, user and
'   password. What a caller leaves blank comes from the project's
'   IHttpAuth, when it has one: Resolve fills it in before each
'   request, Responded hears every status, and after a 401 Renew may
'   supply a new password, and the request is sent once more. The
'   project registers its IHttpAuth with PloneSetAuth; when none is
'   registered (at first use, or after VBA lost its state) Tools_Plone
'   asks for one once through the project's PloneAuthProvider, if the
'   project has it (see Project supplies). Only Plone calls use it:
'   a project calling another API through HttpRequest passes its own
'   credentials.
'
'   Statuses are tested against VBA-Web's WebStatusCode; callers have
'   Tools_Http's HTTP_* constants.
'
' Usage:
'   ' A project with one site and fixed credentials:
'   Set Resp = PloneGet("documents/report", "https://site.example/", User, Pwd)
'   If Resp.StatusCode = HTTP_OK Then Debug.Print Resp.Data("title")
'
'   ' A project with an IHttpAuth (once, at startup):
'   PloneSetAuth New MyPloneAuth
'   Set Items = PloneSearch("documents", "File", Array("title", "modified"))
'   Set Resp = PloneCreate("Document", "notes", Array("title"), Array("Minutes"))
'   Path = PloneDownloadFile("documents/report.docx")    ' into %TEMP%
'   Set Resp = PloneTransition("documents/report", "publish")
'
' Module Variables:
'   mAuth        - the project's IHttpAuth (PloneSetAuth)
'   mAuthAsked   - PloneAuthProvider was asked already (once per state)
'   mCurrentProc - the public call in progress, for log lines
'
' Dependencies:
'   - Tools_Http: HttpRequest, version 1.2 or later (ExpectedStatus),
'     and the HTTP_* constants for callers
'   - WebResponse: the result type of most calls
'   - WebHelpers: WebMethod, WebFormat, WebStatusCode, ConvertFileToBase64
'   - Dictionary: request bodies and headers
'   - IHttpAuth: the project's credential hooks
'   - Tools_PloneTus: PloneTusUpload, PloneTusReplace (files from 10 MB)
'   - Tools_FileFolder: GetFileName, GetAValidFileName
'   - Tools_FileSystem: FileExists
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: WebClient, WebRequest (through Tools_Http)
'   - Host: Any
'   - Project supplies: optionally PloneAuthProvider(ByVal Probe As
'     IHttpAuth) As IHttpAuth, a Function returning the project's
'     IHttpAuth; reached by name, so it handles its own errors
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
'   v2.7 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.6 - 26-12-30
'       * PloneUploadFile with Overwrite replaces the File of the same
'         title: it did not find a name with a space, so it added another
'         File, and one it did find sent the update to the folder
'       * PloneUploadFile with Overwrite uploads nothing when the folder
'         cannot be listed, and looks past the folder's first 25 items
'   v2.5 - 26-12-28
'       * PloneUploadFile waits up to 60 s for a new file under 10 MB, as
'         PloneUpdateFile does (was 2 s: a slow site read as a failed
'         upload)
'   v2.4 - 26-12-24
'       * PloneRequest: new optional ExpectedStatus, passed to HttpRequest
'         (Tools_Http 1.2): that status is logged as INFO, not as an ERROR
'   v2.3 - 26-12-18
'       * PloneDownloadFile's file-name lookup takes a null file, image or
'         parent as missing (IsObject) instead of failing on it with
'         error 13
'   v2.2 - 26-12-03
'       * PloneDownloadFile returns "" and logs an error when the body is
'         empty, cannot be written, or the file-name lookup fails (was a
'         0-byte file, or a file with no name, returned as a good download)
'   v2.1 - 26-11-05
'       * PloneDownloadFile and its file-name lookup go through ++api++
'         (were the plain path, "/noapi/"); the same bytes come back
'   v2.0 - 26-10-24
'       * The HTTP half moves to Tools_Http: PloneRequest builds the Plone
'         path and calls HttpRequest, which sends it, logs the status and
'         runs the 401 retry. The HTTP_* constants are Tools_Http's.
'       * IPloneAuth is now IHttpAuth (PloneSetAuth, PloneAuthProvider);
'         Resolve gets the request's path instead of Resource and
'         FolderPath
'   v1.0 - 26-10-24
'       * The generic half of one project's API_Plone 3.1: UseAPI -> PloneRequest,
'         CreateBody -> PloneBody, GetAPIContent -> PloneGet, CreateAPIContent ->
'         PloneCreate, UpdateAPIContent -> PloneUpdate, DeleteAPIContent -> PloneDelete,
'         CheckAPIFolder -> PloneCheckFolder, CreateAPIFolder -> PloneCreateFolder,
'         GetAPIFolder -> PloneSearch, ResetAPIPassword -> PloneResetPassword,
'         UploadAPIFile -> PloneUploadFile, UpdateAPIFile -> PloneUpdateFile,
'         DownloadAPIFile -> PloneDownloadFile, GetAPIDocumentName -> PloneFileName,
'         UpdateAPIFileWorkflow -> PloneTransition, GetAPIFileWorkflowTransitions ->
'         PloneTransitions
'       * Credentials through IPloneAuth (PloneSetAuth, or the project's
'         PloneAuthProvider) instead of one project's globals, registry and credential
'         modules
'       * PloneDownloadFile: ToFolder (a folder, default %TEMP%) replaces
'         ToTemplatesFolder
'       * Public HTTP_* status constants (were one project's Global_Constants)
'       * PloneBody no longer treats values with a file prefix ("...File:<path>") as
'         files
'       * PloneFileField (was API_Plone's Private FileAsDic) is Public: a
'         local file as a body's file field
'   Full wording and older entries: ChangeLogs/Tools_Plone.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Plone"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Request timeouts, milliseconds: ordinary calls, and calls carrying
' or fetching a file
Private Const PLONE_TIMEOUT_MS As Long = 2000
Private Const PLONE_LONG_TIMEOUT_MS As Long = 60000

' Files at or above this size go through Tools_PloneTus (chunked raw
' bytes with resume) instead of the base64-JSON path. Smaller files
' stay on base64: one JSON round trip beats TUS's session POST + chunk
' PATCH sequence for small payloads. Set very high to disable, or 1 to
' force TUS.
Private Const USE_TUS_MIN_SIZE_BYTES As Long = 10485760  ' 10 MB

' The project's "Project supplies" function that returns its IHttpAuth
Private Const AUTH_PROVIDER As String = "PloneAuthProvider"

Private mAuth As IHttpAuth
Private mAuthAsked As Boolean
Private mCurrentProc As String

'=======================================================
' CREDENTIALS
'=======================================================

'=======================================================
' Sub: PloneSetAuth
' Purpose: Register the project's IHttpAuth
'
' Description:
'   Every later call asks it for whatever credentials the caller left
'   blank. Nothing clears it: register it again after VBA loses its
'   state, or let Tools_Plone ask PloneAuthProvider (see the banner).
'
' Parameters:
'   Auth - the project's IHttpAuth; Nothing unregisters it
'
' Usage:
'   PloneSetAuth New MyPloneAuth
'=======================================================
Public Sub PloneSetAuth(ByVal Auth As IHttpAuth)
    Set mAuth = Auth
    mAuthAsked = True
End Sub

'=======================================================
' Function: CurrentAuth
' Purpose: The registered IHttpAuth, asking the project once if none
'
' Description:
'   With none registered, runs the project's PloneAuthProvider by name,
'   once per VBA state. The provider takes a Probe typed as this
'   project's IHttpAuth: Application.Run by a bare name also finds
'   procedures in other loaded projects, and theirs fail on the type
'   (error 13) before they run, so no other project's credentials come
'   back. A project without the provider gets Nothing.
'
' Returns:
'   IHttpAuth - the project's, or Nothing
'
' Usage:
'   Set Auth = CurrentAuth()
'=======================================================
Private Function CurrentAuth() As IHttpAuth
    Const PROC_NAME As String = "CurrentAuth"
    Dim Probe As IHttpAuth
    Dim Found As Object

    If mAuth Is Nothing And Not mAuthAsked Then
        mAuthAsked = True
        On Error Resume Next
        Set Probe = New IHttpAuth
        Set Found = Application.Run(AUTH_PROVIDER, Probe)
        If Err.Number <> 0 Then
            LogIt LOG_INFO, PROC_NAME, "No " & AUTH_PROVIDER & " in the project (" & _
                Err.Number & "); credentials only from the callers"
        ElseIf TypeOf Found Is IHttpAuth Then
            Set mAuth = Found
            LogIt LOG_INFO, PROC_NAME, "Credentials from " & AUTH_PROVIDER
        End If
        On Error GoTo 0
    End If
    Set CurrentAuth = mAuth
End Function

'=======================================================
' Sub: ResolveCredentials
' Purpose: Fill in the URL, user and password for a call made outside
'          PloneRequest (Tools_PloneTus)
'
' Parameters:
'   BaseURL    - in/out: the site URL
'   User       - in/out: the user
'   Password   - in/out: the password or token
'   Resource   - the endpoint, as given
'   FolderPath - the folder path, as given
'
' Usage:
'   ResolveCredentials BaseURL, User, Password, "", FolderPath
'=======================================================
Private Sub ResolveCredentials(ByRef BaseURL As String, _
    ByRef User As String, _
    ByRef Password As String, _
    ByVal Resource As String, _
    ByVal FolderPath As String)

    Const PROC_NAME As String = "ResolveCredentials"
    Dim Auth As IHttpAuth
    Dim AuthType As String
    Dim Headers As Dictionary
    Dim Context As Variant

    On Error GoTo ErrorHandler

    Set Auth = CurrentAuth()
    If Auth Is Nothing Then Exit Sub
    AuthType = "Basic"
    Auth.Resolve BaseURL, User, Password, AuthType, Headers, _
        PlonePath(Resource, FolderPath, BaseURL), False, Context
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' CORE REQUEST
'=======================================================

'=======================================================
' Function: PloneRequest
' Purpose: Send one request to a Plone site
'
' Description:
'   Builds the Plone path ("/++api++/<folder>/<resource>", or the plain
'   path for a call marked "/noapi/") and sends it through Tools_Http's
'   HttpRequest with the project's IHttpAuth (unless Anonymous), which
'   fills in the credentials, hears the status, and after a 401 may
'   renew them once: the request is then sent again.
'
' Parameters:
'   Body         - request body, Nothing for none
'   Method       - HttpGet, HttpPost, HttpPatch, HttpDelete, ...
'   Resource     - the endpoint or path, relative or a full URL; a
'                  "/noapi/" in it sends the plain path, not ++api++.
'                  Default "".
'   FolderPath   - folder the endpoint is under. Default "".
'   BaseURL      - site URL. Default "": from IHttpAuth.
'   User         - user name or email. Default "": from IHttpAuth.
'   Password     - password or token. Default "": from IHttpAuth.
'   Timeout      - milliseconds. Default 0: 2000.
'   BodyFormat   - body format. Default JSON.
'   AuthType     - "Basic" or "Bearer" (Password is the token).
'                  Default "Basic".
'   Accept       - response format. Default JSON.
'   UseHTTP      - True to allow an insecure (http or unverified)
'                  connection. Default False.
'   Silent       - True for no prompts (passed to IHttpAuth).
'                  Default False.
'   ExtraHeaders - more request headers, name -> value. Default Nothing.
'   Anonymous    - True to skip IHttpAuth: the request carries only
'                  what the caller gave. Default False.
'   ExpectedStatus - a status that is an ordinary answer here (404 for
'                  "none yet", say): logged as INFO, not as an ERROR.
'                  Only the log changes. Default 0: none.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneRequest(Nothing, HttpGet, "@types")
'   Set Resp = PloneRequest(Body, HttpPost, "notes", Timeout:=60000)
'=======================================================
Public Function PloneRequest(ByVal Body As Dictionary, _
    ByVal Method As WebMethod, _
    Optional ByVal Resource As String = vbNullString, _
    Optional ByVal FolderPath As String = vbNullString, _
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
    Optional ByVal Anonymous As Boolean = False, _
    Optional ByVal ExpectedStatus As Long = 0) As WebResponse

    Dim Auth As IHttpAuth
    Dim Path As String

    On Error GoTo ErrorHandler

    ' The project's credentials for whatever the caller left blank
    If Not Anonymous Then Set Auth = CurrentAuth()

    Path = PlonePath(Resource, FolderPath, BaseURL)
    If Timeout = 0 Then Timeout = PLONE_TIMEOUT_MS

    Set PloneRequest = HttpRequest(Body, Method, Path, BaseURL, User, Password, _
        Timeout, BodyFormat, AuthType, Accept, UseHTTP, Silent, ExtraHeaders, Auth, _
        ExpectedStatus)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, mCurrentProc, "Error " & Err.Number & ": " & Err.Description & _
        " (Resource: " & Resource & ")"
    Set PloneRequest = Nothing
End Function

'=======================================================
' Function: PlonePath
' Purpose: The Plone path for an endpoint under a folder
'
' Description:
'   Normally "/++api++/<folder>/<resource>". A "/noapi/" anywhere marks
'   a plain path: the marker is removed from all three (BaseURL too) and
'   the path is "<folder>/<resource>". The site URL stays in: Tools_Http
'   takes it out once IHttpAuth has filled it in.
'
' Parameters:
'   Resource   - the endpoint or path
'   FolderPath - the folder path
'   BaseURL    - in/out: the site URL ("/noapi/" removed from it)
'
' Returns:
'   String - the path ("" on error)
'
' Usage:
'   Path = PlonePath("@search?b_size=10", "documents", URL)
'=======================================================
Private Function PlonePath(ByVal Resource As String, _
    ByVal FolderPath As String, _
    ByRef BaseURL As String) As String

    Const PROC_NAME As String = "PlonePath"
    Const NO_API As String = "/noapi/"

    On Error GoTo ErrorHandler

    If InStr(Resource, NO_API) > 0 Or InStr(BaseURL, NO_API) > 0 Or _
        InStr(FolderPath, NO_API) > 0 Then
        BaseURL = Replace(BaseURL, NO_API, vbNullString)
        PlonePath = Replace(FolderPath, NO_API, vbNullString) & "/" & _
            Replace(Resource, NO_API, vbNullString)
    Else
        PlonePath = "/++api++/" & FolderPath & "/" & Resource
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    PlonePath = vbNullString
End Function

'=======================================================
' REQUEST BODIES
'=======================================================

'=======================================================
' Function: PloneBody
' Purpose: Build a request body from parallel field and value arrays
'
' Description:
'   "@type" is lower-cased with spaces as underscores; an empty "title"
'   becomes "Title"; a "file" value is a local path, sent as base64
'   (filename, content type, data). Other values go in as they are,
'   except empty strings, which are left out. Without a "title", one is
'   added when AddTitle is True: the file's name, or "Title".
'
' Parameters:
'   Fields   - array of field names
'   Values   - array of values, parallel to Fields
'   AddTitle - add a title when there is none. Default True.
'
' Returns:
'   Dictionary - the body, or Nothing when the arrays do not match
'
' Usage:
'   Set Body = PloneBody(Array("@type", "title"), Array("Folder", "Minutes"))
'=======================================================
Public Function PloneBody(ByRef Fields As Variant, _
    ByRef Values As Variant, _
    Optional ByVal AddTitle As Boolean = True) As Dictionary

    Const PROC_NAME As String = "PloneBody"
    Dim Body As Dictionary
    Dim FileName As String
    Dim i As Long
    Dim ErrorMsg As String

    On Error GoTo ErrorHandler

    If Not ValidBodyInputs(Fields, Values, ErrorMsg) Then
        LogIt LOG_ERROR, PROC_NAME, "Validation error: " & ErrorMsg
        Set PloneBody = Nothing
        Exit Function
    End If

    Set Body = New Dictionary

    For i = LBound(Fields) To UBound(Fields)
        AddBodyField Body, Fields(i), Values(i), FileName
    Next i

    If AddTitle And Not Body.Exists("title") Then
        If Len(FileName) > 0 Then
            Body.Add "title", FileName
        Else
            Body.Add "title", "Title"
        End If
    End If

    Set PloneBody = Body
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneBody = Nothing
End Function

'=======================================================
' Function: ValidBodyInputs
' Purpose: Check PloneBody's arrays
'
' Parameters:
'   Fields   - the field names
'   Values   - the values
'   ErrorMsg - out: what is wrong
'
' Returns:
'   Boolean - True when both are arrays with the same bounds
'
' Usage:
'   If Not ValidBodyInputs(F, V, Msg) Then ...
'=======================================================
Private Function ValidBodyInputs(ByRef Fields As Variant, _
    ByRef Values As Variant, _
    ByRef ErrorMsg As String) As Boolean

    ValidBodyInputs = False

    If IsEmpty(Fields) Then
        ErrorMsg = "Fields array is empty"
        Exit Function
    End If

    If IsEmpty(Values) Then
        ErrorMsg = "Values array is empty"
        Exit Function
    End If

    If Not IsArray(Fields) Then
        ErrorMsg = "Fields parameter is not an array"
        Exit Function
    End If

    If Not IsArray(Values) Then
        ErrorMsg = "Values parameter is not an array"
        Exit Function
    End If

    If UBound(Fields) <> UBound(Values) Or LBound(Fields) <> LBound(Values) Then
        ErrorMsg = "Fields and Values arrays have mismatched bounds"
        Exit Function
    End If

    ValidBodyInputs = True
End Function

'=======================================================
' Sub: AddBodyField
' Purpose: Add one field to a request body
'
' Parameters:
'   Body       - the body
'   FieldName  - the field
'   FieldValue - its value
'   FileName   - in/out: the file's name, once a "file" field is seen
'
' Usage:
'   AddBodyField Body, "title", "Minutes", FileName
'=======================================================
Private Sub AddBodyField(ByRef Body As Dictionary, _
    ByVal FieldName As String, _
    ByVal FieldValue As Variant, _
    ByRef FileName As String)

    Dim TitleValue As String

    On Error Resume Next

    Select Case FieldName
        Case "@type"
            Body.Add FieldName, LCase$(Replace(CStr(FieldValue), " ", "_"))

        Case "title"
            TitleValue = CStr(FieldValue)
            Body.Add "title", IIf(Len(TitleValue) > 0, TitleValue, "Title")

        Case "file"
            If Len(FileName) = 0 Then
                FileName = GetFileName(CStr(FieldValue))
            End If
            If Len(FileName) Then
                Body.Add "file", PloneFileField(CStr(FieldValue))
            Else
                Body.Add "file", FileName
            End If

        Case Else
            If TypeName(FieldValue) = "String" Then
                If Len(CStr(FieldValue)) > 0 Then Body.Add FieldName, FieldValue
            Else
                Body.Add FieldName, FieldValue
            End If
    End Select
End Sub

'=======================================================
' Function: PloneFileField
' Purpose: A local file as Plone's file field (base64)
'
' Parameters:
'   FName - full path of the file
'
' Returns:
'   Dictionary - filename, encoding, content-type, data; empty on error
'
' Usage:
'   Body.Add "file", PloneFileField("C:\Docs\Minutes.docx")
'=======================================================
Public Function PloneFileField(ByVal FName As String) As Dictionary
    Const PROC_NAME As String = "PloneFileField"
    Dim FileObj As Dictionary
    Dim FileName As String
    Dim FileExt As String

    On Error GoTo ErrorHandler

    Set FileObj = New Dictionary

    If Len(FName) = 0 Then
        Set PloneFileField = FileObj
        Exit Function
    End If

    FileName = GetFileName(FName, True)
    FileExt = LCase$(Right$(FileName, Len(FileName) - InStrRev(FileName, ".")))

    FileObj.Add "filename", FileName
    FileObj.Add "encoding", "base64"
    FileObj.Add "content-type", ContentTypeOf(FileExt)
    FileObj.Add "data", ConvertFileToBase64(FName)

    Set PloneFileField = FileObj
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " (File: " & FName & ")"
    Set PloneFileField = New Dictionary
End Function

'=======================================================
' Function: ContentTypeOf
' Purpose: The MIME type for a file extension
'
' Parameters:
'   FileExt - the extension, without the dot
'
' Returns:
'   String - the MIME type; "*/*" when unknown
'
' Usage:
'   CT = ContentTypeOf("docx")
'=======================================================
Private Function ContentTypeOf(ByVal FileExt As String) As String
    Select Case LCase$(FileExt)
    Case "txt", "csv": ContentTypeOf = "text/plain"
    Case "jpeg", "jpg": ContentTypeOf = "image/jpeg"
    Case "gif": ContentTypeOf = "image/gif"
    Case "ico": ContentTypeOf = "image/x-icon"
    Case "png": ContentTypeOf = "image/png"
    Case "pdf": ContentTypeOf = "application/pdf"
    Case "xls": ContentTypeOf = "application/vnd.ms-excel"
    Case "xlsx": ContentTypeOf = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    Case "xlsm": ContentTypeOf = "application/vnd.ms-excel.sheet.macroEnabled.12"
    Case "doc": ContentTypeOf = "application/msword"
    Case "docx": ContentTypeOf = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    Case "docm": ContentTypeOf = "application/vnd.ms-word.document.macroEnabled.12"
    Case "dotx": ContentTypeOf = "application/vnd.openxmlformats-officedocument.wordprocessingml.template"
    Case "dotm": ContentTypeOf = "application/vnd.ms-word.template.macroEnabled.12"
    Case "exe": ContentTypeOf = "application/vnd.microsoft.portable-executable"
    Case "msi": ContentTypeOf = "application/x-msdownload"
    Case "zip": ContentTypeOf = "application/zip"
    Case Else: ContentTypeOf = "*/*"
    End Select
End Function

'=======================================================
' CONTENT
'=======================================================

'=======================================================
' Function: PloneGet
' Purpose: Read the content at a URL or path
'
' Parameters:
'   URL      - the content's URL or path
'   BaseURL  - site URL. Default "": from IHttpAuth.
'   User     - user. Default "": from IHttpAuth.
'   Password - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneGet("documents/report")
'=======================================================
Public Function PloneGet(ByVal URL As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneGet"

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(URL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty URL"
        Exit Function
    End If

    Set PloneGet = PloneRequest(Nothing, WebMethod.HttpGet, URL, , BaseURL, User, Password)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneGet = Nothing
End Function

'=======================================================
' Function: PloneDelete
' Purpose: Delete the content at a URL or path
'
' Parameters:
'   URL      - the content's URL or path
'   BaseURL  - site URL. Default "": from IHttpAuth.
'   User     - user. Default "": from IHttpAuth.
'   Password - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneDelete("notes/old-note")
'=======================================================
Public Function PloneDelete(ByVal URL As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneDelete"

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(URL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty URL"
        Exit Function
    End If

    Set PloneDelete = PloneRequest(Nothing, WebMethod.HttpDelete, URL, , BaseURL, User, Password)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneDelete = Nothing
End Function

'=======================================================
' Function: PloneCreate
' Purpose: Create content in a folder
'
' Description:
'   The body comes from PloneBody(Fields, Values); ContentType is its
'   "@type" when Fields has none. A body with a file waits 60 s, other
'   bodies 2 s.
'
' Parameters:
'   ContentType - the portal type, e.g. "Document"
'   FolderPath  - the folder to create it in. Default "": site root.
'   Fields      - field names. Optional.
'   Values      - values, parallel to Fields. Optional.
'   BaseURL     - site URL. Default "": from IHttpAuth.
'   User        - user. Default "": from IHttpAuth.
'   Password    - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneCreate("Document", "notes", Array("title"), Array("Minutes"))
'=======================================================
Public Function PloneCreate(ByVal ContentType As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByRef Fields As Variant, _
    Optional ByRef Values As Variant, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneCreate"
    Dim Body As Dictionary
    Dim Timeout As Long

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME

    Set Body = PloneBody(Fields, Values)
    If Body Is Nothing Then Set Body = New Dictionary
    If Not Body.Exists("@type") Then Body.Add "@type", ContentType

    If Body.Exists("file") Then
        Timeout = PLONE_LONG_TIMEOUT_MS
    Else
        Timeout = PLONE_TIMEOUT_MS
    End If

    Set PloneCreate = PloneRequest(Body, WebMethod.HttpPost, FolderPath, , _
        BaseURL, User, Password, Timeout:=Timeout)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneCreate = Nothing
End Function

'=======================================================
' Function: PloneUpdate
' Purpose: Change fields of existing content (PATCH)
'
' Parameters:
'   FolderPath - the content's URL or path
'   Fields     - field names. Optional.
'   Values     - values, parallel to Fields. Optional.
'   BaseURL    - site URL. Default "": from IHttpAuth.
'   User       - user. Default "": from IHttpAuth.
'   Password   - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneUpdate(TaskURL, Array("title"), Array("New title"))
'=======================================================
Public Function PloneUpdate(ByVal FolderPath As String, _
    Optional ByRef Fields As Variant, _
    Optional ByRef Values As Variant, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneUpdate"
    Dim Body As Dictionary

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FolderPath) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty folder Path"
        Exit Function
    End If

    Set Body = PloneBody(Fields, Values, False)

    Set PloneUpdate = PloneRequest(Body, WebMethod.HttpPatch, FolderPath, , _
        BaseURL, User, Password, Timeout:=PLONE_LONG_TIMEOUT_MS)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneUpdate = Nothing
End Function

'=======================================================
' Function: PloneFileName
' Purpose: The file name of a File content item
'
' Parameters:
'   DocumentURL - the item's URL or path
'   BaseURL     - site URL. Default "": from IHttpAuth.
'   User        - user. Default "": from IHttpAuth.
'   Password    - password or token. Default "": from IHttpAuth.
'
' Returns:
'   String - its file's name, or "" on error
'
' Usage:
'   Name = PloneFileName("documents/report")
'=======================================================
Public Function PloneFileName(ByVal DocumentURL As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As String

    Const PROC_NAME As String = "PloneFileName"
    Dim Response As WebResponse

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(DocumentURL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty document URL"
        Exit Function
    End If

    Set Response = PloneRequest(Nothing, WebMethod.HttpGet, DocumentURL, , _
        BaseURL, User, Password)

    If Response Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to get document name: " & DocumentURL
    ElseIf Response.StatusCode = WebStatusCode.OK Then
        PloneFileName = Response.Data("file")("filename")
    Else
        LogIt LOG_ERROR, PROC_NAME, "Failed to get document name: " & DocumentURL & _
            " - " & Response.Content
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    PloneFileName = vbNullString
End Function

'=======================================================
' FOLDERS AND SEARCH
'=======================================================

'=======================================================
' Function: PloneCheckFolder
' Purpose: Read a folder (its items, and whether it exists)
'
' Parameters:
'   FolderPath - the folder's URL or path
'   BaseURL    - site URL. Default "": from IHttpAuth.
'   User       - user. Default "": from IHttpAuth.
'   Password   - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer (404 when it does not exist), or Nothing
'
' Usage:
'   If PloneCheckFolder("notes").StatusCode = HTTP_OK Then ...
'=======================================================
Public Function PloneCheckFolder(ByVal FolderPath As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneCheckFolder"

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FolderPath) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty folder Path"
        Exit Function
    End If

    Set PloneCheckFolder = PloneRequest(Nothing, WebMethod.HttpGet, FolderPath, , _
        BaseURL, User, Password)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneCheckFolder = Nothing
End Function

'=======================================================
' Function: PloneCreateFolder
' Purpose: Create a Folder
'
' Parameters:
'   FolderName  - the new folder's title
'   FolderPath  - the parent folder. Default "": site root.
'   Description - its description. Default "".
'   NoNav       - exclude it from navigation. Default True.
'   BaseURL     - site URL. Default "": from IHttpAuth.
'   User        - user. Default "": from IHttpAuth.
'   Password    - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneCreateFolder("2026", "minutes")
'=======================================================
Public Function PloneCreateFolder(ByVal FolderName As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal Description As String = vbNullString, _
    Optional ByVal NoNav As Boolean = True, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneCreateFolder"
    Dim Body As Dictionary

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FolderName) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty folder name"
        Exit Function
    End If

    Set Body = New Dictionary
    Body.Add "@type", "Folder"
    Body.Add "title", FolderName
    Body.Add "exclude_from_nav", IIf(NoNav, "1", "0")
    If Len(Description) > 0 Then Body.Add "description", Description

    Set PloneCreateFolder = PloneRequest(Body, WebMethod.HttpPost, FolderPath, , _
        BaseURL, User, Password)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneCreateFolder = Nothing
End Function

'=======================================================
' Function: PloneSearch
' Purpose: Search the catalog under a folder (@search)
'
' Description:
'   A FolderPath starting "NoSearch_" lists that folder through its
'   own query string instead of @search (the prefix is removed).
'   A filter value may be an array: each element becomes its own
'   "&<filter>=<value>".
'
' Parameters:
'   FolderPath     - the folder to search. Default "": site root.
'   DocType        - portal_type filter. Default "": all.
'   MetadataFields - array of metadata fields to return. Optional.
'   SearchFilters  - array of index names to filter on. Optional.
'   Filters        - array of values, parallel to SearchFilters. Optional.
'   SortOnFields   - array of indexes to sort on. Optional.
'   BatchSize      - most items returned. Default 9999.
'   BaseURL        - site URL. Default "": from IHttpAuth.
'   User           - user. Default "": from IHttpAuth.
'   Password       - password or token. Default "": from IHttpAuth.
'
' Returns:
'   Collection - the items, or Nothing on error
'
' Usage:
'   Set Items = PloneSearch("documents", "File", Array("title", "modified"), _
'       Array("review_state"), Array("published"))
'=======================================================
Public Function PloneSearch(Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal DocType As String = vbNullString, _
    Optional ByRef MetadataFields As Variant, _
    Optional ByRef SearchFilters As Variant, _
    Optional ByRef Filters As Variant, _
    Optional ByRef SortOnFields As Variant, _
    Optional ByVal BatchSize As Long = 9999, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As Collection

    Const PROC_NAME As String = "PloneSearch"
    Dim Response As WebResponse
    Dim QueryString As String

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME

    QueryString = BuildSearchQuery(FolderPath, DocType, MetadataFields, _
        SearchFilters, Filters, SortOnFields, BatchSize)

    Set Response = PloneRequest(Nothing, WebMethod.HttpGet, QueryString, FolderPath, _
        BaseURL, User, Password)

    If Response Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Response is Nothing"
    ElseIf Response.StatusCode = WebStatusCode.OK Then
        Set PloneSearch = Response.Data("items")
    Else
        LogIt LOG_ERROR, PROC_NAME, "Failed to get folder: " & QueryString & _
            " - " & Response.Content
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneSearch = Nothing
End Function

'=======================================================
' Function: BuildSearchQuery
' Purpose: The query string for PloneSearch
'
' Parameters:
'   FolderPath     - in/out: the folder ("NoSearch_" removed from it)
'   DocType        - portal_type filter, "" for all
'   MetadataFields - metadata fields to return, or missing
'   SearchFilters  - index names to filter on, or missing
'   Filters        - values, parallel to SearchFilters, or missing
'   SortOnFields   - indexes to sort on, or missing
'   BatchSize      - most items returned
'
' Returns:
'   String - "@search?b_size=..." (or "?b_size=..." for NoSearch_)
'
' Usage:
'   Q = BuildSearchQuery(Folder, "File", Fields, Names, Vals, Sort, 50)
'=======================================================
Private Function BuildSearchQuery(ByRef FolderPath As String, _
    ByVal DocType As String, _
    ByRef MetadataFields As Variant, _
    ByRef SearchFilters As Variant, _
    ByRef Filters As Variant, _
    ByRef SortOnFields As Variant, _
    ByVal BatchSize As Long) As String

    Dim QueryString As String
    Dim i As Long
    Dim j As Long

    On Error Resume Next

    If Left$(FolderPath, 9) = "NoSearch_" Then
        FolderPath = Right$(FolderPath, Len(FolderPath) - 9)
    Else
        QueryString = "@search"
    End If

    QueryString = QueryString & "?b_size=" & BatchSize

    If Len(DocType) > 0 Then
        QueryString = QueryString & "&portal_type=" & DocType
    End If

    If Not IsMissing(MetadataFields) Then
        For i = LBound(MetadataFields) To UBound(MetadataFields)
            QueryString = QueryString & "&metadata_fields=" & MetadataFields(i)
        Next i
    End If

    If Not IsMissing(SearchFilters) And Not IsMissing(Filters) Then
        For i = LBound(SearchFilters) To UBound(SearchFilters)
            If InStr(TypeName(Filters(i)), "()") Then
                For j = LBound(Filters(i)) To UBound(Filters(i))
                    QueryString = QueryString & "&" & SearchFilters(i) & "=" & Filters(i)(j)
                Next j
            Else
                QueryString = QueryString & "&" & SearchFilters(i) & "=" & Filters(i)
            End If
        Next i
    End If

    If Not IsMissing(SortOnFields) Then
        For i = LBound(SortOnFields) To UBound(SortOnFields)
            QueryString = QueryString & "&sort_on=" & SortOnFields(i)
        Next i
    End If

    BuildSearchQuery = QueryString
End Function

'=======================================================
' USERS
'=======================================================

'=======================================================
' Function: PloneResetPassword
' Purpose: Ask the site to send a user a password-reset email
'
' Description:
'   Sent without credentials. A blank BaseURL or UserID comes from
'   IHttpAuth (its URL and user).
'
' Parameters:
'   UserID  - the user's id or email. Default "": from IHttpAuth.
'   BaseURL - site URL. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing when there is no URL or user
'
' Usage:
'   Set Resp = PloneResetPassword("user@example.com", "https://site/")
'=======================================================
Public Function PloneResetPassword(Optional ByVal UserID As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneResetPassword"
    Dim Password As String

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(BaseURL) = 0 Or Len(UserID) = 0 Then
        ResolveCredentials BaseURL, UserID, Password, vbNullString, vbNullString
    End If

    If Len(UserID) = 0 Or Len(BaseURL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Error " & BaseURL & ": " & UserID
    Else
        Set PloneResetPassword = PloneRequest(Nothing, WebMethod.HttpPost, _
            "/@users/" & UserID & "/reset-password", , BaseURL, Anonymous:=True)
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneResetPassword = Nothing
End Function

'=======================================================
' FILES
'=======================================================

'=======================================================
' Function: PloneUploadFile
' Purpose: Upload a local file as a new File
'
' Description:
'   With Overwrite, a File already in the folder whose title is the
'   local file's name is updated instead (PloneUpdateFile); when the
'   folder cannot be listed, nothing is uploaded. Files of 10 MB and
'   more go through Tools_PloneTus; the answer is then the item, read
'   back.
'
' Parameters:
'   FilePath   - the local file
'   FolderPath - the folder to put it in. Default "": site root.
'   BaseURL    - site URL. Default "": from IHttpAuth.
'   User       - user. Default "": from IHttpAuth.
'   Password   - password or token. Default "": from IHttpAuth.
'   Overwrite  - update a File of the same title. Default False.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneUploadFile("C:\Docs\Minutes.docx", "minutes")
'=======================================================
Public Function PloneUploadFile(ByVal FilePath As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString, _
    Optional ByVal Overwrite As Boolean = False) As WebResponse

    Const PROC_NAME As String = "PloneUploadFile"
    Dim Body As Dictionary
    Dim FileName As String
    Dim ItemPath As String
    Dim FileSize As Long
    Dim TusResult As Dictionary
    Dim NewResourceUrl As String

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FilePath) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty file Path"
        Exit Function
    End If

    FileName = GetFileName(FilePath, True)

    ' Already there: update it instead (PloneUpdateFile has its own TUS
    ' route for large files)
    If Overwrite Then
        If Not FindFileByTitle(FileName, FolderPath, BaseURL, User, Password, ItemPath) Then
            LogIt LOG_ERROR, PROC_NAME, "Not uploaded: could not check " & _
                FolderPath & " for an earlier " & FileName
            Exit Function
        End If
        mCurrentProc = PROC_NAME
        If Len(ItemPath) > 0 Then
            Set PloneUploadFile = PloneUpdateFile(FilePath, ItemPath, FileName, _
                BaseURL, User, Password)
            Exit Function
        End If
    End If

    ' Large new files: chunked TUS
    FileSize = FileLen(FilePath)
    If FileSize >= USE_TUS_MIN_SIZE_BYTES Then
        LogIt LOG_INFO, PROC_NAME, "File " & FileSize & " bytes >= " & _
            USE_TUS_MIN_SIZE_BYTES & "; routing to TUS."
        ' Tools_PloneTus takes them filled in; given ones stay as they are
        If Len(BaseURL) = 0 Or Len(User) = 0 Or Len(Password) = 0 Then
            ResolveCredentials BaseURL, User, Password, vbNullString, FolderPath
        End If
        Set TusResult = PloneTusUpload(FilePath, FolderPath, FileName, _
            BaseURL, User, Password)
        If Not TusResult Is Nothing Then
            If TusResult("success") Then
                ' The new file's URL when the server gave one, else the
                ' folder
                If TusResult.Exists("resource_url") Then
                    NewResourceUrl = TusResult("resource_url")
                Else
                    NewResourceUrl = FolderPath
                End If
                Set PloneUploadFile = PloneGet(NewResourceUrl, BaseURL, User, Password)
            Else
                LogIt LOG_ERROR, PROC_NAME, "TUS upload failed: " & TusResult("error")
            End If
        Else
            LogIt LOG_ERROR, PROC_NAME, "TUS upload returned Nothing"
        End If
        Exit Function
    End If

    ' Small new files: base64 JSON
    Set Body = PloneBody(Array("title", "file"), Array(FileName, FilePath))
    Body.Add "@type", "File"

    Set PloneUploadFile = PloneRequest(Body, WebMethod.HttpPost, FolderPath, , _
        BaseURL, User, Password, Timeout:=PLONE_LONG_TIMEOUT_MS)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneUploadFile = Nothing
End Function

'=======================================================
' Function: FindFileByTitle
' Purpose: The path of the File in a folder that has a given title
'
' Description:
'   Looks at the folder's own items only, never in its subfolders. With
'   several of that title, the first is taken and a warning logged.
'
' Parameters:
'   Title      - the title to look for, in any letter case
'   FolderPath - the folder
'   BaseURL    - site URL, or "" (from IHttpAuth)
'   User       - user, or "" (from IHttpAuth)
'   Password   - password or token, or "" (from IHttpAuth)
'   ItemPath   - out: the File's path, "" when there is none
'
' Returns:
'   Boolean - False when the folder could not be listed
'
' Usage:
'   If FindFileByTitle("Plan.pdf", "reports", "", "", "", Path) Then ...
'=======================================================
Private Function FindFileByTitle(ByVal Title As String, _
    ByVal FolderPath As String, _
    ByVal BaseURL As String, _
    ByVal User As String, _
    ByVal Password As String, _
    ByRef ItemPath As String) As Boolean

    Const PROC_NAME As String = "FindFileByTitle"
    Dim Itms As Collection
    Dim Itm As Dictionary
    Dim ItemURL As String
    Dim Matches As Long
    Dim i As Long

    On Error GoTo ErrorHandler

    ItemPath = vbNullString
    Set Itms = PloneSearch("NoSearch_" & FolderPath, BaseURL:=BaseURL, _
        User:=User, Password:=Password)
    If Itms Is Nothing Then Exit Function

    For i = 1 To Itms.Count
        Set Itm = Itms(i)
        ' A title can be null; "&" takes that as ""
        If StrComp(Itm.Item("@type") & vbNullString, "File", vbTextCompare) = 0 And _
            StrComp(Itm.Item("title") & vbNullString, Title, vbTextCompare) = 0 Then
            Matches = Matches + 1
            If Matches = 1 Then ItemURL = CStr(Itm.Item("@id"))
        End If
    Next i

    If Matches > 1 Then
        LogIt LOG_WARNING, PROC_NAME, Matches & " Files titled " & Title & _
            " in " & FolderPath & "; using the first, " & ItemURL
    End If
    If Matches > 0 Then
        If Right$(ItemURL, 1) = "/" Then ItemURL = Left$(ItemURL, Len(ItemURL) - 1)
        ItemPath = FolderPath
        If Right$(ItemPath, 1) <> "/" Then ItemPath = ItemPath & "/"
        ItemPath = ItemPath & Mid$(ItemURL, InStrRev(ItemURL, "/") + 1)
    End If
    FindFileByTitle = True
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    ItemPath = vbNullString
    FindFileByTitle = False
End Function

'=======================================================
' Function: PloneUpdateFile
' Purpose: Replace the file of an existing File
'
' Description:
'   Files of 10 MB and more go through Tools_PloneTus; the answer is
'   then the item, read back, so callers can still read Data("@id").
'
' Parameters:
'   FilePath   - the local file
'   FolderPath - the File's URL or path. Default "".
'   FileName   - its title and file name. Default "": the local name.
'   BaseURL    - site URL. Default "": from IHttpAuth.
'   User       - user. Default "": from IHttpAuth.
'   Password   - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneUpdateFile("C:\Docs\Minutes.docx", "minutes/minutes.docx")
'=======================================================
Public Function PloneUpdateFile(ByVal FilePath As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal FileName As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneUpdateFile"
    Dim Body As Dictionary
    Dim FileSize As Long
    Dim TusResult As Dictionary

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FilePath) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty file Path"
        Exit Function
    End If

    If Len(FileName) = 0 Then FileName = GetFileName(FilePath, True)

    ' Large files: chunked TUS. The base64 path below holds the whole
    ' file in memory and inflates it by a third.
    FileSize = FileLen(FilePath)
    If FileSize >= USE_TUS_MIN_SIZE_BYTES Then
        LogIt LOG_INFO, PROC_NAME, "File " & FileSize & " bytes >= " & _
            USE_TUS_MIN_SIZE_BYTES & "; routing to TUS."
        ' Tools_PloneTus takes them filled in; given ones stay as they are
        If Len(BaseURL) = 0 Or Len(User) = 0 Or Len(Password) = 0 Then
            ResolveCredentials BaseURL, User, Password, vbNullString, FolderPath
        End If
        Set TusResult = PloneTusReplace(FilePath, FolderPath, FileName, _
            BaseURL, User, Password)
        If Not TusResult Is Nothing Then
            If TusResult("success") Then
                Set PloneUpdateFile = PloneGet(FolderPath, BaseURL, User, Password)
            Else
                LogIt LOG_ERROR, PROC_NAME, "TUS update failed: " & TusResult("error")
            End If
        Else
            LogIt LOG_ERROR, PROC_NAME, "TUS update returned Nothing"
        End If
        Exit Function
    End If

    Set Body = New Dictionary
    Body.Add "@type", "File"
    Body.Add "title", FileName
    Body.Add "file", PloneFileField(FilePath)

    Set PloneUpdateFile = PloneRequest(Body, WebMethod.HttpPatch, FolderPath, , _
        BaseURL, User, Password, Timeout:=PLONE_LONG_TIMEOUT_MS)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneUpdateFile = Nothing
End Function

'=======================================================
' Function: PloneDownloadFile
' Purpose: Download a File's file to a local folder
'
' Description:
'   Adds "/@@download/file" when the URL has no @@download. The request
'   goes through ++api++, like every other call: a refused credential
'   answers 401, which HttpRequest renews once through IHttpAuth. A 404 is
'   tried once more with the URL lower-cased and spaces as dashes.
'   Without a name with an extension in FName, the name is looked up on
'   the server. When the local copy is open (locked), the download is
'   saved as "<name> (n).<ext>" (see SaveStreamUnlocked).
'
' Parameters:
'   FileURL    - the File's URL or path
'   AsTemplate - kept for callers; not used. Default False.
'   FName      - the local file name. Default "": the server's.
'   BaseURL    - site URL. Default "": from IHttpAuth.
'   User       - user. Default "": from IHttpAuth.
'   Password   - password or token. Default "": from IHttpAuth.
'   ToFolder   - the folder to save into, which must exist.
'                Default "": %TEMP%.
'
' Returns:
'   String - the local path, or "" on error
'
' Usage:
'   Path = PloneDownloadFile("templates/minutes.dotx")
'   Path = PloneDownloadFile(URL, ToFolder:="C:\Data\Temp")
'=======================================================
Public Function PloneDownloadFile(ByVal FileURL As String, _
    Optional ByVal AsTemplate As Boolean = False, _
    Optional ByVal FName As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString, _
    Optional ByVal ToFolder As String = vbNullString) As String

    Const PROC_NAME As String = "PloneDownloadFile"
    Const DOWNLOAD_SUFFIX As String = "/@@download/file"
    Dim Response As WebResponse

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FileURL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty file URL"
        Exit Function
    End If

    If InStr(FileURL, "@@download") = 0 Then FileURL = FileURL & DOWNLOAD_SUFFIX

    Set Response = PloneRequest(Nothing, WebMethod.HttpGet, FileURL, , _
        BaseURL, User, Password, Timeout:=PLONE_LONG_TIMEOUT_MS)

    If Response Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to download: " & FileURL
    ElseIf Response.StatusCode = WebStatusCode.NotFound Then
        ' Try with lowercase and dashes
        If FileURL <> Replace(LCase$(FileURL), " ", "-") Then
            PloneDownloadFile = PloneDownloadFile(Replace(LCase$(FileURL), " ", "-"), _
                AsTemplate, FName, BaseURL, User, Password, ToFolder)
        End If
    ElseIf Response.StatusCode = WebStatusCode.OK Then
        PloneDownloadFile = SaveDownloadedFile(Response, FileURL, FName, _
            BaseURL, User, Password, ToFolder)
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    PloneDownloadFile = vbNullString
End Function

'=======================================================
' Function: SaveDownloadedFile
' Purpose: Save a download's body to disk
'
' Parameters:
'   Response - the download's response
'   FileURL  - the File's URL, to look its name up
'   FName    - in/out: the bare file name; looked up when it has no
'              extension; the full saved path on return
'   BaseURL  - site URL, for the name lookup
'   User     - user, for the name lookup
'   Password - password or token, for the name lookup
'   ToFolder - the folder; "" for %TEMP%. Default "".
'
' Returns:
'   String - the saved path, or "" on failure: an empty body, a body
'   that cannot be written, a failed file-name lookup or a failed save
'   (each logged at LOG_ERROR)
'
' Usage:
'   Path = SaveDownloadedFile(Resp, URL, "", BaseURL, User, Pwd)
'=======================================================
Private Function SaveDownloadedFile(ByVal Response As WebResponse, _
    ByVal FileURL As String, _
    ByRef FName As String, _
    ByVal BaseURL As String, _
    ByVal User As String, _
    ByVal Password As String, _
    Optional ByVal ToFolder As String = vbNullString) As String

    Const PROC_NAME As String = "SaveDownloadedFile"
    Dim Stream As Object
    Dim MetaResponse As WebResponse
    Dim Stage As String

    On Error GoTo ErrorHandler

    Stage = "writing the body to a stream"
    Set Stream = CreateObject("ADODB.Stream")
    Stream.Open
    Stream.Type = 1 ' adTypeBinary
    Stream.Write Response.Body
    If Stream.Size = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty download, nothing saved: " & FileURL
        GoTo Cleanup
    End If

    ' The server's file name when none was given
    If InStr(FName, ".") = 0 Then
        Stage = "looking up the file name"
        If InStr(FileURL, "@@download") Then
            FileURL = Left$(FileURL, InStr(FileURL, "/@@download") - 1)
        End If

        Set MetaResponse = PloneRequest(Nothing, WebMethod.HttpGet, FileURL, , _
            BaseURL, User, Password)
        If MetaResponse Is Nothing Then
            LogIt LOG_ERROR, PROC_NAME, "No file name, nothing saved: no answer for " & FileURL
            GoTo Cleanup
        End If
        If MetaResponse.StatusCode <> WebStatusCode.OK Then
            LogIt LOG_ERROR, PROC_NAME, "No file name, nothing saved: status " & _
                MetaResponse.StatusCode & " for " & FileURL
            GoTo Cleanup
        End If

        If IsObject(MetaResponse.Data("file")) Then
            FName = MetaResponse.Data("file")("filename")
        ElseIf IsObject(MetaResponse.Data("image")) Then
            FName = MetaResponse.Data("image")("filename")
        ElseIf IsObject(MetaResponse.Data("parent")) Then
            FName = MetaResponse.Data("parent")("title")
        End If
        If Len(FName) = 0 Then
            LogIt LOG_ERROR, PROC_NAME, "No file name, nothing saved: empty name for " & FileURL
            GoTo Cleanup
        End If
    End If

    Stage = "saving to disk"
    If Len(ToFolder) = 0 Then ToFolder = Environ("Temp")
    FName = ToFolder & "\" & FName
    FName = Replace(FName, "\\", "\")

    ' When the copy there is open (locked) it is kept and the download
    ' goes to "<name> (n).<ext>" instead
    SaveDownloadedFile = SaveStreamUnlocked(Stream, FName)
    If Len(SaveDownloadedFile) > 0 Then FName = SaveDownloadedFile

Cleanup:
    On Error Resume Next
    If Not Stream Is Nothing Then Stream.Close
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " (" & Stage & ") | " & FileURL
    SaveDownloadedFile = vbNullString
    Resume Cleanup
End Function

'=======================================================
' Function: SaveStreamUnlocked
' Purpose: Save a stream to a path, or beside it when the path is locked
'
' Description:
'   Overwrites Path. When a file is already there and cannot be
'   overwritten - open in Word, typically: ADODB raises 3004, "Write to
'   file failed", and leaves the old copy - the unused "(n)" copies are
'   deleted and the download is saved under the next free name
'   (GetAValidFileName), "<name> (2).<ext>" and so on. Any other failure
'   is logged and returns "".
'
' Parameters:
'   Stream - open ADODB.Stream holding the download
'   Path   - full path to save to
'
' Returns:
'   String - the path actually saved to, or "" on failure
'
' Usage:
'   Saved = SaveStreamUnlocked(Stream, Environ("Temp") & "\Minutes.dotx")
'=======================================================
Private Function SaveStreamUnlocked(ByVal Stream As Object, ByVal Path As String) As String
    Const PROC_NAME As String = "SaveStreamUnlocked"
    Const ADSAVE_CREATE_OVERWRITE As Long = 2

    Dim Folder As String
    Dim BaseName As String
    Dim Ext As String
    Dim Target As String
    Dim Pos As Long
    Dim ErrNumber As Long
    Dim ErrText As String

    On Error Resume Next

    ' "C:\Folder\" / "Minutes" / ".dotx"
    Pos = InStrRev(Path, "\")
    Folder = Left$(Path, Pos)
    BaseName = Mid$(Path, Pos + 1)
    Pos = InStrRev(BaseName, ".")
    If Pos > 0 Then
        Ext = Mid$(BaseName, Pos)
        BaseName = Left$(BaseName, Pos - 1)
    End If

    Target = Path
    Err.Clear
    Stream.SaveToFile Target, ADSAVE_CREATE_OVERWRITE
    ErrNumber = Err.Number
    ErrText = Err.Description

    ' A file there that cannot be overwritten is open (locked): save
    ' beside it. Nothing there means a real failure.
    If ErrNumber <> 0 And FileExists(Target) Then
        DeleteUnusedCopies Folder, BaseName, Ext, Target
        Target = GetAValidFileName(Path)
        If Len(Target) > 0 Then
            Err.Clear
            Stream.SaveToFile Target, ADSAVE_CREATE_OVERWRITE
            ErrNumber = Err.Number
            ErrText = Err.Description
            If ErrNumber = 0 Then
                LogIt LOG_WARNING, PROC_NAME, Path & " is open; saved as " & Target
            End If
        End If
    End If

    If ErrNumber = 0 And Len(Target) > 0 Then
        DeleteUnusedCopies Folder, BaseName, Ext, Target
        SaveStreamUnlocked = Target
    Else
        LogIt LOG_ERROR, PROC_NAME, "Error " & ErrNumber & " saving " & Path & ": " & ErrText
        SaveStreamUnlocked = vbNullString
    End If
End Function

'=======================================================
' Sub: DeleteUnusedCopies
' Purpose: Delete the "(n)" copies SaveStreamUnlocked left behind
'
' Description:
'   Deletes every "<BaseName> (<digits>)<Ext>" in Folder except Keep. A
'   copy still open in Word cannot be deleted and stays until a later
'   download. The plain "<BaseName><Ext>" is never deleted here: the
'   next download overwrites it.
'
' Parameters:
'   Folder   - folder, with a trailing backslash
'   BaseName - file name without extension
'   Ext      - extension with its dot, or ""
'   Keep     - full path of the copy just saved
'
' Usage:
'   DeleteUnusedCopies "C:\Folder\", "Minutes", ".dotx", Saved
'=======================================================
Private Sub DeleteUnusedCopies(ByVal Folder As String, _
    ByVal BaseName As String, _
    ByVal Ext As String, _
    ByVal Keep As String)

    Dim Found As String
    Dim Number As String
    Dim Names As Collection
    Dim Item As Variant

    On Error Resume Next

    ' Collect first: Kill inside a Dir loop upsets the loop
    Set Names = New Collection
    Found = Dir$(Folder & BaseName & " (*)" & Ext)
    Do While Len(Found) > 0
        Names.Add Found
        Found = Dir$()
    Loop

    For Each Item In Names
        If Left$(Item, Len(BaseName) + 2) = BaseName & " (" And _
            Right$(Item, Len(Ext) + 1) = ")" & Ext Then
            Number = Mid$(Item, Len(BaseName) + 3, _
                Len(Item) - Len(BaseName) - Len(Ext) - 3)
            If Len(Number) > 0 And Not Number Like "*[!0-9]*" _
                And Folder & Item <> Keep Then
                Kill Folder & Item ' fails, and is skipped, while open
            End If
        End If
    Next Item
End Sub

'=======================================================
' WORKFLOW
'=======================================================

'=======================================================
' Function: PloneTransition
' Purpose: Run a workflow transition on content
'
' Parameters:
'   FileURL      - the content's URL or path
'   TransitionID - the transition id ("publish"), or a full
'                  ".../@workflow/<id>" URL
'   BaseURL      - site URL. Default "": from IHttpAuth.
'   User         - user. Default "": from IHttpAuth.
'   Password     - password or token. Default "": from IHttpAuth.
'
' Returns:
'   WebResponse - the answer, or Nothing on error
'
' Usage:
'   Set Resp = PloneTransition("documents/report", "publish")
'=======================================================
Public Function PloneTransition(ByVal FileURL As String, _
    ByVal TransitionID As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As WebResponse

    Const PROC_NAME As String = "PloneTransition"

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(FileURL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty file URL"
        Exit Function
    End If
    If Len(TransitionID) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty transition ID"
        Exit Function
    End If

    If InStr(TransitionID, "/@workflow/") > 0 Then
        Set PloneTransition = PloneRequest(Nothing, WebMethod.HttpPost, TransitionID, , _
            BaseURL, User, Password)
    Else
        Set PloneTransition = PloneRequest(Nothing, WebMethod.HttpPost, _
            FileURL & "/@workflow/" & TransitionID, , BaseURL, User, Password)
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneTransition = Nothing
End Function

'=======================================================
' Function: PloneTransitions
' Purpose: The workflow transitions available on content
'
' Parameters:
'   DocURL   - the content's URL or path
'   BaseURL  - site URL. Default "": from IHttpAuth.
'   User     - user. Default "": from IHttpAuth.
'   Password - password or token. Default "": from IHttpAuth.
'
' Returns:
'   Collection - the transitions (each with "@id" and "title"), or
'                Nothing on error
'
' Usage:
'   Set Trs = PloneTransitions("documents/report")
'=======================================================
Public Function PloneTransitions(ByVal DocURL As String, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString) As Collection

    Const PROC_NAME As String = "PloneTransitions"
    Dim Response As WebResponse

    On Error GoTo ErrorHandler

    mCurrentProc = PROC_NAME
    If Len(DocURL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty document URL"
        Exit Function
    End If

    Set Response = PloneRequest(Nothing, WebMethod.HttpGet, "/noapi/" & DocURL & "/@workflow", , _
        BaseURL, User, Password)

    If Response Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to get workflow transitions: " & DocURL
    ElseIf Response.StatusCode = WebStatusCode.OK Then
        Set PloneTransitions = Response.Data("transitions")
    Else
        LogIt LOG_ERROR, PROC_NAME, "Failed to get workflow transitions: " & DocURL & _
            " - " & Response.Content
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set PloneTransitions = Nothing
End Function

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
