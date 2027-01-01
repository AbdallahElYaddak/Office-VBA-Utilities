VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IHttpAuth"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Class: IHttpAuth
' Library: VBA-Utilities
' Purpose: Interface a project implements to give HTTP requests credentials
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows, Mac (untested)
'
' Description:
'   Tools_Http's HttpRequest calls the implementation it is given around
'   the request:
'     Resolve   - before it: fill in the URL, user, password, auth type
'                 and extra headers the caller left blank
'     Responded - after every answer: the status code, so the project
'                 can remember which sites refuse their own tokens
'     Renew     - after a 401, at most once per request: get a fresh
'                 token; True makes HttpRequest send the request again
'   Context is the project's own: whatever Resolve stores there comes
'   back unchanged in Responded and Renew for the same request (say,
'   "this was the second site"). Nested requests - a Renew that calls
'   the server itself - each get their own.
'
'   The class is only ever used as a type: its bodies are empty. An
'   implementing class declares 'Implements IHttpAuth' and supplies all
'   three members. Tools_Plone hands the project's to every Plone
'   request (PloneSetAuth, or the project's PloneAuthProvider); other
'   callers pass one to HttpRequest's Auth.
'
' Usage:
'   ' In the project's class:
'   Implements IHttpAuth
'   Private Function IHttpAuth_Resolve(BaseURL As String, ...) As Boolean
'       If Len(BaseURL) = 0 Then BaseURL = MySiteURL
'       ...
'   End Function
'
'   ' Once, at startup (Plone):
'   PloneSetAuth New MyPloneAuth
'
' Dependencies:
'   - Dictionary: the Headers parameter type of Resolve
'   - Host: Any
'
' Change Log:
'   v2.1 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.0 - 26-10-24
'       * Renamed from IPloneAuth: HttpRequest (Tools_Http) calls it,
'         Tools_Plone through it
'       * Resolve takes Path, the request's path as the caller built it,
'         instead of Resource and FolderPath
'   v1.0 - 26-10-24
'       * Original version, for Tools_Plone 1.0 (the credential hooks that were one
'         project's API_Plone ConfigureAPICredentials and its 401 retry)
'   Full wording and older entries: ChangeLogs/IHttpAuth.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' Function: Resolve
' Purpose: Fill in what the caller left blank, before a request
'
' Parameters:
'   BaseURL  - in/out: the site URL ("" when the caller gave none).
'              May be changed, e.g. to send the request elsewhere.
'   User     - in/out: the user name or email
'   Password - in/out: the password or token
'   AuthType - in/out: "Basic" or "Bearer"
'   Headers  - in/out: extra request headers (Nothing when none; set it
'              to a new Dictionary to add some)
'   Path     - the request's path as the caller built it, before the
'              site URL is taken out of it (Tools_Plone: with "/++api++/"
'              unless the call was marked "/noapi/")
'   Silent   - True when the caller wants no prompts
'   Context  - out: anything; handed back to Responded and Renew
'
' Returns:
'   Boolean - True when credentials were found. False is logged; the
'             request is still sent.
'
' Usage:
'   (called by Tools_Http)
'=======================================================
Public Function Resolve(ByRef BaseURL As String, _
    ByRef User As String, _
    ByRef Password As String, _
    ByRef AuthType As String, _
    ByRef Headers As Dictionary, _
    ByVal Path As String, _
    ByVal Silent As Boolean, _
    ByRef Context As Variant) As Boolean
End Function

'=======================================================
' Sub: Responded
' Purpose: Hear every answer the server gave
'
' Parameters:
'   BaseURL    - the site URL the request went to
'   StatusCode - the HTTP status
'   Retried    - True when this answer is to the request sent again
'                after Renew
'   Context    - what Resolve stored for this request
'
' Usage:
'   (called by Tools_Http)
'=======================================================
Public Sub Responded(ByVal BaseURL As String, _
    ByVal StatusCode As Long, _
    ByVal Retried As Boolean, _
    ByVal Context As Variant)
End Sub

'=======================================================
' Function: Renew
' Purpose: Get fresh credentials after a 401
'
' Parameters:
'   BaseURL  - the site URL that refused them
'   User     - in/out: the user
'   Password - in/out: the password or token; set it to the new one
'   Silent   - True when the caller wants no prompts
'   Context  - what Resolve stored for this request
'
' Returns:
'   Boolean - True to send the request again with User and Password
'
' Usage:
'   (called by Tools_Http)
'=======================================================
Public Function Renew(ByVal BaseURL As String, _
    ByRef User As String, _
    ByRef Password As String, _
    ByVal Silent As Boolean, _
    ByVal Context As Variant) As Boolean
End Function
