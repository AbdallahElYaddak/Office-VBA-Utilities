VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OAuth2Authenticator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Implements IWebAuthenticator
Option Explicit

'=======================================================
' Module: OAuth2Authenticator
' Library: VBA-Utilities
' Purpose: OAuth2 authenticator for WebClient (password-grant token flow)
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Upstream: https://github.com/VBA-tools/VBA-Web
' Version: 3.0.8
' Platforms: Windows, Mac (untested; its requests go through WebClient)
'
' Description:
'   OAuth2 Authenticator v3.0.5 upstream: implements IWebAuthenticator
'   v4.* (currently using a single token-request flow only). On the first
'   request it fetches a token by POSTing the credentials as querystring
'   parameters to TokenUrl (grant_type=password), reads the token from
'   the JSON response under TokenKey, caches it in Token, and then adds
'   'Authorization: Bearer <token>' to every request. Upstream notes the
'   flow follows Salesforce's implementation (TODO generalise), see
'   http://wiki.developerforce.com/page/Digging_Deeper_into_OAuth_2.0_at_Salesforce.com
'
'   Credentials are write-only (Property Let without Get): once set, no
'   caller holding a reference can read them back; GetToken reads the
'   private backing fields.
'
'   Errors:
'     11041 / 80042b21 / -2147210463 - Error retrieving token (GetToken)
'
' Usage:
'   Dim Auth As New OAuth2Authenticator
'   Auth.Setup ClientId, ClientSecret, LoginEmail, Password
'   Auth.TokenUrl = "https://api.example.com/oauth/token"
'   Auth.TokenKey = "access_token"          ' the default
'   Set Client.Authenticator = Auth        ' token fetched on first Execute
'
' Module Variables:
'   mClientID - client id sent as client_id (write-only via ClientID)
'   mClientSecret - client secret sent as client_secret (write-only)
'   mLoginEmail - user login sent with the token request (write-only)
'   mPassword - user password sent as password (write-only)
'   TokenUrl - (public) URL of the token endpoint
'   TokenKey - (public) JSON key of the token in the response.
'     Default: "access_token"
'   Token - (public) cached bearer token; cleared = fetch again
'
' Dependencies:
'   - IWebAuthenticator: implemented (BeforeExecute, AfterExecute,
'     PrepareHttp, PrepareCurl)
'   - WebClient: Clone, Authenticator, BaseURL, Execute
'   - WebRequest: Resource, Method, AddQuerystringParam, SetHeader
'   - WebResponse: StatusCode, Data, Content
'   - WebHelpers: LogError, WebMethod.HttpPost, WebStatusCode.OK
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
'   v3.0.8 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v3.0.7 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v3.0.6 - 26-09-25
'       * Docs: upstream '' header rewritten as this banner and procedure
'         blocks.
'       * Fixed: the token request sends the login as "username" again
'         (was "LoginEmail"). The LoginEmail property keeps its name.
'   v3.0.5 - Upstream VBA-Web OAuth2 v3.0.5 (Tim Hall), vendored
'       * Local edits vs upstream: ClientId, ClientSecret, Username and
'         Password became write-only Property Let procedures; Username
'         renamed LoginEmail, also as the token request's key.
'   Full wording and older entries: ChangeLogs/OAuth2Authenticator.txt (VBA-Utilities repo)
'=======================================================

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

' Credentials are write-only (Property Let without Get) to reduce the
' read surface area - once set, no caller holding a reference can read
' them back. They are consumed internally via the private backing fields.
Private mClientID As String
Private mClientSecret As String
Private mLoginEmail As String
Private mPassword As String

Public TokenUrl As String
Public TokenKey As String
Public token As String

'=======================================================
' Property Let: ClientID
' Purpose: Set the OAuth2 client id (write-only)
'
' Parameters:
'   Value - client id, sent as client_id. Required.
'
' Usage:
'   Auth.ClientID = "my-client-id"
'=======================================================
Public Property Let ClientID(ByVal Value As String)
    mClientID = Value
End Property

'=======================================================
' Property Let: ClientSecret
' Purpose: Set the OAuth2 client secret (write-only)
'
' Parameters:
'   Value - client secret, sent as client_secret. Required.
'
' Usage:
'   Auth.ClientSecret = "..."
'=======================================================
Public Property Let ClientSecret(ByVal Value As String)
    mClientSecret = Value
End Property

'=======================================================
' Property Let: LoginEmail
' Purpose: Set the user login for the token request (write-only)
'
' Parameters:
'   Value - user login, sent under the key username. Required.
'
' Usage:
'   Auth.LoginEmail = "user@example.com"
'=======================================================
Public Property Let LoginEmail(ByVal Value As String)
    mLoginEmail = Value
End Property

'=======================================================
' Property Let: Password
' Purpose: Set the user password for the token request (write-only)
'
' Parameters:
'   Value - user password, sent as password. Required.
'
' Usage:
'   Auth.Password = "..."
'=======================================================
Public Property Let Password(ByVal Value As String)
    mPassword = Value
End Property

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Sub: Setup
' Purpose: Set all four credentials in one call
'
' Parameters:
'   ClientID - OAuth2 client id. Required.
'   ClientSecret - OAuth2 client secret. Required.
'   LoginEmail - user login. Required.
'   Password - user password. Required.
'
' Usage:
'   Auth.Setup "client-id", "client-secret", "user@example.com", "pw"
'=======================================================
Public Sub Setup(ClientID As String, ClientSecret As String, LoginEmail As String, Password As String)
    Me.ClientID = ClientID
    Me.ClientSecret = ClientSecret
    Me.LoginEmail = LoginEmail
    Me.Password = Password
End Sub

'=======================================================
' Sub: IWebAuthenticator_BeforeExecute
' Purpose: Hook before a request: fetch the token if needed and add the Bearer header
'
' Description:
'   Fetches a token with GetToken the first time (Token empty), then
'   sets 'Authorization: Bearer <Token>' on the request.
'
' Parameters:
'   Client - the WebClient that is about to execute the request. Required.
'   Request - (in/out) the WebRequest about to be executed. Required.
'
' Usage:
'   ' Called by WebClient through the interface; not called directly:
'   Set Client.Authenticator = Auth
'=======================================================
Private Sub IWebAuthenticator_BeforeExecute(ByVal Client As WebClient, ByRef Request As WebRequest)
    If Me.token = vbNullString Then
        Me.token = Me.GetToken(Client)
    End If
    
    Request.SetHeader "Authorization", "Bearer " & Me.token
End Sub

'=======================================================
' Sub: IWebAuthenticator_AfterExecute
' Purpose: Hook after a request has been executed (no action)
'
' Description:
'   Empty. Upstream placeholder: e.g. handle 401 Unauthorized or other issues.
'
' Parameters:
'   Client - the WebClient that executed the request. Required.
'   Request - the WebRequest that was just executed. Required.
'   Response - (in/out) the WebResponse to the request. Required.
'
' Usage:
'   ' Called by WebClient.Execute through the interface
'=======================================================
Private Sub IWebAuthenticator_AfterExecute(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Response As WebResponse)
    ' e.g. Handle 401 Unauthorized or other issues
End Sub

'=======================================================
' Sub: IWebAuthenticator_PrepareHttp
' Purpose: Hook for updating the WinHttpRequest before send (no action)
'
' Description:
'   Empty. Upstream placeholder: e.g. update options, headers, etc.
'
' Parameters:
'   Client - the WebClient preparing the request. Required.
'   Request - the WebRequest being prepared. Required.
'   Http - (in/out) the WinHttpRequest object. Required.
'
' Usage:
'   ' Called by WebClient.PrepareHttpRequest through the interface
'=======================================================
Private Sub IWebAuthenticator_PrepareHttp(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Http As Object)
    ' e.g. Update option, headers, etc.
End Sub

'=======================================================
' Sub: IWebAuthenticator_PrepareCurl
' Purpose: Hook for updating the cURL command before send (no action)
'
' Description:
'   Empty. Upstream placeholder: e.g. add flags to cURL.
'
' Parameters:
'   Client - the WebClient preparing the request. Required.
'   Request - the WebRequest being prepared. Required.
'   Curl - (in/out) the cURL command line. Required.
'
' Usage:
'   ' Called by WebClient.PrepareCurlRequest through the interface
'=======================================================
Private Sub IWebAuthenticator_PrepareCurl(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Curl As String)
    ' e.g. Add flags to cURL
End Sub

'=======================================================
' Function: GetToken
' Purpose: Request a token from TokenUrl for the given client
'
' Description:
'   Internal (upstream @internal). Clones the client without its
'   authenticator or BaseURL (to avoid accidental interactions), POSTs
'   grant_type=password plus client_id, client_secret, username (from
'   LoginEmail) and
'   password as querystring parameters to TokenUrl, and returns
'   Response.Data(TokenKey) on 200 OK. Any failure is logged through
'   WebHelpers.LogError and raised as
'   11041 / 80042b21 / -2147210463 from OAuth2Authenticator.GetToken.
'
' Parameters:
'   auth_Client - the WebClient whose settings (proxy, timeout, ...) the
'     token request uses. Required.
'
' Returns:
'   String - the access token
'
' Usage:
'   Auth.Token = Auth.GetToken(Client)
'=======================================================
Public Function GetToken(auth_Client As WebClient) As String
    ' Generate token request using client credentials flow
    ' This is currently setup using Salesforce's implementation
    ' TODO Generalize flow
    ' [Digging Deeper into OAuth 2.0 on Force.com](http://wiki.developerforce.com/page/Digging_Deeper_into_OAuth_2.0_at_Salesforce.com)
    
    On Error GoTo auth_Cleanup
    
    Dim auth_TokenClient As WebClient
    Dim auth_Request As New WebRequest
    Dim auth_Response As WebResponse
    
    ' Clone client (to avoid accidental interactions)
    Set auth_TokenClient = auth_Client.Clone
    Set auth_TokenClient.Authenticator = Nothing
    auth_TokenClient.BaseURL = vbNullString
    
    ' Prepare token request
    '@Ignore UnassignedVariableUsage
    auth_Request.Resource = Me.TokenUrl
    auth_Request.Method = WebMethod.HttpPost
    
    auth_Request.AddQuerystringParam "grant_type", "password"
    auth_Request.AddQuerystringParam "client_id", mClientID
    auth_Request.AddQuerystringParam "client_secret", mClientSecret
    auth_Request.AddQuerystringParam "username", mLoginEmail
    auth_Request.AddQuerystringParam "password", mPassword
    
    Set auth_Response = auth_TokenClient.Execute(auth_Request)
    
    If auth_Response.StatusCode = WebStatusCode.OK Then
        GetToken = auth_Response.Data(Me.TokenKey)
    Else
        Err.Raise 11041 + vbObjectError, _
            Description:=auth_Response.StatusCode & ": " & auth_Response.Content
    End If
    
auth_Cleanup:

    Set auth_TokenClient = Nothing
    Set auth_Request = Nothing
    Set auth_Response = Nothing
    
    ' Rethrow error
    If Err.Number <> 0 Then
        Dim auth_ErrorDescription As String
        
        auth_ErrorDescription = "An error occurred while retrieving token." & vbNewLine
        If Err.Number - vbObjectError <> 11041 Then
            auth_ErrorDescription = auth_ErrorDescription & _
                Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": "
        End If
        auth_ErrorDescription = auth_ErrorDescription & Err.Description
    
        WebHelpers.LogError auth_ErrorDescription, "OAuth2Authenticator.GetToken", 11041 + vbObjectError
        Err.Raise 11041 + vbObjectError, "OAuth2Authenticator.GetToken", auth_ErrorDescription
    End If
End Function

' ============================================= '
' Private Methods
' ============================================= '

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the default TokenKey
'
' Usage:
'   Dim Auth As New OAuth2Authenticator   ' TokenKey = "access_token"
'=======================================================
Private Sub Class_Initialize()
    Me.TokenKey = "access_token"
End Sub


