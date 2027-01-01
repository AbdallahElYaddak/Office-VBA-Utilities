VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IWebAuthenticator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'=======================================================
' Module: IWebAuthenticator
' Library: VBA-Utilities
' Purpose: Interface that WebClient authenticators implement
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Upstream: https://github.com/VBA-tools/VBA-Web
' Version: 4.1.9
' Platforms: Windows, Mac (untested)
'
' Description:
'   Interface for creating authenticators for the rest client
'   (IWebAuthenticator v4.1.6 upstream). WebClient holds one in its
'   Authenticator property and calls the four hooks around every
'   request: BeforeExecute before the request is prepared, PrepareHttp
'   (Windows) or PrepareCurl (Mac) just before it is sent, and
'   AfterExecute once the response has come back. An implementing class
'   declares 'Implements IWebAuthenticator' and supplies all four
'   procedures (see OAuth2Authenticator). The bodies here are empty; the
'   class is only ever used as a type.
'
' Usage:
'   ' In an authenticator class:
'   Implements IWebAuthenticator
'   Private Sub IWebAuthenticator_BeforeExecute(ByVal Client As WebClient, _
'       ByRef Request As WebRequest)
'       Request.SetHeader "Authorization", "Bearer ..."
'   End Sub
'
'   ' Attaching it:
'   Set Client.Authenticator = Auth       ' every Execute now calls the hooks
'
' Dependencies:
'   - WebClient: the Client parameter type of every hook
'   - WebRequest: the Request parameter type of every hook
'   - WebResponse: the Response parameter type of AfterExecute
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
'   v4.1.9 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v4.1.8 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v4.1.7 - 26-09-24
'       * Docs only: upstream '' header rewritten as this banner and
'         procedure blocks. No code changed.
'   v4.1.6 - Upstream VBA-Web IWebAuthenticator v4.1.6 (Tim Hall), vendored
'       * Matches upstream master apart from the header comment.
'   Full wording and older entries: ChangeLogs/IWebAuthenticator.txt (VBA-Utilities repo)
'=======================================================

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Sub: BeforeExecute
' Purpose: Hook for taking action before a request is executed
'
' Description:
'   Called by WebClient before the request is prepared, so headers,
'   cookies or querystring parameters added here are sent. E.g. add
'   headers, cookies, etc.
'
' Parameters:
'   Client - the WebClient that is about to execute the request. Required.
'   Request - (in/out) the WebRequest about to be executed. Required.
'
' Usage:
'   Private Sub IWebAuthenticator_BeforeExecute(ByVal Client As WebClient, _
'       ByRef Request As WebRequest)
'       Request.SetHeader "Authorization", "Bearer " & Token
'   End Sub
'=======================================================
Public Sub BeforeExecute(ByVal Client As WebClient, ByRef Request As WebRequest)
    ' e.g Add headers, cookies, etc.
End Sub

'=======================================================
' Sub: AfterExecute
' Purpose: Hook for taking action after a request has been executed
'
' Description:
'   Called by WebClient.Execute once the response exists. E.g. handle
'   401 Unauthorized or other issues, updating Response in place.
'
' Parameters:
'   Client - the WebClient that executed the request. Required.
'   Request - the WebRequest that was just executed. Required.
'   Response - (in/out) the WebResponse to the request. Required.
'
' Usage:
'   Private Sub IWebAuthenticator_AfterExecute(ByVal Client As WebClient, _
'       ByVal Request As WebRequest, ByRef Response As WebResponse)
'       If Response.StatusCode = WebStatusCode.Unauthorized Then ...
'   End Sub
'=======================================================
Public Sub AfterExecute(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Response As WebResponse)
    ' e.g. Handle 401 Unauthorized or other issues
End Sub

'=======================================================
' Sub: PrepareHttp
' Purpose: Hook for updating the WinHttpRequest before it is sent
'
' Description:
'   Windows path only. E.g. update options, headers, etc. on the
'   late-bound WinHttp.WinHttpRequest.5.1 object.
'
' Parameters:
'   Client - the WebClient preparing the request. Required.
'   Request - the WebRequest being prepared. Required.
'   Http - (in/out) the WinHttpRequest object, typed As Object. Required.
'
' Usage:
'   Private Sub IWebAuthenticator_PrepareHttp(ByVal Client As WebClient, _
'       ByVal Request As WebRequest, ByRef Http As Object)
'       Http.SetClientCertificate "..."
'   End Sub
'=======================================================
Public Sub PrepareHttp(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Http As Object)
    ' e.g. Update option, headers, etc.
End Sub

'=======================================================
' Sub: PrepareCurl
' Purpose: Hook for updating the cURL command before it is sent
'
' Description:
'   Mac path only. E.g. add flags to the cURL command string.
'
' Parameters:
'   Client - the WebClient preparing the request. Required.
'   Request - the WebRequest being prepared. Required.
'   Curl - (in/out) the cURL command line built so far. Required.
'
' Usage:
'   Private Sub IWebAuthenticator_PrepareCurl(ByVal Client As WebClient, _
'       ByVal Request As WebRequest, ByRef Curl As String)
'       Curl = Curl & " --cert ..."
'   End Sub
'=======================================================
Public Sub PrepareCurl(ByVal Client As WebClient, ByVal Request As WebRequest, ByRef Curl As String)
    ' e.g. Add flags to cURL
End Sub
