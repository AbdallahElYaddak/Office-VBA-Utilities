VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebRequest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'=======================================================
' Module: WebRequest
' Library: VBA-Utilities
' Purpose: Describe one HTTP request: resource, method, format, body and headers
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Upstream: https://github.com/VBA-tools/VBA-Web
' Version: 4.1.9
' Platforms: Windows, Mac (untested)
'
' Description:
'   WebRequest v4.1.6 upstream. `WebRequest` is used to create detailed
'   requests (including formatting, querystrings, headers, cookies, and
'   much more). WebClient.Execute sends it; Body is converted to text by
'   RequestFormat and the response parsed by ResponseFormat, through
'   WebHelpers.
'
'   Errors:
'     11020 / 80042b0c / -2147210484 - Cannot add body parameter to
'       non-Dictionary (AddBodyParameter)
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Resource = "users/{Id}"
'
'   Request.Method = WebMethod.HttpPut
'   Request.RequestFormat = WebFormat.UrlEncoded
'   Request.ResponseFormat = WebFormat.Json
'
'   Dim Body As New Dictionary
'   Body.Add "name", "XYZ"
'   Body.Add "project", "VBA-Web"
'   Set Request.Body = Body
'
'   Request.AddUrlSegment "Id", 123
'   Request.AddQuerystringParam "api_key", "abcd"
'   Request.AddHeader "Authorization", "Token ..."
'
'   ' -> PUT (Client.BaseUrl)users/123?api_key=abcd
'   '    Authorization: Token ...
'   '
'   '    name=XYZ&project=VBA-Web
'
' Module Variables:
'   Resource - (public) request part of the url, appended to BaseUrl
'   Method - (public) WebMethod: GET, POST, PUT, PATCH, DELETE
'   Headers - (public) Collection of KeyValue headers (use AddHeader)
'   QuerystringParams - (public) Collection of KeyValue (AddQuerystringParam)
'   UrlSegments - (public) Dictionary of {name} replacements (AddUrlSegment)
'   Cookies - (public) Collection of KeyValue cookies (use AddCookie)
'   UserAgent - (public) User-Agent header. Default: WebUserAgent
'   web_pRequestFormat / web_pResponseFormat - backing fields of the formats
'   web_pCustomRequestFormat / web_pCustomResponseFormat - custom converter
'     names
'   web_pBody - the body as set (String, Array or object)
'   web_pConvertedBody - cached Body converted by RequestFormat
'   web_pContentType / web_pAccept - explicit header overrides
'   web_pContentLength - explicit Content-Length; -1 = length of Body
'   web_pId - nonce behind the ID property
'
' Dependencies:
'   - Dictionary: Body, UrlSegments, KeyValue items, CreateFromOptions
'     Options
'   - WebHelpers: ConvertToFormat, FormatToMediaType, UrlEncode,
'     ConvertToUrlEncoded, CreateKeyValue, AddOrReplaceInKeyValues,
'     CloneCollection, CloneDictionary, CreateNonce, LogError, WebUserAgent,
'     WebFormat, WebMethod, UrlEncodingMode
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
'   v4.1.7 - 26-09-25
'       * Docs: upstream '' header rewritten as this banner and procedure
'         blocks.
'       * Fixed: Property Let Accept no longer sets ResponseFormat, which
'         raised a type mismatch on any Accept value and broke Clone.
'   v4.1.6 - Upstream VBA-Web WebRequest v4.1.6 (Tim Hall), vendored
'       * Local edits vs upstream: AcceptEncoding and its header removed;
'         Let Accept also set ResponseFormat (fixed in v4.1.7); Prepare
'         sends Content-Type/Length only when Method is not GET.
'       * "" written as vbNullString, VBA.Hex as VBA.Hex$.
'   Full wording and older entries: ChangeLogs/WebRequest.txt (VBA-Utilities repo)
'=======================================================

' --------------------------------------------- '
' Constants and Private Variables
' --------------------------------------------- '

Private web_pRequestFormat As WebFormat
Private web_pResponseFormat As WebFormat
Private web_pCustomRequestFormat As String
Private web_pCustomResponseFormat As String
Private web_pBody As Variant
Private web_pConvertedBody As Variant
Private web_pContentType As String
Private web_pAccept As String
Private web_pContentLength As Long
Private web_pId As String

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

''
' Set the request's portion of the url to be appended to the client's BaseUrl.
' Can include Url Segments for dynamic values
' and Querystring parameters are smart enough to be appended to existing querystring
' (or added to resource if there isn't an existing querystring).
'
' @example
' ```VB.net
' Dim Client As New WebClient
' Client.BaseUrl = "https://api.example.com/"
'
' Dim Request As New WebRequest
' Request.Resource = "messages"
'
' ' -> Url: https://api.example.com/messages
'
' Request.Resource = "messages/{id}?a=1"
' Request.AddUrlSegment "id", 123
' Request.AddQuerystringParam "b", 2
'
' ' -> Url: https://api.example.com/messages/123?a=1&b=2
' ```
'
' @property Resource
' @type String
''
Public Resource As String

''
' Set the HTTP method to be used for the request:
' GET, POST, PUT, PATCH, DELETE
'
' @example
' ```VB.net
' Dim Request As New WebRequest
' Request.Method = WebMethod.HttpGet
' Request.Method = WebMethod.HttpPost
' ' or HttpPut / HttpPatch / HttpDelete
' ```
'
' @property Method
' @type WebMethod
''
Public Method As WebMethod

''
' _Note_ To add headers, use [`AddHeader`](#/WebRequest/AddHeader).
'
' `Collection` of Headers to include with request,
' stored as `KeyValue` (`Dictionary: {Key: "...", Value: "..."}`).
'
' @property Headers
' @type Collection
''
Public headers As Collection

''
' _Note_ To add querystring parameters, use [`AddQuerystringParam`](#/WebRequest/AddQuerystringParam).
'
' `Collection` of querystring parameters to include with request,
' stored as `KeyValue` (`Dictionary: {Key: "...", Value: "..."}`).
'
' @property QuerystringParams
' @type Collection
''
Public QuerystringParams As Collection

''
' _Note_ To add Url Segments, use [`AddUrlSegment`](#/WebRequest/AddUrlSegment)
'
' Url Segments are used to easily add dynamic values to `Resource`.
' Create a Url Segement in `Resource` with curly brackets and then
' replace with dynamic value with [`AddUrlSegment`](#AddUrlSegment).
'
' @example
' ```VB.net
' Dim Request As New WebRequest
'
' Dim User As String
' Dim Id As Long
' User = "XYZ"
' Id = 123
'
' ' OK: Use string concatenation for dynamic values
' Request.Resource = User & "/messages/" & Id
'
' ' BETTER: Use Url Segments for dynamic values
' Request.Resource = "{User}/messages/{Id}"
' Request.AddUrlSegment "User", User
' Request.AddUrlSegment "Id", Id
'
' Request.FormattedResource ' = "XYZ/messages/123"
' ```
'
' @property UrlSegments
' @type Dictionary
''
Public UrlSegments As Dictionary

''
' _Note_ To add cookies, use [`AddCookie`](#/WebRequest/AddCookie).
'
' `Collection` of cookies to include with request,
' stored as `KeyValue` (`Dictionary: {Key: "...", Value: "..."}`).
'
' @property Cookies
' @type Collection
''
Public Cookies As Collection

''
' User agent to use with request
'
' @example
' ```VB.net
' Dim Request As New WebRequest
' Request.UserAgent = "Mozilla/5.0"
'
' ' -> (Header) User-Agent: Mozilla/5.0
' ```
'
' @property UserAgent
' @type String
' @default "VBA-Web v#.#.# (https://github.com/VBA-tools/VBA-Web)"
''
Public UserAgent As String

'=======================================================
' Property Get: Format
' Purpose: The request format (RequestFormat)
'
' Description:
'   Set `RequestFormat`, `ResponseFormat`, and `Content-Type` and
'   `Accept` headers for the `WebRequest` through the Let.
'
' Returns:
'   WebFormat - the RequestFormat
'
' Usage:
'   Debug.Print Request.Format
'=======================================================
Public Property Get Format() As WebFormat
    Format = RequestFormat
End Property
'=======================================================
' Property Let: Format
' Purpose: Set RequestFormat and ResponseFormat together
'
' Parameters:
'   Value - WebFormat for both request and response. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Format = WebFormat.Json
'   ' -> Request.RequestFormat = WebFormat.Json
'   '    Request.ResponseFormat = WebFormat.Json
'   '    (Header) Content-Type: application/json
'   '    (Header) Accept: application/json
'=======================================================
Public Property Let Format(Value As WebFormat)
    Me.RequestFormat = Value
    Me.ResponseFormat = Value
End Property

'=======================================================
' Property Get: RequestFormat
' Purpose: Format used to convert Body to text and for Content-Type
'
' Description:
'   Note: if `WebFormat.Custom` is used, `CustomRequestFormat` must be set.
'
' Returns:
'   WebFormat - the request format. Default: WebFormat.Json
'
' Usage:
'   Debug.Print Request.RequestFormat
'=======================================================
Public Property Get RequestFormat() As WebFormat
    RequestFormat = web_pRequestFormat
End Property
'=======================================================
' Property Let: RequestFormat
' Purpose: Set the request format and clear the cached converted body
'
' Parameters:
'   Value - WebFormat for Body and Content-Type. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Body = Array("A", "B", "C")
'
'   Request.RequestFormat = WebFormat.Json
'
'   ' -> (Header) Content-Type: application/json
'   ' -> Convert Body to JSON string
'   Request.Body ' = "["A","B","C"]"
'=======================================================
Public Property Let RequestFormat(Value As WebFormat)
    If Value <> web_pRequestFormat Then
        web_pRequestFormat = Value

        ' Clear cached converted body
        web_pConvertedBody = Empty
    End If
End Property

'=======================================================
' Property Get: ResponseFormat
' Purpose: Format used to parse the response Content into Data and for Accept
'
' Description:
'   Note: if `WebFormat.Custom` is used, `CustomResponseFormat` must be set.
'
' Returns:
'   WebFormat - the response format. Default: WebFormat.Json
'
' Usage:
'   Debug.Print Request.ResponseFormat
'=======================================================
Public Property Get ResponseFormat() As WebFormat
    ResponseFormat = web_pResponseFormat
End Property
'=======================================================
' Property Let: ResponseFormat
' Purpose: Set the response format and clear the cached converted body
'
' Parameters:
'   Value - WebFormat for parsing the response and for Accept. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.ResponseFormat = WebFormat.Json
'
'   ' -> (Header) Accept: application/json
'
'   Dim Response As WebResponse
'   ' ... from Execute
'   Response.Content = "{""message"":""Howdy!""}"
'
'   ' -> Parse Content to JSON Dictionary
'   Debug.Print Response.Data("message") ' -> "Howdy!"
'=======================================================
Public Property Let ResponseFormat(Value As WebFormat)
    If Value <> web_pResponseFormat Then
        web_pResponseFormat = Value

        ' Clear cached converted body
        web_pConvertedBody = Empty
    End If
End Property

'=======================================================
' Property Get: CustomRequestFormat
' Purpose: Name of the custom converter used for Body
'
' Description:
'   A converter registered with `WebHelpers.RegisterConverter`
'   converts `Body` to string and sets the `Content-Type` header.
'
' Returns:
'   String - the converter name, or vbNullString
'
' Usage:
'   Debug.Print Request.CustomRequestFormat
'=======================================================
Public Property Get CustomRequestFormat() As String
    CustomRequestFormat = web_pCustomRequestFormat
End Property
'=======================================================
' Property Let: CustomRequestFormat
' Purpose: Use a registered converter for Body
'
' Description:
'   Clears the cached converted body and, for a non-empty name, sets
'   RequestFormat to WebFormat.Custom automatically.
'
' Parameters:
'   Value - converter name given to WebHelpers.RegisterConverter. Required.
'
' Usage:
'   WebHelpers.RegisterConverter "csv", "text/csv", "Module.ConvertToCsv", "Module.ParseCsv"
'
'   Dim Request As New WebRequest
'   Request.CustomRequestFormat = "csv"
'
'   ' -> (Header) Content-Type: text/csv
'   ' -> Body converted to string with Module.ConvertToCsv
'=======================================================
Public Property Let CustomRequestFormat(Value As String)
    If Value <> web_pCustomRequestFormat Then
        web_pCustomRequestFormat = Value

        ' Clear cached converted body
        web_pConvertedBody = Empty

        If Value <> vbNullString Then
            web_pRequestFormat = WebFormat.CUSTOM
        End If
    End If
End Property

'=======================================================
' Property Get: CustomResponseFormat
' Purpose: Name of the custom converter used for the response
'
' Description:
'   A converter registered with `WebHelpers.RegisterConverter`
'   converts the response `Content` to `Data` and sets the `Accept` header.
'
' Returns:
'   String - the converter name, or vbNullString
'
' Usage:
'   Debug.Print Request.CustomResponseFormat
'=======================================================
Public Property Get CustomResponseFormat() As String
    CustomResponseFormat = web_pCustomResponseFormat
End Property
'=======================================================
' Property Let: CustomResponseFormat
' Purpose: Use a registered converter for the response
'
' Description:
'   Clears the cached converted body and, for a non-empty name, sets
'   ResponseFormat to WebFormat.Custom automatically.
'
' Parameters:
'   Value - converter name given to WebHelpers.RegisterConverter. Required.
'
' Usage:
'   WebHelpers.RegisterConverter "csv", "text/csv", "Module.ConvertToCsv", "Module.ParseCsv"
'
'   Dim Request As New WebRequest
'   Request.CustomResponseFormat = "csv"
'
'   ' -> (Header) Accept: text/csv
'   ' -> WebResponse Content converted Data with Module.ParseCsv
'=======================================================
Public Property Let CustomResponseFormat(Value As String)
    If Value <> web_pCustomResponseFormat Then
        web_pCustomResponseFormat = Value

        ' Clear cached converted body
        web_pConvertedBody = Empty

        If Value <> vbNullString Then
            ResponseFormat = WebFormat.CUSTOM
        End If
    End If
End Property

'=======================================================
' Property Get: ContentType
' Purpose: Content-Type header for the request
'
' Description:
'   Set automatically from `RequestFormat` or `CustomRequestFormat`,
'   unless overridden with the Let.
'
' Returns:
'   String - the override, else the media type of the request format
'
' Usage:
'   Debug.Print Request.ContentType
'=======================================================
Public Property Get ContentType() As String
    If web_pContentType <> vbNullString Then
        ContentType = web_pContentType
    Else
        ContentType = WebHelpers.FormatToMediaType(Me.RequestFormat, Me.CustomRequestFormat)
    End If
End Property
'=======================================================
' Property Let: ContentType
' Purpose: Override the Content-Type header
'
' Parameters:
'   Value - media type, e.g. "text/csv". Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.ContentType = "text/csv"
'
'   ' -> (Header) Content-Type: text/csv
'=======================================================
Public Property Let ContentType(Value As String)
    web_pContentType = Value
End Property

'=======================================================
' Property Get: Accept
' Purpose: Accept header for the request
'
' Description:
'   Set automatically from `ResponseFormat` or `CustomResponseFormat`,
'   unless overridden with the Let.
'
' Returns:
'   String - the override, else the media type of the response format
'
' Usage:
'   Debug.Print Request.Accept
'=======================================================
Public Property Get Accept() As String
    If web_pAccept <> vbNullString Then
        Accept = web_pAccept
    Else
        Accept = WebHelpers.FormatToMediaType(Me.ResponseFormat, Me.CustomResponseFormat)
    End If
End Property
'=======================================================
' Property Let: Accept
' Purpose: Override the Accept header
'
' Parameters:
'   Value - media type, e.g. "text/csv". Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Accept = "text/csv"
'
'   ' -> (Header) Accept: text/csv
'=======================================================
Public Property Let Accept(Value As String)
    web_pAccept = Value
End Property

'=======================================================
' Property Get: ContentLength
' Purpose: Content-Length header for the request
'
' Description:
'   Set automatically by the length of `Body`, unless overridden with
'   the Let.
'
' Returns:
'   Long - the override, else Len(Body)
'
' Usage:
'   Debug.Print Request.ContentLength
'=======================================================
Public Property Get ContentLength() As Long
    If web_pContentLength >= 0 Then
        ContentLength = web_pContentLength
    Else
        ContentLength = Len(Me.Body)
    End If
End Property
'=======================================================
' Property Let: ContentLength
' Purpose: Override the Content-Length header
'
' Parameters:
'   Value - length in bytes; -1 means use the length of Body. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.ContentLength = 200
'
'   ' -> (Header) Content-Length: 200
'=======================================================
Public Property Let ContentLength(Value As Long)
    web_pContentLength = Value
End Property

'=======================================================
' Property Get: Body
' Purpose: Body value converted to string
'
' Description:
'   Converted with `RequestFormat` or `CustomRequestFormat` and cached
'   until the body or a format changes. A String body is returned as
'   is. Types: String|Array|Collection|Dictionary|Variant.
'
' Returns:
'   Variant - the body as text (Empty when no body is set)
'
' Usage:
'   Dim Request As New WebRequest
'   Request.RequestFormat = WebFormat.Json
'
'   ' Let: String|Array
'   Request.Body = "text"
'   Debug.Print Request.Body ' -> "text"
'
'   Request.Body = Array("A", "B", "C")
'   Debug.Print Request.Body ' -> "["A","B","C"]"
'
'   ' Set: Collection|Dictionary|Object
'   Dim Body As Object
'   Set Body = New Collection
'   Body.Add "Howdy!"
'   Set Request.Body = Body
'   Debug.Print Request.Body ' -> "["Howdy!"]"
'
'   Set Body = New Dictionary
'   Body.Add "a", 123
'   Body.Add "b", 456
'   Set Request.Body = Body
'   Debug.Print Request.Body ' -> "{"a":123,"b":456}"
'=======================================================
Public Property Get Body() As Variant
    If Not VBA.IsEmpty(web_pBody) Then
        If VBA.VarType(web_pBody) = vbString Then
            Body = web_pBody
        ElseIf IsEmpty(web_pConvertedBody) Then
            ' Convert body and cache
            Body = WebHelpers.ConvertToFormat(web_pBody, Me.RequestFormat, Me.CustomRequestFormat)
            web_pConvertedBody = Body
        Else
            Body = web_pConvertedBody
        End If
    End If
End Property
'=======================================================
' Property Let: Body
' Purpose: Set a String or Array body
'
' Parameters:
'   Value - String or Array to send. Required.
'
' Usage:
'   Request.Body = Array("A", "B", "C")
'=======================================================
Public Property Let Body(Value As Variant)
    web_pConvertedBody = Empty
    web_pBody = Value
End Property
'=======================================================
' Property Set: Body
' Purpose: Set a Collection, Dictionary or other object body
'
' Parameters:
'   Value - Collection, Dictionary or Object to send. Required.
'
' Usage:
'   Set Request.Body = Body
'=======================================================
Public Property Set Body(Value As Variant)
    web_pConvertedBody = Empty
    Set web_pBody = Value
End Property

'=======================================================
' Property Get: FormattedResource
' Purpose: Resource with Url Segments replaced and the querystring added
'
' Description:
'   Segments are UrlEncoded. The querystring is appended with ? or &
'   (if Resource already has one). For querystrings W3C defines
'   form-urlencoded as the required encoding, but space -> "+" can
'   cause issues: an explicitly form-urlencoded request uses
'   FormUrlEncoding (space -> "+"), anything else QueryUrlEncoding, a
'   subset of RFC 3986 and form-urlencoded (space -> "%20").
'
' Returns:
'   String - the formatted resource
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Resource = "examples/{Id}"
'   Request.AddUrlSegment "Id", 123
'   Request.AddQuerystringParam "message", "Hello"
'
'   Debug.Print Request.FormattedResource ' -> "examples/123?message=Hello"
'=======================================================
Public Property Get FormattedResource() As String
    Dim web_Segment As Variant
    Dim web_Encoding As UrlEncodingMode

    FormattedResource = Me.Resource

    ' Replace url segments
    For Each web_Segment In Me.UrlSegments.keys
        FormattedResource = VBA.Replace(FormattedResource, "{" & web_Segment & "}", WebHelpers.UrlEncode(Me.UrlSegments(web_Segment)))
    Next web_Segment

    ' Add querystring
    If Me.QuerystringParams.Count > 0 Then
        If VBA.InStr(FormattedResource, "?") <= 0 Then
            FormattedResource = FormattedResource & "?"
        Else
            FormattedResource = FormattedResource & "&"
        End If

        ' For querystrings, W3C defines form-urlencoded as the required encoding,
        ' but the treatment of space -> "+" (rather than "%20") can cause issues
        '
        ' If the request format is explicitly form-urlencoded, use FormUrlEncoding (space -> "+")
        ' otherwise, use subset of RFC 3986 and form-urlencoded that should work for both cases (space -> "%20")
        If Me.RequestFormat = WebFormat.FormUrlEncoded Then
            web_Encoding = UrlEncodingMode.FormUrlEncoding
        Else
            web_Encoding = UrlEncodingMode.QueryUrlEncoding
        End If
        FormattedResource = FormattedResource & WebHelpers.ConvertToUrlEncoded(Me.QuerystringParams, EncodingMode:=web_Encoding)
    End If
End Property

'=======================================================
' Property Get: ID
' Purpose: Unique id of this request
'
' Description:
'   Internal (upstream @internal). Created with WebHelpers.CreateNonce
'   on first read and kept.
'
' Returns:
'   String - the request id
'
' Usage:
'   Debug.Print Request.ID
'=======================================================
Public Property Get ID() As String
    If web_pId = vbNullString Then: web_pId = WebHelpers.CreateNonce
    ID = web_pId
End Property

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Sub: AddHeader
' Purpose: Add a header to be sent with the request
'
' Description:
'   Adds even when a header with that key already exists; use
'   SetHeader for headers that may appear only once.
'
' Parameters:
'   Key - header name. Required.
'   Value - header value. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.AddHeader "Authentication", "Bearer ..."
'
'   ' -> (Header) Authorization: Bearer ...
'=======================================================
Public Sub AddHeader(Key As String, Value As Variant)
    Me.headers.Add WebHelpers.CreateKeyValue(Key, Value)
End Sub

'=======================================================
' Sub: SetHeader
' Purpose: Add or replace a header to be sent with the request
'
' Description:
'   `SetHeader` should be used for headers that can only be included
'   once with a request (e.g. Authorization, Content-Type, etc.).
'
' Parameters:
'   Key - header name. Required.
'   Value - header value. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.AddHeader "Authorization", "A..."
'   Request.AddHeader "Authorization", "B..."
'
'   ' -> Headers:
'   '    Authorization: A...
'   '    Authorization: B...
'
'   Request.SetHeader "Authorization", "C..."
'
'   ' -> Headers:
'   '    Authorization: C...
'=======================================================
Public Sub SetHeader(Key As String, Value As Variant)
    WebHelpers.AddOrReplaceInKeyValues Me.headers, Key, Value
End Sub

'=======================================================
' Sub: AddUrlSegment
' Purpose: Set the value for a {Segment} placeholder in Resource
'
' Description:
'   Url Segments are used to easily add dynamic values to `Resource`.
'   Create a Url Segment in `Resource` with curly brackets and then
'   replace it with a dynamic value with `AddUrlSegment`.
'
' Parameters:
'   Segment - placeholder name, without the braces. Required.
'   Value - value to put in its place (UrlEncoded). Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Dim User As String
'   Dim Id As Long
'
'   User = "XYZ"
'   Id = 123
'
'   ' OK: Use string concatenation for dynamic values
'   Request.Resource = User & "/messages/" & Id
'
'   ' BETTER: Use Url Segments for dynamic values
'   Request.Resource = "{User}/messages/{Id}"
'   Request.AddUrlSegment "User", User
'   Request.AddUrlSegment "Id", Id
'
'   Debug.Print Request.FormattedResource ' > "XYZ/messages/123"
'=======================================================
Public Sub AddUrlSegment(Segment As String, Value As Variant)
    Me.UrlSegments.Item(Segment) = Value
End Sub

'=======================================================
' Sub: AddQuerystringParam
' Purpose: Add a querystring parameter to be used in FormattedResource
'
' Parameters:
'   Key - parameter name. Required.
'   Value - parameter value. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Resource = "messages"
'   Request.AddQuerystringParam "from", "XYZ"
'
'   Request.FormattedResource ' = "messages?from=XYZ"
'=======================================================
Public Sub AddQuerystringParam(Key As String, Value As Variant)
    Me.QuerystringParams.Add WebHelpers.CreateKeyValue(Key, Value)
End Sub

'=======================================================
' Sub: AddCookie
' Purpose: Add a cookie to be sent with the request
'
' Description:
'   The name is encoded with web_EncodeCookieName and the value
'   UrlEncoded in CookieUrlEncoding mode.
'
' Parameters:
'   Key - cookie name. Required.
'   Value - cookie value. Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.AddCookie "a", "abc"
'   Request.AddCookie "b", 123
'
'   ' -> (Header) Cookie: a=abc; b=123;
'=======================================================
Public Sub AddCookie(Key As String, Value As Variant)
    Me.Cookies.Add WebHelpers.CreateKeyValue( _
        web_EncodeCookieName(Key), _
        WebHelpers.UrlEncode(Value, EncodingMode:=UrlEncodingMode.CookieUrlEncoding) _
        )
End Sub

'=======================================================
' Sub: AddBodyParameter
' Purpose: Add a Key-Value to a Dictionary Body
'
' Description:
'   `Body` must be a `Dictionary` (created if empty); if it is an
'   `Array` or `Collection` the error
'   11020 / 80042b0c / -2147210484 is logged and raised. Clears the
'   cached converted body.
'
' Parameters:
'   Key - key to add or overwrite. Required.
'   Value - value (object or scalar). Required.
'
' Usage:
'   Dim Request As New WebRequest
'   Request.Format = WebFormat.Json
'
'   Request.AddBodyParameter "a", 123
'   Debug.Print Request.Body ' -> "{"a":123}"
'
'   ' Can add parameters to existing Dictionary
'   Dim Body As New Dictionary
'   Body.Add "a", 123
'
'   Set Request.Body = Body
'   Request.AddBodyParameter "b", 456
'
'   Debug.Print Request.Body ' -> "{"a":123,"b":456}"
'=======================================================
Public Sub AddBodyParameter(Key As Variant, Value As Variant)
    If VBA.IsEmpty(web_pBody) Then
        Set web_pBody = New Dictionary
    ElseIf Not TypeOf web_pBody Is Dictionary Then
        Dim web_ErrorDescription As String
        web_ErrorDescription = "Cannot add body parameter to non-Dictionary Body (existing Body must be of type Dictionary)"

        WebHelpers.LogError web_ErrorDescription, "WebRequest.AddBodyParameter", 11020 + vbObjectError
        Err.Raise 11020 + vbObjectError, "WebRequest.AddBodyParameter", web_ErrorDescription
    End If

    If VBA.IsObject(Value) Then
        Set web_pBody(Key) = Value
    Else
        web_pBody(Key) = Value
    End If

    ' Clear cached converted body
    web_pConvertedBody = Empty
End Sub

'=======================================================
' Sub: Prepare
' Purpose: Prepare the request for execution
'
' Description:
'   Internal (upstream @internal). Adds/replaces the general headers:
'   User-Agent and Accept always, Content-Type and Content-Length when
'   Method is not GET.
'
' Usage:
'   Request.Prepare     ' WebClient calls it after BeforeExecute
'=======================================================
Public Sub Prepare()
    ' Add/replace general headers for request
    SetHeader "User-Agent", Me.UserAgent
    SetHeader "Accept", Me.Accept
    If Me.Method <> WebMethod.HttpGet Then
        SetHeader "Content-Type", Me.ContentType
        SetHeader "Content-Length", VBA.CStr(Me.ContentLength)
    End If
End Sub

'=======================================================
' Function: Clone
' Purpose: Return a copy of this request
'
' Description:
'   Internal (upstream @internal). Copies the underlying fields for
'   properties with default values (Accept, ContentType,
'   ContentLength), the formats, and clones of the Headers,
'   QuerystringParams, UrlSegments and Cookies; the body is shared.
'
' Returns:
'   WebRequest - the new request
'
' Usage:
'   Set Copy = Request.Clone
'=======================================================
Public Function Clone() As WebRequest
    Set Clone = New WebRequest

    ' Note: Clone underlying for properties with default values
    Clone.Resource = Me.Resource
    Clone.Method = Me.Method
    Clone.UserAgent = Me.UserAgent
    Clone.Accept = web_pAccept
    Clone.ContentType = web_pContentType
    Clone.ContentLength = web_pContentLength
    Clone.RequestFormat = Me.RequestFormat
    Clone.ResponseFormat = Me.ResponseFormat
    Clone.CustomRequestFormat = Me.CustomRequestFormat
    Clone.CustomResponseFormat = Me.CustomResponseFormat

    Set Clone.headers = WebHelpers.CloneCollection(Me.headers)
    Set Clone.QuerystringParams = WebHelpers.CloneCollection(Me.QuerystringParams)
    Set Clone.UrlSegments = WebHelpers.CloneDictionary(Me.UrlSegments)
    Set Clone.Cookies = WebHelpers.CloneCollection(Me.Cookies)

    If VBA.IsObject(web_pBody) Then
        Set Clone.Body = web_pBody
    Else
        Clone.Body = web_pBody
    End If
End Function

'=======================================================
' Sub: CreateFromOptions
' Purpose: Load Headers, Cookies, QuerystringParams and UrlSegments from options
'
' Description:
'   Options keys (each optional):
'     Headers - Collection of KeyValue
'     Cookies - Collection of KeyValue
'     QuerystringParams - Collection of KeyValue
'     UrlSegments - Dictionary
'   Nothing is changed when Options is Nothing.
'
' Parameters:
'   Options - Dictionary of options, or Nothing. Required.
'
' Usage:
'   web_Request.CreateFromOptions Options
'=======================================================
Public Sub CreateFromOptions(Options As Dictionary)
    If Not Options Is Nothing Then
        If Options.Exists("Headers") Then
            Set Me.headers = Options("Headers")
        End If
        If Options.Exists("Cookies") Then
            Set Me.Cookies = Options("Cookies")
        End If
        If Options.Exists("QuerystringParams") Then
            Set Me.QuerystringParams = Options("QuerystringParams")
        End If
        If Options.Exists("UrlSegments") Then
            Set Me.UrlSegments = Options("UrlSegments")
        End If
    End If
End Sub

' ============================================= '
' Private Functions
' ============================================= '

'=======================================================
' Function: web_EncodeCookieName
' Purpose: Encode a cookie name
'
' Description:
'   Keeps ALPHA / DIGIT / "!" / "#" / "$" / "&" / "'" / "*" / "+" /
'   "-" / "." / "^" / "_" / "`" / "|" / "~" and percent-encodes the
'   rest. "%" is allowed in the spec but excluded due to parsing
'   issues. References: RFC 6265 https://tools.ietf.org/html/rfc6265
'
' Parameters:
'   web_CookieName - cookie name. Required.
'
' Returns:
'   String - the encoded name
'
' Usage:
'   web_EncodeCookieName(Key)
'=======================================================
Private Function web_EncodeCookieName(web_CookieName As Variant) As String
    Dim web_CookieVal As String
    Dim web_StringLen As Long

    web_CookieVal = VBA.CStr(web_CookieName)
    web_StringLen = VBA.Len(web_CookieVal)

    If web_StringLen > 0 Then
        Dim web_Result() As String
        Dim web_i As Long
        Dim web_CharCode As Integer
        Dim web_Char As String
        ReDim web_Result(web_StringLen)

        ' ALPHA / DIGIT / "!" / "#" / "$" / "&" / "'" / "*" / "+" / "-" / "." / "^" / "_" / "`" / "|" / "~"
        ' Note: "%" is allowed in spec, but is currently excluded due to parsing issues

        ' Loop through string characters
        For web_i = 1 To web_StringLen
            ' Get character and ascii code
            web_Char = VBA.Mid$(web_CookieVal, web_i, 1)
            web_CharCode = VBA.Asc(web_Char)

            Select Case web_CharCode
                Case 65 To 90, 97 To 122
                    ' ALPHA
                    web_Result(web_i) = web_Char
                Case 48 To 57
                    ' DIGIT
                    web_Result(web_i) = web_Char
                Case 33, 35, 36, 38, 39, 42, 43, 45, 46, 94, 95, 96, 124, 126
                    ' "!" / "#" / "$" / "&" / "'" / "*" / "+" / "-" / "." / "^" / "_" / "`" / "|" / "~"
                    web_Result(web_i) = web_Char

                Case 0 To 15
                    web_Result(web_i) = "%0" & VBA.Hex$(web_CharCode)
                Case Else
                    web_Result(web_i) = "%" & VBA.Hex$(web_CharCode)
            End Select
        Next web_i

        web_EncodeCookieName = VBA.Join$(web_Result, vbNullString)
    End If
End Function

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the request defaults
'
' Description:
'   RequestFormat and ResponseFormat = WebFormat.Json, UserAgent =
'   WebUserAgent, empty Headers / QuerystringParams / UrlSegments /
'   Cookies, ContentLength = -1 (use the length of Body).
'
' Usage:
'   Dim Request As New WebRequest
'=======================================================
Private Sub Class_Initialize()
    ' Set default values
    Me.RequestFormat = WebFormat.JSON
    Me.ResponseFormat = WebFormat.JSON
    Me.UserAgent = WebUserAgent

    Set Me.headers = New Collection
    Set Me.QuerystringParams = New Collection
    Set Me.UrlSegments = New Dictionary
    Set Me.Cookies = New Collection
    Me.ContentLength = -1
End Sub


