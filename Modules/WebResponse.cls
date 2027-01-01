VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WebResponse"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Option Explicit

'=======================================================
' Module: WebResponse
' Library: VBA-Utilities
' Purpose: Wrap an http/cURL response, with Data parsed by the request's format
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Web), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Upstream: https://github.com/VBA-tools/VBA-Web
' Version: 4.1.9
' Platforms: Windows, Mac (untested)
'
' Description:
'   WebResponse v4.1.6 upstream. Wrapper for http/cURL responses that
'   includes parsed Data based on WebRequest.ResponseFormat, plus the
'   status, raw content and bytes, headers and cookies. WebClient builds
'   it with CreateFromHttp (Windows) or CreateFromCurl (Mac).
'
'   Errors:
'     11030 / 80042b16 / -2147210474 - Error creating from http
'     11031 / 80042b17 / -2147210473 - Error creating from cURL
'     11032 / 80042b18 / -2147210472 - Error extracting headers
'     A parse failure of Content is logged, not raised; Data stays Nothing.
'
' Usage:
'   Dim Response As WebResponse
'   Set Response = Client.Execute(Request)
'
'   If Response.StatusCode = WebStatusCode.Ok Then
'     ' Response.Headers, Response.Cookies
'     ' Response.Data -> Parsed Response.Content based on Request.ResponseFormat
'     ' Response.Body -> Raw response bytes
'   Else
'     Debug.Print "Error: " & Response.StatusCode & " - " & Response.Content
'   End If
'
' Module Variables:
'   StatusCode - (public) WebStatusCode the server returned (e.g. 200)
'   StatusDescription - (public) status text (e.g. 404 -> "Not Found")
'   Content - (public) content string the server returned
'   Body - (public) raw bytes of the response (Byte())
'   Data - (public) Content or Body parsed by ResponseFormat
'     (Dictionary|Collection)
'   Headers - (public) Collection of KeyValue response headers
'   Cookies - (public) Collection of KeyValue response cookies
'   web_CrLf - vbCr & vbLf, set in Class_Initialize
'
' Dependencies:
'   - WebClient: Client parameter type of CreateFromHttp / CreateFromCurl
'   - WebRequest: ResponseFormat, CustomResponseFormat
'   - Dictionary: KeyValue header items
'   - WebHelpers: ParseByFormat, CreateKeyValue, UrlDecode,
'     StringToAnsiBytes, LogError, LogWarning, WebStatusCode, WebFormat,
'     UrlEncodingMode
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
'   v4.1.6 - Upstream VBA-Web WebResponse v4.1.6 (Tim Hall), vendored
'       * Matches upstream master apart from the header comment and
'         "" written as vbNullString, VBA.Trim as VBA.Trim$.
'   Full wording and older entries: ChangeLogs/WebResponse.txt (VBA-Utilities repo)
'=======================================================

Private web_CrLf As String

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

''
' Status code that the server returned (e.g. 200).
'
' @property StatusCode
' @type WebStatusCode
''
Public StatusCode As WebStatusCode

''
' Status string that the server returned (e.g. `404 -> "Not Found"`)
'
' @property StatusDescription
' @type String
''
Public StatusDescription As String

''
' Content string that the server returned.
'
' @property Content
' @type String
''
Public Content As String

''
' Raw bytes for the response.
'
' @property Body
' @type Byte()
''
Public Body As Variant

''
' Parsed `Content` or `Body` based on the `WebRequest.ResponseFormat`.
'
' @property Data
' @type Dictionary|Collection
''
Public Data As Object

''
' Headers that were included with the response.
' (`Collection` of `KeyValue`)
'
' @property Headers
' @type Collection
''
Public headers As Collection

''
' Cookies that were included with the response.
' (`Collection` of `KeyValue`)
'
' @property Cookies
' @type Collection
''
Public Cookies As Collection

' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Sub: Update
' Purpose: Copy every value from another response into this one
'
' Description:
'   Useful for `ByRef` cases to update the response in place (e.g. an
'   authenticator's AfterExecute retrying a request).
'
' Parameters:
'   Updated - the WebResponse to pull the updated values from. Required.
'
' Usage:
'   Response.Update Client.Execute(Request)
'=======================================================
Public Sub Update(Updated As WebResponse)
    Me.StatusCode = Updated.StatusCode
    Me.StatusDescription = Updated.StatusDescription
    Me.Content = Updated.Content
    Me.Body = Updated.Body
    Set Me.headers = Updated.headers
    Set Me.Cookies = Updated.Cookies
    Set Me.Data = Updated.Data
End Sub

'=======================================================
' Sub: CreateFromHttp
' Purpose: Fill the response from a completed WinHttpRequest
'
' Description:
'   Internal (upstream @internal). Reads status, status text, text and
'   bytes, then parses Data, Headers and Cookies. Raises
'   11030 / 80042b16 / -2147210474 on error.
'
' Parameters:
'   Client - the WebClient that executed the request. Required.
'   Request - the WebRequest (its ResponseFormat drives parsing). Required.
'   Http - the completed WinHttp.WinHttpRequest.5.1. Required.
'
' Usage:
'   web_Response.CreateFromHttp Me, Request, web_Http
'=======================================================
Public Sub CreateFromHttp(Client As WebClient, Request As WebRequest, Http As Object)
    On Error GoTo web_ErrorHandling

    Me.StatusCode = Http.Status
    Me.StatusDescription = Http.StatusText
    Me.Content = Http.responseText
    Me.Body = Http.responseBody

    web_LoadValues Http.GetAllResponseHeaders, Me.Content, Me.Body, Request

    Exit Sub

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred while creating response from http" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    WebHelpers.LogError web_ErrorDescription, "WebResponse.CreateFromHttp", 11030 + vbObjectError
    Err.Raise 11030 + vbObjectError, "WebResponse.CreateFromHttp", web_ErrorDescription
End Sub

'=======================================================
' Sub: CreateFromCurl
' Purpose: Fill the response from cURL output
'
' Description:
'   Internal (upstream @internal); used on Mac. Splits the output on
'   CRLF into status line, headers and body. Raises
'   11031 / 80042b17 / -2147210473 on error.
'
' Parameters:
'   Client - the WebClient that executed the request. Required.
'   Request - the WebRequest (its ResponseFormat drives parsing). Required.
'   result - the raw cURL -i output. Required.
'
' Usage:
'   web_Response.CreateFromCurl Me, Request, web_Result.Output
'=======================================================
Public Sub CreateFromCurl(Client As WebClient, Request As WebRequest, result As String)
    On Error GoTo web_ErrorHandling

    Dim web_Lines() As String

    web_Lines = VBA.Split(result, web_CrLf)

    Me.StatusCode = web_ExtractStatusFromCurlResponse(web_Lines)
    Me.StatusDescription = web_ExtractStatusTextFromCurlResponse(web_Lines)
    Me.Content = web_ExtractResponseTextFromCurlResponse(web_Lines)
    Me.Body = WebHelpers.StringToAnsiBytes(Me.Content)

    web_LoadValues web_ExtractHeadersFromCurlResponse(web_Lines), Me.Content, Me.Body, Request

    Exit Sub

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred while creating response from cURL" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    WebHelpers.LogError web_ErrorDescription, "WebResponse.CreateFromCurl", 11031 + vbObjectError
    Err.Raise 11031 + vbObjectError, "WebResponse.CreateFromCurl", web_ErrorDescription
End Sub

'=======================================================
' Function: ExtractHeaders
' Purpose: Parse raw response headers into KeyValues
'
' Description:
'   Internal (upstream @internal). Lines without a colon are joined to
'   the previous header (multi-line headers). Raises
'   11032 / 80042b18 / -2147210472 on error (logged with the source
'   "WebResponse.CreateFromCurl").
'
' Parameters:
'   ResponseHeaders - the header block, one header per CRLF line. Required.
'
' Returns:
'   Collection - Headers, as KeyValue dictionaries
'
' Usage:
'   Set Me.Headers = ExtractHeaders(Http.GetAllResponseHeaders)
'=======================================================
Public Function ExtractHeaders(ResponseHeaders As String) As Collection
    On Error GoTo web_ErrorHandling

    Dim web_Lines As Variant
    Dim web_i As Integer
    Dim web_Headers As New Collection
    Dim web_Header As Dictionary
    Dim web_ColonPosition As Long
    Dim web_Multiline As Boolean

    web_Lines = VBA.Split(ResponseHeaders, web_CrLf)

    For web_i = LBound(web_Lines) To (UBound(web_Lines) + 1)
        If web_i > UBound(web_Lines) Then
            web_Headers.Add web_Header
        ElseIf web_Lines(web_i) <> vbNullString Then
            web_ColonPosition = VBA.InStr(1, web_Lines(web_i), ":")
            If web_ColonPosition = 0 And Not web_Header Is Nothing Then
                ' Assume part of multi-line header
                web_Multiline = True
            ElseIf web_Multiline Then
                ' Close out multi-line string
                web_Multiline = False
                web_Headers.Add web_Header
            ElseIf Not web_Header Is Nothing Then
                ' Add previous header
                web_Headers.Add web_Header
            End If

            If Not web_Multiline Then
                Set web_Header = WebHelpers.CreateKeyValue( _
                    Key:=VBA.Trim$(VBA.Mid$(web_Lines(web_i), 1, web_ColonPosition - 1)), _
                    Value:=VBA.Trim$(VBA.Mid$(web_Lines(web_i), web_ColonPosition + 1, VBA.Len(web_Lines(web_i)))) _
                    )
            Else
                web_Header("Value") = web_Header("Value") & web_CrLf & web_Lines(web_i)
            End If
        End If
    Next web_i

    Set ExtractHeaders = web_Headers
    Exit Function

web_ErrorHandling:

    Dim web_ErrorDescription As String
    web_ErrorDescription = "An error occurred while extracting headers" & vbNewLine & _
        Err.Number & VBA.IIf(Err.Number < 0, " (" & VBA.LCase$(VBA.Hex$(Err.Number)) & ")", vbNullString) & ": " & Err.Description

    WebHelpers.LogError web_ErrorDescription, "WebResponse.CreateFromCurl", 11032 + vbObjectError
    Err.Raise 11032 + vbObjectError, "WebResponse.CreateFromCurl", web_ErrorDescription
End Function

'=======================================================
' Function: ExtractCookies
' Purpose: Pull the cookies out of the Set-Cookie headers
'
' Description:
'   Internal (upstream @internal). Ignores text after the first
'   semicolon and surrounding quotes, UrlDecodes the value, and logs a
'   warning for any Set-Cookie without "=".
'
' Parameters:
'   headers - Collection of KeyValue response headers. Required.
'
' Returns:
'   Collection - Cookies, as KeyValue dictionaries
'
' Usage:
'   Set Me.Cookies = ExtractCookies(Me.Headers)
'=======================================================
Public Function ExtractCookies(headers As Collection) As Collection
    Dim web_Header As Dictionary
    Dim web_Cookie As String
    Dim web_Key As String
    Dim web_Value As String
    Dim web_Cookies As New Collection

    For Each web_Header In headers
        If web_Header("Key") = "Set-Cookie" Then
            web_Cookie = web_Header("Value")
            If VBA.InStr(1, web_Cookie, "=") > 0 Then
                web_Key = VBA.Mid$(web_Cookie, 1, VBA.InStr(1, web_Cookie, "=") - 1)
                web_Value = VBA.Mid$(web_Cookie, VBA.InStr(1, web_Cookie, "=") + 1, VBA.Len(web_Cookie))

                ' Ignore text after semi-colon
                If VBA.InStr(1, web_Value, ";") > 0 Then
                    web_Value = VBA.Mid$(web_Value, 1, VBA.InStr(1, web_Value, ";") - 1)
                End If

                ' Ignore surrounding quotes
                If VBA.Left$(web_Value, 1) = """" Then
                    web_Value = VBA.Mid$(web_Value, 2, VBA.Len(web_Value) - 2)
                End If

                web_Cookies.Add WebHelpers.CreateKeyValue(web_Key, WebHelpers.UrlDecode(web_Value, PlusAsSpace:=False, EncodingMode:=UrlEncodingMode.CookieUrlEncoding))
            Else
                WebHelpers.LogWarning _
                    "Unrecognized cookie format: " & web_Cookie, "WebResponse.ExtractCookies"
            End If
        End If
    Next web_Header

    Set ExtractCookies = web_Cookies
End Function

' ============================================= '
' Private Functions
' ============================================= '

'=======================================================
' Sub: web_LoadValues
' Purpose: Parse Data, Headers and Cookies
'
' Description:
'   Data is parsed only when ResponseFormat is not PlainText; a parse
'   error is logged and cleared, leaving Data as Nothing.
'
' Parameters:
'   web_Headers - raw header block. Required.
'   web_Content - response text. Required.
'   web_Body - response bytes. Required.
'   web_Request - the request, for its response formats. Required.
'
' Usage:
'   web_LoadValues Http.GetAllResponseHeaders, Me.Content, Me.Body, Request
'=======================================================
Private Sub web_LoadValues(web_Headers As String, web_Content As String, web_Body As Variant, web_Request As WebRequest)
    ' Convert content to data by format
    If web_Request.ResponseFormat <> WebFormat.PlainText Then
        On Error Resume Next
        Set Me.Data = _
            WebHelpers.ParseByFormat(web_Content, web_Request.ResponseFormat, web_Request.CustomResponseFormat, web_Body)

        If Err.Number <> 0 Then
            WebHelpers.LogError Err.Description, Err.Source, Err.Number
            Err.Clear
        End If
        On Error GoTo 0
    End If

    ' Extract headers
    Set Me.headers = ExtractHeaders(web_Headers)

    ' Extract cookies
    Set Me.Cookies = ExtractCookies(Me.headers)
End Sub

'=======================================================
' Function: web_ExtractStatusFromCurlResponse
' Purpose: Status code from the cURL status line
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   Long - the status code
'
' Usage:
'   Me.StatusCode = web_ExtractStatusFromCurlResponse(web_Lines)
'=======================================================
Private Function web_ExtractStatusFromCurlResponse(web_CurlResponseLines() As String) As Long
    Dim web_StatusLineParts() As String

    web_StatusLineParts = VBA.Split(web_CurlResponseLines(web_FindStatusLine(web_CurlResponseLines)), " ")
    web_ExtractStatusFromCurlResponse = VBA.CLng(web_StatusLineParts(1))
End Function

'=======================================================
' Function: web_ExtractStatusTextFromCurlResponse
' Purpose: Status text from the cURL status line
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   String - the status text, e.g. "OK"
'
' Usage:
'   Me.StatusDescription = web_ExtractStatusTextFromCurlResponse(web_Lines)
'=======================================================
Private Function web_ExtractStatusTextFromCurlResponse(web_CurlResponseLines() As String) As String
    Dim web_StatusLineParts() As String
    Dim web_i As Long
    Dim web_StatusText As String

    web_StatusLineParts = VBA.Split(web_CurlResponseLines(web_FindStatusLine(web_CurlResponseLines)), " ", 3)
    web_ExtractStatusTextFromCurlResponse = web_StatusLineParts(2)
End Function

'=======================================================
' Function: web_ExtractHeadersFromCurlResponse
' Purpose: Header lines between the status line and the blank line
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   String - the header lines joined with CRLF
'
' Usage:
'   web_ExtractHeadersFromCurlResponse(web_Lines)
'=======================================================
Private Function web_ExtractHeadersFromCurlResponse(web_CurlResponseLines() As String) As String
    Dim web_StatusLineIndex As Long
    Dim web_BlankLineIndex As Long
    Dim web_HeaderLines() As String
    Dim web_WriteIndex As Long
    Dim web_ReadIndex As Long

    ' Find status line and blank line before body
    web_StatusLineIndex = web_FindStatusLine(web_CurlResponseLines)
    web_BlankLineIndex = web_FindBlankLine(web_CurlResponseLines)

    ' Extract headers string
    ReDim web_HeaderLines(0 To web_BlankLineIndex - 2 - web_StatusLineIndex)

    web_WriteIndex = 0
    For web_ReadIndex = (web_StatusLineIndex + 1) To web_BlankLineIndex - 1
        web_HeaderLines(web_WriteIndex) = web_CurlResponseLines(web_ReadIndex)
        web_WriteIndex = web_WriteIndex + 1
    Next web_ReadIndex

    web_ExtractHeadersFromCurlResponse = VBA.Join$(web_HeaderLines, web_CrLf)
End Function

'=======================================================
' Function: web_ExtractResponseTextFromCurlResponse
' Purpose: Body text after the blank line of the cURL output
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   String - the body lines joined with CRLF
'
' Usage:
'   Me.Content = web_ExtractResponseTextFromCurlResponse(web_Lines)
'=======================================================
Private Function web_ExtractResponseTextFromCurlResponse(web_CurlResponseLines() As String) As String
    Dim web_BlankLineIndex As Long
    Dim web_BodyLines() As String
    Dim web_WriteIndex As Long
    Dim web_ReadIndex As Long

    ' Find blank line before body
    web_BlankLineIndex = web_FindBlankLine(web_CurlResponseLines)

    ' Extract body string
    ReDim web_BodyLines(0 To UBound(web_CurlResponseLines) - web_BlankLineIndex - 1)

    web_WriteIndex = 0
    For web_ReadIndex = web_BlankLineIndex + 1 To UBound(web_CurlResponseLines)
        web_BodyLines(web_WriteIndex) = web_CurlResponseLines(web_ReadIndex)
        web_WriteIndex = web_WriteIndex + 1
    Next web_ReadIndex

    web_ExtractResponseTextFromCurlResponse = VBA.Join$(web_BodyLines, web_CrLf)
End Function

'=======================================================
' Function: web_FindStatusLine
' Purpose: Index of the final status line in cURL output
'
' Description:
'   Special case for cURL: 100 Continue is included before the final
'   status code, so 100 lines are skipped.
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   Long - index of the status line
'
' Usage:
'   web_FindStatusLine(web_CurlResponseLines)
'=======================================================
Private Function web_FindStatusLine(web_CurlResponseLines() As String) As Long
    ' Special case for cURL: 100 Continue is included before final status code
    ' -> ignore 100 and find final status code (next non-100 status code)
    For web_FindStatusLine = LBound(web_CurlResponseLines) To UBound(web_CurlResponseLines)
        If VBA.Trim$(web_CurlResponseLines(web_FindStatusLine)) <> vbNullString Then
            If VBA.Split(web_CurlResponseLines(web_FindStatusLine), " ")(1) <> "100" Then
                Exit Function
            End If
        End If
    Next web_FindStatusLine
End Function

'=======================================================
' Function: web_FindBlankLine
' Purpose: Index of the blank line that ends the headers
'
' Parameters:
'   web_CurlResponseLines - the cURL output split into lines. Required.
'
' Returns:
'   Long - index of the first blank line after the status line
'
' Usage:
'   web_FindBlankLine(web_CurlResponseLines)
'=======================================================
Private Function web_FindBlankLine(web_CurlResponseLines() As String) As Long
    For web_FindBlankLine = (web_FindStatusLine(web_CurlResponseLines) + 1) To UBound(web_CurlResponseLines)
        If VBA.Trim$(web_CurlResponseLines(web_FindBlankLine)) = vbNullString Then
            Exit Function
        End If
    Next web_FindBlankLine
End Function

'=======================================================
' Sub: Class_Initialize
' Purpose: Set web_CrLf and empty Headers and Cookies
'
' Usage:
'   Dim Response As New WebResponse
'=======================================================
Private Sub Class_Initialize()
    web_CrLf = VBA.Chr$(13) & VBA.Chr$(10)

    Set headers = New Collection
    Set Cookies = New Collection
End Sub


