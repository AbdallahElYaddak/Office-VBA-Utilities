Attribute VB_Name = "Tools_Wv2Url"
Option Explicit

'=======================================================
' Module: Tools_Wv2Url
' Library: VBA-Utilities
' Purpose: Stateless URL helpers for the Wv2 browser: scheme test, percent-encoding, UTF-8 bytes
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.1
' Platforms: Windows (ADODB.Stream for UTF-8)
'
' Description:
'   Pure functions - the output depends on the input only - that
'   Wv2Browser uses to turn what the user typed into a URL. The
'   browser-dependent parts (NormalizeUrl, BuildSearchUrl, which read
'   the search-engine setting) stay in Wv2Browser and call these.
'   Utf8Bytes goes through ADODB.Stream: plain data conversion, no part
'   of the WebView2 plumbing, which uses no external COM library.
'
' Usage:
'   If IsAlphaOnly("about") Then ...          ' a scheme name, no digits
'   q = UrlEncodeComponent("a b&c")          ' "a%20b%26c"
'   b = Utf8Bytes("text")                    ' UTF-8 bytes, no BOM
'
' Dependencies:
'   - Reference: none - ADODB.Stream is late-bound (CreateObject)
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2026 tarboh (WebView2-For-Excel-VBA)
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
'   v1.1 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.0 - 26-10-24
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, module
'         Wv2Url), vendored as Tools_Wv2Url and documented in English;
'         the Japanese comments dropped. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_Wv2Url.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' Function: IsAlphaOnly
' Purpose: Whether a string is made of the letters A-Z / a-z only
'
' Description:
'   Wv2Browser.NormalizeUrl uses it to tell a scheme ("about:") from a
'   host and port ("example.com:8080"): anything with a digit is False.
'
' Parameters:
'   s - the text to test. Required.
'
' Returns:
'   Boolean - True for one or more letters and nothing else; False for
'             "" or any other character
'
' Usage:
'   If IsAlphaOnly(Left$(t, p - 1)) Then ...   ' t = "about:blank"
'=======================================================
Public Function IsAlphaOnly(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    Dim i As Long
    Dim c As String
    For i = 1 To Len(s)
        c = LCase$(Mid$(s, i, 1))
        If c < "a" Or c > "z" Then Exit Function
    Next i
    IsAlphaOnly = True
End Function

'=======================================================
' Function: UrlEncodeComponent
' Purpose: Percent-encode text for a URL, as JavaScript's encodeURIComponent
'
' Description:
'   RFC 3986: the unreserved characters A-Z a-z 0-9 - _ . ~ pass
'   through; everything else is turned into UTF-8 bytes (Utf8Bytes, so
'   surrogate pairs such as emoji stay whole) and each byte into %XX.
'   A space becomes %20, never "+".
'
' Parameters:
'   s - the text to encode. Required.
'
' Returns:
'   String - the encoded text; "" for ""
'
' Usage:
'   url = template & UrlEncodeComponent(query)
'=======================================================
Public Function UrlEncodeComponent(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function

    Dim bytes() As Byte
    bytes = Utf8Bytes(s)

    On Error Resume Next
    Dim lb As Long, ub As Long
    lb = LBound(bytes)
    ub = UBound(bytes)
    If Err.Number <> 0 Then
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    Dim sb As String
    Dim i As Long
    Dim b As Integer
    Dim c As String
    For i = lb To ub
        b = bytes(i)
        c = Chr$(b)
        If (b >= 65 And b <= 90) _
        Or (b >= 97 And b <= 122) _
        Or (b >= 48 And b <= 57) _
        Or b = 45 Or b = 95 Or b = 46 Or b = 126 Then
            sb = sb & c
        Else
            sb = sb & "%" & Right$("0" & Hex$(b), 2)
        End If
    Next i

    UrlEncodeComponent = sb
End Function

'=======================================================
' Function: Utf8Bytes
' Purpose: Convert a VBA String (UTF-16LE) to UTF-8 bytes
'
' Description:
'   Writes the text to an ADODB.Stream with Charset "utf-8" and reads
'   it back as binary. That writes no BOM; a leading EF BB BF is
'   removed anyway, in case that ever changes.
'
' Parameters:
'   s - the text. Required.
'
' Returns:
'   Byte() - the UTF-8 bytes, without a BOM; an empty array for ""
'
' Usage:
'   b = Utf8Bytes(s)
'=======================================================
Public Function Utf8Bytes(ByVal s As String) As Byte()
    Dim st As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2   ' adTypeText
    st.Charset = "utf-8"
    st.Open
    st.WriteText s
    st.Position = 0
    st.Type = 1   ' adTypeBinary: switching resets Position to 0
    Dim raw() As Byte
    raw = st.Read
    st.Close
    Set st = Nothing

    On Error Resume Next
    Dim lb As Long, ub As Long
    lb = LBound(raw)
    ub = UBound(raw)
    If Err.Number <> 0 Then
        On Error GoTo 0
        Utf8Bytes = raw
        Exit Function
    End If
    On Error GoTo 0

    If (ub - lb) >= 2 Then
        If raw(lb) = &HEF And raw(lb + 1) = &HBB And raw(lb + 2) = &HBF Then
            Dim out() As Byte
            ReDim out(0 To (ub - lb) - 3)
            Dim j As Long
            For j = lb + 3 To ub
                out(j - (lb + 3)) = raw(j)
            Next j
            Utf8Bytes = out
            Exit Function
        End If
    End If

    Utf8Bytes = raw
End Function
