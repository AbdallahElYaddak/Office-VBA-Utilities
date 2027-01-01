Attribute VB_Name = "Tools_Wv2Json"
Option Explicit

'=======================================================
' Module: Tools_Wv2Json
' Library: VBA-Utilities
' Purpose: Minimal JSON helpers for messages between VBA and the Wv2 pages' script
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.1
' Platforms: Windows, Mac (untested)
'
' Description:
'   Not a JSON parser. Stateless helpers, enough for the flat JSON the
'   Wv2 classes exchange with script they wrote themselves (the tab
'   bar, the nav bar, ExecuteScript results): escape a string for a
'   JSON literal, take one "key":value out of an object, write a
'   Boolean. No nesting, arrays or whitespace after the colon are
'   handled, and a key is found by plain text search, so it must not
'   also appear inside an earlier value.
'
'   Two ways to read a string value:
'     - JsonGetStr does not decode escapes. For values our own script
'       sends that can hold none (cmd, index).
'     - JsonPickStr / JsonUnescape / JsonUnescapeAt decode every JSON
'       escape, \uXXXX included. Use them for anything from a page
'       (innerText, innerHTML, attribute values): ExecuteScript's JSON
'       sends "<" as \u003C, so every tag of an innerHTML arrives
'       escaped. A surrogate pair (\uD83D\uDE00) comes back whole,
'       since a VBA String is UTF-16 code units: the two halves
'       appended make the pair.
'
' Usage:
'   js = "{""title"":""" & JsonEscape(title) & """}"
'   cmd = JsonGetStr(msg, "cmd")            ' {"cmd":"close","index":2} -> close
'   n = JsonGetNum(msg, "index")            ' -> 2
'   s = "{""on"":" & JsonBool(isOn) & "}"    ' true / false
'   If JsonPickStr(res, "v", v) Then ...    ' v decoded
'   text = JsonUnescape(EvalSync("document.title"))
'
' Dependencies:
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
'         Wv2Json), vendored as Tools_Wv2Json and documented in English;
'         the Japanese comments dropped. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_Wv2Json.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' Function: JsonEscape
' Purpose: Escape text for use inside a JSON string literal
'
' Description:
'   Escapes " and \, writes \b \t \n \f \r, and \uXXXX for the other
'   control characters (0x00-0x1F). Everything else, non-ASCII
'   included, passes through unchanged: AscW returns characters from
'   &H8000 up as negative numbers, hence the ch >= 0 test. Does not add
'   the surrounding quotes.
'
' Parameters:
'   s - the text. Required.
'
' Returns:
'   String - the escaped text, without quotes
'
' Usage:
'   js = "setTitle(""" & JsonEscape(title) & """)"
'=======================================================
Public Function JsonEscape(ByVal s As String) As String
    Dim out As String
    Dim i As Long
    Dim ch As Long
    Dim c As String

    out = ""
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        ch = AscW(c)
        Select Case ch
            Case 34   ' " (double quote)
                out = out & "\"""
            Case 92   ' \ (backslash)
                out = out & "\\"
            Case 8   ' backspace
                out = out & "\b"
            Case 9   ' tab
                out = out & "\t"
            Case 10   ' LF
                out = out & "\n"
            Case 12   ' FF
                out = out & "\f"
            Case 13   ' CR
                out = out & "\r"
            Case Else
                If ch >= 0 And ch < 32 Then
                    out = out & "\u" & Right$("0000" & Hex$(ch), 4)
                Else
                    out = out & c
                End If
        End Select
    Next i

    JsonEscape = out
End Function

'=======================================================
' Function: JsonGetStr
' Purpose: The raw text of a "key":"value" string value, escapes not decoded
'
' Description:
'   Finds the first "key":" and returns everything up to the next
'   double quote, so a value holding an escaped quote is cut short.
'   Meant for values our own script sends that need no escaping; use
'   JsonPickStr for anything else.
'
' Parameters:
'   json - the JSON object text. Required.
'   key  - the key. Required.
'
' Returns:
'   String - the value as written; "" when the key is missing
'
' Usage:
'   cmd = JsonGetStr("{""cmd"":""activate"",""index"":3}", "cmd")   ' activate
'=======================================================
Public Function JsonGetStr(ByVal json As String, ByVal key As String) As String
    Dim pat As String
    pat = """" & key & """:"""

    Dim p As Long
    p = InStr(json, pat)
    If p = 0 Then
        JsonGetStr = ""
        Exit Function
    End If

    Dim st As Long
    st = p + Len(pat)   ' start of the value

    Dim en As Long
    en = InStr(st, json, """")   ' closing quote
    If en = 0 Then
        JsonGetStr = ""
        Exit Function
    End If

    JsonGetStr = Mid$(json, st, en - st)
End Function

'=======================================================
' Function: JsonGetNum
' Purpose: A "key":123 value as a Long
'
' Description:
'   Skips spaces after the colon and reads digits 0-9 only: a minus
'   sign gives 0 and "1.5" gives 1. Digits beyond the Long range
'   raise overflow (error 6). Used for small positive indexes.
'
' Parameters:
'   json - the JSON object text. Required.
'   key  - the key. Required.
'
' Returns:
'   Long - the number; 0 when the key is missing or no digit follows
'
' Usage:
'   n = JsonGetNum("{""cmd"":""close"",""index"":2}", "index")   ' 2
'=======================================================
Public Function JsonGetNum(ByVal json As String, ByVal key As String) As Long
    Dim pat As String
    pat = """" & key & """:"

    Dim p As Long
    p = InStr(json, pat)
    If p = 0 Then
        JsonGetNum = 0
        Exit Function
    End If

    Dim st As Long
    st = p + Len(pat)

    Do While st <= Len(json)
        If Mid$(json, st, 1) <> " " Then Exit Do
        st = st + 1
    Loop

    Dim buf As String
    Dim c As String
    Do While st <= Len(json)
        c = Mid$(json, st, 1)
        If c < "0" Or c > "9" Then Exit Do
        buf = buf & c
        st = st + 1
    Loop

    If Len(buf) = 0 Then
        JsonGetNum = 0
    Else
        JsonGetNum = CLng(buf)
    End If
End Function

'=======================================================
' Function: JsonBool
' Purpose: A Boolean as the JSON literal true or false
'
' Description:
'   Not CStr: that gives "True", capitalised, and may depend on the
'   locale.
'
' Parameters:
'   b - the value. Required.
'
' Returns:
'   String - "true" or "false"
'
' Usage:
'   js = "setBusy(" & JsonBool(busy) & ")"
'=======================================================
Public Function JsonBool(ByVal b As Boolean) As String
    If b Then
        JsonBool = "true"
    Else
        JsonBool = "false"
    End If
End Function

'=======================================================
' Function: JsonUnescapeAt
' Purpose: Read and decode a JSON string literal's contents from a position
'
' Description:
'   Reads from startPos to the first unescaped double quote, decoding
'   \" \\ \/ \b \f \n \r \t and \uXXXX; any other \x gives x (invalid
'   JSON, but kept rather than failing). A \u followed by fewer than
'   four hex digits raises a run-time error (CLng).
'
' Parameters:
'   json     - the whole JSON text. Required.
'   startPos - the character after the opening quote (1-based).
'              Required.
'   outVal   - receives the decoded value; "" when the literal is not
'              closed. Required.
'
' Returns:
'   Long - the position of the closing quote; 0 when not closed or
'          startPos < 1
'
' Usage:
'   en = JsonUnescapeAt(json, p + Len(pat), v)
'=======================================================
Public Function JsonUnescapeAt(ByVal json As String, _
                               ByVal startPos As Long, _
                               ByRef outVal As String) As Long
    Dim i As Long
    Dim buf As String
    Dim c As String
    Dim d As String

    outVal = ""
    JsonUnescapeAt = 0

    If startPos < 1 Then Exit Function

    i = startPos
    Do While i <= Len(json)
        c = Mid$(json, i, 1)

        If c = "\" Then
            d = Mid$(json, i + 1, 1)
            Select Case d
                Case """"
                    buf = buf & """"
                Case "\"
                    buf = buf & "\"
                Case "/"
                    buf = buf & "/"
                Case "b"
                    buf = buf & Chr$(8)
                Case "f"
                    buf = buf & Chr$(12)
                Case "n"
                    buf = buf & vbLf
                Case "r"
                    buf = buf & vbCr
                Case "t"
                    buf = buf & vbTab
                Case "u"
                    buf = buf & ChrW$(CLng("&H" & Mid$(json, i + 2, 4)))
                    i = i + 4
                Case Else
                    buf = buf & d
            End Select
            i = i + 2

        ElseIf c = """" Then
            outVal = buf
            JsonUnescapeAt = i
            Exit Function

        Else
            buf = buf & c
            i = i + 1
        End If
    Loop
End Function

'=======================================================
' Function: JsonUnescape
' Purpose: Turn one JSON value into plain text
'
' Description:
'   A string literal (first character a double quote) loses its quotes
'   and has its escapes decoded. Anything else - a number, true,
'   false, null, an object or array - comes back unchanged, so an
'   EvalSync result can be passed straight in. A literal with no
'   closing quote comes back unchanged too, so the caller can see it.
'
' Parameters:
'   raw - the JSON value. Required.
'
' Returns:
'   String - the decoded text, or raw unchanged
'
' Usage:
'   gen = JsonUnescape(res)   ' """g1""" -> g1
'=======================================================
Public Function JsonUnescape(ByVal raw As String) As String
    Dim v As String
    Dim en As Long

    If Len(raw) = 0 Then
        JsonUnescape = ""
        Exit Function
    End If

    If Left$(raw, 1) <> """" Then
        JsonUnescape = raw
        Exit Function
    End If

    en = JsonUnescapeAt(raw, 2, v)
    If en > 0 Then
        JsonUnescape = v
    Else
        JsonUnescape = raw
    End If
End Function

'=======================================================
' Function: JsonPickStr
' Purpose: Take a "key":"value" string value out of an object, decoded
'
' Parameters:
'   json   - the JSON object text. Required.
'   key    - the key; its value must be a string. Required.
'   outVal - receives the decoded value; "" on failure. Required.
'
' Returns:
'   Boolean - True when the key was found and its value closed; False
'             when the key is missing or the value unterminated
'
' Usage:
'   If JsonPickStr(res, "g", gen) Then m_domGen = gen
'=======================================================
Public Function JsonPickStr(ByVal json As String, _
                            ByVal key As String, _
                            ByRef outVal As String) As Boolean
    Dim pat As String
    Dim p As Long
    Dim en As Long

    outVal = ""
    JsonPickStr = False

    pat = """" & key & """:"""
    p = InStr(1, json, pat)
    If p = 0 Then Exit Function

    en = JsonUnescapeAt(json, p + Len(pat), outVal)
    JsonPickStr = (en > 0)
    If Not JsonPickStr Then outVal = ""
End Function
