Attribute VB_Name = "Tools_RegexEngine"
Option Explicit

'=======================================================
' Module: Tools_RegexEngine
' Library: VBA-Utilities
' Purpose: A regular-expression engine in plain VBA, for when VBScript.RegExp is not there
' Author: sihlfall and contributors, vba-regex (https://github.com/sihlfall/vba-regex) -
'         the engine, commit __COMMIT__
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         the single-module build and the string-level API
' License: MIT (vba-regex, Copyright (c) 2023 sihlfall); the notice is below, before the Change Log
' Version: 1.0
' Platforms: Windows, Mac (untested; plain VBA, no Declare and no COM object)
'
' Description:
'   vba-regex's 18 modules built into one by
'   scripts/regex_engine/build_regex_engine.py (VBA-Utilities repo). Do not
'   edit the engine part by hand: change the build or the engine and build
'   again. The engine follows JavaScript regular expressions; the
'   string-level API at the top (RegexEngine*) gives the results
'   VBScript.RegExp gives, for Tools_Regex to use when it cannot create a
'   RegExp. Every engine procedure is Private except its own API.
'   About 100 times slower than RegExp.
'
' Usage:
'   If RegexEngineTest("\d+", "abc 123") Then ...
'   s = RegexEngineReplace("(\d{3})[\s.-](\d{4})", "Call 555.1234", "$1-$2")
'   m = RegexEngineExecute("\d+", "a1 b22")   ' array of matches, see the procedure
'   ' The engine's own API:
'   Dim Rx As RegexTy
'   InitializeRegex Rx, "(?<y>\d{4})"
'   Debug.Print MatchReplace(Rx, "[$<y>]", "in 1776")   ' "in [1776]"
'
' Dependencies:
'   - Host: Any
'
' vba-regex licence:
'   MIT License
'
'   Copyright (c) 2023 sihlfall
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
'   v1.0 - 26-12-02
'       * Original version: vba-regex built into one module, with a string-level API (RegexEngine*) giving VBScript.RegExp's results
'       * Engine changes: VBScript's case folding; captures of repeated groups that can match empty taken as VBScript does
'       * A runaway search raises error 7, as RegExp does
'   Full wording and older entries: ChangeLogs/Tools_RegexEngine.txt (VBA-Utilities repo)
'=======================================================
