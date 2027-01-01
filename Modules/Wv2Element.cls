VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Wv2Element"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Wv2Element
' Library: VBA-Utilities
' Purpose: A handle to one DOM element in a Wv2Pane's page, read and driven through script
' Author: tarboh, WebView2-For-Excel-VBA (https://github.com/tarboh/WebView2-For-Excel-VBA),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/tarboh/WebView2-For-Excel-VBA)
' Version: 1.1
' Platforms: Windows (x64 only, through Wv2Pane; Microsoft Edge WebView2 Runtime)
'
' Description:
'   Wv2Pane.GetElementById and Wv2Pane.QuerySelector return one; do not
'   create it with New (it has no pane then, and every call fails with
'   "no-pane"). The element itself stays in the page, in a script-side
'   registry (window.__wv2.els); this class keeps only the pane, the
'   element's index in that registry and the registry's generation.
'   Every property read or action is one ExecuteScript round trip
'   (Wv2Pane.EvalSync); to read many values at once, one EvalSync
'   expression is faster.
'
'   Stale handles: the page creates the generation string. Navigation
'   wipes the script context, so the next access builds a new
'   registry with a new generation, and older handles report "stale".
'   Script decides, not VBA (an SPA's pushState keeps the DOM while
'   navigation events still fire). Wv2Pane's cached generation only
'   short-cuts the case that is certainly stale. An element removed
'   from the DOM is not stale: it is still a live object to script.
'
'   Results: reads return "" on failure as well as for a genuinely
'   empty value, so check LastOk after a read that returned "";
'   LastError then holds stale, no-pane, in-callback, timeout(n s) or
'   the script exception (Wv2Pane.LastEvalError). Click and
'   SetAttribute return a Boolean; Value = cannot, so check LastOk.
'   Success means the script ran without an exception, not that it had
'   the intended effect (a disabled button still "clicks"): read back
'   to check.
'
'   Value = uses the element prototype's native value setter when there
'   is one, which gets past the value tracker React and Vue put on the
'   instance (a plain assignment goes unnoticed by them), then fires
'   input (React) and change (jQuery) events. Click calls e.click() or
'   dispatches a bubbling MouseEvent; no mousedown/mouseup, and the
'   events are synthetic (isTrusted false), so pages that check that
'   ignore them.
'
'   Class_Terminate frees nothing in the page: it cannot control when
'   or where it runs, and calling script from there risks the
'   in-callback guard or a closed pane. The registry goes with the
'   page; Wv2Pane.ClearElementRegistry empties it by hand.
'
' Usage:
'   Set el = pane.QuerySelector("input[name='q']")
'   If Not el Is Nothing Then
'       el.Value = "search words"
'       If el.LastOk Then pane.QuerySelector("button[type='submit']").Click
'   End If
'   s = el.InnerText: If s = "" And Not el.LastOk Then Debug.Print el.LastError
'
' Module Variables:
'   m_pane      - the Wv2Pane (tab) the element lives in; Nothing if New'ed
'   m_handle    - the element's index in window.__wv2.els (from 0)
'   m_gen       - the registry generation when the element was found
'   m_lastOk    - whether the last read or action succeeded
'   m_lastError - why the last read or action failed
'   m_lastInfo  - the path the last action took (setter, direct, click, ...)
'
' Dependencies:
'   - Wv2Pane: Elem_Read, Elem_Exec, Elem_CheckStale, JsQuote,
'     AutoWaitAfterAction, WaitSettled
'   - Tools_Wv2Log: LogW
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
'       * Original code (tarboh, WebView2-For-Excel-VBA 7da8e24, class
'         Wv2Element), vendored and documented in English; the
'         Japanese comments dropped and the Japanese text in code
'         translated. No code changed.
'   Full wording and older entries: ChangeLogs/Wv2Element.txt (VBA-Utilities repo)
'=======================================================

Private m_pane   As Wv2Pane
Private m_handle As Long
Private m_gen    As String

Private m_lastOk    As Boolean
Private m_lastError As String

Private m_lastInfo  As String

'=======================================================
' Sub: Class_Initialize
' Purpose: Start with no pane, handle -1 and no result
'
' Usage:
'   ' Called by VBA on New Wv2Element (in Wv2Pane)
'=======================================================
Private Sub Class_Initialize()
    Set m_pane = Nothing
    m_handle = -1
    m_gen = ""
    m_lastOk = False
    m_lastError = ""
    m_lastInfo = ""
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Drop the pane reference; deliberately frees nothing in the page
'
' Usage:
'   ' Called by VBA when the last reference goes
'=======================================================
Private Sub Class_Terminate()
    Set m_pane = Nothing
End Sub

'=======================================================
' Sub: InitElement
' Purpose: Bind the handle to its pane, registry index and generation
'
' Description:
'   The only way in: Wv2Pane calls it with what script returned. Sets
'   LastOk to True and clears LastError and LastInfo.
'
' Parameters:
'   ownerPane  - the Wv2Pane the element lives in. Required.
'   elemHandle - the index in window.__wv2.els. Required.
'   elemGen    - the registry generation. Required.
'
' Usage:
'   el.InitElement Me, h, gen   ' in Wv2Pane.FindOne
'=======================================================
Friend Sub InitElement(ByVal ownerPane As Wv2Pane, _
                       ByVal elemHandle As Long, _
                       ByVal elemGen As String)
    Set m_pane = ownerPane
    m_handle = elemHandle
    m_gen = elemGen
    m_lastOk = True
    m_lastError = ""
    m_lastInfo = ""
End Sub

'=======================================================
' Property Get: Handle
' Purpose: The element's index in the script registry (for debugging)
'
' Returns:
'   Long - the index; -1 when never initialised
'
' Usage:
'   Debug.Print el.Handle
'=======================================================
Public Property Get Handle() As Long
    Handle = m_handle
End Property

'=======================================================
' Property Get: Generation
' Purpose: The registry generation when the element was found (for debugging)
'
' Returns:
'   String - the generation; "" when never initialised
'
' Usage:
'   Debug.Print el.Generation, pane.CurrentDomGen
'=======================================================
Public Property Get Generation() As String
    Generation = m_gen
End Property

'=======================================================
' Property Get: LastOk
' Purpose: Whether the last read or action succeeded
'
' Description:
'   Tells a genuinely empty "" (True) from a failure (False; reason in
'   LastError). The only success test after Value =.
'
' Returns:
'   Boolean - True when the last call succeeded
'
' Usage:
'   el.Value = "abc": If Not el.LastOk Then Debug.Print el.LastError
'=======================================================
Public Property Get LastOk() As Boolean
    LastOk = m_lastOk
End Property

'=======================================================
' Property Get: LastError
' Purpose: Why the last read or action failed
'
' Returns:
'   String - stale, no-pane, in-callback, timeout(n s) or the script
'            error; "" after a success
'
' Usage:
'   If Not el.LastOk Then Debug.Print el.LastError
'=======================================================
Public Property Get LastError() As String
    LastError = m_lastError
End Property

'=======================================================
' Property Get: LastInfo
' Purpose: The path the last action took, for diagnosis
'
' Description:
'   Value =: "setter" (native setter) or "direct" (plain assignment);
'   Click: "click" (e.click()) or "dispatch" (synthetic event);
'   SetAttribute: "ok". Any read resets it to "", so read it right
'   after the action. Not a success test: use LastOk or the return
'   value.
'
' Returns:
'   String - the path name; "" after a read or a failure
'
' Usage:
'   el.Value = "x": Debug.Print el.LastInfo
'=======================================================
Public Property Get LastInfo() As String
    LastInfo = m_lastInfo
End Property

'=======================================================
' Property Get: TagName
' Purpose: The element's tag name, in capitals (e.g. INPUT)
'
' Returns:
'   String - the tag name; "" on failure (see LastOk)
'
' Usage:
'   If el.TagName = "INPUT" Then ...
'=======================================================
Public Property Get TagName() As String
    TagName = ReadProp("e.tagName")
End Property

'=======================================================
' Property Get: InnerText
' Purpose: The element's rendered text
'
' Returns:
'   String - the text; "" when empty or on failure (see LastOk)
'
' Usage:
'   Debug.Print el.InnerText
'=======================================================
Public Property Get InnerText() As String
    InnerText = ReadProp("e.innerText")
End Property

'=======================================================
' Property Get: InnerHTML
' Purpose: The element's inner HTML
'
' Description:
'   ExecuteScript's JSON delivers "<" as \u003C; the JSON decoding in
'   Wv2Pane.Elem_Read turns it back, so this is plain HTML.
'
' Returns:
'   String - the HTML; "" when empty or on failure (see LastOk)
'
' Usage:
'   html = el.InnerHTML
'=======================================================
Public Property Get InnerHTML() As String
    InnerHTML = ReadProp("e.innerHTML")
End Property

'=======================================================
' Property Get: Value
' Purpose: The current value of an input, textarea or select
'
' Description:
'   Other elements have no value property: "" with LastOk True. This
'   is the live value; GetAttribute("value") is the initial one.
'
' Returns:
'   String - the value; "" when none or on failure (see LastOk)
'
' Usage:
'   s = el.Value
'=======================================================
Public Property Get value() As String
    value = ReadProp("e.value")
End Property

'=======================================================
' Function: GetAttribute
' Purpose: Read an attribute of the element
'
' Description:
'   A missing attribute gives "" with LastOk True. For an edited input,
'   GetAttribute("value") is still the initial value; Value is the
'   current one.
'
' Parameters:
'   attrName - the attribute name, e.g. "href" or "data-id". Required.
'
' Returns:
'   String - the attribute value; "" when missing or on failure
'            (see LastOk)
'
' Usage:
'   url = el.GetAttribute("href")
'=======================================================
Public Function GetAttribute(ByVal attrName As String) As String
    If m_pane Is Nothing Then
        m_lastOk = False
        m_lastError = "no-pane"
        GetAttribute = ""
        Exit Function
    End If
    GetAttribute = ReadProp("e.getAttribute(" & m_pane.JsQuote(attrName) & ")")
End Function

'=======================================================
' Property Let: Value
' Purpose: Set the element's value so that page frameworks notice it
'
' Description:
'   Calls the prototype's native value setter when there is one
'   (LastInfo "setter"), else assigns e.value ("direct"), then fires
'   bubbling input and change events. On an element with no value
'   property (a div) the assignment only adds a script property and
'   LastOk is still True: read back to check the effect. Runs
'   Wv2Pane.WaitSettled afterwards when the pane's AutoWaitAfterAction
'   is on.
'
' Parameters:
'   newValue - the text to set. Required.
'
' Usage:
'   el.Value = "search words"
'   If Not el.LastOk Then Debug.Print "write failed: " & el.LastError
'=======================================================
Public Property Let value(ByVal newValue As String)
    Dim jsVal As String
    Dim js As String

    If m_pane Is Nothing Then
        m_lastOk = False
        m_lastError = "no-pane"
        m_lastInfo = ""
        Exit Property
    End If

    jsVal = m_pane.JsQuote(newValue)

    js = "var d=Object.getOwnPropertyDescriptor(e.constructor.prototype,'value');" & _
         "if(d&&d.set){d.set.call(e," & jsVal & ");rv='setter';}" & _
         "else{e.value=" & jsVal & ";rv='direct';}" & _
         "e.dispatchEvent(new Event('input',{bubbles:true}));" & _
         "e.dispatchEvent(new Event('change',{bubbles:true}));"

    ExecAction js, "Value"
End Property

'=======================================================
' Function: Click
' Purpose: Click the element
'
' Description:
'   Calls e.click() when it exists (LastInfo "click"), else dispatches
'   a bubbling, cancelable MouseEvent "click" ("dispatch"). Both are
'   synthetic (isTrusted false). True does not mean anything happened:
'   a disabled button returns True too. Runs Wv2Pane.WaitSettled
'   afterwards when the pane's AutoWaitAfterAction is on; the result
'   does not depend on it.
'
' Returns:
'   Boolean - True when the script ran without an exception; False on
'             failure (reason in LastError)
'
' Usage:
'   If Not el.Click() Then Debug.Print el.LastError
'=======================================================
Public Function Click() As Boolean
    Dim js As String

    js = "if(typeof e.click==='function'){e.click();rv='click';}" & _
         "else{e.dispatchEvent(new MouseEvent('click'," & _
         "{bubbles:true,cancelable:true,view:window}));rv='dispatch';}"

    Click = ExecAction(js, "Click")
End Function

'=======================================================
' Function: SetAttribute
' Purpose: Write an attribute of the element
'
' Description:
'   SetAttribute "value" changes the attribute only, not the current
'   value of an edited input: use Value = for that. An invalid name
'   ("" for one) makes script throw InvalidCharacterError: False, with
'   the message in LastError.
'
' Parameters:
'   attrName  - the attribute name. Required.
'   attrValue - the value to write. Required.
'
' Returns:
'   Boolean - True when written; False on failure (reason in LastError)
'
' Usage:
'   el.SetAttribute "data-id", "42"
'=======================================================
Public Function SetAttribute(ByVal attrName As String, _
                             ByVal attrValue As String) As Boolean
    Dim js As String

    SetAttribute = False

    If m_pane Is Nothing Then
        m_lastOk = False
        m_lastError = "no-pane"
        m_lastInfo = ""
        Exit Function
    End If

    js = "e.setAttribute(" & m_pane.JsQuote(attrName) & "," & _
         m_pane.JsQuote(attrValue) & ");rv='ok';"

    SetAttribute = ExecAction(js, "SetAttribute")
End Function

'=======================================================
' Property Get: IsStale
' Purpose: Whether the handle can no longer be used
'
' Description:
'   True when the registry was rebuilt (navigation, a new generation)
'   or the index holds no element. When the check itself fails it also
'   returns True, with LastOk False and the reason in LastError. An
'   element detached from the DOM is not stale. One round trip, unless
'   the pane's cached generation already shows it is stale.
'
' Returns:
'   Boolean - True when stale or when it could not be checked
'
' Usage:
'   If el.IsStale Then Set el = pane.QuerySelector(sel)
'=======================================================
Public Property Get IsStale() As Boolean
    Dim st As String
    Dim stale As Boolean

    m_lastOk = False
    m_lastError = ""
    m_lastInfo = ""

    If m_pane Is Nothing Then
        m_lastError = "no-pane"
        IsStale = True
        Exit Property
    End If

    stale = m_pane.Elem_CheckStale(m_handle, m_gen, st)

    If Len(st) = 0 Then
        m_lastOk = True
    Else
        m_lastError = st
    End If

    IsStale = stale
End Property

'=======================================================
' Function: ReadProp
' Purpose: Read one script expression of the element; sets LastOk / LastError
'
' Parameters:
'   valueExpr - a script expression using the variable e (the
'               element), e.g. "e.innerText". Required.
'
' Returns:
'   String - the value as a string; "" for null / undefined or on
'            failure
'
' Usage:
'   TagName = ReadProp("e.tagName")
'=======================================================
Private Function ReadProp(ByVal valueExpr As String) As String
    Dim v As String
    Dim st As String
    Dim ok As Boolean

    m_lastOk = False
    m_lastError = ""
    m_lastInfo = ""
    ReadProp = ""

    If m_pane Is Nothing Then
        m_lastError = "no-pane"
        Exit Function
    End If

    ok = m_pane.Elem_Read(m_handle, m_gen, valueExpr, v, st)

    If ok Then
        m_lastOk = True
        ReadProp = v
    Else
        m_lastError = st
    End If
End Function

'=======================================================
' Function: ExecAction
' Purpose: Run script statements against the element; sets LastOk / LastError / LastInfo
'
' Description:
'   The write-side counterpart of ReadProp. The statements may set the
'   variable rv to name the path taken; it becomes LastInfo. On
'   success, waits with Wv2Pane.WaitSettled when the pane's
'   AutoWaitAfterAction is on (off by default); the wait does not
'   change the result (see the pane's LastSettleInfo). A failure is
'   logged as a warning.
'
' Parameters:
'   actionStmts - script statements using the variable e (the
'                 element). Required.
'   apiName     - the calling member's name, for the log. Required.
'
' Returns:
'   Boolean - True when the statements ran without an exception
'
' Usage:
'   Click = ExecAction(js, "Click")
'=======================================================
Private Function ExecAction(ByVal actionStmts As String, _
                            ByVal apiName As String) As Boolean
    Dim v As String
    Dim st As String

    m_lastOk = False
    m_lastError = ""
    m_lastInfo = ""
    ExecAction = False

    If m_pane Is Nothing Then
        m_lastError = "no-pane"
        Exit Function
    End If

    If m_pane.Elem_Exec(m_handle, m_gen, actionStmts, v, st) Then
        m_lastOk = True
        m_lastInfo = v
        ExecAction = True

        If m_pane.AutoWaitAfterAction Then m_pane.WaitSettled
    Else
        m_lastError = st
        Tools_Wv2Log.LogW "Wv2Element." & apiName & ": failed (handle=" & m_handle & _
                    ") err=" & st
    End If
End Function
