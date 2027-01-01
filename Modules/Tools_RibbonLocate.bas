Attribute VB_Name = "Tools_RibbonLocate"
Option Explicit

'=======================================================
' Module: Tools_RibbonLocate
' Library: VBA-Utilities
' Purpose: Find where a ribbon control sits on screen, through UI Automation
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.8
' Platforms: Windows (UI Automation and MSAA; GetScalingFactor needs
'            Windows 10 1607 or later)
'
' Description:
'   GetCustomControlLocation searches the active window's UI Automation
'   tree (in Word with no document open, Word's own window, which still
'   shows the ribbon) for a control by one key - its label, a built-in's idMso, or its
'   keytip (RibbonFindBy) - and returns a Dictionary of Rect objects: key
'   "Application" for the window and, when the control is found,
'   "Element" for the control; each key is present only when found, and
'   the Dictionary is empty (never Nothing) when there is no active
'   window or the lookup fails. A keytip can be the full path or, with
'   InTab, the control's own keytip under a tab found by name:
'   GetRibbonTabKeytip reads the path Word assigned to that tab (Word
'   gives a tab its own keytip only when no other tab asks for the same
'   one - otherwise the automatic Y1, Y2, ...), so the lookup holds
'   whatever other add-ins are loaded. Coordinates are screen pixels
'   divided by the window's scaling factor (GetScalingFactor), i.e.
'   pixels at 100%.
'   FindRibbonElementIAccessible searches the ribbon's MSAA tree,
'   recursively through AccessibleChildren (oleacc), for an element by
'   its accessible name and, unless told not to, runs its default action
'   (presses it).
'   The commented-out GetRibbonControlLocation / GetApplicationRect below
'   are an unfinished draft, kept as found.
'
' Usage:
'   Dim LocDict As Dictionary
'   Set LocDict = GetCustomControlLocation("Tasks")     ' by label
'   Set LocDict = GetCustomControlLocation("Bold", rfbIdMso)          ' built-in
'   Set LocDict = GetCustomControlLocation("Alt, D, Q T", rfbKeytip)  ' keytip
'   Set LocDict = GetCustomControlLocation("QT", rfbKeytip, "My Tab|My Tab (Admin)")
'   TabPath = GetRibbonTabKeytip("My Tab|My Tab (Admin)")  ' "Alt, Y 2"
'   Set Rects = GetRibbonKeytipRects("My Tab|My Tab (Admin)") ' one pass
'   If Rects.Exists("TK") Then Debug.Print Rects("TK").Left
'   If LocDict.Exists("Element") Then                    ' always check:
'       Debug.Print LocDict("Element").Left, LocDict("Element").Top
'   End If                                               ' may be empty
'   If FindRibbonElementIAccessible("Bold", False) Then ...  ' find only
'   FindRibbonElementIAccessible "Home"                 ' find and press
'
' Enums:
'   RibbonFindBy - what GetCustomControlLocation matches its key against.
'     Office exposes a customUI control's label, supertip and keytip
'     through UI Automation, but not its id or its tag (AutomationId and
'     ItemStatus are empty); a built-in's AutomationId is its idMso.
'
' Dependencies:
'   - Tools_MonitorInfo: GetScalingFactor, RECT
'   - Rect: the rectangles in the returned Dictionary (Top, Left, Right,
'     Bottom, Height, Width, HCenter, VCenter)
'   - Dictionary: Add (the project's Dictionary class; a project class
'     takes precedence over a Scripting Runtime reference)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: UIAutomationClient (CUIAutomation, IUIAutomationElement,
'     IUIAutomationCondition, UIA_* and TreeScope_* in GetCustomControlLocation)
'   - Reference: Microsoft Office Object Library (Office.IAccessible in
'     FindRibbonElementIAccessible and SearchAccChildren; the oleacc
'     Accessibility library is not needed)
'   - Host: Any (written for Word; Excel untested)
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). To set it:
'                     Tools > <project> Properties > General >
'                     Conditional Compilation Arguments, add
'                     NO_TOOLS_LOG = 1 (several separated by " : "),
'                     then Debug > Compile and save. It is stored in
'                     the Office file: importing this module never
'                     sets it.
'
' Change Log:
'   v2.8 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.7 - 26-12-26
'       * Dependencies: added Tools_MonitorInfo's RECT. No code changed.
'   v2.6 - 26-12-17
'       * GetCustomControlLocation, GetRibbonTabKeytip, GetRibbonKeytipRects:
'         in Word with no document open (no active window, error 4248) they
'         search Word's own visible window (class OpusApp, this process),
'         so a control is found there as with a document open. New private
'         HostWindowHandle; the 4248 warning is gone.
'   v2.5 - 26-12-11
'       * GetCustomControlLocation: Word with no document open (error 4248
'         on Application.ActiveWindow) is logged as a warning that says the
'         caller places its window itself, not as an error. It still returns
'         the empty Dictionary.
'   v2.4 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.3 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.2 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v2.1 - 26-10-13
'       * New GetRibbonKeytipRects(TabNames): every control on the tab with
'         its own keytip, and its rectangle, in one pass - for callers that
'         look up many controls (a miss no longer searches the whole window)
'   v2.0 - 26-10-13
'       * GetCustomControlLocation(Key, FindBy, InTab): CtrlTag removed -
'         Office does not expose a customUI tag (ItemStatus is empty), so it
'         never matched. New enum RibbonFindBy: rfbLabel (default),
'         rfbIdMso, rfbKeytip. Callers passing a second argument must change.
'       * New GetRibbonTabKeytip(TabNames) and InTab: a control by its tab's
'         name (Like patterns, "|" between them) plus its own keytip.
'   v1.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   Full wording and older entries: ChangeLogs/Tools_RibbonLocate.txt (VBA-Utilities repo)
'=======================================================
' Enumerates an MSAA container's children (oleacc.h). rgvarChildren is the
' first element of a Variant array of cChildren elements; iChildStart is
' zero-based. Returns an HRESULT (S_OK 0, S_FALSE 1 when fewer obtained).
#If VBA7 Then
Private Declare PtrSafe Function AccessibleChildren Lib "oleacc" (ByVal paccContainer As Office.IAccessible, ByVal iChildStart As Long, ByVal cChildren As Long, ByRef rgvarChildren As Variant, ByRef pcObtained As Long) As Long
#Else
Private Declare Function AccessibleChildren Lib "oleacc" (ByVal paccContainer As Office.IAccessible, ByVal iChildStart As Long, ByVal cChildren As Long, ByRef rgvarChildren As Variant, ByRef pcObtained As Long) As Long
#End If

' HostWindowHandle: Word's own top-level window (class OpusApp) of this
' process, for Word with no document open
#If VBA7 Then
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
Private Declare Function FindWindowExW Lib "user32" (ByVal hWndParent As Long, ByVal hWndChildAfter As Long, ByVal lpszClass As Long, ByVal lpszWindow As Long) As Long
Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function IsWindowVisible Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

Private Const MODULE_NAME As String = "Tools_RibbonLocate"

' MSAA: the element itself, rather than one of its simple children
Private Const CHILDID_SELF As Long = 0
' MSAA accState bit for a hidden element (& keeps it a Long, not -32768)
Private Const STATE_SYSTEM_INVISIBLE As Long = &H8000&

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' What GetCustomControlLocation matches its key against (a UI Automation
' property). Measured 26-10-13: Office leaves AutomationId and ItemStatus
' empty for customUI controls, so neither a custom control's id nor its
' tag can be searched; these three identify one.
Public Enum RibbonFindBy
    rfbLabel = 0     ' Name: the label (custom and built-in controls; also
                     ' set when showLabel="false")
    rfbIdMso = 1     ' AutomationId: the idMso - built-in controls only
    rfbKeytip = 2    ' AccessKey: the full keytip path as Word shows it,
                     ' e.g. "Alt, H, Q A" (tab H, then keytip QA)
End Enum

'Function GetRibbonControlLocation(ByVal CtrlName As String, ByVal CtrlTag As String) As Collection
'    Dim RootRect As tagRECT
'    RootRect = GetApplicationRect
'
'End Function
'Function GetApplicationRect() As tagRECT
'    Dim UIA As New CUIAutomation, hwnd As LongPtr
'    Dim Root As IUIAutomationElement
'    hwnd = Application.ActiveWindow.hwnd
'    If hwnd = 0 Then
'        WriteLog Error, "LocateRibbonControls", "GetCustomControlLocation", "Could not find Word window handle."
'        Exit Function
'    End If
'    Set Root = UIA.ElementFromHandle(ByVal hwnd)
'    Dim ScaleFactor As Double
'    ScaleFactor = GetScalingFactor
'    With Root.CurrentBoundingRectangle
'        GetApplicationRect.Top = .Top / ScaleFactor
'        GetApplicationRect.Bottom = .Bottom / ScaleFactor
'        GetApplicationRect.Left = .Left / ScaleFactor
'        GetApplicationRect.Right = .Right / ScaleFactor
'    End With
'End Function

'=======================================================
' Function: GetCustomControlLocation
' Purpose: Screen rectangles of the active window and of a ribbon control
'
' Description:
'   Builds a UI Automation condition on the property FindBy names and
'   finds the first descendant of the active window whose value equals
'   Key exactly. With rfbKeytip and InTab, Key is the control's own keytip
'   as written in customUI ("QT"): the path Word assigned to the tab InTab
'   names is put in front and the keytip spaced as Word writes it
'   ("Alt, Y 2, Q T"); no matching tab logs an error and returns the
'   window only. A split button appears twice under one label (its anchor
'   and its button), and a menu's items are not in the tree while the
'   menu is closed; the ribbon is in the tree only while the window is
'   drawn (a hidden Word has none). The window's rectangle is added as
'   "Application"; the control's as "Element" only when it is found.
'   Rectangles are divided by GetScalingFactor; Height, Width, HCenter
'   and VCenter are filled in. With an empty Key only the window is
'   returned.
'   Never returns Nothing: with no active window handle, or when anything
'   fails before the window's rectangle is read, the Dictionary is empty;
'   an error during the control search is logged and cleared, and the
'   Dictionary built so far (with "Application") is returned. Callers
'   must check .Exists("Application") and .Exists("Element") before
'   reading either key.
'
' Parameters:
'   Key    - the label, idMso or keytip path to find. Optional; empty
'            returns the window only.
'   FindBy - RibbonFindBy: rfbLabel (default), rfbIdMso or rfbKeytip.
'            Optional.
'   InTab  - with rfbKeytip: the tab's name as VBA Like patterns, "|"
'            between alternatives ("My Tab|My Tab (Admin)"); Key is then
'            the control's own keytip. Optional; ignored for other FindBy.
'
' Returns:
'   Dictionary - Rect objects keyed "Application" and "Element", each
'                present only when found; empty on failure, never Nothing.
'                In Word with no document open, Word's own window is
'                searched (HostWindowHandle).
'
' Usage:
'   Set LocDict = GetCustomControlLocation("Tasks")
'   Set LocDict = GetCustomControlLocation("Alt, D, Q T", rfbKeytip)
'   Set LocDict = GetCustomControlLocation("QT", rfbKeytip, "My Tab|My Tab (Admin)")
'   If LocDict.Exists("Element") Then Debug.Print LocDict("Element").Top
'=======================================================
Function GetCustomControlLocation(Optional ByVal Key As String, _
        Optional ByVal FindBy As RibbonFindBy = rfbLabel, _
        Optional ByVal InTab As String) As Dictionary
    Dim UIA As New CUIAutomation
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If
    Dim Root As IUIAutomationElement
    Dim PropId As Long
    Dim TabPath As String
    Dim Element As IUIAutomationElement
    Dim ScaleFactor As Double
    Dim CtrlLoc As New Dictionary
    Dim RootRect As New RECT, ElementRect As New RECT

    ' Empty until filled below: every exit returns a Dictionary, never Nothing
    Set GetCustomControlLocation = CtrlLoc
    On Error GoTo ErrorHandler

    hwnd = HostWindowHandle()
    If hwnd = 0 Then
        LogIt LOG_WARNING, "GetCustomControlLocation", "No window to search for '" & Key & _
            "' (no document window and no visible Word window); the caller places its window itself"
        Exit Function                   ' the empty Dictionary
    End If

    Set Root = UIA.ElementFromHandle(ByVal hwnd)
'    Set root = uia.ElementFromHandle(ByVal Application.hwnd)
    ScaleFactor = GetScalingFactor
    With Root.CurrentBoundingRectangle
        RootRect.Top = .Top / ScaleFactor
        RootRect.Bottom = .Bottom / ScaleFactor ' 0 '.Bottom / scaleFactor
        RootRect.Left = .Left / ScaleFactor
        RootRect.Right = .Right / ScaleFactor
    End With
    With RootRect
        .Height = .Bottom - .Top
        .Width = .Right - .Left
        .HCenter = .Left + (0.5 * (.Right - .Left))
        .VCenter = .Top + (0.5 * (.Bottom - .Top))
    End With
    CtrlLoc.Add "Application", RootRect
    Select Case FindBy
        Case rfbIdMso:  PropId = UIA_AutomationIdPropertyId
        Case rfbKeytip: PropId = UIA_AccessKeyPropertyId
        Case Else:      PropId = UIA_NamePropertyId
    End Select
    If Len(Key) > 0 And FindBy = rfbKeytip And Len(InTab) > 0 Then
        TabPath = TabKeytipUnder(UIA, Root, InTab)
        If Len(TabPath) = 0 Then
            LogIt LOG_ERROR, "GetCustomControlLocation", _
                "No ribbon tab named like '" & InTab & "' (looking for keytip " & Key & ")."
            Exit Function                   ' the window only
        End If
        Key = TabPath & ", " & SpaceKeytip(Key)
    End If
    If Len(Key) Then
        Set Element = Root.FindFirst(TreeScope_Descendants, UIA.CreatePropertyCondition(PropId, Key))
        
        If Not Element Is Nothing Then
            With Element.CurrentBoundingRectangle
                ElementRect.Top = .Top / ScaleFactor 'Root.CurrentBoundingRectangle.Right / ScaleFactor ' To know when to flip '.Top / scaleFactor
                ElementRect.Bottom = .Bottom / ScaleFactor
                ElementRect.Left = .Left / ScaleFactor
                ElementRect.Right = .Right / ScaleFactor
            End With
            With ElementRect
                .Height = .Bottom - .Top
                .Width = .Right - .Left
                .HCenter = .Left + (0.5 * (.Right - .Left))
                .VCenter = .Top + (0.5 * (.Bottom - .Top))
            End With
            CtrlLoc.Add "Element", ElementRect
        Else
            LogIt LOG_ERROR, "GetCustomControlLocation", _
                "Control not found (" & Key & "). Ensure the tab is active and visible."
        End If
    End If
    Set GetCustomControlLocation = CtrlLoc
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it.
    LogIt LOG_ERROR, "GetCustomControlLocation", _
        "Error " & Err.Number & ": " & Err.Description
    Err.Clear
    Set GetCustomControlLocation = CtrlLoc
End Function

'=======================================================
' Function: HostWindowHandle
' Purpose: The window whose ribbon the lookups search
'
' Description:
'   The active window's handle. Word with no document open has no active window
'   (Application.ActiveWindow raises 4248), but its own top-level window (class OpusApp)
'   stays on screen with the ribbon; the first visible OpusApp window of this process is
'   returned then. The same process also owns a hidden OpusApp window, which is skipped.
'   Measured 26-12-17 (Word 16.0.20326, UI Automation from outside Word): with no
'   document, the visible OpusApp was the window the document had used, with the same
'   rectangle, and a ribbon button was found in it at the same place. Other hosts get 0
'   when they have no active window.
'
' Returns:
'   LongPtr - the window handle; 0 when there is none
'
' Usage:
'   hwnd = HostWindowHandle()
'   If hwnd = 0 Then Exit Function
'=======================================================
#If VBA7 Then
Private Function HostWindowHandle() As LongPtr
    Dim hwnd As LongPtr
#Else
Private Function HostWindowHandle() As Long
    Dim hwnd As Long
#End If
    Dim WndPid As Long
    Dim OwnPid As Long

    On Error Resume Next
    hwnd = Application.ActiveWindow.hwnd    ' 4248 with no document: hwnd stays 0
    If hwnd <> 0 Then
        HostWindowHandle = hwnd
        Exit Function
    End If
    Err.Clear
    On Error GoTo 0

    ' No active window: this process's visible OpusApp window
    OwnPid = GetCurrentProcessId()
    hwnd = FindWindowExW(0, 0, StrPtr("OpusApp"), 0)
    Do While hwnd <> 0
        GetWindowThreadProcessId hwnd, WndPid
        If WndPid = OwnPid And IsWindowVisible(hwnd) <> 0 Then
            LogIt LOG_INFO, "HostWindowHandle", "No active window (no document open); using Word's own window"
            HostWindowHandle = hwnd
            Exit Function
        End If
        hwnd = FindWindowExW(0, hwnd, StrPtr("OpusApp"), 0)
    Loop
End Function

'=======================================================
' Function: GetRibbonTabKeytip
' Purpose: The keytip path Word assigned to a ribbon tab found by name
'
' Description:
'   Reads the active window's ribbon tabs (UI Automation TabItem elements)
'   in ribbon order and returns the AccessKey of the first whose name
'   matches one of the patterns - "Alt, H" for Home, "Alt, Y 2" for a tab
'   whose own keytip lost to another tab's. A tab is in the tree only
'   while the window is drawn. Never raises; errors are logged.
'
' Parameters:
'   TabNames - VBA Like patterns, "|" between alternatives:
'              "My Tab|My Tab (Admin)". * ? # [ ] are wildcards; a
'              name with none must match exactly. Required.
'
' Returns:
'   String - the path ("Alt, Y 2"); "" when no tab matches or on error
'
' Usage:
'   TabPath = GetRibbonTabKeytip("My Tab|My Tab (Admin)")
'=======================================================
Public Function GetRibbonTabKeytip(ByVal TabNames As String) As String
    Dim UIA As New CUIAutomation
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If

    On Error GoTo ErrorHandler
    hwnd = HostWindowHandle()
    If hwnd = 0 Then Exit Function
    GetRibbonTabKeytip = TabKeytipUnder(UIA, UIA.ElementFromHandle(ByVal hwnd), TabNames)
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_ERROR, "GetRibbonTabKeytip", _
        "Error " & Err.Number & ": " & Err.Description
    GetRibbonTabKeytip = ""
End Function

'=======================================================
' Function: GetRibbonKeytipRects
' Purpose: Every control showing on a ribbon tab that has its own keytip,
'          with its screen rectangle, in one pass
'
' Description:
'   Finds the tab as GetRibbonTabKeytip does (VBA Like patterns, "|"
'   between them), reads the path Word assigned to it ("Alt, Y 2"), then
'   makes one UI Automation pass over the active window for elements that
'   have an AccessKey and keeps those directly under that path ("Alt, Y 2,
'   T K" - not a menu's items, whose path goes one level further). Each is
'   keyed by its own keytip without spaces ("TK"), as written in customUI;
'   the first element with a keytip wins (a split button's anchor, which
'   carries it). The window's rectangle is added as "Application".
'   Rectangles are divided by GetScalingFactor, as GetCustomControlLocation
'   returns them. Only the tab showing is in the tree, so call it with
'   that tab active. Never returns Nothing and never raises: on failure,
'   or with no matching tab, the Dictionary holds what was found so far
'   (at most "Application"); errors are logged.
'   Use it where many controls are looked up at once - each
'   GetCustomControlLocation call searches the window again, and a control
'   that is not showing costs a search of the whole window.
'
' Parameters:
'   TabNames - VBA Like patterns, "|" between alternatives:
'              "My Tab|My Tab (Admin)". Required.
'
' Returns:
'   Dictionary - Rect objects keyed by keytip ("TK") and "Application"
'
' Usage:
'   Set Rects = GetRibbonKeytipRects("My Tab|My Tab (Admin)")
'   If Rects.Exists("TK") Then Debug.Print Rects("TK").HCenter
'=======================================================
Public Function GetRibbonKeytipRects(ByVal TabNames As String) As Dictionary
    Dim UIA As New CUIAutomation
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If
    Dim Root As IUIAutomationElement
    Dim Found As IUIAutomationElementArray
    Dim Element As IUIAutomationElement
    Dim Rects As New Dictionary
    Dim ScaleFactor As Double
    Dim Prefix As String, AccessKey As String, Own As String
    Dim i As Long

    Set GetRibbonKeytipRects = Rects
    On Error GoTo ErrorHandler
    hwnd = HostWindowHandle()
    If hwnd = 0 Then Exit Function
    Set Root = UIA.ElementFromHandle(ByVal hwnd)
    ScaleFactor = GetScalingFactor
    With Root.CurrentBoundingRectangle
        Rects.Add "Application", NewRect(.Left, .Top, .Right, .Bottom, ScaleFactor)
    End With

    Prefix = TabKeytipUnder(UIA, Root, TabNames)
    If Len(Prefix) = 0 Then
        LogIt LOG_WARNING, "GetRibbonKeytipRects", "No ribbon tab named like '" & TabNames & "'."
        Exit Function
    End If
    Prefix = Prefix & ", "

    Set Found = Root.FindAll(TreeScope_Descendants, _
                    UIA.CreateNotCondition(UIA.CreatePropertyCondition(UIA_AccessKeyPropertyId, "")))
    For i = 0 To Found.Length - 1
        Set Element = Found.GetElement(i)
        AccessKey = Element.CurrentAccessKey
        If Left$(AccessKey, Len(Prefix)) = Prefix Then
            Own = Mid$(AccessKey, Len(Prefix) + 1)
            If InStr(Own, ",") = 0 Then             ' not a menu item further down
                Own = Replace(Own, " ", "")
                If Not Rects.Exists(Own) Then
                    With Element.CurrentBoundingRectangle
                        Rects.Add Own, NewRect(.Left, .Top, .Right, .Bottom, ScaleFactor)
                    End With
                End If
            End If
        End If
    Next
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_ERROR, "GetRibbonKeytipRects", "Error " & Err.Number & ": " & Err.Description
    Err.Clear
End Function

'=======================================================
' Function: NewRect
' Purpose: A Rect from screen pixels, divided by the scaling factor, with
'          Height, Width, HCenter and VCenter filled in
'
' Parameters:
'   L           - left edge, screen pixels. Required.
'   T           - top edge, screen pixels. Required.
'   R           - right edge, screen pixels. Required.
'   B           - bottom edge, screen pixels. Required.
'   ScaleFactor - GetScalingFactor's value. Required.
'
' Returns:
'   Rect
'
' Usage:
'   Set R = NewRect(.Left, .Top, .Right, .Bottom, GetScalingFactor)
'=======================================================
Private Function NewRect(ByVal l As Double, ByVal t As Double, ByVal r As Double, ByVal b As Double, _
        ByVal ScaleFactor As Double) As RECT
    Dim Result As New RECT
    With Result
        .Left = l / ScaleFactor
        .Top = t / ScaleFactor
        .Right = r / ScaleFactor
        .Bottom = b / ScaleFactor
        .Height = .Bottom - .Top
        .Width = .Right - .Left
        .HCenter = .Left + (0.5 * (.Right - .Left))
        .VCenter = .Top + (0.5 * (.Bottom - .Top))
    End With
    Set NewRect = Result
End Function

'=======================================================
' Function: TabKeytipUnder
' Purpose: GetRibbonTabKeytip's search, under a window element already found
'
' Parameters:
'   UIA      - the automation object. Required.
'   Root     - the window's element. Required.
'   TabNames - Like patterns, "|" between them. Required.
'
' Returns:
'   String - the first matching tab's AccessKey; "" when none matches
'
' Usage:
'   TabPath = TabKeytipUnder(UIA, Root, "My Tab|My Tab (Admin)")
'=======================================================
Private Function TabKeytipUnder(ByVal UIA As CUIAutomation, ByVal Root As IUIAutomationElement, _
        ByVal TabNames As String) As String
    Dim Tabs As IUIAutomationElementArray
    Dim i As Long
    Dim TabName As String
    Dim Pattern As Variant

    Set Tabs = Root.FindAll(TreeScope_Descendants, _
                            UIA.CreatePropertyCondition(UIA_ControlTypePropertyId, UIA_TabItemControlTypeId))
    For i = 0 To Tabs.Length - 1
        TabName = Tabs.GetElement(i).CurrentName
        For Each Pattern In Split(TabNames, "|")
            If Len(Pattern) > 0 And TabName Like CStr(Pattern) Then
                TabKeytipUnder = Tabs.GetElement(i).CurrentAccessKey
                Exit Function
            End If
        Next
    Next
End Function

'=======================================================
' Function: SpaceKeytip
' Purpose: A keytip as Word writes it in AccessKey: "QT" -> "Q T"
'
' Parameters:
'   Keytip - the keytip as written in customUI; spaces in it are ignored.
'            Required.
'
' Returns:
'   String - the characters separated by single spaces
'
' Usage:
'   Path = TabPath & ", " & SpaceKeytip("QT")   ' "Alt, Y 2, Q T"
'=======================================================
Private Function SpaceKeytip(ByVal Keytip As String) As String
    Dim i As Long
    Dim Spaced As String

    Keytip = Replace(Keytip, " ", "")
    For i = 1 To Len(Keytip)
        If i > 1 Then Spaced = Spaced & " "
        Spaced = Spaced & Mid$(Keytip, i, 1)
    Next
    SpaceKeytip = Spaced
End Function

'=======================================================
' Function: FindRibbonElementIAccessible
' Purpose: Find a ribbon element by its accessible name and, optionally, press it
'
' Description:
'   Takes the ribbon as an IAccessible (Application.CommandBars("Ribbon"))
'   and searches its MSAA tree depth-first through SearchAccChildren, down
'   to MaxDepth levels below the ribbon. Names compare trimmed and
'   case-insensitively; an element reporting STATE_SYSTEM_INVISIBLE is
'   not matched, so a hidden copy (on a tab that is not showing) does not
'   win over a visible one. The first match ends the search: with ClickIt
'   its default action runs (accDoDefaultAction - pressing it).
'   Never raises: elements that throw on accName or accChildCount are
'   skipped, and real failures (no ribbon, AccessibleChildren failing,
'   the default action failing, anything unexpected) are logged at
'   LOG_WARNING. A found element is logged at LOG_INFO.
'
' Parameters:
'   TargetName - the element's accessible name, e.g. a button's label.
'                Required; empty returns False.
'   ClickIt    - True to run the element's default action once found.
'                Optional, default True.
'   MaxDepth   - how many levels below the ribbon to search; the ribbon's
'                own children are level 1. Optional, default 12.
'
' Returns:
'   Boolean - True when the element was found and, with ClickIt, its
'             default action ran; False when it was not found within
'             MaxDepth, or was found but the action failed (logged)
'
' Usage:
'   If FindRibbonElementIAccessible("Bold", False) Then  ' find only
'       Debug.Print "Bold is on the ribbon"
'   End If
'   FindRibbonElementIAccessible "Home"                  ' find and press
'=======================================================
Public Function FindRibbonElementIAccessible(ByVal TargetName As String, _
        Optional ByVal ClickIt As Boolean = True, _
        Optional ByVal MaxDepth As Long = 12) As Boolean
    Const PROC_NAME As String = "FindRibbonElementIAccessible"
    Dim RibbonAcc As Office.IAccessible
    Dim Pressed As Boolean
    Dim ErrText As String

    TargetName = Trim$(TargetName)
    If Len(TargetName) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "No target name given."
        Exit Function
    End If

    On Error Resume Next
    Set RibbonAcc = Application.CommandBars("Ribbon")
    If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo ErrorHandler
    If RibbonAcc Is Nothing Then
        LogIt LOG_WARNING, PROC_NAME, "No ribbon to search. " & ErrText
        Exit Function
    End If

    If SearchAccChildren(RibbonAcc, TargetName, ClickIt, 1, MaxDepth, Pressed) Then
        FindRibbonElementIAccessible = Pressed
    End If
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_WARNING, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (searching for """ & TargetName & """)"
    FindRibbonElementIAccessible = False
End Function

'=======================================================
' Function: SearchAccChildren
' Purpose: Depth-first search of one MSAA container's children, by name
'
' Description:
'   Lists the container's children with AccessibleChildren. Each is a
'   Variant holding either an object - a full accessible element, tested
'   by its own name (CHILDID_SELF) and then searched in turn, one level
'   deeper - or a Long child id - a simple element of the container,
'   tested and pressed through the container. For a Long id the container
'   is also asked for accChild(id): when that returns an element (some
'   servers list a full element by id), it is tested by its own name and
'   searched as an object child is. Recursion stops below
'   MaxDepth. An element that throws on accChildCount is treated as
'   having no children; a failing AccessibleChildren is logged at
'   LOG_WARNING and that branch skipped. Never raises.
'
' Parameters:
'   Container  - the element whose children are searched. Required.
'   TargetName - the name sought, already trimmed. Required.
'   ClickIt    - True to run the match's default action. Required.
'   Depth      - the level of Container's children (1 = ribbon's). Required.
'   MaxDepth   - the deepest level searched. Required.
'   Pressed    - ByRef out: True when the match was found and, with
'                ClickIt, its default action ran.
'
' Returns:
'   Boolean - True when a match was found (the search is over, whether
'             or not the action succeeded); False to keep searching
'
' Usage:
'   If SearchAccChildren(RibbonAcc, "Bold", True, 1, 12, Pressed) Then ...
'=======================================================
Private Function SearchAccChildren(ByVal Container As Office.IAccessible, _
        ByVal TargetName As String, ByVal ClickIt As Boolean, _
        ByVal Depth As Long, ByVal MaxDepth As Long, _
        ByRef Pressed As Boolean) As Boolean
    Const PROC_NAME As String = "SearchAccChildren"
    Dim ChildCount As Long, Obtained As Long, i As Long, Hr As Long
    Dim Kids() As Variant
    Dim Kid As Office.IAccessible
    Dim ChildId As Long

    If Depth > MaxDepth Or Container Is Nothing Then Exit Function

    On Error Resume Next
    ChildCount = Container.accChildCount
    If Err.Number <> 0 Then ChildCount = 0      ' some elements throw here
    On Error GoTo ErrorHandler
    If ChildCount <= 0 Then Exit Function

    ReDim Kids(0 To ChildCount - 1)
    Hr = AccessibleChildren(Container, 0, ChildCount, Kids(0), Obtained)
    If Hr < 0 Then                              ' FAILED(hr); S_FALSE is 1
        LogIt LOG_WARNING, PROC_NAME, "AccessibleChildren failed (HRESULT &H" & _
            Hex$(Hr) & ") at depth " & Depth & "; branch skipped."
        Exit Function
    End If
    If Obtained > ChildCount Then Obtained = ChildCount

    For i = 0 To Obtained - 1
        If IsObject(Kids(i)) Then
            ' A full element: test its own name, then search below it
            Set Kid = Nothing
            On Error Resume Next
            Set Kid = Kids(i)                   ' QueryInterface; may fail
            On Error GoTo ErrorHandler
            If Not Kid Is Nothing Then
                If AccNameMatches(Kid, CHILDID_SELF, TargetName) Then
                    Pressed = AccPress(Kid, CHILDID_SELF, TargetName, ClickIt)
                    SearchAccChildren = True
                    Exit Function
                End If
                If SearchAccChildren(Kid, TargetName, ClickIt, Depth + 1, MaxDepth, Pressed) Then
                    SearchAccChildren = True
                    Exit Function
                End If
            End If
        ElseIf VarType(Kids(i)) = vbLong Then
            ' A simple element: it exists only through its container
            ChildId = Kids(i)
            If AccNameMatches(Container, ChildId, TargetName) Then
                Pressed = AccPress(Container, ChildId, TargetName, ClickIt)
                SearchAccChildren = True
                Exit Function
            End If
            ' The id may stand for a full element: accChild returns it then
            ' (Nothing, or an error, for a truly simple one)
            Set Kid = Nothing
            On Error Resume Next
            Set Kid = Container.accChild(ChildId)   ' QueryInterface; may fail
            On Error GoTo ErrorHandler
            If Not Kid Is Nothing Then
                If AccNameMatches(Kid, CHILDID_SELF, TargetName) Then
                    Pressed = AccPress(Kid, CHILDID_SELF, TargetName, ClickIt)
                    SearchAccChildren = True
                    Exit Function
                End If
                If SearchAccChildren(Kid, TargetName, ClickIt, Depth + 1, MaxDepth, Pressed) Then
                    SearchAccChildren = True
                    Exit Function
                End If
            End If
        End If
    Next i
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " at depth " & Depth & "; branch skipped."
    SearchAccChildren = False
End Function

'=======================================================
' Function: AccNameMatches
' Purpose: Whether an MSAA element has the name sought and is not hidden
'
' Description:
'   Compares Acc.accName(ChildId), trimmed, with TargetName, ignoring
'   case. A match whose accState has STATE_SYSTEM_INVISIBLE set does not
'   count. An element that throws on accName does not match (normal for
'   some ribbon elements, so not logged); one that throws on accState is
'   taken as visible.
'
' Parameters:
'   Acc        - the element, or the container of a simple element. Required.
'   ChildId    - CHILDID_SELF for Acc itself, else the simple child's id. Required.
'   TargetName - the name sought, already trimmed. Required.
'
' Returns:
'   Boolean - True when the names match and the element is not invisible
'
' Usage:
'   If AccNameMatches(Kid, CHILDID_SELF, "Bold") Then ...
'=======================================================
Private Function AccNameMatches(ByVal Acc As Office.IAccessible, ByVal ChildId As Long, _
        ByVal TargetName As String) As Boolean
    Dim AccNameText As String
    Dim AccStateValue As Variant

    On Error Resume Next
    AccNameText = Trim$(Acc.accName(ChildId) & vbNullString)
    If Err.Number <> 0 Then Exit Function
    If StrComp(AccNameText, TargetName, vbTextCompare) <> 0 Then Exit Function

    AccStateValue = Acc.accState(ChildId)
    If Err.Number = 0 Then
        If (CLng(AccStateValue) And STATE_SYSTEM_INVISIBLE) <> 0 Then Exit Function
    End If
    AccNameMatches = True
End Function

'=======================================================
' Function: AccPress
' Purpose: Log a found element and, when asked, run its default action
'
' Description:
'   Logs the find at LOG_INFO. With ClickIt, runs accDoDefaultAction on
'   the element; a failure is logged at LOG_WARNING and returns False.
'
' Parameters:
'   Acc        - the element, or the container of a simple element. Required.
'   ChildId    - CHILDID_SELF for Acc itself, else the simple child's id. Required.
'   TargetName - the name sought, for the log. Required.
'   ClickIt    - True to run the default action. Required.
'
' Returns:
'   Boolean - True when found and, with ClickIt, the action ran
'
' Usage:
'   Pressed = AccPress(Kid, CHILDID_SELF, "Bold", True)
'=======================================================
Private Function AccPress(ByVal Acc As Office.IAccessible, ByVal ChildId As Long, _
        ByVal TargetName As String, ByVal ClickIt As Boolean) As Boolean
    Const PROC_NAME As String = "AccPress"
    Dim ErrText As String

    LogIt LOG_INFO, PROC_NAME, "Found """ & TargetName & """."
    If Not ClickIt Then
        AccPress = True
        Exit Function
    End If

    On Error Resume Next
    Acc.accDoDefaultAction ChildId
    If Err.Number <> 0 Then ErrText = "Error " & Err.Number & ": " & Err.Description
    On Error GoTo 0
    If Len(ErrText) Then
        LogIt LOG_WARNING, PROC_NAME, "Found """ & TargetName & """ but its default action failed. " & ErrText
    Else
        AccPress = True
    End If
End Function

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it, as one reached
'   through Application.Run could (tested 26-10-13). A project without
'   Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional compilation in
'   the banner) and the entries go to the Immediate window (Debug.Print).
'   There is no error trap: WriteLog handles its own errors. Read Err
'   before calling, as the usual "Error " & Err.Number argument does.
'
'   Its entries are marked as a library's (SourceIsLibrary:=True): with
'   Tools_Log's source filter at lsProjectOnly, their INFO lines are
'   left out.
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
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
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
