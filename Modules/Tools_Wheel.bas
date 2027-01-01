Attribute VB_Name = "Tools_Wheel"
Option Explicit

'=======================================================
' Module: Tools_Wheel
' Library: VBA-Utilities
' Purpose: Mouse-wheel scrolling for UserForms, ListBoxes and ComboBoxes
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.3
' Platforms: Windows (Win32 low-level mouse hook)
'
' Description:
'   MSForms controls receive no wheel messages of their own, so this
'   module installs a low-level mouse hook (WH_MOUSE_LL) and drives the
'   scroll position by hand for whichever target was bound:
'     - a ListBox: its TopIndex moves
'     - a ComboBox: its ListIndex moves
'     - a UserForm: its ScrollTop moves, 20 points per notch
'   A form is recognised by its TypeName starting with "frm"; anything
'   else is treated as a list control.
'
'   The hook is system wide and must never outlive the form that owns
'   it, so three independent guards release it:
'     1. The cursor leaving the form rectangle, tested in the callback
'     2. The form losing foreground focus - Alt+Tab, Win+D, a click
'        into another application - tested in the callback and by a
'        SetTimer watchdog, since Alt+Tab raises no mouse event at all
'     3. The form's own Deactivate / QueryClose / Terminate handlers,
'        which the owner form must supply (each calls UnhookMouseWheel)
'
'   Modifier keys held while scrolling:
'     Ctrl  - jump to the start / end of the list
'     Shift - scroll one page
'     none  - scroll three rows (lists) or 20 points (forms)
'
'   Uses the Windows API only (user32: SetWindowsHookEx, CallNextHookEx,
'   SetTimer, GetForegroundWindow and others; kernel32: RtlMoveMemory,
'   GetCurrentThreadId). No project references are required.
'
' Usage:
'   ' Bind on MouseMove, passing the owner form as second argument:
'   Private Sub ListBox1_MouseMove(ByVal Button As Integer, _
'       ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
'       HookMouseWheel Me.ListBox1, Me
'   End Sub
'
'   ' Scroll the form itself instead of one of its controls:
'   HookMouseWheel Me
'
'   ' Release explicitly - safe to call when nothing is hooked:
'   Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
'       UnhookMouseWheel
'   End Sub
'
' Module Variables:
'   hHook       - Handle of the installed mouse hook, 0 when idle
'   m_FormHwnd  - Window handle of the owner form, resolved at hook time
'   m_TimerId   - Handle of the focus watchdog timer, 0 when idle
'   m_Control   - Bound ListBox / ComboBox, Nothing when scrolling a form
'   m_Form      - Owner form: supplies the window handle and bounds test
'
' Dependencies:
'   - Host: Any
'
' Change Log:
'   v2.3 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v2.1 - 26-09-24
'       * Docs only: banner Library/Host lines and procedure blocks. No
'         code changed.
'   v2.0 - 26-09-13
'       * Focus watchdog: a SetTimer callback releases the hook once the
'         form loses the foreground (Alt+Tab); same test as guard 0 of
'         LowLevelMouseProc.
'       * Form window handle cached at hook time, not FindWindow per event.
'       * HookMouseWheel takes an optional OwnerForm and re-binds cleanly
'         to a different target.
'       * UnhookMouseWheel clears m_Form and m_FormHwnd (a stale form used
'         to drive the bounds test).
'       * Application.Max / Min replaced by MaxLng, MinLng and ClampLng.
'       * Empty-list guard: ListCount = 0 used to set index -1.
'       * Module documentation and procedure headers added.
'   v1.0 - Original version
'       * Documented in the repo on 26-09-24: module banner and a
'         comment block on every procedure. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_Wheel.txt (VBA-Utilities repo)
'=======================================================

' --- API Low-Level Mouse Hook Declarations ---
#If VBA7 Then
    Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As LongPtr) As Long
    Private Declare PtrSafe Function CallNextHookEx Lib "user32" (ByVal hHook As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As LongPtr)
    Private Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
    Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Private Declare PtrSafe Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    ' --- Focus watchdog ---
    Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Private Declare PtrSafe Function GetAncestor Lib "user32" (ByVal hwnd As LongPtr, ByVal gaFlags As Long) As LongPtr
    Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, lpdwProcessId As Long) As Long
    Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare PtrSafe Function SetTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    Private Declare PtrSafe Function KillTimer Lib "user32" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
    Private hHook As LongPtr
    Private m_FormHwnd As LongPtr
    Private m_TimerId As LongPtr
#Else
    Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, ByVal dwThreadId As Long) As Long
    Private Declare Function UnhookWindowsHookEx Lib "user32" (ByVal hHook As Long) As Long
    Private Declare Function CallNextHookEx Lib "user32" (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)
    Private Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
    Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Private Declare Function GetKeyState Lib "user32" (ByVal nVirtKey As Long) As Integer
    ' --- Focus watchdog ---
    Private Declare Function GetForegroundWindow Lib "user32" () As Long
    Private Declare Function GetAncestor Lib "user32" (ByVal hwnd As Long, ByVal gaFlags As Long) As Long
    Private Declare Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As Long, lpdwProcessId As Long) As Long
    Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare Function SetTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
    Private Declare Function KillTimer Lib "user32" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long
    Private hHook As Long
    Private m_FormHwnd As Long
    Private m_TimerId As Long
#End If

Private Const WH_MOUSE_LL As Long = 14
Private Const WM_MOUSEWHEEL As Long = &H20A
Private Const VK_SHIFT As Long = &H10
Private Const VK_CONTROL As Long = &H11
Private Const GA_ROOTOWNER As Long = 3
Private Const WATCHDOG_INTERVAL_MS As Long = 200

' --- Crash-Proof Low-Level Structure ---
Private Type POINTAPI
    x As Long
    y As Long
End Type
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type


#If VBA7 Then
    Private Type MSLLHOOKSTRUCT
        pt As POINTAPI
        mouseData As Long
        flags As Long
        time As Long
        dwExtraInfo As LongPtr
    End Type
#Else
    Private Type MSLLHOOKSTRUCT
        pt As POINTAPI
        mouseData As Long
        flags As Long
        time As Long
        dwExtraInfo As Long
    End Type
#End If

Private m_Control As Object
Private m_Form As Object

' --- Public Interface ---
'=======================================================
' Sub: HookMouseWheel
' Purpose: Start routing mouse-wheel notches to a form or list control
'
' Description:
'   Binds the wheel to a control, or to a form, installs the hook and
'   starts the focus watchdog. Cheap to call from MouseMove: a repeat
'   call for the target already bound does nothing, and a call for a
'   different target unhooks and re-binds cleanly. Nothing does nothing.
'
' Parameters:
'   Ctrl      - ListBox / ComboBox to scroll, or the UserForm itself
'               (TypeName starting "frm"). Required.
'   OwnerForm - the form that owns Ctrl. Optional, but pass it: it
'               supplies the window handle behind the bounds and focus
'               guards. Ignored when Ctrl is itself a form.
'               Default: Nothing.
'
' Usage:
'   HookMouseWheel Me.ListBox1, Me   ' from ListBox1_MouseMove
'   HookMouseWheel Me                ' from UserForm_MouseMove
'=======================================================
Public Sub HookMouseWheel(Ctrl As Object, Optional OwnerForm As Object)
    Dim IsForm As Boolean
    On Error Resume Next
    If Ctrl Is Nothing Then Exit Sub
    IsForm = (TypeName(Ctrl) Like "frm*")

    ' MouseMove fires dozens of times a second: if we are already bound to
    ' this same target there is nothing to do.
    If hHook <> 0 Then
        If IsForm Then
            If Ctrl Is m_Form Then Exit Sub
        Else
            If Ctrl Is m_Control Then Exit Sub
        End If
        UnhookMouseWheel                    ' different target: rebind cleanly
    End If

    Set m_Control = Nothing
    Set m_Form = Nothing
    If IsForm Then
        Set m_Form = Ctrl
    Else
        Set m_Control = Ctrl
        ' The owner form is only used for the window handle and the bounds
        ' test: m_Control still decides what actually gets scrolled.
        If Not OwnerForm Is Nothing Then Set m_Form = OwnerForm
    End If

    m_FormHwnd = FormHandle(m_Form)
    hHook = SetWindowsHookEx(WH_MOUSE_LL, AddressOf LowLevelMouseProc, 0, 0)
    If hHook <> 0 Then StartWatchdog
End Sub

'=======================================================
' Sub: UnhookMouseWheel
' Purpose: Remove the mouse hook and release every bound reference
'
' Description:
'   Stops the watchdog, removes the hook and clears m_Control, m_Form
'   and m_FormHwnd. Safe at any time, including from inside the hook
'   callback itself and when nothing is hooked, so form teardown can
'   call it unconditionally.
'
' Usage:
'   UnhookMouseWheel                 ' from UserForm_QueryClose
'=======================================================
Public Sub UnhookMouseWheel()
    On Error Resume Next
    StopWatchdog
    If hHook <> 0 Then
        UnhookWindowsHookEx hHook
        hHook = 0
    End If
    Set m_Control = Nothing
    Set m_Form = Nothing
    m_FormHwnd = 0
End Sub

' --- Focus Watchdog -------------------------------------------------------
' Alt+Tab raises no MSForms event, and the hook callback only runs on mouse
' input, so a timer is the only way to notice we lost focus while the mouse
' sits still. Application.OnTime cannot do this: it is blocked for as long
' as a modal UserForm is on screen.

'=======================================================
' Sub: StartWatchdog
' Purpose: Start the focus watchdog timer if it is not already running
'
' Description:
'   A thread timer (SetTimer with no window) that calls
'   WheelWatchdogProc every WATCHDOG_INTERVAL_MS (200 ms). Timer id 0
'   asks Windows to allocate an id, returned by SetTimer and kept in
'   m_TimerId.
'
' Usage:
'   If hHook <> 0 Then StartWatchdog ' in HookMouseWheel
'=======================================================
Private Sub StartWatchdog()
    If m_TimerId = 0 Then
        m_TimerId = SetTimer(0, 0, WATCHDOG_INTERVAL_MS, AddressOf WheelWatchdogProc)
    End If
End Sub

'=======================================================
' Sub: StopWatchdog
' Purpose: Stop the focus watchdog timer
'
' Description:
'   Must run before the VBA project resets, or Windows is left calling
'   into a dead AddressOf target. Safe when no timer is running.
'
' Usage:
'   StopWatchdog                     ' in UnhookMouseWheel
'=======================================================
Private Sub StopWatchdog()
    If m_TimerId <> 0 Then
        KillTimer 0, m_TimerId
        m_TimerId = 0
    End If
End Sub

'=======================================================
' Sub: WheelWatchdogProc
' Purpose: Timer callback that releases the hook once the form loses focus
'
' Description:
'   Public only because AddressOf needs it; never call it directly.
'   Dispatched by the form's own message pump, so it keeps ticking
'   while a modal form is on screen - which Application.OnTime does
'   not. Stops itself when no hook is installed, and calls
'   UnhookMouseWheel when TargetIsActive is False. Errors are
'   swallowed: an unhandled error in a callback kills the host.
'
' Parameters:
'   hwnd    - supplied by Windows (0 for a thread timer); not used
'   UMsg    - supplied by Windows (WM_TIMER); not used
'   IdEvent - supplied by Windows, the timer id; not used
'   DwTime  - supplied by Windows, tick count; not used
'
' Usage:
'   m_TimerId = SetTimer(0, 0, WATCHDOG_INTERVAL_MS, AddressOf WheelWatchdogProc)
'=======================================================
#If VBA7 Then
Public Sub WheelWatchdogProc(ByVal hwnd As LongPtr, ByVal UMsg As Long, ByVal IdEvent As LongPtr, ByVal DwTime As Long)
#Else
Public Sub WheelWatchdogProc(ByVal hwnd As Long, ByVal UMsg As Long, ByVal IdEvent As Long, ByVal DwTime As Long)
#End If
    On Error Resume Next                    ' an unhandled error in a callback kills the host
    If hHook = 0 Then
        StopWatchdog
        Exit Sub
    End If
    If Not TargetIsActive() Then UnhookMouseWheel
End Sub

'=======================================================
' Function: FormHandle
' Purpose: Return the window handle of a UserForm, or 0 when it cannot be trusted
'
' Description:
'   Resolves the form window once, at hook time, instead of on every
'   mouse event. Looks the caption up as a ThunderDFrame, then a
'   ThunderXFrame window. Captions are not unique across running
'   applications, so a window belonging to another thread gives 0.
'
' Parameters:
'   Frm - the form to look up. Nothing returns 0. Required.
'
' Returns:
'   LongPtr (Long on VBA6) - the form's window handle, or 0
'
' Usage:
'   m_FormHwnd = FormHandle(m_Form)
'=======================================================
#If VBA7 Then
Private Function FormHandle(Frm As Object) As LongPtr
    Dim h As LongPtr
#Else
Private Function FormHandle(Frm As Object) As Long
    Dim h As Long
#End If
    Dim PID As Long
    On Error Resume Next
    If Frm Is Nothing Then Exit Function

    h = FindWindow("ThunderDFrame", Frm.Caption)
    If h = 0 Then h = FindWindow("ThunderXFrame", Frm.Caption)

    ' Captions are not unique across running applications: only trust a
    ' window that actually belongs to this thread.
    If h <> 0 Then
        If GetWindowThreadProcessId(h, PID) <> GetCurrentThreadId() Then h = 0
    End If
    FormHandle = h
End Function

'=======================================================
' Function: TargetIsActive
' Purpose: Tell whether the bound form (or a popup it owns) is in front
'
' Description:
'   This is the only reliable signal for Alt+Tab: MSForms raises no
'   event of its own when the whole application goes to the background.
'   With a resolved m_FormHwnd, compares it with the foreground window
'   and that window's root owner (combo drop-downs, message boxes).
'   Without one, falls back to "the foreground window belongs to this
'   VBA thread". A locked screen (no foreground window) counts as
'   inactive.
'
' Returns:
'   Boolean - True while the bound form or a popup it owns is the
'             foreground window
'
' Usage:
'   If Not TargetIsActive() Then UnhookMouseWheel
'=======================================================
Private Function TargetIsActive() As Boolean
    #If VBA7 Then
        Dim Fg As LongPtr
    #Else
        Dim Fg As Long
    #End If
    Dim PID As Long
    On Error Resume Next

    Fg = GetForegroundWindow()
    If Fg = 0 Then Exit Function             ' locked screen / nothing in front

    If m_FormHwnd <> 0 Then
        If Fg = m_FormHwnd Then TargetIsActive = True: Exit Function
        If GetAncestor(Fg, GA_ROOTOWNER) = m_FormHwnd Then TargetIsActive = True
        Exit Function
    End If

    ' Fallback: the form window was never resolved, so settle for
    ' "the foreground window belongs to this VBA thread".
    TargetIsActive = (GetWindowThreadProcessId(Fg, PID) = GetCurrentThreadId())
End Function

' --- Arithmetic helpers ---------------------------------------------------
' Deliberately plain VBA: calling Application.Max / Application.Min from
' inside a low-level hook callback can fail outright while the host is busy,
' and On Error Resume Next would then silently leave the index wrong.

'=======================================================
' Function: MaxLng
' Purpose: Return the larger of two values
'
' Description:
'   Plain VBA stand-in for Application.Max, safe inside the hook callback.
'
' Parameters:
'   a - first value. ByVal so that properties such as ListRows can be
'       passed straight in. Required.
'   b - second value. Required.
'
' Returns:
'   Long - the larger of a and b
'
' Usage:
'   LinesToScroll = MaxLng(1, m_Control.ListRows)
'=======================================================
Private Function MaxLng(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxLng = a Else MaxLng = b
End Function

'=======================================================
' Function: MinLng
' Purpose: Return the smaller of two values
'
' Description:
'   Plain VBA stand-in for Application.Min, safe inside the hook callback.
'
' Parameters:
'   a - first value. Required.
'   b - second value. Required.
'
' Returns:
'   Long - the smaller of a and b
'
' Usage:
'   ClampLng = MinLng(UpperBound, MaxLng(LowerBound, Value))
'=======================================================
Private Function MinLng(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLng = a Else MinLng = b
End Function

'=======================================================
' Function: ClampLng
' Purpose: Hold a value inside an inclusive range
'
' Parameters:
'   Value      - the value to constrain. Required.
'   LowerBound - lowest result allowed, returned when Value is below
'                it. Required.
'   UpperBound - highest result allowed, returned when Value is above
'                it. Required.
'
' Returns:
'   Long - Value, limited to LowerBound..UpperBound
'
' Usage:
'   CurrentIndex = ClampLng(CurrentIndex, 0, MaxCount - 1)
'=======================================================
Private Function ClampLng(ByVal Value As Long, ByVal LowerBound As Long, ByVal UpperBound As Long) As Long
    ClampLng = MinLng(UpperBound, MaxLng(LowerBound, Value))
End Function

' --- Safe Callback Logic Engine ---
'=======================================================
' Function: LowLevelMouseProc
' Purpose: The hook callback Windows calls for every mouse event
'
' Description:
'   Public only because AddressOf needs it; never call it directly.
'   Runs for every mouse event raised anywhere on the desktop, so it
'   stays short and swallows its own errors - an unhandled error in a
'   callback takes the host down. Unhooks when the form is no longer
'   in front (guard 0) or the cursor leaves the form (guard 2), turns
'   WM_MOUSEWHEEL into scrolling of the bound target, and never blocks
'   the event: every path chains on through CallNextHookEx.
'
' Parameters:
'   nCode  - hook code from Windows; below zero means pass the event
'            on without inspecting it
'   wParam - the mouse message id; WM_MOUSEWHEEL is the only one acted on
'   lParam - pointer to the MSLLHOOKSTRUCT holding position and wheel delta
'
' Returns:
'   LongPtr (Long on VBA6) - CallNextHookEx's result, handed back to Windows
'
' Usage:
'   hHook = SetWindowsHookEx(WH_MOUSE_LL, AddressOf LowLevelMouseProc, 0, 0)
'=======================================================
#If VBA7 Then
Public Function LowLevelMouseProc(ByVal nCode As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
#Else
Public Function LowLevelMouseProc(ByVal nCode As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
#End If
    On Error Resume Next

    If nCode >= 0 Then
        ' 0. FOCUS GUARD: Alt+Tab, Win+D, or a click into another application.
        '    Let go of the wheel the moment we are no longer in front.
        If Not TargetIsActive() Then
            UnhookMouseWheel
            LowLevelMouseProc = CallNextHookEx(0, nCode, wParam, lParam)
            Exit Function
        End If

        If Not m_Form Is Nothing And m_FormHwnd <> 0 Then
            Dim FRect As RECT
            Dim CurrentMouse As POINTAPI

            ' 1. Window area of the active form (handle cached at hook time)
            GetWindowRect m_FormHwnd, FRect
            GetCursorPos CurrentMouse

            ' 2. CRUCIAL SAFEGUARD: Check if the mouse has exited the form bounds completely
            If CurrentMouse.x < FRect.Left Or CurrentMouse.x > FRect.Right Or _
               CurrentMouse.y < FRect.Top Or CurrentMouse.y > FRect.Bottom Then
                UnhookMouseWheel ' Auto-unhook instantly on exit
                LowLevelMouseProc = CallNextHookEx(0, nCode, wParam, lParam)
                Exit Function
            End If
        End If

        ' 3. Process scrolling if the wheel is spinning inside the form
        If wParam = WM_MOUSEWHEEL Then
            Dim HookStruct As MSLLHOOKSTRUCT
            CopyMemory HookStruct, ByVal lParam, LenB(HookStruct)

            Dim ScrollDelta As Integer
            CopyMemory ScrollDelta, ByVal VarPtr(HookStruct.mouseData) + 2, 2

            If Not m_Control Is Nothing Then
                Dim IsListBox As Boolean
                Dim CurrentIndex As Long
                Dim MaxCount As Long
                Dim LinesToScroll As Long

                ' 1. Identify control class property types dynamically
                MaxCount = m_Control.ListCount
                If MaxCount = 0 Then
                    ' Nothing to scroll: an empty list would clamp the index to -1
                    LowLevelMouseProc = CallNextHookEx(hHook, nCode, wParam, lParam)
                    Exit Function
                End If

                IsListBox = (TypeName(m_Control) = "ListBox")
                If IsListBox Then
                    CurrentIndex = m_Control.TopIndex
                Else
                    ' ComboBox uses ListIndex instead of TopIndex
                    CurrentIndex = m_Control.ListIndex
                End If

                ' 2. Calculate line step size based on user modifier keys
                If GetKeyState(VK_CONTROL) < 0 Then
                    ' Ctrl Key down: Set step size to the maximum bounds to instantly jump
                    LinesToScroll = MaxCount
                ElseIf GetKeyState(VK_SHIFT) < 0 Then
                    ' Shift Key down: Calculate page window size
                    If IsListBox Then
                        LinesToScroll = MaxLng(1, CLng(m_Control.Height) \ 10)
                    Else
                        ' ComboBox dropdown typical display list size defaults to 8 rows
                        LinesToScroll = MaxLng(1, m_Control.ListRows)
                        If LinesToScroll = 0 Then LinesToScroll = 8
                    End If
                Else
                    ' Default behavior: 3 rows per wheel click
                    LinesToScroll = 3
                End If

                ' 3. Apply the scroll index change, then clamp it to the list
                If ScrollDelta > 0 Then
                    ' Scroll Up / Move Index Backward
                    CurrentIndex = CurrentIndex - LinesToScroll
                ElseIf ScrollDelta < 0 Then
                    ' Scroll Down / Move Index Forward
                    CurrentIndex = CurrentIndex + LinesToScroll
                End If
                CurrentIndex = ClampLng(CurrentIndex, 0, MaxCount - 1)

                ' 4. Commit changes back to the active UI component
                If IsListBox Then
                    m_Control.TopIndex = CurrentIndex
                Else
                    m_Control.ListIndex = CurrentIndex
                End If
            Else
                Dim NewScrollTop As Double
                Dim ScrollStep As Double

                ' Set scroll speed adjustment (15-20 points matches standard desktop behavior)
                ' Check modifiers via GetKeyState
                If GetKeyState(VK_CONTROL) < 0 Then
                    ' Ctrl Key: Instant jump to absolute bounds
                    ScrollStep = m_Form.ScrollHeight
                ElseIf GetKeyState(VK_SHIFT) < 0 Then
                    ' Shift Key: Scroll by a full page window view height
                    ScrollStep = m_Form.InsideHeight
                Else
                    ' Standard scroll speed
                    ScrollStep = 20
                End If
                If ScrollDelta > 0 Then
                    ' Scroll Up: Decrease ScrollTop value safely
                    NewScrollTop = m_Form.ScrollTop - ScrollStep
                    If NewScrollTop < 0 Then NewScrollTop = 0
                    m_Form.ScrollTop = NewScrollTop
                ElseIf ScrollDelta < 0 Then
                    ' Scroll Down: Increase ScrollTop value without exceeding maximum height
                    NewScrollTop = m_Form.ScrollTop + ScrollStep
                    If NewScrollTop > m_Form.ScrollHeight - m_Form.InsideHeight Then
                        NewScrollTop = m_Form.ScrollHeight - m_Form.InsideHeight
                    End If
                    m_Form.ScrollTop = NewScrollTop
                End If
            End If
        End If
    End If

    LowLevelMouseProc = CallNextHookEx(hHook, nCode, wParam, lParam)
End Function
