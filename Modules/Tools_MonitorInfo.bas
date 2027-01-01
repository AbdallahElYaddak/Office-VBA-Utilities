Attribute VB_Name = "Tools_MonitorInfo"
Option Explicit

'=======================================================
' Module: Tools_MonitorInfo
' Library: VBA-Utilities
' Purpose: Monitor, DPI and window-to-monitor information from the Windows API
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.6
' Platforms: Windows (user32, gdi32 and kernel32 Declares; per-monitor DPI
'            through GetDpiForWindow from Windows 10 1607, the system
'            DPI before)
'
' Description:
'   Monitors: GetMonitorId counts the display monitors (EnumDisplayMonitors
'   with the MonitorEnumProc callback, which keeps their handles in
'   MonitorId). GetWindowMonitorId gives the monitor a window is on (the
'   foreground window by default) and GetWindowMonitorInfo returns that
'   monitor's details as a Collection; GetActiveMonitorId does the same
'   for a UserForm, found by its caption. Collection keys: "Monitor ID",
'   "Device Name", "Primary Display", "Monitor Left" / "Top" / "Right" /
'   "Bottom" and "Work area Left" / "Top" / "Right" / "Bottom" (pixels).
'   DPI: GetDpi reads the screen's horizontal (system) DPI, PixelToTwips
'   converts with it (96 when it cannot be read), GetWindowDpi gives a
'   window's own per-monitor DPI (the system DPI where Windows has no
'   GetDpiForWindow; never 0), and GetScalingFactor gives the active
'   window's scaling (1 at 100%, 1.5 at 150%; 1 when there is no active
'   window or anything fails). GetWindowMonitorInfo / GetActiveMonitorId
'   return Nothing when Windows cannot describe the monitor.
'   FunctionExist checks that a DLL exports a function. FAILED (Private)
'   logs an API failure, with its LastDllError, at LOG_ERROR.
'   The API Declares, RECT, MONITORINFOEX and the constants are Public.
'
' Usage:
'   Debug.Print GetScalingFactor                ' 1.5 at 150% scaling
'   Debug.Print GetWindowDpi                    ' 144 at 150% (active window)
'   Debug.Print PixelToTwips(100)               ' 100 pixels in twips
'   Debug.Print "Number of monitors in this system : " & GetMonitorId
'   Dim Info As Collection, Key As Variant
'   Set Info = GetWindowMonitorInfo             ' the foreground window's monitor
'   If Info Is Nothing Then Exit Sub            ' the monitor could not be read
'   For Each Key In Array("Monitor ID", "Device Name", "Primary Display", _
'           "Work area Left", "Work area Top", "Work area Right", "Work area Bottom")
'       Debug.Print Key & " : " & Info(Key)
'   Next Key
'   Set Info = GetActiveMonitorId(Me)           ' in a UserForm: the form's monitor
'
' Module Variables:
'   MonitorId() - monitor handles, as text, from index 1, found by the last
'                 GetMonitorId (filled by MonitorEnumProc)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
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
'   v1.6 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.5 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.4 - 26-10-20
'       * Public Consts typed: CCHDEVICENAME, TwipsPerInch, NULL_MONITOR,
'         PRIMARY_MONITOR, NEAREST_MONITOR As Long (were Integer, from the
'         literal); DpiPerPixelCm As Double.
'   v1.3 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v1.2 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v1.1 - 26-10-10
'       * VBA7 Declares typed as Windows declares them (DWORD flags Long;
'         BOOL returns Long, not Boolean); pre-VBA7 branch compiles.
'       * New Public GetWindowDpi(hwnd): the window's per-monitor DPI, or
'         the system DPI; 0 = active window; 96 when nothing is readable.
'       * GetScalingFactor no longer needs GetDpiForWindow; with no
'         window or on error it logs a warning and returns 1 (it raised,
'         or returned 0).
'       * GetMonInfo returns Nothing when GetMonitorInfo fails (was a
'         Collection of zeros). PixelToTwips uses 96 DPI when GetDpi fails
'         (returned a negative number).
'       * GetMonitorId returns Long (was Variant); value unchanged.
'       * Platforms: GetDpiForWindow no longer required.
'   v1.0 - 26-10-08
'       * Original code, now documented
'       * Tools_Log optional: WriteLog goes through a private LogIt.
'       * GetDpiForWindow Declare moved here (Private) from
'         Tools_RibbonLocate.
'       * FAILED and LOGPIXELSX made Private (clashed with WebView2's).
'       * VBA7 Declares carry handles as LongPtr; #Else compiles.
'       * Removed test procedures test, TestActiveMonitorId and
'         PrintMonitorInfo.
'       * New GetWindowMonitorId and GetWindowMonitorInfo for any window
'         (0 = foreground window); GetActiveMonitorId unchanged outside.
'       * RECT: comment that Left and Right must not be renamed.
'       * FAILED always logs at LOG_ERROR with Err.LastDllError; its
'         message box (broken) and errMsg parameter removed, with the
'         MessageBoxEx Declares and MB_* constants.
'       * FunctionExist logs missing DLL / function and stops instead of
'         calling GetProcAddress on a zero handle.
'   Full wording and older entries: ChangeLogs/Tools_MonitorInfo.txt (VBA-Utilities repo)
'=======================================================
#If VBA7 Then
Public Declare PtrSafe Function LoadLibraryEx Lib "kernel32.dll" Alias "LoadLibraryExA" (ByVal lpFileName As String, ByVal hFile As LongPtr, ByVal dwFlags As Long) As LongPtr
Public Declare PtrSafe Function GetProcAddress Lib "kernel32.dll" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Public Declare PtrSafe Function GetModuleHandle Lib "kernel32.dll" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As LongPtr
Public Declare PtrSafe Function FreeLibrary Lib "kernel32.dll" (ByVal hLibModule As LongPtr) As Long
Public Declare PtrSafe Function EnumDisplayMonitors Lib "user32.dll" (ByVal hdc As LongPtr, ByRef lprcClip As Any, ByVal lpfnEnum As LongPtr, ByVal dwData As LongPtr) As Long
Public Declare PtrSafe Function GetMonitorInfo Lib "user32.dll" Alias "GetMonitorInfoA" (ByVal hMonitor As LongPtr, ByRef lpmi As MONITORINFOEX) As Long
Public Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal DWORD As Long) As LongPtr
Public Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
'@EntryPoint
Public Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Public Declare PtrSafe Function GetDeviceCaps Lib "gdi32.dll" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Public Declare PtrSafe Function GetDC Lib "user32.dll" (ByVal hwnd As LongPtr) As LongPtr
Public Declare PtrSafe Function ReleaseDC Lib "user32.dll" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
' Per-monitor DPI of a window (Windows 10 1607 or later); GetWindowDpi,
' which checks it exists first
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
' The window the user is working in; GetWindowMonitorId's default
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
#Else
Public Declare Function LoadLibraryEx Lib "kernel32.dll" Alias "LoadLibraryExA" (ByVal lpFileName As String, ByVal hFile As Long, ByVal dwFlags As Long) As Long
Public Declare Function GetProcAddress Lib "kernel32.dll" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Public Declare Function GetModuleHandle Lib "kernel32.dll" Alias "GetModuleHandleA" (ByVal lpModuleName As String) As Long
Public Declare Function FreeLibrary Lib "kernel32.dll" (ByVal hLibModule As Long) As Long
Public Declare Function EnumDisplayMonitors Lib "user32.dll" (ByVal hdc As Long, ByRef lprcClip As Any, ByVal lpfnEnum As Long, ByVal dwData As Long) As Long
Public Declare Function GetMonitorInfo Lib "user32.dll" Alias "GetMonitorInfoA" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFOEX) As Long
Public Declare Function MonitorFromWindow Lib "user32" (ByVal HWND As Long, ByVal DWORD As Long) As Long
Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function GetDeviceCaps Lib "gdi32.dll" ( ByVal hdc As Long, ByVal nIndex As Long) As Long
Public Declare Function GetDC Lib "user32.dll" ( ByVal hwnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32.dll" ( ByVal hwnd As Long, ByVal hdc As Long) As Long
Private Declare Function GetDpiForWindow Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long
#End If
Public Const CCHDEVICENAME As Long = 32
Public Const TwipsPerInch As Long = 1440
Public Const DpiPerPixelCm As Double = 2.54
Private Const LOGPIXELSX As Long = 88
' DPI at 100% scaling; used whenever no real DPI can be read
Private Const DEFAULT_DPI As Long = 96

Public Const NULL_MONITOR As Long = &H0   '   0x00000000
Public Const PRIMARY_MONITOR As Long = &H1 '   0x00000001
Public Const NEAREST_MONITOR As Long = &H2 '   0x00000002

' RECT mirrors the Windows RECT struct. Left and Right are the struct's
' own member names and the established public interface: they must not
' be renamed. Both are VBA reserved words (the Left and Right
' functions) - never reuse them as a new identifier.
Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type MONITORINFOEX
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
    szDevice As String * CCHDEVICENAME
End Type

Private MonitorId() As String

Private Const MODULE_NAME As String = "Tools_MonitorInfo"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' Function: PixelToTwips
' Purpose: Convert a length in screen pixels to twips
'
' Description:
'   Uses the screen's horizontal DPI (GetDpi): twips = pixels / DPI * 1440.
'   When GetDpi fails (-1) it uses 96 DPI, so the result is never
'   negative.
'
' Parameters:
'   NPixels - the length in pixels. Required.
'
' Returns:
'   Long - the length in twips
'
' Usage:
'   Debug.Print PixelToTwips(100)   ' 1500 at 96 DPI
'=======================================================
'@EntryPoint
Function PixelToTwips(ByVal NPixels As Long) As Long
    '    Dim x As Single, PpCm As Single
    '    x = GetDpi
    '    PpCm = x / DpiPerPixelCm
    Dim ScreenDpi As Long

    ScreenDpi = GetDpi
    If ScreenDpi <= 0 Then ScreenDpi = DEFAULT_DPI  ' GetDpi failed (-1)
    PixelToTwips = NPixels / ScreenDpi * TwipsPerInch
    '  PixelToTwips = TwipsPerPixelX() * NPixels
End Function
'1 pixel/cm = 2.54 dpi.

'=======================================================
' Function: GetDpi
' Purpose: Read the screen's horizontal DPI
'
' Description:
'   Takes the screen DC (GetDC(0)), reads LOGPIXELSX with GetDeviceCaps
'   and releases the DC. This is the system DPI, not a monitor's own; see
'   GetScalingFactor for the per-monitor value.
'
' Returns:
'   Long - the DPI (96 at 100% scaling), or -1 when there is no screen DC
'
' Usage:
'   Debug.Print GetDpi
'=======================================================
Public Function GetDpi() As Long
#If VBA7 Then
    Dim HdcScreen As LongPtr
#Else
    Dim HdcScreen As Long
#End If
    Dim IDPI As Long
    IDPI = -1
    HdcScreen = GetDC(0)
    If (HdcScreen) Then
        IDPI = GetDeviceCaps(HdcScreen, LOGPIXELSX)
        ReleaseDC 0, HdcScreen
    End If
    GetDpi = IDPI
End Function

'=======================================================
' Function: GetWindowMonitorId
' Purpose: The handle of the monitor a window is on
'
' Description:
'   Asks MonitorFromWindow for the window's monitor, falling back to the
'   nearest one. Window 0 means the foreground window (GetForegroundWindow).
'
' Parameters:
'   hwnd - the window's handle. Optional, default 0: the foreground window.
'
' Returns:
'   LongPtr (Long before VBA7) - the monitor handle
'
' Usage:
'   Debug.Print GetWindowMonitorId                   ' foreground window
'   Debug.Print GetWindowMonitorId(Application.ActiveWindow.hWnd)
'=======================================================
#If VBA7 Then
Public Function GetWindowMonitorId(Optional ByVal hwnd As LongPtr = 0) As LongPtr
#Else
Public Function GetWindowMonitorId(Optional ByVal hwnd As Long = 0) As Long
#End If
    If hwnd = 0 Then hwnd = GetForegroundWindow
    GetWindowMonitorId = MonitorFromWindow(hwnd, NEAREST_MONITOR)
End Function

'=======================================================
' Function: GetWindowMonitorInfo
' Purpose: Details of the monitor a window is on
'
' Description:
'   GetWindowMonitorId's monitor, described by GetMonInfo. When Windows
'   cannot describe the monitor (GetMonitorInfo fails, logged) the result
'   is Nothing: check it before reading a key.
'
' Parameters:
'   hwnd - the window's handle. Optional, default 0: the foreground window.
'
' Returns:
'   Collection - the monitor's details, keys as in the banner; Nothing
'                when the monitor cannot be read
'
' Usage:
'   Set Info = GetWindowMonitorInfo
'   If Info Is Nothing Then Exit Sub
'   Debug.Print Info("Device Name"), Info("Work area Right")
'=======================================================
#If VBA7 Then
Public Function GetWindowMonitorInfo(Optional ByVal hwnd As LongPtr = 0) As Collection
#Else
Public Function GetWindowMonitorInfo(Optional ByVal hwnd As Long = 0) As Collection
#End If
    Set GetWindowMonitorInfo = GetMonInfo(CStr(GetWindowMonitorId(hwnd)))
End Function

'=======================================================
' Function: GetActiveMonitorId
' Purpose: Details of the monitor a UserForm is on
'
' Description:
'   Despite its name it returns the monitor's details, not its id. The
'   form's window is found by class (ThunderDFrame) and caption, so two
'   forms with one caption can be confused; GetWindowMonitorInfo then
'   describes its monitor. When no window matches, MonitorFromWindow is
'   asked about window 0, as before the split, and Windows answers with
'   its nearest-monitor default - not the foreground window's monitor.
'   Either way the result is Nothing when Windows cannot describe the
'   monitor (GetMonitorInfo fails, logged).
'
' Parameters:
'   Window - the UserForm (anything with a Caption). Required.
'
' Returns:
'   Collection - the monitor's details, keys as in the banner; Nothing
'                when the monitor cannot be read
'
' Usage:
'   Set Info = GetActiveMonitorId(Me)    ' in a UserForm
'   If Info Is Nothing Then Exit Sub
'=======================================================
'@EntryPoint
Public Function GetActiveMonitorId(Window As Object) As Collection
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If
    hwnd = FindWindow("ThunderDFrame", Window.Caption)
    If hwnd = 0 Then
        ' No such form window: as before, ask about window 0 rather than
        ' take GetWindowMonitorInfo's foreground-window default
        Set GetActiveMonitorId = GetMonInfo(CStr(MonitorFromWindow(0, NEAREST_MONITOR)))
    Else
        Set GetActiveMonitorId = GetWindowMonitorInfo(hwnd)
    End If
End Function

'=======================================================
' Function: GetMonitorId
' Purpose: Count the display monitors and record their handles
'
' Description:
'   Empties MonitorId, then, when user32 exports EnumDisplayMonitors,
'   enumerates the monitors; MonitorEnumProc appends each handle to
'   MonitorId from index 1.
'
' Returns:
'   Long - the number of monitors found; 0 when none
'
' Usage:
'   Debug.Print "Monitors: " & GetMonitorId
'=======================================================
Public Function GetMonitorId() As Long
    ReDim MonitorId(0)
    ' Of course dual screen systems are not available on All Win versions.
    If FunctionExist("user32.dll", "EnumDisplayMonitors") = True Then
        If EnumDisplayMonitors(&H0, ByVal &H0, AddressOf MonitorEnumProc, &H0) = 0 Then
            FAILED "EnumDisplayMonitors"
        End If
    End If
    GetMonitorId = UBound(MonitorId)
End Function

'=======================================================
' Function: GetMonInfo
' Purpose: Details of one monitor, by its handle
'
' Description:
'   Calls GetMonitorInfo and copies the device name, the primary flag
'   and the monitor and work-area rectangles into a Collection. A
'   failed call is passed to FAILED (logged) and returns Nothing - there
'   are no details to report.
'
' Parameters:
'   ForMonitorID - the monitor handle, as text. Required.
'
' Returns:
'   Collection - keys as in the banner; Nothing when GetMonitorInfo fails
'
' Usage:
'   Set Info = GetMonInfo(MonitorId(1))
'   If Info Is Nothing Then Exit Sub
'=======================================================
Private Function GetMonInfo(ForMonitorID As String) As Collection
    Dim Coll As Collection
    Dim MONITORINFOEX As MONITORINFOEX
    Dim InfoRead As Boolean
    MONITORINFOEX.cbSize = Len(MONITORINFOEX)
#If VBA7 Then
    InfoRead = (GetMonitorInfo(CLngPtr(ForMonitorID), MONITORINFOEX) <> 0)
#Else
    InfoRead = (GetMonitorInfo(CLng(ForMonitorID), MONITORINFOEX) <> 0)
#End If
    If Not InfoRead Then
        FAILED "GetMonitorInfo"     ' straight after the call: reads LastDllError
        Exit Function               ' Nothing
    End If

    Set Coll = New Collection
    With MONITORINFOEX
        Coll.Add ForMonitorID, "Monitor ID"
        Coll.Add .szDevice, "Device Name"
        If .dwFlags And PRIMARY_MONITOR Then Coll.Add True, "Primary Display" Else Coll.Add False, "Primary Display"
        With .rcMonitor
            Coll.Add .Left, "Monitor Left"
            Coll.Add .Top, "Monitor Top"
            Coll.Add .Right, "Monitor Right"
            Coll.Add .Bottom, "Monitor Bottom"
        End With
        With .rcWork
            Coll.Add .Left, "Work area Left"
            Coll.Add .Top, "Work area Top"
            Coll.Add .Right, "Work area Right"
            Coll.Add .Bottom, "Work area Bottom"
        End With
    End With
    Set GetMonInfo = Coll
End Function

'=======================================================
' Function: FunctionExist
' Purpose: Check that a DLL exports a function
'
' Description:
'   Uses the DLL if it is loaded already; otherwise loads it with
'   LoadLibraryEx, looks the function up and frees it again.
'   Logging: a DLL that is not loaded yet, and a function the DLL does
'   not have, are normal answers and logged as warnings; a DLL that
'   cannot be loaded is an error (through FAILED) and ends the check
'   with False - no lookup on a handle that does not exist.
'
' Parameters:
'   StrModule   - the DLL, e.g. "user32.dll". Required.
'   StrFunction - the exported function's name. Required.
'
' Returns:
'   Boolean - True when GetProcAddress finds the function
'
' Usage:
'   If FunctionExist("user32.dll", "GetDpiForWindow") Then ...
'=======================================================
Public Function FunctionExist(ByVal StrModule As String, ByVal StrFunction As String) As Boolean
    Const PROC_NAME As String = "FunctionExist"
#If VBA7 Then
    Dim hHandle As LongPtr
#Else
    Dim hHandle As Long
#End If
    Dim LoadedHere As Boolean

    hHandle = GetModuleHandle(StrModule)
    If hHandle = &H0 Then
        ' Not loaded yet - normal, so a warning, not an error
        LogIt LOG_WARNING, PROC_NAME, StrModule & " is not loaded yet - loading it to look for " & StrFunction
        hHandle = LoadLibraryEx(StrModule, &H0, &H0)
        If hHandle = &H0 Then
            FAILED "LoadLibrary " & StrModule      ' a real failure: logged as an error
            Exit Function
        End If
        LoadedHere = True
    End If

    If GetProcAddress(hHandle, StrFunction) = &H0 Then
        ' The answer is No - the caller asked exactly this, so a warning
        LogIt LOG_WARNING, PROC_NAME, StrModule & " has no function " & StrFunction
    Else
        FunctionExist = True
    End If

    If LoadedHere Then
        If FreeLibrary(hHandle) = 0 Then FAILED "FreeLibrary " & StrModule
    End If
End Function

'=======================================================
' Sub: FAILED
' Purpose: Log a failed API call
'
' Description:
'   Reads Err.LastDllError first - any later API call, LogIt's included,
'   can reset it - then logs "<name> failed (LastDllError <n>)" through
'   LogIt at LOG_ERROR. Call it straight after the failed API call.
'
' Parameters:
'   StrFunction - name of the API call that failed. Required.
'
' Usage:
'   If GetMonitorInfo(h, mi) = 0 Then FAILED "GetMonitorInfo"
'=======================================================
Private Sub FAILED(ByVal StrFunction As String)
    Dim DllError As Long
    DllError = Err.LastDllError     ' first, before anything can reset it
    LogIt LOG_ERROR, "FAILED", StrFunction & " failed (LastDllError " & DllError & ")"
End Sub

'=======================================================
' Function: MonitorEnumProc
' Purpose: EnumDisplayMonitors callback: record one monitor's handle
'
' Description:
'   Called by Windows once per monitor; appends the handle, as text, to
'   MonitorId. Public because AddressOf needs it in a standard module.
'
' Parameters:
'   hMonitor    - the monitor's handle (LongPtr; Long before VBA7).
'   HdcMonitor  - device context (0 when EnumDisplayMonitors had none).
'   LprcMonitor - the monitor's rectangle. Not used.
'   dwData      - the value passed to EnumDisplayMonitors. Not used.
'
' Returns:
'   Boolean - True, to continue the enumeration
'
' Usage:
'   EnumDisplayMonitors 0, ByVal 0, AddressOf MonitorEnumProc, 0
'=======================================================
#If VBA7 Then
Public Function MonitorEnumProc(ByVal hMonitor As LongPtr, ByVal HdcMonitor As LongPtr, ByRef LprcMonitor As RECT, ByVal dwData As LongPtr) As Boolean
#Else
Public Function MonitorEnumProc(ByVal hMonitor As Long, ByVal HdcMonitor As Long, ByRef LprcMonitor As RECT, ByVal dwData As Long) As Boolean
#End If
    Dim Ub As Integer
    Ub = 0
    On Error Resume Next
    Ub = UBound(MonitorId)
    On Error GoTo 0
    ReDim Preserve MonitorId(Ub + 1)
    MonitorId(UBound(MonitorId)) = CStr(hMonitor)
    MonitorEnumProc = 1
End Function

'=======================================================
' Function: GetWindowDpi
' Purpose: The DPI of the monitor a window is on
'
' Description:
'   Asks GetDpiForWindow for the window's DPI when user32 has that
'   function (Windows 10 1607 or later; checked with FunctionExist).
'   Where it is missing, or answers 0 (an invalid window), the system
'   DPI from GetDpi is used instead, and 96 when that cannot be read
'   either - the result is never 0. Window 0 means the host's active
'   window (Application.ActiveWindow.hwnd); with no active window it is
'   the system DPI. GetDpiForWindow reports the DPI the window is
'   scaled for, so a window that is not per-monitor DPI aware reads
'   96 or the system DPI wherever it sits. An error is logged as a
'   warning and answered with the system DPI (or 96).
'   Tools_BitMapPicture calls it by name through Application.Run.
'
' Parameters:
'   hwnd - the window's handle. Optional, default 0: the active window.
'
' Returns:
'   Long - the DPI (96 at 100% scaling, 144 at 150%); never 0
'
' Usage:
'   Debug.Print GetWindowDpi                        ' the active window
'   Debug.Print GetWindowDpi(FindWindow("ThunderDFrame", Me.Caption))
'=======================================================
#If VBA7 Then
Public Function GetWindowDpi(Optional ByVal hwnd As LongPtr = 0) As Long
#Else
Public Function GetWindowDpi(Optional ByVal hwnd As Long = 0) As Long
#End If
    Const PROC_NAME As String = "GetWindowDpi"
    Dim WindowDpi As Long

    On Error GoTo ErrorHandler

    If hwnd = 0 Then hwnd = ActiveWindowHandle
    If hwnd <> 0 Then
        If FunctionExist("user32.dll", "GetDpiForWindow") Then
            WindowDpi = GetDpiForWindow(hwnd)       ' 0 for an invalid window
        End If
    End If
    If WindowDpi <= 0 Then WindowDpi = GetDpi       ' system DPI; -1 on failure
    If WindowDpi <= 0 Then WindowDpi = DEFAULT_DPI
    GetWindowDpi = WindowDpi
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " - using the system DPI"
    On Error Resume Next
    WindowDpi = GetDpi
    If WindowDpi <= 0 Then WindowDpi = DEFAULT_DPI
    GetWindowDpi = WindowDpi
End Function

'=======================================================
' Function: ActiveWindowHandle
' Purpose: The window handle of the host application's active window
'
' Description:
'   Reads Application.ActiveWindow.hwnd. When the host has no active
'   window, or its window object has no hwnd, the error is swallowed and
'   the result is 0. Used by GetWindowDpi and GetScalingFactor.
'
' Returns:
'   LongPtr (Long before VBA7) - the handle, or 0 when there is none
'
' Usage:
'   hwnd = ActiveWindowHandle
'   If hwnd = 0 Then Exit Function
'=======================================================
#If VBA7 Then
Private Function ActiveWindowHandle() As LongPtr
#Else
Private Function ActiveWindowHandle() As Long
#End If
    On Error Resume Next        ' no active window: the result stays 0
    ActiveWindowHandle = Application.ActiveWindow.hwnd
End Function

'=======================================================
' Function: GetScalingFactor
' Purpose: The display scaling of the host application's active window
'
' Description:
'   GetWindowDpi of Application.ActiveWindow, divided by 96: the
'   per-monitor DPI where Windows has GetDpiForWindow (Windows 10 1607 or
'   later), else the system DPI. When there is no active window, or
'   anything fails, it logs a warning and returns 1 (no scaling) - never
'   0, so callers can divide by it.
'
' Returns:
'   Double - 1 at 100%, 1.25 at 125%, 1.5 at 150%; 1 with no window or
'            on an error
'
' Usage:
'   Debug.Print GetScalingFactor
'=======================================================
Public Function GetScalingFactor() As Double
    Const PROC_NAME As String = "GetScalingFactor"
#If VBA7 Then
    Dim hwnd As LongPtr
#Else
    Dim hwnd As Long
#End If

    GetScalingFactor = 1        ' no scaling, unless a DPI is read below
    On Error GoTo ErrorHandler

    hwnd = ActiveWindowHandle   'FindWindow("OpusApp", vbNullString)
    If hwnd = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "No active window handle - no scaling (1) assumed."
        Exit Function
    End If
    GetScalingFactor = GetWindowDpi(hwnd) / DEFAULT_DPI     ' GetWindowDpi is never 0
    Exit Function

ErrorHandler:
    ' The message reads Err before LogIt runs: LogIt's On Error clears it
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " - no scaling (1) assumed."
    GetScalingFactor = 1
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
