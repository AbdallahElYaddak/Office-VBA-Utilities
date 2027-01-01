VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UserFormStyler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'=======================================================
' Module: UserFormStyler
' Library: VBA-Utilities
' Purpose: Window-level styling for a UserForm through the Windows API
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.21
' Platforms: Windows (Win32 window styling: user32, gdi32, dwmapi)
'
' Description:
'   Attach a UserForm, then change what MSForms cannot: remove the title
'   bar or the close button, make the form resizable, round its corners,
'   color the title bar (Windows 11) or switch it to dark mode
'   (Windows 10), and center it on the application window.
'   FormatUserForm adds a branded header (app name, project name and a
'   colored line) and shifts the form's controls down to make room -
'   when there is something to show in it; otherwise the form keeps its
'   layout, with no empty band at the top.
'   With WEBBROWSER = 1 (see Conditional compilation) the header also shows
'   the project's logo (LogoIcon) and, when FormatUserForm is given a help
'   topic, a help icon (HelpIcon) whose click opens it: SVG files from
'   IconFolder, shown through CtrlEvent.LoadSVG; the click comes back as
'   Evs' OpenLink event, and Tools_GoToLink's GoToLocation opens the
'   link. FormBackColor paints the
'   form, and ProjectName, ProjectColor and AppName fill the header when
'   FormatUserForm is not given them. A project can set all of these once,
'   for every form, in a ConfigureFormStyler of its own (see Project hook).
'
'   The window handle is found with FindWindow on a temporary caption.
'   Calls go to user32 (GetWindowLong, SetWindowLong, FindWindow,
'   DrawMenuBar, GetWindowRect, SetWindowRgn, SetLayeredWindowAttributes,
'   SetWindowPos, MonitorFromWindow, GetMonitorInfo),
'   gdi32 (CreateRoundRectRgn) and dwmapi (DwmSetWindowAttribute). The
'   Windows build is read late-bound through WMI (winmgmts). Every public
'   procedure takes an optional Frm, which attaches it on first use;
'   FormatUserForm also attaches a Frm other than the attached one.
'
' Usage:
'   Private FormStyler As New UserFormStyler     ' in the form
'   FormStyler.CenterUserForm Me                 ' attach and center
'   FormStyler.HideTitleBar                      ' already attached
'   FormStyler.ApplyTitleColors , 0, 70, 127     ' title bar color (Win 11)
'   FormStyler.LogoIcon = "Acme"                 ' Acme.svg, before FormatUserForm
'   FormStyler.FormatUserForm Me, HelpURL:="41"  ' help icon -> help topic 41
'   FormStyler.FormatUserForm Me, StandardSize:=True   ' text in BodyFontSize
'
' Module Variables:
'   mFrm       - attached form as MSForms.UserForm (WithEvents)
'   mObjFrm    - the same form late-bound, for Caption/Left/Top/StartUpPosition
'   LngHWnd    - window handle of the attached form
'   LngStyle   - window style bits, read on Attach and updated by each call
'   AppNameTop - top of the lbAppName header label
'   IconHeight - height of the header icon (left edge of the labels)
'   mImgIcons  - header icon controls, keyed by image name
'   Evs        - CtrlEvents collection for the header icons (WithEvents:
'                its OpenLink opens the help icon's link)
'   LineTop    - top of the colored lbLine under the header
'   mSetUpFrm  - the form FormatUserForm last set up; a repeat call for
'                it skips the setup
'   mHasHeader - mSetUpFrm has the header band and its labels (AddHeader)
'   mRoundMsgShown - ApplyRoundCorners has printed its "no window handle"
'                message for the attached form; Attach clears it
'   mAppName   - the header's first line, set by FormatUserForm's AppName
'                or the AppName property; "" shows DEFAULT_APP_NAME
'                ("Custom Tools")
'   mIconFolder, mLogoIcon, mHelpIcon, mHelpBaseURL - the icon and help
'                settings (properties IconFolder, LogoIcon, HelpIcon,
'                HelpBaseURL)
'   mFormBackColor, mHasBackColor - FormBackColor, and whether it was set
'   mProjectName, mHasProjectName, mProjectColor, mHasProjectColor -
'                ProjectName and ProjectColor (FormatUserForm's defaults
'                for PName and PClr), and whether each was set
'   mLineColor, mHasLineColor - LineColor, and whether it was set
'   mNameAlign - ProjectNameAlign; 0 (not set) counts as left
'
' Dependencies:
'   - CtrlEvents: UserForm, Add (FormatUserForm creates the collection;
'     LoadIcon hooks each icon in it); event OpenLink (version 3.0 or
'     later; only with WEBBROWSER = 1)
'   - CtrlEvent: LoadSVG, SetDoc (version 5.0 or later; only with
'     WEBBROWSER = 1)
'   - Tools_GoToLink: GoToLocation (Evs_OpenLink; only with
'     WEBBROWSER = 1)
'   - Tools_Colors: FullColor (TransparentColor)
'   - Tools_MonitorInfo: GetScalingFactor (only with WEBBROWSER = 1)
'   - Tools_FileSystem: FileExists (only with WEBBROWSER = 1)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Optional: Tools_BitMapPicture (SetPageBackColor, called through
'     Application.Run by UserFormColor; without it MultiPage pages keep
'     their own colour)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.UserForm,
'     MSForms.Label, Control)
'   - Reference: Microsoft Internet Controls (SHDocVw.WebBrowser in
'     LoadIcon; only with WEBBROWSER = 1)
'   - Host: Any
'   - Project supplies: ConfigureFormStyler (optional, reached through
'     Application.Run - see Project hook)
'
' Conditional compilation:
'   The header icons need a WebBrowser control, which a project may not
'   have referenced. They are compiled only when the project switches them
'   on; left off, the class still compiles and the header has no icons
'   (its labels then start at the left margin).
'   To switch it on:
'     1. Tools > References: tick Microsoft Internet Controls, and set up
'        CtrlEvent's WEBBROWSER part too (its banner lists what it needs).
'     2. Tools > <project> Properties > General > Conditional Compilation
'        Arguments: add WEBBROWSER = 1, several separated by " : ", e.g.
'          MSCOMCTL = 1 : WEBBROWSER = 1 : DATEPICKER = 1
'     3. Debug > Compile, then save the file.
'   The argument is stored in the Office file, not in any module, so
'   importing this class never sets it: set it once in each file. It is
'   the same WEBBROWSER switch CtrlEvent uses.
'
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
' Project hook:
'   A new styler runs, through Application.Run, the project's
'       Public Sub ConfigureFormStyler(ByVal Styler As UserFormStyler)
'   if the project has one, passing itself, so one procedure gives every
'   form the project's look - its own forms and library ones (such as
'   frmInputBox) that only call FormStyler.FormatUserForm Me. It can set
'   IconFolder, LogoIcon, HelpIcon, HelpBaseURL, FormBackColor, AppName,
'   ProjectName, ProjectColor, LineColor and ProjectNameAlign; what a form
'   sets itself afterwards wins.
'   The hook must handle its own errors (On Error): an error raised inside
'   a procedure run through Application.Run does not come back to the
'   caller - VBA shows its run-time error box (Word and Excel, tested
'   26-10-13). A project without the hook: nothing happens, nothing is
'   logged.
'   Type Styler as the project's own UserFormStyler, never As Object.
'   From an add-in (a Word template in STARTUP, an Excel .xlam)
'   Application.Run finds the hook for every other file's stylers too;
'   theirs are a different type, so the call fails (type mismatch, 13)
'   before the hook runs, and the styler goes on unstyled, silently. As
'   Object would style every file's forms as the add-in's (tested in Word
'   and Excel, 26-10-13).
'
' Change Log:
'   v1.21 - 27-01-01
'       * 32-bit Office: GetWindowLong and SetWindowLong call the 32-bit
'         functions. They called 64-bit-only ones, missing from 32-bit
'         Windows. No change in 64-bit Office; not run in 32-bit Office.
'   v1.20 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v1.19 - 26-12-24
'       * New MaxFormHeight and MaxFormWidth: the tallest and the widest
'         the attached form can be and still fit the host window's screen.
'   v1.18 - 26-12-24
'       * New LineColor: the header line's own colour, whatever PClr or
'         ProjectColor is. Not set, the line takes the project colour.
'       * New ProjectNameAlign: project name left, centred or right on the
'         form's width, never over the logo. Not set, left as before.
'   v1.17 - 26-12-24
'       * New BodyFontSize: the standard size of a form's text, 10 points.
'       * FormatUserForm takes StandardSize (optional, last): True gives every
'         control that size at set-up. Left out, forms keep their own sizes.
'   v1.16 - 26-12-18
'       * The help icon's link opens here: Evs is WithEvents and
'         Evs_OpenLink calls Tools_GoToLink's GoToLocation (WEBBROWSER),
'         replacing the project's CtrlEventOpenLink hook that CtrlEvent 5.0
'         no longer calls. Needs CtrlEvents 3.0 and Tools_GoToLink.
'   v1.15 - 26-12-07
'       * CenterUserForm also centers in pixels on the host's window
'         (new private HostWindow), kept inside that screen's work area:
'         the form now opens on Excel's screen, centered, also where
'         Application.Left is wrong (mixed scaling).
'   v1.14 - 26-12-03
'       * TransparentColor, RemoveCloseButton, ResizableForm, ApplyRoundCorners,
'         HideTitleBar and CenterUserForm log a missing window handle or an
'         error through LogIt (WARNING, with the error number) instead of
'         Debug.Print; FormatUserForm logs its errors (its handler was empty).
'   v1.13 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.12 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   Full wording and older entries: ChangeLogs/UserFormStyler.txt (VBA-Utilities repo)
'=======================================================
'===============================================================================
' WINDOWS API DECLARATIONS
'===============================================================================
' Platform-compatible declarations for 32-bit and 64-bit Office
'===============================================================================
#If VBA7 Then
    Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi.dll" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Any, ByVal cbAttribute As Long) As Long
    ' Declarations for transparency
    Private Declare PtrSafe Function SetLayeredWindowAttributes Lib "user32" ( _
        ByVal hwnd As LongPtr, _
        ByVal crKey As Long, _
        ByVal bAlpha As Byte, _
        ByVal dwFlags As Long) As Long
    
    Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" ( _
        ByVal X1 As Long, _
        ByVal Y1 As Long, _
        ByVal X2 As Long, _
        ByVal Y2 As Long, _
        ByVal X3 As Long, _
        ByVal Y3 As Long) As LongPtr
            
    Private Declare PtrSafe Function GetWindowRect Lib "user32" ( _
        ByVal hwnd As LongPtr, _
        lpRect As RECT) As Long
            
    Private Declare PtrSafe Function SetWindowRgn Lib "user32" ( _
        ByVal hwnd As LongPtr, _
        ByVal hRgn As LongPtr, _
        ByVal bRedraw As Long) As Long
            
    ' 32-bit user32 exports no GetWindowLongPtrA or SetWindowLongPtrA
    #If Win64 Then
    Private Declare PtrSafe Function GetWindowLong Lib "user32" _
        Alias "GetWindowLongPtrA" ( _
        ByVal hwnd As LongPtr, _
        ByVal nIndex As Long) As LongPtr

    Private Declare PtrSafe Function SetWindowLong Lib "user32" _
        Alias "SetWindowLongPtrA" ( _
        ByVal hwnd As LongPtr, _
        ByVal nIndex As Long, _
        ByVal dwNewLong As LongPtr) As LongPtr
    #Else
    Private Declare PtrSafe Function GetWindowLong Lib "user32" _
        Alias "GetWindowLongA" ( _
        ByVal hwnd As LongPtr, _
        ByVal nIndex As Long) As LongPtr

    Private Declare PtrSafe Function SetWindowLong Lib "user32" _
        Alias "SetWindowLongA" ( _
        ByVal hwnd As LongPtr, _
        ByVal nIndex As Long, _
        ByVal dwNewLong As LongPtr) As LongPtr
    #End If
    
    Private Declare PtrSafe Function FindWindow Lib "user32" _
        Alias "FindWindowA" ( _
        ByVal lpClassName As String, _
        ByVal lpWindowName As String) As LongPtr
            
    Private Declare PtrSafe Function DrawMenuBar Lib "user32" ( _
        ByVal hwnd As LongPtr) As Long

    ' CenterUserForm: place the form in pixels, on the host window's screen
    Private Declare PtrSafe Function SetWindowPos Lib "user32" ( _
        ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, _
        ByVal PosX As Long, ByVal PosY As Long, _
        ByVal SizeX As Long, ByVal SizeY As Long, ByVal wFlags As Long) As Long
    Private Declare PtrSafe Function MonitorFromWindow Lib "user32" ( _
        ByVal hwnd As LongPtr, ByVal dwFlags As Long) As LongPtr
    Private Declare PtrSafe Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" ( _
        ByVal hMonitor As LongPtr, lpmi As MONITORINFO) As Long
                    
    ' Module-level timer ID for timer operations
    Private LngStyle As LongPtr
    Private LngHWnd As LongPtr
    
#Else
    Private Declare Function SetLayeredWindowAttributes Lib "user32" ( _
        ByVal hwnd As Long, _
        ByVal crKey As Long, _
        ByVal bAlpha As Byte, _
        ByVal dwFlags As Long) As Long
        
    Private Declare Function CreateRoundRectRgn Lib "gdi32" ( _
        ByVal X1 As Long, _
        ByVal Y1 As Long, _
        ByVal X2 As Long, _
        ByVal Y2 As Long, _
        ByVal X3 As Long, _
        ByVal Y3 As Long) As Long

    Private Declare Function GetWindowRect Lib "user32" ( _
        ByVal hwnd As Long, _
        lpRect As RECT) As Long

    Private Declare Function SetWindowRgn Lib "user32" ( _
        ByVal hwnd As Long, _
        ByVal hRgn As Long, _
        ByVal bRedraw As Long) As Long

    Private Declare Function GetWindowLong Lib "user32" _
        Alias "GetWindowLongA" ( _
        ByVal hWnd As Long, _
        ByVal nIndex As Long) As Long
            
    Private Declare Function SetWindowLong Lib "user32" _
        Alias "SetWindowLongA" ( _
        ByVal hWnd As Long, _
        ByVal nIndex As Long, _
        ByVal dwNewLong As Long) As Long
            
    Private Declare Function FindWindow Lib "user32" _
        Alias "FindWindowA" ( _
        ByVal lpClassName As String, _
        ByVal lpWindowName As String) As Long
            
    Private Declare Function DrawMenuBar Lib "user32" ( _
        ByVal hWnd As Long) As Long

    ' CenterUserForm: place the form in pixels, on the host window's screen
    Private Declare Function SetWindowPos Lib "user32" ( _
        ByVal hWnd As Long, ByVal hWndInsertAfter As Long, _
        ByVal PosX As Long, ByVal PosY As Long, _
        ByVal SizeX As Long, ByVal SizeY As Long, ByVal wFlags As Long) As Long
    Private Declare Function MonitorFromWindow Lib "user32" ( _
        ByVal hWnd As Long, ByVal dwFlags As Long) As Long
    Private Declare Function GetMonitorInfo Lib "user32" Alias "GetMonitorInfoA" ( _
        ByVal hMonitor As Long, lpmi As MONITORINFO) As Long
                   
    ' Module-level timer ID for timer operations
    Private LngStyle As Long
    Private LngHWnd As Long
        
    Private Declare Function DwmSetWindowAttribute Lib "dwmapi.dll" (ByVal hwnd As Long, ByVal dwAttribute As Long, ByRef pvAttribute As Any, ByVal cbAttribute As Long) As Long
#End If
'===============================================================================
' WINDOW STYLE CONSTANTS
'===============================================================================
' Windows API window style flags used for modifying form appearance.
' Reference: https://docs.microsoft.com/en-us/windows/win32/winmsg/window-styles
'===============================================================================

Public Enum McWindowStyle
    GWL_STYLE = &HFFF0          ' GetWindowLong index for window style
    WS_BORDER = &H800000        ' Thin-line border
    WS_CAPTION = &HC00000       ' Title bar (includes WS_BORDER)
    WS_CHILD = &H40000000       ' Child window (no menu bar)
    WS_CHILDWINDOW = &H40000000 ' Same as WS_CHILD
    WS_CLIPCHILDREN = &H2000000 ' Excludes child window area when drawing
    WS_CLIPSIBLINGS = &H4000000 ' Clips child windows relative to each other
    WS_DISABLED = &H8000000     ' Initially disabled
    WS_DLGFRAME = &H400000      ' Dialog box border style
    WS_GROUP = &H20000          ' First control of a group
    WS_HSCROLL = &H100000       ' Horizontal scroll bar
    WS_ICONIC = &H20000000      ' Initially minimized (same as WS_MINIMIZE)
    WS_MAXIMIZE = &H1000000     ' Initially maximized
    WS_MAXIMIZEBOX = &H10000    ' Maximize button
    WS_MINIMIZE = &H20000000    ' Initially minimized (same as WS_ICONIC)
    WS_MINIMIZEBOX = &H20000    ' Minimize button
    WS_OVERLAPPED = &H0         ' Overlapped window with title bar and border
    WS_POPUP = &H80000000       ' Pop-up window
    WS_SIZEBOX = &H40000        ' Sizing border (same as WS_THICKFRAME)
    WS_SYSMENU = &H80000        ' Window menu on title bar
    WS_TABSTOP = &H10000        ' Can receive keyboard focus via TAB
    WS_THICKFRAME = &H40000     ' Sizing border (same as WS_SIZEBOX)
    WS_TILED = &H0              ' Same as WS_OVERLAPPED
    WS_VISIBLE = &H10000000     ' Initially visible
    WS_VSCROLL = &H200000       ' Vertical scroll bar
    WS_OVERLAPPEDWINDOW = &HCF0000  ' Overlapped with All standard controls
    WS_TILEDWINDOW = &HCF0000       ' Same as WS_OVERLAPPEDWINDOW
    WS_POPUPWINDOW = &H80880000     ' Pop-up with border and system menu
    WS_EX_APPWINDOW = &H40000
    LWA_COLORKEY = &H1
    WS_EX_LAYERED = &H80000
    WS_EX_DLGMODALFRAME = &H1   'Controls if the window has an icon
    GWL_EXSTYLE = -20
End Enum
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
' GetMonitorInfo's MONITORINFO (CenterUserForm keeps the form on the screen's work area)
Private Type MONITORINFO
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
End Type
Private Const SWP_NOSIZE As Long = &H1
Private Const SWP_NOZORDER As Long = &H4
Private Const SWP_NOACTIVATE As Long = &H10
Private Const MONITOR_DEFAULTTONEAREST As Long = 2

Private WithEvents mFrm As MSForms.UserForm
Attribute mFrm.VB_VarHelpID = -1
Private mObjFrm As Object

' API Constants for Windows 10/11 Dark Mode
Private Const DWMWA_USE_IMMERSIVE_DARK_MODE_BEFORE_20H1 As Long = 19
Private Const DWMWA_USE_IMMERSIVE_DARK_MODE As Long = 20
Private Const DWMWA_CAPTION_COLOR As Long = 35
Private Const DWMWA_TEXT_COLOR As Long = 36
Private Const IconSize As Long = 65
Private Const VideoIconSize As Long = 30

Private Const IconTop As Single = 5
Private Const LineHeight As Single = 3
Private Const LabelHeight As Single = 20   ' lbAppName / lbProjectName height

' lbAppName's text colour: RGB(47, 79, 79), &H4F4F2F. The value of Word's
' xlDarkSlateGrey (XlRgbColor, Word type library; Excel's is
' rgbDarkSlateGrey), kept here so the class needs neither host's library.
Private Const DARK_SLATE_GREY As Long = 5197615

Private AppNameTop As Single
Private IconHeight As Single
Private mImgIcons As Collection ' Control 'SHDocVw.WebBrowser
Private WithEvents Evs As CtrlEvents
Private LineTop As Single
Private mSetUpFrm As Object  ' form FormatUserForm last set up
Private mHasHeader As Boolean  ' mSetUpFrm has the header band and labels
Private Const FORM_FONT As String = "Inter"   ' AllFonts / header labels; was "Segoe UI", "aptos"
Private Const BODY_FONT_SIZE As Single = 10   ' BodyFontSize, in points
Private mRoundMsgShown As Boolean  ' ApplyRoundCorners' no-handle message printed
Private mAppName As String          ' header's first line; "" = DEFAULT_APP_NAME
Private Const DEFAULT_APP_NAME As String = "Custom Tools"

' Icon and help settings (properties IconFolder, LogoIcon, HelpIcon, HelpBaseURL)
Private mIconFolder As String
Private mLogoIcon As String
Private mHelpIcon As String
Private mHelpBaseURL As String
Private Const DEFAULT_LOGO_ICON As String = "Logo"
Private Const DEFAULT_HELP_ICON As String = "HelpVideo"
' FormBackColor, ProjectName and ProjectColor, and whether each was set
Private mFormBackColor As Long
Private mHasBackColor As Boolean
Private mProjectName As String
Private mHasProjectName As Boolean
Private mProjectColor As Long
Private mHasProjectColor As Boolean
' LineColor and whether it was set; ProjectNameAlign (0 = not set, left)
Private mLineColor As Long
Private mHasLineColor As Boolean
Private mNameAlign As fmTextAlign
' The project's optional set-up procedure, run when a styler is created
Private Const PROJECT_HOOK As String = "ConfigureFormStyler"

Private Const MODULE_NAME As String = "UserFormStyler"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError


'=======================================================
' Sub: Attach
' Purpose: Attach the target UserForm and read its window handle and style
'
' Description:
'   Also clears mRoundMsgShown, so ApplyRoundCorners may print its
'   "no window handle" message once for the newly attached form.
'
' Parameters:
'   Frm - the UserForm to style. Required.
'
' Usage:
'   FormStyler.Attach Me
'=======================================================
Public Sub Attach(ByRef Frm As Object)
    Set mFrm = Frm
    Set mObjFrm = Frm
    LngHWnd = GetFormHandle
    LngStyle = GetWindowLong(LngHWnd, GWL_STYLE)
    mRoundMsgShown = False
End Sub

'===============================================================================
' PROPERTIES - the header's icons, colours and texts
'===============================================================================
'=======================================================
' Property Get: IconFolder
' Purpose: The folder holding the header's SVG icons
'
' Description:
'   Empty (the default): no icons. A missing trailing "\" is added when
'   the icons are loaded.
'
' Returns:
'   String - the folder as set ("" when not set)
'
' Usage:
'   f = FormStyler.IconFolder
'=======================================================
Public Property Get IconFolder() As String
    IconFolder = mIconFolder
End Property
'=======================================================
' Property Let: IconFolder
' Purpose: Set the folder holding the header's SVG icons
'
' Parameters:
'   Value - folder path; "" for no icons.
'
' Usage:
'   FormStyler.IconFolder = "C:\Icons\"
'=======================================================
Public Property Let IconFolder(ByVal Value As String)
    mIconFolder = Value
End Property

'=======================================================
' Property Get: LogoIcon
' Purpose: The logo icon's file name, without ".svg"
'
' Description:
'   The logo sits at the top left and the header labels start beside
'   it. Default: "Logo". "" shows no logo.
'
' Returns:
'   String - the logo's file name
'
' Usage:
'   n = FormStyler.LogoIcon
'=======================================================
Public Property Get LogoIcon() As String
    LogoIcon = mLogoIcon
End Property
'=======================================================
' Property Let: LogoIcon
' Purpose: Set the logo icon's file name, without ".svg"
'
' Parameters:
'   Value - file name in IconFolder, without ".svg".
'
' Usage:
'   FormStyler.LogoIcon = "Acme"
'=======================================================
Public Property Let LogoIcon(ByVal Value As String)
    mLogoIcon = Value
End Property

'=======================================================
' Property Get: HelpIcon
' Purpose: The help icon's file name, without ".svg"
'
' Description:
'   Shown at the top right when FormatUserForm is given a help topic.
'   Default: "HelpVideo".
'
' Returns:
'   String - the help icon's file name
'
' Usage:
'   n = FormStyler.HelpIcon
'=======================================================
Public Property Get HelpIcon() As String
    HelpIcon = mHelpIcon
End Property
'=======================================================
' Property Let: HelpIcon
' Purpose: Set the help icon's file name, without ".svg"
'
' Parameters:
'   Value - file name in IconFolder, without ".svg".
'
' Usage:
'   FormStyler.HelpIcon = "Help"
'=======================================================
Public Property Let HelpIcon(ByVal Value As String)
    mHelpIcon = Value
End Property

'=======================================================
' Property Get: HelpBaseURL
' Purpose: The help site the help icon links into
'
' Description:
'   A numeric help topic n opens <base>/index.html?context=n; any other
'   topic opens <base>/<topic>. Empty (the default): the help icon is
'   shown without a link.
'
' Returns:
'   String - the address as set ("" when not set)
'
' Usage:
'   u = FormStyler.HelpBaseURL
'=======================================================
Public Property Get HelpBaseURL() As String
    HelpBaseURL = mHelpBaseURL
End Property
'=======================================================
' Property Let: HelpBaseURL
' Purpose: Set the help site the help icon links into
'
' Parameters:
'   Value - the help site's address, with or without a trailing "/".
'
' Usage:
'   FormStyler.HelpBaseURL = "https://help.example.com/"
'=======================================================
Public Property Let HelpBaseURL(ByVal Value As String)
    mHelpBaseURL = Value
End Property

'=======================================================
' Property Get: FormBackColor
' Purpose: The colour the form is painted with
'
' Description:
'   Not set (the default): the form keeps the colours it was designed
'   with. Applied once, when FormatUserForm sets the form up.
'
' Returns:
'   Long - the colour as set (0 when not set)
'
' Usage:
'   c = FormStyler.FormBackColor
'=======================================================
Public Property Get FormBackColor() As Long
    FormBackColor = mFormBackColor
End Property
'=======================================================
' Property Let: FormBackColor
' Purpose: Set the colour the form is painted with
'
' Parameters:
'   Value - colour as a Long, e.g. FullColor("e3dbcf").Long.
'
' Usage:
'   FormStyler.FormBackColor = RGB(227, 219, 207)
'=======================================================
Public Property Let FormBackColor(ByVal Value As Long)
    mFormBackColor = Value
    mHasBackColor = True
End Property

'=======================================================
' Property Get: AppName
' Purpose: The header's first line
'
' Description:
'   FormatUserForm's AppName argument sets it too. Empty (the
'   default): "Custom Tools".
'
' Returns:
'   String - the text as set ("" when not set)
'
' Usage:
'   a = FormStyler.AppName
'=======================================================
Public Property Get AppName() As String
    AppName = mAppName
End Property
'=======================================================
' Property Let: AppName
' Purpose: Set the header's first line
'
' Parameters:
'   Value - the text; "" shows "Custom Tools".
'
' Usage:
'   FormStyler.AppName = "Acme Tools"
'=======================================================
Public Property Let AppName(ByVal Value As String)
    mAppName = Value
End Property

'=======================================================
' Property Get: ProjectName
' Purpose: The project name FormatUserForm shows when not given PName
'
' Description:
'   Not set (the default): a call without PName leaves the project
'   name label as it is.
'
' Returns:
'   String - the name as set ("" when not set)
'
' Usage:
'   n = FormStyler.ProjectName
'=======================================================
Public Property Get ProjectName() As String
    ProjectName = mProjectName
End Property
'=======================================================
' Property Let: ProjectName
' Purpose: Set the project name FormatUserForm shows when not given PName
'
' Parameters:
'   Value - the project name.
'
' Usage:
'   FormStyler.ProjectName = ProjectNameStr
'=======================================================
Public Property Let ProjectName(ByVal Value As String)
    mProjectName = Value
    mHasProjectName = True
End Property

'=======================================================
' Property Get: ProjectColor
' Purpose: The colour FormatUserForm uses when not given PClr
'
' Description:
'   Colours the project name and the line under the header. Not set
'   (the default): a call without PClr leaves those colours as they are.
'
' Returns:
'   Long - the colour as set (0 when not set)
'
' Usage:
'   c = FormStyler.ProjectColor
'=======================================================
Public Property Get ProjectColor() As Long
    ProjectColor = mProjectColor
End Property
'=======================================================
' Property Let: ProjectColor
' Purpose: Set the colour FormatUserForm uses when not given PClr
'
' Parameters:
'   Value - colour as a Long.
'
' Usage:
'   FormStyler.ProjectColor = RGB(0, 70, 127)
'=======================================================
Public Property Let ProjectColor(ByVal Value As Long)
    mProjectColor = Value
    mHasProjectColor = True
End Property

'=======================================================
' Property Get: LineColor
' Purpose: The header line's own colour
'
' Description:
'   Not set (the default), the line takes the project colour.
'
' Returns:
'   Long - the colour as set (0 when not set)
'
' Usage:
'   c = FormStyler.LineColor
'=======================================================
Public Property Get LineColor() As Long
    LineColor = mLineColor
End Property
'=======================================================
' Property Let: LineColor
' Purpose: Give the header line a colour of its own
'
' Description:
'   Wins over PClr and ProjectColor, which then colour the project
'   name only. Set it before FormatUserForm.
'
' Parameters:
'   Value - colour as a Long.
'
' Usage:
'   FormStyler.LineColor = vbBlack
'=======================================================
Public Property Let LineColor(ByVal Value As Long)
    mLineColor = Value
    mHasLineColor = True
End Property

'=======================================================
' Property Get: ProjectNameAlign
' Purpose: Where the project name sits in the header
'
' Returns:
'   fmTextAlign - fmTextAlignLeft (the default), fmTextAlignCenter or
'                 fmTextAlignRight
'
' Usage:
'   a = FormStyler.ProjectNameAlign
'=======================================================
Public Property Get ProjectNameAlign() As fmTextAlign
    If mNameAlign = 0 Then ProjectNameAlign = fmTextAlignLeft Else ProjectNameAlign = mNameAlign
End Property
'=======================================================
' Property Let: ProjectNameAlign
' Purpose: Set where the project name sits in the header
'
' Description:
'   Left is under the application name, beside the logo. Center and
'   right are on the form's whole width; a name too long for that starts
'   where the left one does, so it never covers the logo. Set it before
'   FormatUserForm.
'
' Parameters:
'   Value - fmTextAlignLeft, fmTextAlignCenter or fmTextAlignRight.
'
' Usage:
'   FormStyler.ProjectNameAlign = fmTextAlignCenter
'=======================================================
Public Property Let ProjectNameAlign(ByVal Value As fmTextAlign)
    mNameAlign = Value
End Property

'=======================================================
' Property Get: BodyFontSize
' Purpose: The standard size of a form's text, in points
'
' Description:
'   What FormatUserForm's StandardSize gives the controls. A form that
'   adds controls at run time reads it for them.
'
' Returns:
'   Single - the size in points (10)
'
' Usage:
'   Lb.Font.Size = FormStyler.BodyFontSize
'=======================================================
Public Property Get BodyFontSize() As Single
    BodyFontSize = BODY_FONT_SIZE
End Property

'===============================================================================
' HELPER FUNCTIONS
'===============================================================================


'=======================================================
' Sub: TransparentColor
' Purpose: Remove the caption and make the form a layered window
'
' Description:
'   Strips WS_CAPTION and the modal frame and sets WS_EX_LAYERED,
'   then makes one color transparent with SetLayeredWindowAttributes
'   (LWA_COLORKEY): every pixel of that color shows through.
'   With Clr missing, the form's BackColor is the transparent color.
'   With Clr given, it is converted with FullColor, set as the form's
'   BackColor, and the form's border is removed (fmBorderStyleNone).
'
' Parameters:
'   Clr - color to make transparent, in any form FullColor accepts
'         (Long, hex string, system color). Default: Missing (the
'         form's BackColor).
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.TransparentColor , Me
'=======================================================
Public Sub TransparentColor(Optional Clr As Variant, Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    On Error GoTo ErrorHandler
    
    ' Get the form's window handle
    If LngHWnd = 0 Then
        LogIt LOG_WARNING, "TransparentColor", "Could not find the window handle of the form."
        Exit Sub
    End If
    LngStyle = LngStyle And (Not WS_CAPTION)
    SetWindowLong LngHWnd, GWL_STYLE, LngStyle  ' (LngStyle Or WS_SYSMENU)
    SetWindowLong LngHWnd, GWL_EXSTYLE, GetWindowLong(LngHWnd, GWL_EXSTYLE) And (Not WS_EX_DLGMODALFRAME)
    DrawMenuBar LngHWnd
    SetWindowLong LngHWnd, GWL_EXSTYLE, GetWindowLong(LngHWnd, GWL_EXSTYLE) Or WS_EX_LAYERED ' And (Not WS_EX_DLGMODALFRAME)
    
    ' Get current window style
    'LngStyle = GetWindowLong(LngHWnd, GWL_STYLE)
    '    LngStyle = LngStyle And (Not WS_CAPTION) 'Or WS_SYSMENU
    
    ' Apply layered window style for transparency
    '    If (LngStyle And WS_SYSMENU) = 0 Then
    '        SetWindowLong LngHWnd, GWL_EXSTYLE, (LngStyle Or WS_SYSMENU)
    '    End If
    If IsMissing(Clr) Then
        Clr = mFrm.BackColor
    Else
        Clr = FullColor(Clr).Long
        If mFrm.BackColor <> Clr Then mFrm.BackColor = Clr
        If mFrm.BorderStyle <> fmBorderStyleNone Then mFrm.BorderStyle = fmBorderStyleNone
    End If
    SetLayeredWindowAttributes LngHWnd, Clr, 100, LWA_COLORKEY
    
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "TransparentColor", _
        "Error " & Err.Number & ": " & Err.Description

End Sub

'===============================================================================
' PUBLIC PROCEDURES
'===============================================================================

'=======================================================
' Sub: RemoveCloseButton
' Purpose: Remove the close (X) button and system menu from a UserForm
'
' Description:
'   Removes the entire system menu (close, minimize, maximize); the
'   form must offer another way to close.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.RemoveCloseButton Me   ' from UserForm_Initialize
'=======================================================
Public Sub RemoveCloseButton(Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    
    On Error GoTo ErrorHandler
    
    ' Get the form's window handle
    If LngHWnd = 0 Then
        LogIt LOG_WARNING, "RemoveCloseButton", "Could not find the window handle of the form."
        Exit Sub
    End If
    LngStyle = LngStyle And Not WS_SYSMENU
    
    ' Remove system menu if present (fixed operator precedence with parentheses)
'    If (LngStyle And WS_SYSMENU) <> 0 Then
    SetWindowLong LngHWnd, GWL_STYLE, LngStyle
'    End If
    
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "RemoveCloseButton", _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: ResizableForm
' Purpose: Make a UserForm resizable by adding a sizing border
'
' Description:
'   Adds WS_THICKFRAME; controls may need repositioning in the
'   form's Resize event.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.ResizableForm Me   ' from UserForm_Initialize
'=======================================================
Public Sub ResizableForm(Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    
    
    On Error GoTo ErrorHandler
    
    ' Get the form's window handle
    If LngHWnd = 0 Then
        LogIt LOG_WARNING, "ResizableForm", "Could not find the window handle of the form."
        Exit Sub
    End If
    
    ' Add thick frame style for resizing
    LngStyle = LngStyle Or WS_THICKFRAME
    SetWindowLong LngHWnd, GWL_STYLE, LngStyle
    
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "ResizableForm", _
        "Error " & Err.Number & ": " & Err.Description
End Sub
'=======================================================
' Sub: ApplyRoundCorners
' Purpose: Remove the title bar and give the form rounded corners
'
' Description:
'   Clears WS_CAPTION, keeps WS_SYSMENU, sets WS_EX_APPWINDOW and
'   trims the window with SetWindowShape. Without a window handle it
'   does nothing and logs "Could not find the window handle" (WARNING) -
'   once per attached form (mRoundMsgShown), not on every call.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.ApplyRoundCorners Me
'=======================================================
Public Sub ApplyRoundCorners(Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    If LngHWnd = 0 Then
        ' Once per attached form: Attach clears the flag
        If Not mRoundMsgShown Then
            LogIt LOG_WARNING, "ApplyRoundCorners", "Could not find the window handle of the form."
            mRoundMsgShown = True
        End If
        Exit Sub
    End If
    
    ' Get current style and remove caption
    LngStyle = LngStyle And (Not WS_CAPTION) Or WS_SYSMENU
    
    ' Apply new style and refresh menu bar
    SetWindowLong LngHWnd, GWL_STYLE, LngStyle
    SetWindowLong LngHWnd, GWL_EXSTYLE, WS_EX_APPWINDOW
    DrawMenuBar LngHWnd
    SetWindowShape
    
End Sub
'=======================================================
' Sub: SetWindowShape
' Purpose: Trim the form's window to a rounded rectangle
'
' Parameters:
'   Rounding - corner ellipse width and height in pixels. Default: 50.
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.SetWindowShape 30, Me
'=======================================================
Sub SetWindowShape(Optional Rounding As Long = 50, Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm

    Dim lpRect      As RECT
    Dim LFrmWidth   As Long, LFrmHeight As Long
#If VBA7 Then
    Dim hRgn        As LongPtr
#Else
    Dim hRgn        As Long
#End If

    ' get the bounding rectangle's size
    GetWindowRect LngHWnd, lpRect
    LFrmWidth = lpRect.Right - lpRect.Left
    LFrmHeight = lpRect.Bottom - lpRect.Top

    ' rounded rectangle
    hRgn = CreateRoundRectRgn(0, 0, LFrmWidth - 13, LFrmHeight, Rounding, Rounding)

    ' trim the window to the region
    SetWindowRgn LngHWnd, hRgn, True
End Sub

'=======================================================
' Sub: HideTitleBar
' Purpose: Remove the title bar from a UserForm
'
' Description:
'   Clears WS_CAPTION. The form can no longer be dragged; offer
'   another way to move and close it.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.HideTitleBar Me   ' from UserForm_Initialize
'=======================================================
Public Sub HideTitleBar(Optional ByVal Frm As Object)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    On Error GoTo ErrorHandler
    
    ' Get the form's window handle
    If LngHWnd = 0 Then
        LogIt LOG_WARNING, "HideTitleBar", "Could not find the window handle of the form."
        Exit Sub
    End If
    
    ' Get current style and remove caption
    LngStyle = LngStyle And (Not WS_CAPTION)
    
    ' Apply new style and refresh menu bar
    SetWindowLong LngHWnd, GWL_STYLE, LngStyle
    DrawMenuBar LngHWnd
    
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "HideTitleBar", _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: CenterUserForm
' Purpose: Center a UserForm on the application window
'
' Description:
'   Sets StartUpPosition to 0 (manual) and centers the form on the
'   host application window, not the screen. First in points, from
'   Application.Left, Top, Width and Height; then, when both windows'
'   handles are known (HostWindow; the attached form's LngHWnd), in
'   pixels from the two window rectangles, moving the form's window with
'   SetWindowPos and keeping it inside the work area of the host
'   window's screen. The pixel step is what puts the form in the middle
'   of the host window on every screen: Excel's Application.Left is off
'   by hundreds of pixels on some screen layouts with mixed scaling. In a
'   host without Application.Left the error is logged and the form
'   stays put.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Usage:
'   FormStyler.CenterUserForm Me   ' from UserForm_Initialize
'=======================================================
Public Sub CenterUserForm(Optional ByVal Frm As Object)
#If VBA7 Then
    Dim HostWnd As LongPtr, Mon As LongPtr
#Else
    Dim HostWnd As Long, Mon As Long
#End If
    Dim HostRect As RECT, FormRect As RECT
    Dim Info As MONITORINFO
    Dim FormW As Long, FormH As Long, NewX As Long, NewY As Long

    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    On Error GoTo ErrorHandler

    With mObjFrm
        ' Set manual positioning mode
        .StartUpPosition = 0

        ' Calculate center position relative to application window
        .Left = Application.Left + (0.5 * Application.Width) - (0.5 * .Width)
        .Top = Application.Top + (0.5 * Application.Height) - (0.5 * .Height)
    End With

    ' Then in pixels, when both windows are known
    HostWnd = HostWindow()
    If HostWnd = 0 Or LngHWnd = 0 Then Exit Sub
    If GetWindowRect(HostWnd, HostRect) = 0 Then Exit Sub
    If GetWindowRect(LngHWnd, FormRect) = 0 Then Exit Sub
    FormW = FormRect.Right - FormRect.Left
    FormH = FormRect.Bottom - FormRect.Top
    NewX = (HostRect.Left + HostRect.Right - FormW) \ 2
    NewY = (HostRect.Top + HostRect.Bottom - FormH) \ 2

    Mon = MonitorFromWindow(HostWnd, MONITOR_DEFAULTTONEAREST)
    Info.cbSize = Len(Info)
    If Mon <> 0 Then
        If GetMonitorInfo(Mon, Info) <> 0 Then
            With Info.rcWork
                If NewX + FormW > .Right Then NewX = .Right - FormW
                If NewY + FormH > .Bottom Then NewY = .Bottom - FormH
                If NewX < .Left Then NewX = .Left
                If NewY < .Top Then NewY = .Top
            End With
        End If
    End If
    SetWindowPos LngHWnd, 0, NewX, NewY, 0, 0, SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "CenterUserForm", _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: MaxFormHeight
' Purpose: The tallest the form can be and still fit on the screen
'
' Description:
'   The height, in points as the form's Height counts them, of the work
'   area (the screen less the taskbar) that CenterUserForm keeps the form
'   on. Points per pixel come from the form itself: its Height against its
'   window rectangle.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Returns:
'   Single - points, or 0 when it cannot be told (no window handle)
'
' Usage:
'   If Me.Height > FormStyler.MaxFormHeight Then ...
'=======================================================
Public Function MaxFormHeight(Optional ByVal Frm As Object) As Single
    MaxFormHeight = WorkAreaPoints(Frm, False)
End Function

'=======================================================
' Function: MaxFormWidth
' Purpose: The widest the form can be and still fit on the screen
'
' Description:
'   As MaxFormHeight, for the width.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Returns:
'   Single - points, or 0 when it cannot be told (no window handle)
'
' Usage:
'   Limit = FormStyler.MaxFormWidth / 3
'=======================================================
Public Function MaxFormWidth(Optional ByVal Frm As Object) As Single
    MaxFormWidth = WorkAreaPoints(Frm, True)
End Function

'=======================================================
' Function: WorkAreaPoints
' Purpose: The host screen's work area, in the form's points
'
' Description:
'   Serves MaxFormHeight and MaxFormWidth. An error is logged.
'
' Parameters:
'   Frm     - form to attach if none is attached yet, or Nothing. Required.
'   AsWidth - True for the width, False for the height. Required.
'
' Returns:
'   Single - points, or 0 when it cannot be told
'
' Usage:
'   Pts = WorkAreaPoints(Nothing, True)
'=======================================================
Private Function WorkAreaPoints(ByVal Frm As Object, ByVal AsWidth As Boolean) As Single
#If VBA7 Then
    Dim HostWnd As LongPtr, Mon As LongPtr
#Else
    Dim HostWnd As Long, Mon As Long
#End If
    Dim FormRect As RECT
    Dim Info As MONITORINFO

    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    On Error GoTo ErrorHandler
    If LngHWnd = 0 Then Exit Function
    HostWnd = HostWindow()
    If HostWnd = 0 Then HostWnd = LngHWnd
    Mon = MonitorFromWindow(HostWnd, MONITOR_DEFAULTTONEAREST)
    Info.cbSize = Len(Info)
    If Mon = 0 Then Exit Function
    If GetMonitorInfo(Mon, Info) = 0 Then Exit Function
    If GetWindowRect(LngHWnd, FormRect) = 0 Then Exit Function
    If FormRect.Bottom <= FormRect.Top Or FormRect.Right <= FormRect.Left Then Exit Function
    If AsWidth Then
        WorkAreaPoints = (Info.rcWork.Right - Info.rcWork.Left) * _
            (mObjFrm.Width / (FormRect.Right - FormRect.Left))
    Else
        WorkAreaPoints = (Info.rcWork.Bottom - Info.rcWork.Top) * _
            (mObjFrm.Height / (FormRect.Bottom - FormRect.Top))
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, "WorkAreaPoints", _
        "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: HostWindow
' Purpose: The window handle of the host application's main window
'
' Description:
'   Excel's Application.Hwnd; in Word and PowerPoint, which have no
'   Application.Hwnd, the active window's Hwnd. Late-bound, so the class
'   compiles in every host. 0 when there is none (Word with no document
'   open), and in hosts without either property.
'
' Returns:
'   LongPtr (Long before VBA7) - the window handle, or 0
'
' Usage:
'   HostWnd = HostWindow()
'=======================================================
#If VBA7 Then
Private Function HostWindow() As LongPtr
#Else
Private Function HostWindow() As Long
#End If
    Dim App As Object

    Set App = Application
    On Error Resume Next
    HostWindow = App.Hwnd
    If HostWindow = 0 Then HostWindow = App.ActiveWindow.Hwnd
    Err.Clear
End Function

'=======================================================
' Sub: ApplyTitleColors
' Purpose: Color the title bar, or switch it to dark mode
'
' Description:
'   On Windows 11 (build 22000+) sets the caption and caption text
'   colors through DwmSetWindowAttribute. On older builds it turns
'   on immersive dark mode instead and the colors are ignored.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'   BackColorR - red part of the title bar color. Default: 135.
'   BackColorG - green part of the title bar color. Default: 97.
'   BackColorB - blue part of the title bar color. Default: 2.
'   ForeColorR - red part of the title text color. Default: 255.
'   ForeColorG - green part of the title text color. Default: 255.
'   ForeColorB - blue part of the title text color. Default: 255.
'
' Usage:
'   FormStyler.ApplyTitleColors Me, 0, 70, 127
'=======================================================
Public Sub ApplyTitleColors(Optional ByVal Frm As Object, _
            Optional BackColorR As Long = 135, Optional BackColorG As Long = 97, Optional BackColorB As Long = 2, _
            Optional ForeColorR As Long = 255, Optional ForeColorG As Long = 255, Optional ForeColorB As Long = 255)
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    
    If IsWindows11 Then
        ' 3. Apply the attributes
        'Windows API colors are typically represented as BGR
        DwmSetWindowAttribute LngHWnd, DWMWA_CAPTION_COLOR, RGB(BackColorB, BackColorG, BackColorR), 4
        DwmSetWindowAttribute LngHWnd, DWMWA_TEXT_COLOR, RGB(ForeColorB, ForeColorG, ForeColorR), 4
    Else
        Dim Attr As Long
        ' Select attribute based on Windows 10 Build (19 for older, 20 for newer)
        ' This works on Windows 10 (Build 17763+) and Windows 11
        If IsWindows11(17763) Then
            Attr = DWMWA_USE_IMMERSIVE_DARK_MODE
        Else
            Attr = DWMWA_USE_IMMERSIVE_DARK_MODE_BEFORE_20H1
        End If
        DwmSetWindowAttribute LngHWnd, Attr, 1, 4
        'DwmSetWindowAttribute LngHWnd, 19, 1, 4
    End If
End Sub

'=======================================================
' Function: GetFormHandle
' Purpose: Retrieve the window handle for a UserForm
'
' Description:
'   Sets the caption to "TempCaption", finds the window with
'   FindWindow and puts the caption back.
'
' Parameters:
'   Frm - form to attach if none is attached yet; ignored once the
'         styler is attached. Default: Nothing (use the attached form).
'
' Returns:
'   LongPtr (Long before VBA7) - the window handle, or 0 if not found
'
' Usage:
'   h = FormStyler.GetFormHandle(Me)
'=======================================================
#If VBA7 Then
Public Function GetFormHandle(Optional ByVal Frm As Object) As LongPtr
#Else
Public Function GetFormHandle(Optional ByVal Frm As Object) As Long
#End If
    If Not Frm Is Nothing And mFrm Is Nothing Then Attach Frm
    On Error Resume Next
    Dim OldCpation As String
    Const TempCaption As String = "TempCaption"
    OldCpation = mObjFrm.Caption
    mObjFrm.Caption = TempCaption
    GetFormHandle = FindWindow(vbNullString, TempCaption)
    On Error GoTo 0
    mObjFrm.Caption = OldCpation
End Function

'=======================================================
' Function: IsWindows11
' Purpose: Check whether the Windows build is at least a given number
'
' Description:
'   Reads Win32_OperatingSystem.BuildNumber through WMI. With the
'   default it tests for Windows 11; ApplyTitleColors also calls it
'   with 17763 to test for a recent Windows 10.
'
' Parameters:
'   RefVer - minimum build number. Default: 22000 (Windows 11).
'
' Returns:
'   Boolean - True if the build is RefVer or later
'
' Usage:
'   If IsWindows11 Then ...
'   If IsWindows11(17763) Then ...
'=======================================================
Private Function IsWindows11(Optional RefVer As Long = 22000) As Boolean ' Windows 11 starts at Build 22000
    Dim ObjWMIService As Object
    Dim ColOS As Object
    Dim ObjOS As Object
    Dim BuildNum As Long

    On Error Resume Next
    Set ObjWMIService = GetObject("winmgmts:\\.\root\cimv2")
    Set ColOS = ObjWMIService.ExecQuery("Select BuildNumber from Win32_OperatingSystem")

    For Each ObjOS In ColOS
        BuildNum = CLng(ObjOS.BuildNumber)
        If BuildNum >= RefVer Then IsWindows11 = True
    Next ObjOS
    On Error GoTo 0
End Function


'=======================================================
' Sub: FormatUserForm
' Purpose: Add the branded header to a form and restyle it
'
' Description:
'   A Frm other than the attached form is attached first (Attach), so
'   it is the one set up and labelled.
'   On the first call for the attached form: creates the CtrlEvents
'   collection, adds the header band when there is something to put in
'   it (AddHeader: shifts the controls down under the header, grows the
'   form, adds the header labels), colors the title bar, sets all fonts
'   to Inter and centers the form. mSetUpFrm then holds that form, and a
'   repeat call for it skips all of this - running it again would shift
'   the controls a second time and fail on the labels that already
'   exist. A form attached later (Attach, or a different Frm here) is
'   set up on its next call. Every call, first or not, updates the
'   header labels with what was given (UpdateLabels: positions, plus the
'   project name from PName and the colors from PClr); with both omitted
'   the labels are left untouched.
'   Something to put in the band: a logo or help icon loaded, or
'   anything for the labels - PName, PClr or AppName given, or
'   ProjectName, ProjectColor or AppName set (by the project's
'   ConfigureFormStyler, say, which has run by then). With none of these
'   the form gets no band: no shift, no labels. A later call that brings
'   something for the labels adds the band then (AddHeader) and centers
'   the form again.
'   mSetUpFrm is set before the setup runs, so a setup that fails part
'   way is not retried on the next call. Errors are swallowed.
'   The setup also paints the form when FormBackColor is set
'   (UserFormColor) and, with WEBBROWSER = 1, loads the logo (LogoIcon)
'   and - when HelpURL is given - the help icon (HelpIcon), before the
'   controls are shifted.
'   The colored line goes under the header band: LineTop is
'   IconTop + BandHeight + IconTop. With the logo the band is the logo's
'   height; with no logo in mImgIcons (no WEBBROWSER, no IconFolder, or
'   no such file) it is the height of the two labels and their gap, so
'   the line goes under the labels, not across them.
'   A missing PName or PClr takes ProjectName / ProjectColor when those
'   are set, and the labels are updated whenever anything is given or
'   an AppName is set - on a form that has the band.
'
' Parameters:
'   Frm - form to attach and set up when it is not the attached one.
'         Default: Nothing (use the attached form).
'   PName   - project name for lbProjectName. Default: Missing
'             (ProjectName if set, else the caption is left as it is).
'   PClr    - project color for lbProjectName and, unless LineColor is
'             set, lbLine, as a Long.
'             Default: Missing (ProjectColor if set, else the colors are
'             left as they are).
'   HelpURL - help topic for the help icon: a number or a path on the
'             HelpBaseURL site (see HelpLink); "" shows no help icon.
'             Default: "".
'   AppName - the header's first line (lbAppName), kept for this
'             styler's later calls. Default: Missing (the name already
'             set, or "Custom Tools").
'   StandardSize - True gives every control the standard text size
'             (BodyFontSize) at set-up; the header keeps its own sizes.
'             Default: False (each control keeps its designed size).
'
' Usage:
'   FormStyler.FormatUserForm Me, "Project A", RGB(0, 70, 127)
'   FormStyler.FormatUserForm Me, "Project A", , , "My Application"
'   FormStyler.FormatUserForm Me, HelpURL:="41"   ' with a help icon
'=======================================================
Public Sub FormatUserForm(Optional Frm As Object, Optional PName As Variant, Optional PClr As Variant, _
        Optional HelpURL As String, Optional AppName As Variant, _
        Optional ByVal StandardSize As Boolean = False)
    Dim HasLabels As Boolean

    On Error GoTo ErrorHandler
    ' A form other than the attached one is attached, then set up below
    If Not Frm Is Nothing Then
        If Not Frm Is mObjFrm Then Attach Frm
    End If
    If Not IsMissing(AppName) Then mAppName = CStr(AppName)
    ' A missing PName or PClr takes ProjectName / ProjectColor when set;
    ' one still missing passes on as missing
    If IsMissing(PName) And mHasProjectName Then PName = mProjectName
    If IsMissing(PClr) And mHasProjectColor Then PClr = mProjectColor
    ' Something for the header labels: given now, or set before
    HasLabels = Not (IsMissing(PName) And IsMissing(PClr) And IsMissing(AppName)) _
            Or Len(mAppName) > 0
    ' Set up once per form: a repeat call only updates the labels
    If Not mSetUpFrm Is mObjFrm Then
        Set mSetUpFrm = mObjFrm
        mHasHeader = False
        Set Evs = New CtrlEvents
        Set Evs.UserForm = mObjFrm
        Set mImgIcons = New Collection
        IconHeight = 0
        If mHasBackColor Then UserFormColor mFormBackColor
#If WEBBROWSER Then
        ' WEBBROWSER branch - compiled only when the project defines
        ' WEBBROWSER = 1 (Tools > <project> Properties > Conditional
        ' Compilation Arguments) and has the reference Microsoft Internet
        ' Controls. See "Conditional compilation" in the banner.
        LoadIcon mLogoIcon, True
        If Len(HelpURL) Then LoadIcon mHelpIcon, True, HelpURL
#End If
        ' The header band only when there is something to put in it
        If HasLabels Or mImgIcons.Count > 0 Then AddHeader
        ApplyTitleColors
    '    AddColoredBackground
        AllFonts FORM_FONT, IIf(StandardSize, BODY_FONT_SIZE, 0)
        CenterUserForm
    ElseIf HasLabels And Not mHasHeader Then
        ' Set up without a header; the labels arrive now
        AddHeader
        CenterUserForm
    End If
    If HasLabels And mHasHeader Then UpdateLabels PName, PClr
    Exit Sub

ErrorHandler:
    LogIt LOG_WARNING, "FormatUserForm", _
        "Error " & Err.Number & ": " & Err.Description
End Sub
'=======================================================
' Sub: AddHeader
' Purpose: Make room for the header band and add its labels
'
' Description:
'   Sets LineTop (IconTop + BandHeight + IconTop, the band the logo's
'   height or, with no logo in mImgIcons, the two labels'), shifts the
'   controls down under the band, adds the header labels and sets
'   mHasHeader. Called by FormatUserForm once per form, at setup or on the
'   first later call that brings something for the labels.
'
' Usage:
'   If Not mHasHeader Then AddHeader
'=======================================================
Private Sub AddHeader()
    Dim LogoHeight As Single

    ' No logo: its height counts as 0 instead of the lookup raising
    On Error Resume Next
    LogoHeight = mImgIcons(mLogoIcon).Height
    On Error GoTo 0
    LineTop = IconTop + BandHeight(LogoHeight) + IconTop
    ShiftControls LineTop + LineHeight
    AddLabels
    mHasHeader = True
End Sub
'=======================================================
' Sub: AllFonts
' Purpose: Set the font of every control on the form
'
' Parameters:
'   FontName - font to apply. Default: "Tahoma".
'   FontSize - size in points. Default: 0 (sizes are left as they are).
'
' Usage:
'   AllFonts "Inter"
'=======================================================
Private Sub AllFonts(Optional FontName As String = "Tahoma", _
        Optional ByVal FontSize As Single = 0)
    Dim Ctrl As Control
    On Error Resume Next
    For Each Ctrl In mFrm.Controls
        Ctrl.Font.Name = FontName
        If FontSize > 0 Then Ctrl.Font.Size = FontSize
    Next
End Sub
'=======================================================
' Sub: UpdateLabels
' Purpose: Lay out and fill the header labels
'
' Description:
'   Positions lbAppName (mAppName, "Custom Tools" when none was given),
'   lbProjectName and the colored lbLine. The project name and the
'   colors are set only when given; an omitted one is left as it is.
'   lbProjectName goes where ProjectNameAlign says, measured after its
'   AutoSize; LineColor, when set, colours lbLine instead of PClr.
'   lbAppName sits beside the logo (Left IconHeight) and is
'   centred in its band; without the logo (IconHeight 0) it sits at
'   Left IconTop, in a band the height of the two labels (BandHeight).
'
' Parameters:
'   PName - project name to show. Default: Missing (caption unchanged).
'   PClr  - color for the project name and line, converted with CLng.
'           Default: Missing (colors unchanged).
'
' Usage:
'   UpdateLabels PName, PClr   ' either may be missing
'=======================================================
Private Sub UpdateLabels(Optional PName As Variant, Optional PClr As Variant)
    Dim NameLeft As Single

'    If Len(PName) = 0 Then PName = ProjectNameStr
'    If PClr = 0 Then PClr = FullColor(ProjectColorStr).Long
    With mFrm.Controls("lbAppName")
        ' Beside the icon; without one, at the icon's margin, not at 0
        If IconHeight > 0 Then .Left = IconHeight Else .Left = IconTop
        .Width = mFrm.InsideWidth - .Left
        .Height = LabelHeight
        .ForeColor = DARK_SLATE_GREY
        .Font.Size = 15
        If Len(mAppName) Then .Caption = mAppName Else .Caption = DEFAULT_APP_NAME
        ' IconHeight = (2 * .Height) + (3 * Spacing)
        ' Spacing = (IconHeight - (2 * .Height))/3
        AppNameTop = IconTop + ((BandHeight(IconHeight) - (2 * .Height)) / 4)
'        AppNameTop = IconTop + LineHeight
        .Top = AppNameTop
        .AutoSize = False
        .AutoSize = True
    End With
    With mFrm.Controls("lbProjectName")
        .Top = AppNameTop + mFrm.Controls("lbAppName").Height + LineHeight
        .Left = mFrm.Controls("lbAppName").Left
        .Height = LabelHeight
        .WordWrap = False
        If Not IsMissing(PClr) Then .ForeColor = CLng(PClr)
        .Font.Size = 13
        .Font.Bold = True
        If Not IsMissing(PName) Then .Caption = CStr(PName)
        .AutoSize = False
        .Width = mFrm.InsideWidth - .Left
        .AutoSize = True
        ' Now as wide as its text: place it, but never over the logo
        Select Case mNameAlign
        Case fmTextAlignCenter: NameLeft = (mFrm.InsideWidth - .Width) / 2
        Case fmTextAlignRight: NameLeft = mFrm.InsideWidth - .Width - IconTop
        End Select
        If NameLeft > .Left Then .Left = NameLeft
    End With
    With mFrm.Controls("lbLine")
        .Caption = ""
        .Top = LineTop
        .Width = mFrm.InsideWidth
        .Left = 0
        .Height = LineHeight
        If mHasLineColor Then
            .BackColor = mLineColor
        ElseIf Not IsMissing(PClr) Then
            .BackColor = CLng(PClr)
        End If
    End With
End Sub
'=======================================================
' Function: BandHeight
' Purpose: Height of the header band the labels are centred in
'
' Description:
'   With the logo it is the logo's height (the layout as it was).
'   Without it (IconH 0) it is the two labels and the gap between them,
'   2 * LabelHeight + LineHeight, so lbAppName starts just below IconTop
'   and the colored line (LineTop) goes under the labels.
'
' Parameters:
'   IconH - height of the header icon, 0 when there is none. Required.
'
' Returns:
'   Single - the band height in points
'
' Usage:
'   LineTop = IconTop + BandHeight(LogoHeight) + IconTop
'=======================================================
Private Function BandHeight(ByVal IconH As Single) As Single
    If IconH > 0 Then
        BandHeight = IconH
    Else
        BandHeight = (2 * LabelHeight) + LineHeight
    End If
End Function
'=======================================================
' Sub: AddLabels
' Purpose: Add the header labels to the form
'
' Description:
'   Creates lbAppName, lbProjectName and lbLine in the form's font
'   (FORM_FONT), so labels added after the setup's AllFonts match;
'   UpdateLabels fills them.
'
' Usage:
'   AddLabels
'=======================================================
Private Sub AddLabels()
    Dim LbAppName As MSForms.label
    Dim Lb As MSForms.label
    Set LbAppName = mFrm.Controls.Add("Forms.Label.1", "lbAppName", True)
    LbAppName.Font.Name = FORM_FONT
    Set Lb = mFrm.Controls.Add("Forms.Label.1", "lbProjectName", True)
    Lb.Font.Name = FORM_FONT
    Set Lb = mFrm.Controls.Add("Forms.Label.1", "lbLine", True)
    Lb.Font.Name = FORM_FONT
'    UpdateLabels
End Sub
'=======================================================
' Sub: UserFormColor
' Purpose: Paint the form and its controls one background colour
'
' Description:
'   Sets the form's BackColor; every control whose BackColor is a system
'   colour (negative) gets FrmClr and a transparent back style, and a
'   MultiPage gets FrmClr with its pages coloured by Tools_BitMapPicture's
'   SetPageBackColor, run through Application.Run - without that module
'   the pages keep their own colour. Called by name, it may come from
'   another loaded add-in when this project lacks it: the same library
'   code, doing the same job. Controls named lbBackColor* are left
'   alone. Errors are ignored control by control.
'
' Parameters:
'   FrmClr - the colour, as a Long. Default: 14481663.
'
' Usage:
'   If mHasBackColor Then UserFormColor mFormBackColor
'=======================================================
Private Sub UserFormColor(Optional ByVal FrmClr As Long = 14481663)
    Dim Ctrl As MSForms.Control, Page As MSForms.Page, MPs As MSForms.MultiPage
    On Error Resume Next
    For Each Ctrl In mFrm.Controls
        If Ctrl.Name <> "lbBackColor" And Not Ctrl.Name Like "lbBackColor*" Then
            If TypeName(Ctrl) = "MultiPage" Then
                Set MPs = Ctrl
                Ctrl.BackColor = FrmClr
                For Each Page In MPs.Pages
                    Application.Run "SetPageBackColor", Page, FrmClr
                Next
            Else
                Select Case Ctrl.BackColor
                Case -2147483643, -2147483633, Is < 0
                    Ctrl.BackStyle = fmBackStyleTransparent
                    Ctrl.BackColor = FrmClr
                End Select
            End If
        End If
    Next
    mFrm.BackColor = FrmClr
End Sub
'Private Sub AddColoredBackground(Optional Clr As Long = 100)
'    Dim lb As MSForms.label
'    Set lb = mFrm.Controls.Add("Forms.Label.1", "lbBackgroundColor", True)
'    With lb
'        .Caption = ""
'        .Top = 0
'        .Width = mFrm.InsideWidth
'        .Left = 0
'        .Height = LineTop
'        .BackColor = Clr 'FullColor(ProjectColor).Long
'    End With
'End Sub
#If WEBBROWSER Then
'=======================================================
' Sub: LoadIcon
' Purpose: Show an SVG icon in the form's header
'
' Description:
'   Looks for <IconFolder>\<ImageName>.svg (IconFolderPath) and, when it
'   is there, adds a WebBrowser control (Shell.Explorer.2) named
'   imgIcon<ImageName>, hooks it in Evs and shows the SVG through
'   CtrlEvent.LoadSVG. The logo (LogoIcon) is IconSize wide at the top
'   left, and its height becomes IconHeight, where the header labels
'   start; any other icon is two thirds of that, at the top right. With
'   a help link (HelpLink) the control's "HelpLink" property is set and a
'   click on the icon opens it (CtrlEvent.SetDoc). No folder or no file:
'   nothing is added. An error is logged and leaves the header without
'   that icon.
'
' Parameters:
'   ImageName - the SVG file's name, without ".svg". Required.
'   BackColor - background for LoadSVG; True takes the form's BackColor.
'               Default: Missing (none).
'   HelpTopic - help topic for the icon's link (see HelpLink). Default: "".
'
' Usage:
'   LoadIcon mLogoIcon, True
'   LoadIcon mHelpIcon, True, "41"
'=======================================================
Private Sub LoadIcon(ByVal ImageName As String, Optional BackColor As Variant, _
        Optional ByVal HelpTopic As String)
    ' WEBBROWSER branch - compiled only when the project defines WEBBROWSER = 1
    ' (Tools > <project> Properties > Conditional Compilation Arguments) and
    ' has the reference Microsoft Internet Controls. See "Conditional
    ' compilation" in the banner.
    Const PROC_NAME As String = "LoadIcon"
    Dim ImgIcon As SHDocVw.WebBrowser
    Dim Ev As CtrlEvent
    Dim FName As String
    Dim Link As String
    Dim Wdth As Single
    Dim IsLogo As Boolean

    On Error GoTo ErrorHandler
    If Len(ImageName) = 0 Then Exit Sub
    FName = IconFolderPath
    If Len(FName) = 0 Then Exit Sub
    FName = FName & ImageName & ".svg"
    If Not FileExists(FName) Then Exit Sub
    IsLogo = (ImageName = mLogoIcon)
    Set ImgIcon = mFrm.Controls.Add("Shell.Explorer.2", "imgIcon" & IconCtlName(ImageName), True)
    mImgIcons.Add ImgIcon, ImageName
    Set Ev = Evs.Add(mImgIcons(ImageName))
    With ImgIcon
        .AddressBar = False
        .FullScreen = True
        .MenuBar = False
        .Offline = True
        .RegisterAsBrowser = False
        .Silent = True
        .StatusBar = False
        .Visible = False
        .Width = IIf(IsLogo, IconSize, IconSize / 1.5)
        .Height = .Width
        .Top = IconTop
        Ev.LoadSVG FName, BackColor
        Wdth = .Width
        .Left = IIf(IsLogo, IconTop, GetScalingFactor * ((mFrm.InsideWidth / 0.75) - Wdth - IconTop))
        .Width = Wdth
        If IsLogo Then IconHeight = .Height
        Link = HelpLink(HelpTopic)
        If Len(Link) Then
            .PutProperty "HelpLink", Link
            Ev.SetDoc
        End If
    End With
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (" & ImageName & ")"
End Sub

'=======================================================
' Sub: Evs_OpenLink
' Purpose: Open a header icon's help link when the icon is clicked
'
' Description:
'   Evs raises it when the user clicks an icon that has a "HelpLink"
'   (LoadIcon sets it; CtrlEvent reads it). Tools_GoToLink's GoToLocation
'   opens the link and tells the user when nothing could. Traps its own
'   errors: one let out would show VBA's error box.
'
' Parameters:
'   Ev      - the clicked icon's CtrlEvent (unused). Required.
'   Link    - the link to open. Required.
'   Handled - set True; nothing reads it since CtrlEvents 3.0. Required.
'
' Usage:
'   (event handler - Evs raises it)
'=======================================================
Private Sub Evs_OpenLink(ByVal Ev As CtrlEvent, ByVal Link As String, Handled As Boolean)
    Const PROC_NAME As String = "Evs_OpenLink"

    On Error GoTo ErrorHandler
    GoToLocation Link
    Handled = True
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & " (" & Link & ")"
End Sub
#End If

'=======================================================
' Function: HelpLink
' Purpose: Build the help icon's link from a help topic
'
' Description:
'   A topic of digits only n gives <HelpBaseURL>/index.html?context=n;
'   any other topic gives <HelpBaseURL>/<topic>. The base's trailing "/"
'   and the topic's leading "/" are dropped first, so the two are joined
'   by exactly one. No topic or no HelpBaseURL: "".
'
' Parameters:
'   HelpTopic - the topic FormatUserForm was given. Required.
'
' Returns:
'   String - the link, or "" for none
'
' Usage:
'   Link = HelpLink("41")   ' https://help.example.com/index.html?context=41
'=======================================================
Private Function HelpLink(ByVal HelpTopic As String) As String
    Dim Base As String

    If Len(HelpTopic) = 0 Or Len(mHelpBaseURL) = 0 Then Exit Function
    Base = mHelpBaseURL
    Do While Right$(Base, 1) = "/"
        Base = Left$(Base, Len(Base) - 1)
    Loop
    If IsDigits(HelpTopic) Then
        HelpLink = Base & "/index.html?context=" & HelpTopic
    Else
        Do While Left$(HelpTopic, 1) = "/"
            HelpTopic = Mid$(HelpTopic, 2)
        Loop
        HelpLink = Base & "/" & HelpTopic
    End If
End Function

'=======================================================
' Function: IsDigits
' Purpose: Whether a text is made of digits only
'
' Description:
'   IsNumeric is not used: it accepts spaces, signs and decimals.
'
' Parameters:
'   Text - the text to test. Required.
'
' Returns:
'   Boolean - True for one or more digits and nothing else
'
' Usage:
'   If IsDigits("41") Then ...
'=======================================================
Private Function IsDigits(ByVal Text As String) As Boolean
    Dim i As Long

    If Len(Text) = 0 Then Exit Function
    For i = 1 To Len(Text)
        If Not Mid$(Text, i, 1) Like "#" Then Exit Function
    Next
    IsDigits = True
End Function

'=======================================================
' Function: IconFolderPath
' Purpose: The folder the header icons are loaded from
'
' Description:
'   IconFolder, with a missing trailing "\" added; "" when it is not set.
'
' Returns:
'   String - the folder with a trailing "\", or "" for none
'
' Usage:
'   FName = IconFolderPath & ImageName & ".svg"
'=======================================================
Private Function IconFolderPath() As String
    Dim Folder As String

    Folder = mIconFolder
    If Len(Folder) > 0 And Right$(Folder, 1) <> "\" Then Folder = Folder & "\"
    IconFolderPath = Folder
End Function

'=======================================================
' Function: IconCtlName
' Purpose: An icon's file name made fit for a control name
'
' Description:
'   Keeps letters, digits and underscores, drops everything else.
'
' Parameters:
'   ImageName - the icon's file name. Required.
'
' Returns:
'   String - ImageName with only letters, digits and "_"
'
' Usage:
'   "imgIcon" & IconCtlName("Help Video")   ' imgIconHelpVideo
'=======================================================
Private Function IconCtlName(ByVal ImageName As String) As String
    Dim i As Long
    Dim Ch As String

    For i = 1 To Len(ImageName)
        Ch = Mid$(ImageName, i, 1)
        If Ch Like "[A-Za-z0-9_]" Then IconCtlName = IconCtlName & Ch
    Next
End Function

'=======================================================
' Sub: RunProjectHook
' Purpose: Let the project set this styler up (ConfigureFormStyler)
'
' Description:
'   Runs the project's ConfigureFormStyler through Application.Run,
'   passing this styler. Not logged: "no such macro" (Word -2147352573,
'   Excel 1004, Access 2517) - the project has no hook - and a type
'   mismatch (13) - another project's hook, typed for its own styler,
'   found because that project is a loaded add-in. Any other failure (a
'   hook with the wrong parameters, say) is logged as a warning. An error
'   raised inside the hook never reaches here - VBA shows it itself - so
'   the hook handles its own (see Project hook in the banner).
'
' Usage:
'   RunProjectHook   ' from Class_Initialize
'=======================================================
Private Sub RunProjectHook()
    Const PROC_NAME As String = "RunProjectHook"
    Dim ErrNum As Long
    Dim ErrText As String

    On Error Resume Next
    Application.Run PROJECT_HOOK, Me
    ErrNum = Err.Number
    ErrText = Err.Description
    On Error GoTo 0
    Select Case ErrNum
    Case 0, 13, -2147352573, 1004, 2517   ' ran; another project's hook; no hook
    Case Else
        LogIt LOG_WARNING, PROC_NAME, _
            PROJECT_HOOK & " could not be run: Error " & ErrNum & ": " & ErrText & _
            " (expected: Public Sub " & PROJECT_HOOK & "(ByVal Styler As UserFormStyler))"
    End Select
End Sub


'=======================================================
' Sub: ShiftControls
' Purpose: Shift all controls down and grow the form
'
' Description:
'   Moves every control that sits directly on the form (not the
'   header icons) down by TopShift and adds TopShift to the form
'   height. Errors are logged through WriteLog.
'
' Parameters:
'   TopShift - points to shift. Required.
'
' Usage:
'   ShiftControls LineTop + LineHeight
'=======================================================
Private Sub ShiftControls(TopShift As Single)
    Const PROC_NAME As String = "ShiftControls"
    
    Dim t As Single
    Dim h As Single
    Dim IsImage As Boolean
'    Dim tMin As Single
    Dim HSpacing As Single
    Dim i As Long
    Dim Ctrl As Control
    Dim Parents As Variant
    
    On Error GoTo ErrorHandler
    
'    tMin = mFrm.InsideHeight + mFrm.Top
    
'    ' Process controls to hide/show
'    For i = LBound(Ctrls) To UBound(Ctrls)
'        Set Ctrl = Ctrls(i)
''        Ctrl.Visible = Not Hide
'        t = GetTop(Ctrl) + TopShift
'        If tMin > t Then tMin = t
'        If h < Ctrl.Height Then h = Ctrl.Height
'        HSpacing = IIf(Ctrl.Name Like "fra*", SETTINGS_FRAME_HSPACE, SETTINGS_OTHER_HSPACE)
'    Next i
'
    ' Adjust positions of other controls
    For Each Ctrl In mFrm.Controls
        IsImage = False
        For i = 1 To mImgIcons.Count
            IsImage = Ctrl.Name = mImgIcons(i).Name
            If IsImage Then Exit For
        Next
        If Not IsImage Then
            If Ctrl.Parent.Name = mObjFrm.Name Then
                Ctrl.Top = Ctrl.Top + TopShift
'            ElseIf Ctrl.Parent.Name = Ctrls(0).Parent.Name Then
'                Ctrl.Top = IIf(Hide, Ctrl.Top - h, Ctrl.Top + h)
            End If
        End If
    Next Ctrl
    
    ' Adjust form height
    mObjFrm.Height = mObjFrm.Height + TopShift

'    ' Adjust parent container heights
'    Parents = GetParents(Ctrls(0))
'    For i = 0 To UBound(Parents)
'        Parents(i).Height = IIf(Hide, Parents(i).Height - h, Parents(i).Height + h)
'    Next i
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: GetTop
' Purpose: Get absolute top position of control
'
' Description:
'   No caller at present (its use in ShiftControls is commented out).
'
' Parameters:
'   Ctrl - control to get the position of. Required.
'
' Returns:
'   Single - absolute top position including parent offsets
'
' Usage:
'   t = GetTop(Ctrl)
'=======================================================
Private Function GetTop(ByVal Ctrl As Variant) As Single
    Dim Parents As Variant
    Dim i As Long
    
    On Error Resume Next
    
    Parents = GetParents(Ctrl)
    GetTop = Ctrl.Top
    
    For i = 0 To UBound(Parents)
        GetTop = GetTop + Parents(i).Top
    Next i
End Function

'=======================================================
' Function: GetParents
' Purpose: Get array of parent containers for a control
'
' Parameters:
'   Ctrl - control to get the parents of. Required.
'
' Returns:
'   Variant - array of parent controls, innermost first
'
' Usage:
'   Parents = GetParents(Ctrl)
'=======================================================
Private Function GetParents(ByVal Ctrl As Variant) As Variant
    Dim Arr() As Control
    Dim i As Long
    
    On Error Resume Next
    
    ReDim Arr(0 To 0)
    
    Do While Ctrl.Parent.Name <> mFrm.Name
        ReDim Preserve Arr(0 To i)
        Set Arr(i) = Ctrl.Parent
        Set Ctrl = Ctrl.Parent
        i = i + 1
    Loop
    
    GetParents = Arr
End Function

'=======================================================
' END OF MODULE
'=======================================================

'=======================================================
' Sub: Class_Initialize
' Purpose: Set the icon defaults and run the project hook
'
' Description:
'   LogoIcon "Logo", HelpIcon "HelpVideo"; then the project's
'   ConfigureFormStyler, if it has one (RunProjectHook), so a form's own
'   settings, made after the styler exists, override the project's.
'
' Usage:
'   Private FormStyler As New UserFormStyler   ' runs on first use
'=======================================================
Private Sub Class_Initialize()
    mLogoIcon = DEFAULT_LOGO_ICON
    mHelpIcon = DEFAULT_HELP_ICON
    RunProjectHook
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Release the CtrlEvents collection when the styler is destroyed
'
' Usage:
'   Set FormStyler = Nothing   ' runs automatically
'=======================================================
Private Sub Class_Terminate()
'    Dim i As Long
'    For i = 1 To Evs.Count
'        Set Evs(i) = Nothing
'    Next
    Set Evs = Nothing
End Sub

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
