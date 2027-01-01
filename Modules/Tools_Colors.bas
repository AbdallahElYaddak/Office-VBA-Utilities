Attribute VB_Name = "Tools_Colors"
Option Explicit

'=======================================================
' Module: Tools_Colors
' Library: VBA-Utilities
' Purpose: Color conversion, components, luminance and Office dark-mode test
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.8
' Platforms: Windows (GetSysColor from user32.dll for system colors;
'             IsDarkModeSelected reads the registry through Tools_Reg)
'
' Description:
'   FullColor takes a color in any common form - a Long, a hex string
'   in RGB order (#RRGGBB or 0xRRGGBB, short forms padded) or a
'   negative system color such as vbButtonFace (&H8000000F) - and
'   returns a TypColor: red, green and blue components, the Long value,
'   the hex string in BGR and RGB order, the inverse color, a GDI+ ARGB
'   value and TooDark (perceived luminance, ITU-R BT.709 weights, under
'   COLOR_DARK_THRESHOLD - light text is wanted on it).
'   IsDarkModeSelected reads the Office UI theme from the registry and
'   says whether a dark theme is selected.
'   The other procedures are the conversion and extraction steps that
'   FullColor uses. System colors are resolved with GetSysColor
'   (user32.dll). A string VBA reads as a number, "&HRRGGBB" included,
'   is taken as a Long in BGR order, not as a web color.
'
' Usage:
'   Dim clr As TypColor
'   clr = FullColor("#FF5733")          ' web color, RGB order
'   clr = FullColor(vbButtonFace)       ' system color
'   clr = FullColor(RGB(0, 70, 127))    ' Long
'   If clr.TooDark Then lbl.ForeColor = vbWhite
'   If IsDarkModeSelected Then ...      ' Office Dark Gray / Black theme
'
' Module Variables:
'   None (constants only)
'
' Dependencies:
'   - Tools_Reg: GetReg (IsDarkModeSelected reads the UI Theme value)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any (Application.Version)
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
'   v2.7 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.6 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.5 - 26-10-20
'       * VBAColorToRGB's VBAColor is ByVal As Long (was an untyped ByRef).
'   v2.4 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v2.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v2.2 - 26-10-10
'       * NormalizeHexString always prefixes "&H"; "#123456" came back
'         "563412", which ToLongColor read as a decimal number.
'       * StripHexPrefix strips 0x / &H in any case. IsDarkModeSelected:
'         a missing or empty "UI Theme" is not dark (no type mismatch);
'         a non-numeric value is logged as a warning and is not dark.
'       * VBAColorToRGB's local array RGB renamed Components.
'   v2.1 - 26-10-08
'       * Docs: house banner (Library, Author, Platforms, Usage, Module
'         Variables), Dependencies corrected, procedure blocks completed.
'       * Logs through a private LogIt (Tools_Log optional); FullColor
'         used the old level name Error, other handlers called
'         WebHelpers.LogError with arguments in the wrong order.
'       * The COLOR_* / OFFICE_* constants are Private here; the module
'         no longer needs Global_Constants.
'       * FullColor: system colors had red and blue swapped.
'       * FullColor: every hex string such as "#FF5733" came back black.
'       * Comments only on TypColor's Long / Hex names and ToLongColor's
'         unreachable branch; neither changed.
'   v2.0 - Nov 2025
'       * Added comprehensive error handling
'       * Added function documentation
'       * Split CleanHex into single-purpose functions
'       * Added RGB extraction helper functions
'       * Added luminance calculation helpers
'       * Removed dead/commented code
'       * Used explicit Variant type declarations
'       * Constants moved to Global_Constants
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_Colors.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Colors"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Luminance weights (ITU-R BT.709) and the TooDark threshold: colors
' with luminance below it need light text. Declared here so the module stands alone.
Private Const COLOR_LUMA_RED As Double = 0.2126
Private Const COLOR_LUMA_GREEN As Double = 0.7152
Private Const COLOR_LUMA_BLUE As Double = 0.0722
Private Const COLOR_DARK_THRESHOLD As Long = 60

' Office "UI Theme" registry values that mean a dark theme
' (Office 2016+: 0 Colorful, 3 Dark Gray, 4 Black, 5 White;
'  Office 2013: 0 White, 1 Light Gray, 2 Dark Gray)
Private Const OFFICE_THEME_DARK_GRAY As Long = 3
Private Const OFFICE_THEME_BLACK As Long = 4
Private Const OFFICE_2013_DARK_GRAY As Long = 2

'=======================================================
' API DECLARATIONS
'=======================================================
#If VBA7 Then
Private Declare PtrSafe Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
#Else
Private Declare Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
#End If

'=======================================================
' TYPE DEFINITIONS
'=======================================================

'-------------------------------------------------------
' Type: TypColor
' Purpose: Comprehensive color information structure
'
' Members:
'   Red        - Red component (0-255)
'   Green      - Green component (0-255)
'   Blue       - Blue component (0-255)
'   Long       - Combined Long color value (BGR format)
'   GDIPlus    - GDI+ ARGB value, fully opaque (&HFF in the alpha byte)
'   Hex        - Hex string representation (BGR format, 6 digits)
'   FlippedHex - Hex string in RGB (web) order
'   Inverse    - Inverse color value (&HFFFFFF - Long)
'   TooDark    - True if luminance below threshold
'
'   Long and Hex are the established public interface: callers read
'   clr.Long and clr.Hex, so these members must not be renamed. Both
'   names are VBA built-ins (the Long type, the Hex function); a Type
'   member tolerates them, but never reuse either as a new identifier.
'
' Usage:
'   Dim clr As TypColor
'   clr = FullColor("#FF5733")
'   lbl.BackColor = clr.Long
'-------------------------------------------------------
Public Type TypColor
    Red As Long
    Green As Long
    Blue As Long
    Long As Long
    GDIPlus As Long
    Hex As String
    FlippedHex As String
    Inverse As Long
    TooDark As Boolean
End Type

'=======================================================
' PUBLIC FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: FullColor
' Purpose:  Converts any color input to a comprehensive TypColor structure
'
' Parameters:
'   Color - Variant: Color value as Long, Hex string (#RRGGBB, 0xRRGGBB),
'           or system color constant
'
' Description:
'   A negative number is a system color: VBAColorToRGB resolves it
'   through GetSysColor. Anything else goes through ToLongColor (Long,
'   numeric string or hex string). An empty Color returns an all-zero
'   TypColor at once.
'
' Returns:
'   TypColor - Structure containing All color information:
'              RGB components, hex string, inverse, darkness flag
'
' Error Handling:
'   Returns black color (0) on any error, logged through LogIt
'
' Usage:
'   Dim clr As TypColor
'   clr = FullColor("#FF5733")
'   Debug.Print "Red:", clr.Red, "Too Dark:", clr.TooDark
'
'   clr = FullColor(16711680)  ' Blue in Long format
'   Debug.Print "Hex:", clr.Hex
'
'   clr = FullColor(vbButtonFace)  ' system color
'-------------------------------------------------------
Public Function FullColor(ByVal Color As Variant) As TypColor
    
    On Error GoTo ErrorHandler
    
    Dim LngColor As Long
    Dim IsSystemColor As Boolean
    If Len(Color) = 0 Then Exit Function
    ' Only a number can be a system color: "#FF5733" < 0 would be a
    ' type mismatch, which sent every hex string to the handler (black)
    If IsNumeric(Color) Then IsSystemColor = (CDbl(Color) < 0)
    If IsSystemColor Then
        Dim RGBArr As Variant
        RGBArr = VBAColorToRGB(Color)
        ' VBAColorToRGB returns (1) red, (2) green, (3) blue
        LngColor = RGB(RGBArr(1), RGBArr(2), RGBArr(3))
    Else
        ' Convert input to Long color value
        LngColor = ToLongColor(Color)
        'RGBArr = VBAColorToRGB(LngColor)
    End If
    ' Populate All color structure members
    With FullColor
        .Long = LngColor
        .Hex = FormatColorToHex(LngColor)
        .Red = ExtractRedComponent(LngColor)
        .Green = ExtractGreenComponent(LngColor)
        .Blue = ExtractBlueComponent(LngColor)
        .Inverse = CalculateInverseColor(LngColor)
        .TooDark = IsColorTooDark(.Red, .Green, .Blue)
        .FlippedHex = SwapRGBToBGR(.Hex)
        .GDIPlus = &HFF000000 Or (.Red * &H10000) Or (.Green * &H100) Or .Blue
    End With
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "FullColor", "Error " & Err.Number & ": " & Err.Description
    
    ' Return default black color on error
    With FullColor
        .Long = 0
        .Hex = "000000"
        .Red = 0
        .Green = 0
        .Blue = 0
        .Inverse = &HFFFFFF
        .TooDark = True
    End With
End Function

'-------------------------------------------------------
' Function: IsDarkModeSelected
' Purpose:  Detects if Office dark mode theme is currently selected
'
' Parameters:
'   None
'
' Returns:
'   Boolean - True if dark mode (Dark Gray, Black, or Office 2013 Dark)
'             is selected, False otherwise
'
' Notes:
'   Office 2016+ theme values:
'     0 = Colorful, 3 = Dark Gray, 4 = Black, 5 = White
'   Office 2013 theme values:
'     0 = White, 1 = Light Grey, 2 = Dark Grey
'
' Registry Location:
'   HKEY_CURRENT_USER\Software\Microsoft\Office\{Version}\Common\UI Theme
'
'   A missing or empty value (GetReg returns "") means the default
'   theme: False, nothing logged. A value that is not a number is
'   logged as a warning and gives False; any other error is logged
'   and gives False.
'
' Usage:
'   If IsDarkModeSelected Then lbl.ForeColor = vbWhite
'-------------------------------------------------------
Public Function IsDarkModeSelected() As Boolean
    
    On Error GoTo ErrorHandler
    
    Dim LngTheme As Long
    Dim StrRegPath As String
    Dim VarTheme As Variant

    ' Build registry Path for current Office version
    StrRegPath = "HKEY_CURRENT_USER\Software\Microsoft\Office\" & _
        Application.Version & "\Common"

    ' Read theme value from registry. GetReg returns "" when the value
    ' is missing: that is the default theme, not dark, and no error
    VarTheme = GetReg("UI Theme", StrRegPath)
    If Not IsNumeric(VarTheme) Then
        If Len(VarTheme) > 0 Then
            LogIt LOG_WARNING, "IsDarkModeSelected", _
                "UI Theme value is not a number: '" & VarTheme & "'"
        End If
        IsDarkModeSelected = False
        Exit Function
    End If
    LngTheme = CLng(VarTheme)

    ' Check for dark theme values
    Select Case LngTheme
        Case OFFICE_2013_DARK_GRAY, OFFICE_THEME_DARK_GRAY, OFFICE_THEME_BLACK
            IsDarkModeSelected = True
        Case Else
            IsDarkModeSelected = False
    End Select
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "IsDarkModeSelected", "Error " & Err.Number & ": " & Err.Description
    IsDarkModeSelected = False
End Function

'=======================================================
' COLOR CONVERSION FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: ToLongColor
' Purpose:  Converts any color input to a Long color value
'
' Parameters:
'   Color - Variant: Color as Long, Hex string, or system color
'
' Returns:
'   Long - Color value in VBA Long format (BGR)
'
' Notes:
'   - Handles hex strings with #, 0x, or &H prefixes
'   - Resolves negative values as system colors
'   - That negative branch is unreachable from FullColor, its only
'     caller: FullColor sends every negative number to VBAColorToRGB,
'     and a hex string normalised here is 6 digits, never negative.
'     Kept as it is.
'   - Returns 0 on error.
'
' Usage:
'   LngColor = ToLongColor("#FF5733")   ' &H3357FF
'-------------------------------------------------------
Private Function ToLongColor(ByVal Color As Variant) As Long
    
    On Error GoTo ErrorHandler
    
    Dim LngResult As Long
    
    ' Convert string colors to numeric
    If Not IsNumeric(Color) Then
        Color = NormalizeHexString(CStr(Color))
    End If
    
    ' Convert to Long
    LngResult = CLng(Color)
    
    ' Handle system colors (negative values)
    If LngResult < 0 Then
        LngResult = GetSysColor(CLng("&H" & Right$(Hex(LngResult), 6)))
    End If
    
    ToLongColor = LngResult
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "ToLongColor", "Error " & Err.Number & ": " & Err.Description
    ToLongColor = 0
End Function

'-------------------------------------------------------
' Function: VBAColorToRGB
' Purpose:  Resolve a system color to its red, green and blue components
'
' Description:
'   Masks the system color index out of VBAColor (its low byte), asks
'   GetSysColor for the current color and splits it into components.
'   Meant for system colors (&H800000xx); any other value is read by
'   its low byte as a system color index too.
'
' Parameters:
'   VBAColor - system color constant, e.g. vbButtonFace. Required.
'
' Returns:
'   Variant - Long array (1 To 3): (1) red, (2) green, (3) blue, 0-255
'
' Usage:
'   Dim c As Variant
'   c = VBAColorToRGB(vbButtonFace)
'   LngColor = RGB(c(1), c(2), c(3))
'-------------------------------------------------------
Function VBAColorToRGB(ByVal VBAColor As Long) As Variant
    Dim SystemColor As Long
    Dim RgbColor As Long
    Dim Components(1 To 3) As Long
    '    Dim Red As Byte
    '    Dim Green As Byte
    '    Dim Blue As Byte

    ' The &H8000000F& constant needs to be "masked" to get the system color index.
    ' The '&HFF' part isolates the lower byte which contains the index.
    SystemColor = GetSysColor(VBAColor And &HFF&) '(&H8000000F And &HFF&)

    ' Extract the individual RGB components from the returned Long value
    Components(1) = SystemColor And &HFF
    Components(2) = (SystemColor And &HFF00&) \ &H100
    Components(3) = (SystemColor And &HFF0000) \ &H10000
    VBAColorToRGB = Components
    '    MsgBox VBAColor & " To RGB: " & Red & ", " & Green & ", " & Blue
End Function

'-------------------------------------------------------
' Function: FormatColorToHex
' Purpose:  Converts a Long color value to a hex string
'
' Parameters:
'   LongColor - Long: Color value in BGR format
'
' Returns:
'   String - hex string of at least 6 characters (BGR order), or
'            "000000" on error
'
' Usage:
'   FormatColorToHex(255) returns "0000FF" (red: the low byte prints last)
'   FormatColorToHex(&HFF0000) returns "FF0000" (blue)
'-------------------------------------------------------
Function FormatColorToHex(ByVal LongColor As Long) As String
    
    On Error GoTo ErrorHandler
    
    Dim StrHex As String
    
    StrHex = Hex(LongColor)
    
    ' Pad to 6 characters with leading Repeat
    Do While Len(StrHex) < 6
        StrHex = "0" & StrHex
    Loop
    
    FormatColorToHex = StrHex
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "FormatColorToHex", "Error " & Err.Number & ": " & Err.Description
    FormatColorToHex = "000000"
End Function

'=======================================================
' HEX STRING PROCESSING FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: NormalizeHexString
' Purpose:  Converts any hex color string to VBA-compatible format
'
' Parameters:
'   HexColor - String: Hex color with any common prefix
'
' Returns:
'   String - Normalized hex string with &H prefix
'
' Notes:
'   Combines StripHexPrefix, PadHexToSixDigits, and SwapRGBToBGR, then
'   always puts "&H" in front, so ToLongColor's CLng reads the digits
'   as hex even when they are all 0-9 ("563412" alone would be read
'   as a decimal number).
'   Returns "&H000000" on error.
'
' Usage:
'   NormalizeHexString("#FF5733") returns "&H3357FF"
'   NormalizeHexString("#123456") returns "&H563412"
'-------------------------------------------------------
Private Function NormalizeHexString(ByVal HexColor As String) As String
    
    On Error GoTo ErrorHandler
    
    Dim StrClean As String
    
    ' Step 1: Remove any prefix
    StrClean = StripHexPrefix(HexColor)
    
    ' Step 2: Pad to 6 digits
    StrClean = PadHexToSixDigits(StrClean)
    
    ' Step 3: Swap RGB to BGR for VBA
    StrClean = SwapRGBToBGR(StrClean)
    
    ' Step 4: Add the VBA hex prefix - always: digits that are all 0-9
    ' would otherwise be read as a decimal number
    StrClean = "&H" & StrClean

    NormalizeHexString = StrClean
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "NormalizeHexString", "Error " & Err.Number & ": " & Err.Description
    NormalizeHexString = "&H000000"
End Function

'-------------------------------------------------------
' Function: StripHexPrefix
' Purpose:  Removes common hex prefixes from a color string
'
' Parameters:
'   HexColor - String: Hex color possibly with #, 0x, or &H prefix
'
' Returns:
'   String - Hex digits only, no prefix
'
' Notes:
'   The 0x and &H prefixes are matched in any case (0x, 0X, &h, &H).
'   Returns "" for an empty string or on error.
'
' Usage:
'   StripHexPrefix("#FF5733") returns "FF5733"
'   StripHexPrefix("0xFF5733") returns "FF5733"
'   StripHexPrefix("0XFF5733") returns "FF5733"
'   StripHexPrefix("&hFF5733") returns "FF5733"
'-------------------------------------------------------
Private Function StripHexPrefix(ByVal HexColor As String) As String
    
    On Error GoTo ErrorHandler
    
    ' Handle empty string
    If Len(HexColor) = 0 Then
        StripHexPrefix = ""
        Exit Function
    End If
    
    ' Remove # prefix
    If Left$(HexColor, 1) = "#" Then
        HexColor = Mid$(HexColor, 2)
        ' Remove 0x prefix (any case)
    ElseIf Len(HexColor) >= 2 And UCase$(Left$(HexColor, 2)) = "0X" Then
        HexColor = Mid$(HexColor, 3)
        ' Remove &H prefix (any case)
    ElseIf Len(HexColor) >= 2 And UCase$(Left$(HexColor, 2)) = "&H" Then
        HexColor = Mid$(HexColor, 3)
    End If
    
    StripHexPrefix = HexColor
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "StripHexPrefix", "Error " & Err.Number & ": " & Err.Description
    StripHexPrefix = ""
End Function

'-------------------------------------------------------
' Function: PadHexToSixDigits
' Purpose:  Pads a hex color string to exactly 6 digits
'
' Parameters:
'   HexColor - String: Hex color string (1-6 characters)
'
' Returns:
'   String - 6-character hex string, padded with trailing Repeat
'
' Notes:
'   Longer strings are cut to their first 6 characters.
'   Returns "000000" on error.
'
' Usage:
'   PadHexToSixDigits("F00") returns "F00000"
'   PadHexToSixDigits("FF5733") returns "FF5733"
'-------------------------------------------------------
Private Function PadHexToSixDigits(ByVal HexColor As String) As String
    
    On Error GoTo ErrorHandler
    
    ' Pad with trailing Repeat until 6 characters
    Do While Len(HexColor) < 6
        HexColor = HexColor & "0"
    Loop
    
    ' Truncate if longer than 6
    If Len(HexColor) > 6 Then
        HexColor = Left$(HexColor, 6)
    End If
    
    PadHexToSixDigits = HexColor
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "PadHexToSixDigits", "Error " & Err.Number & ": " & Err.Description
    PadHexToSixDigits = "000000"
End Function

'-------------------------------------------------------
' Function: SwapRGBToBGR
' Purpose:  Converts RGB byte order to BGR byte order for VBA
'
' Parameters:
'   HexColor - String: 6-character hex string in RGB order
'
' Returns:
'   String - 6-character hex string in BGR order
'
' Notes:
'   VBA stores colors as Long in BGR format (Blue-Green-Red)
'   Web colors are typically RGB format (Red-Green-Blue)
'
'   The swap is symmetric, so it also turns BGR back into RGB.
'   Returns "000000" on error.
'
' Usage:
'   SwapRGBToBGR("FF5733") returns "3357FF"
'   (Red=FF, Green=57, Blue=33) -> (Blue=33, Green=57, Red=FF)
'-------------------------------------------------------
Private Function SwapRGBToBGR(ByVal HexColor As String) As String
    
    On Error GoTo ErrorHandler
    
    ' Ensure 6 characters
    If Len(HexColor) < 6 Then
        HexColor = PadHexToSixDigits(HexColor)
    End If
    
    ' Swap: RRGGBB -> BBGGRR
    ' Positions: 1-2=RR, 3-4=GG, 5-6=BB
    ' Result:    5-6=BB, 3-4=GG, 1-2=RR
    SwapRGBToBGR = Right$(HexColor, 2) & Mid$(HexColor, 3, 2) & Left$(HexColor, 2)
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "SwapRGBToBGR", "Error " & Err.Number & ": " & Err.Description
    SwapRGBToBGR = "000000"
End Function

'=======================================================
' RGB COMPONENT EXTRACTION FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: ExtractRedComponent
' Purpose:  Extracts the red component from a Long color
'
' Parameters:
'   LongColor - Long: Color value in BGR format
'
' Returns:
'   Long - Red component value (0-255)
'
' Notes:
'   In VBA Long format, Red is in the lowest byte (bits 0-7)
'   Returns 0 on error.
'
' Usage:
'   ExtractRedComponent(RGB(10, 20, 30)) returns 10
'-------------------------------------------------------
Private Function ExtractRedComponent(ByVal LongColor As Long) As Long
    
    On Error GoTo ErrorHandler
    
    ExtractRedComponent = LongColor And &HFF
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "ExtractRedComponent", "Error " & Err.Number & ": " & Err.Description
    ExtractRedComponent = 0
End Function

'-------------------------------------------------------
' Function: ExtractGreenComponent
' Purpose:  Extracts the green component from a Long color
'
' Parameters:
'   LongColor - Long: Color value in BGR format
'
' Returns:
'   Long - Green component value (0-255)
'
' Notes:
'   In VBA Long format, Green is in the second byte (bits 8-15)
'   Returns 0 on error.
'
' Usage:
'   ExtractGreenComponent(RGB(10, 20, 30)) returns 20
'-------------------------------------------------------
Private Function ExtractGreenComponent(ByVal LongColor As Long) As Long
    
    On Error GoTo ErrorHandler
    
    ExtractGreenComponent = (LongColor \ &H100&) And &HFF&
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "ExtractGreenComponent", "Error " & Err.Number & ": " & Err.Description
    ExtractGreenComponent = 0
End Function

'-------------------------------------------------------
' Function: ExtractBlueComponent
' Purpose:  Extracts the blue component from a Long color
'
' Parameters:
'   LongColor - Long: Color value in BGR format
'
' Returns:
'   Long - Blue component value (0-255)
'
' Notes:
'   In VBA Long format, Blue is in the third byte (bits 16-23)
'   Returns 0 on error.
'
' Usage:
'   ExtractBlueComponent(RGB(10, 20, 30)) returns 30
'-------------------------------------------------------
Private Function ExtractBlueComponent(ByVal LongColor As Long) As Long
    
    On Error GoTo ErrorHandler
    
    ExtractBlueComponent = (LongColor \ &H10000) And &HFF&
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "ExtractBlueComponent", "Error " & Err.Number & ": " & Err.Description
    ExtractBlueComponent = 0
End Function

'=======================================================
' COLOR CALCULATION FUNCTIONS
'=======================================================

'-------------------------------------------------------
' Function: CalculateInverseColor
' Purpose:  Calculates the inverse (complementary) color
'
' Parameters:
'   LongColor - Long: Original color value
'
' Returns:
'   Long - Inverse color value
'
' Notes:
'   Inverse is calculated by subtracting from white (&HFFFFFF)
'   Returns &HFFFFFF on error.
'
' Usage:
'   CalculateInverseColor(vbBlack) returns &HFFFFFF (white)
'-------------------------------------------------------
Private Function CalculateInverseColor(ByVal LongColor As Long) As Long
    
    On Error GoTo ErrorHandler
    
    CalculateInverseColor = &HFFFFFF - LongColor
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "CalculateInverseColor", "Error " & Err.Number & ": " & Err.Description
    CalculateInverseColor = &HFFFFFF
End Function

'-------------------------------------------------------
' Function: CalculateLuminance
' Purpose:  Calculates the perceived luminance of a color
'
' Parameters:
'   Red   - Long: Red component (0-255)
'   Green - Long: Green component (0-255)
'   Blue  - Long: Blue component (0-255)
'
' Returns:
'   Double - Luminance value (0-255 scale)
'
' Notes:
'   Uses ITU-R BT.709 coefficients for perceived brightness:
'   - Red:   0.2126 (humans are less sensitive to red)
'   - Green: 0.7152 (humans are most sensitive to green)
'   - Blue:  0.0722 (humans are least sensitive to blue)
'
' Reference:
'   https://en.wikipedia.org/wiki/Relative_luminance
'
'   Returns 0 on error.
'
' Usage:
'   CalculateLuminance(255, 255, 255) returns 255 (white)
'-------------------------------------------------------
Private Function CalculateLuminance(ByVal Red As Long, _
    ByVal Green As Long, _
    ByVal Blue As Long) As Double
    
    On Error GoTo ErrorHandler
    
    CalculateLuminance = (COLOR_LUMA_RED * Red) + _
        (COLOR_LUMA_GREEN * Green) + _
        (COLOR_LUMA_BLUE * Blue)
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "CalculateLuminance", "Error " & Err.Number & ": " & Err.Description
    CalculateLuminance = 0
End Function

'-------------------------------------------------------
' Function: IsColorTooDark
' Purpose:  Determines if a color is too dark for readable text
'
' Parameters:
'   Red   - Long: Red component (0-255)
'   Green - Long: Green component (0-255)
'   Blue  - Long: Blue component (0-255)
'
' Returns:
'   Boolean - True if luminance is below threshold (too dark)
'
' Notes:
'   Uses COLOR_DARK_THRESHOLD constant (default 60)
'   Useful for determining if white text should be used on a background
'   Returns True on error.
'
' Usage:
'   If IsColorTooDark(0, 70, 127) Then lbl.ForeColor = vbWhite
'-------------------------------------------------------
Private Function IsColorTooDark(ByVal Red As Long, _
    ByVal Green As Long, _
    ByVal Blue As Long) As Boolean
    
    On Error GoTo ErrorHandler
    
    IsColorTooDark = CalculateLuminance(Red, Green, Blue) < COLOR_DARK_THRESHOLD
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "IsColorTooDark", "Error " & Err.Number & ": " & Err.Description
    IsColorTooDark = True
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

'=======================================================
' END OF MODULE
'=======================================================



