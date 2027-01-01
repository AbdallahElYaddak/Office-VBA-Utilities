Attribute VB_Name = "Tools_Rounding"
Option Explicit

'===============================================================================
' Module: Tools_Rounding
' Library: VBA-Utilities
' Purpose: Mathematical rounding utility functions
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.3
' Platforms: Windows, Mac (untested)
'
' Description:
'   Provides various rounding methods for numeric calculations including:
'   - RndDown: Round down (Int, toward negative infinity)
'   - RndUp: Round up, away from zero, like Excel's ROUNDUP (a value
'     already on a whole unit is left alone)
'   - RoundUpx/RoundDownx: Round to a multiple of X
'   - Rndx: Configurable rounding with custom midpoint threshold; with
'     the default midpoint a half rounds away from zero (3.45 -> 3.5)
'   RndUp and Rndx work on the number's decimal digits (Decimal subtype,
'   or the digits CStr writes), so binary fractions do not tip them:
'   RndUp(2.3, 1) is 2.3, not 2.4. Rndx reads those digits with the
'   system decimal separator.
'   - Repeat: Generate repeated character strings
'   Invalid input returns the #VALUE! error value (CVErr 2015), which
'   Excel shows as #VALUE! when a function is used in a cell.
'
' Usage:
'   x = RndDown(3.789, 2)        ' 3.78
'   x = RndUp(3.781, 2)          ' 3.79
'   x = RoundUpx(23, 10)         ' 30
'   x = RoundDownx(27, 5)        ' 25
'   x = Rndx(3.46, 1)            ' 3.5
'   s = Repeat(3, "Xy")          ' "XyXyXy"
'
' Dependencies:
'   None
'   - Host: Any
'
' Change Log:
'   v2.3 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.2 - 26-10-10
'       * NormalizeScientificNotation / BuildDecimalString expand E
'         notation correctly, negatives included ("-1.5E-3" gave
'         "0.0-15"); KNOWN BUG notes updated.
'       * Repeat's parameter Str renamed RepeatText; unused decimalPos
'         removed from ExtractBaseValue and ExtractComparisonDigits.
'       * RndUp rounds away from zero like ROUNDUP: RndUp(3, 0) is 3 (was
'         4), RndUp(-3.7, 0) is -4 (was -3), RndUp(2.3, 1) is 2.3. So
'         RoundUpx(110, 10) is 110 (was 120). ROUND_UP_FACTOR removed.
'       * Rndx's default midpoint rounds a half away from zero
'         (Rndx(3.45, 1) was 3.4); custom midpoint rewritten, fixing
'         negative Digits and numbers (Rndx(-3.47, 1, 4) gave -3.3).
'         CalculateRoundingPosition, ExtractBaseValue and
'         ExtractComparisonDigits take the digit string and kept count.
'       * System decimal separator (new SystemDecimalSeparator) used;
'         DECIMAL_CHAR removed.
'   v2.1 - 26-10-08
'       * Docs only: house banner and Usage blocks; KNOWN BUG notes in
'         RndUp, RoundUpx, NormalizeScientificNotation,
'         BuildDecimalString; RndDown's block corrected (Int rounds
'         toward negative infinity). No code changed.
'   v2.0 - 2025-11-30
'       * Added comprehensive error handling
'       * Split complex functions into single-purpose helpers
'       * Improved variable naming for clarity
'       * Added module and function documentation
'       * Documented magic numbers with constants
'   v1.0 - 2025-01-22
'       * Original version
'   Full wording and older entries: ChangeLogs/Tools_Rounding.txt (VBA-Utilities repo)
'===============================================================================

'===============================================================================
' MODULE-LEVEL CONSTANTS
'===============================================================================

' Excel error value constant for #VALUE! errors
' Used when input validation fails or unexpected errors occur
Private Const XL_ERR_VALUE As Long = 2015

' Scaled values this large have no digit left to round: a Double holds
' about 15 significant digits, all of them at or above the unit here
Private Const MAX_SCALED As Double = 1E+15

' Default midpoint value for standard rounding (0.5 rounds up)
Private Const DEFAULT_MIDPOINT As Integer = 5

' Scientific notation indicator character
Private Const SCIENTIFIC_NOTATION_CHAR As String = "E"

'===============================================================================
' PUBLIC FUNCTIONS
'===============================================================================

'-------------------------------------------------------------------------------
' Function: RndDown
' Purpose: Round a number down to specified decimal places
'
' Parameters:
'   Amount - The number to round (Variant to handle errors gracefully)
'   Digits - Number of decimal places to round to (default 0 for whole number)
'
' Returns:
'   Variant - Rounded value, or #VALUE! error if input is non-numeric
'
' Notes:
'   Int rounds toward negative infinity, so a negative number moves
'   away from zero: -3.789 becomes -3.79, not -3.78.
'
' Usage:
'   RndDown(3.789, 2) = 3.78
'   RndDown(3.789, 0) = 3
'   RndDown(-3.789, 2) = -3.79 (toward negative infinity)
'-------------------------------------------------------------------------------
Function RndDown(Amount As Variant, Optional Digits As Integer = 0) As Variant
    On Error GoTo ErrorHandler
    
    ' Validate input is numeric
    If Not IsNumeric(Amount) Then
        RndDown = CVErr(XL_ERR_VALUE)
        Exit Function
    End If
    
    ' Calculate the multiplier based on decimal places
    Dim Multiplier As Double
    Multiplier = 10 ^ Digits
    
    ' Apply floor function: Int truncates toward negative infinity
    RndDown = Int(Amount * Multiplier) / Multiplier
    Exit Function
    
ErrorHandler:
    RndDown = CVErr(XL_ERR_VALUE)
End Function

'-------------------------------------------------------------------------------
' Function: RndUp
' Purpose: Round a number up (away from zero) to specified decimal places
'
' Parameters:
'   Amount - The number to round (Variant to handle errors gracefully)
'   Digits - Number of decimal places to round to (default 0 for whole number)
'
' Returns:
'   Variant - Rounded value, or #VALUE! error if input is non-numeric
'
' Notes:
'   Works like Excel's ROUNDUP: a value already on a whole unit at Digits
'   is left alone, anything past it goes one unit further from zero
'   (so a negative number goes down). The value is scaled as a Decimal
'   (CDec keeps 15 significant digits), so a binary fraction such as
'   2.3 (stored as 2.2999...) is not pushed up a unit. A negative Digits
'   rounds to tens, hundreds... A value whose scaled size reaches
'   MAX_SCALED has no digit left to round and is returned unchanged.
'
' Usage:
'   RndUp(3.781, 2) = 3.79
'   RndUp(3.14159, 2) = 3.15
'   RndUp(4, 0) = 4
'   RndUp(4.1, 0) = 5
'   RndUp(-3.7, 0) = -4
'   RndUp(2.3, 1) = 2.3
'   RndUp(1234, -2) = 1300
'-------------------------------------------------------------------------------
Function RndUp(Amount As Variant, Optional Digits As Integer = 0) As Variant
    On Error GoTo ErrorHandler

    ' Validate input is numeric
    If Not IsNumeric(Amount) Then
        RndUp = CVErr(XL_ERR_VALUE)
        Exit Function
    End If

    ' Too large to have a digit below the rounding position
    If Abs(CDbl(Amount)) * 10 ^ Digits >= MAX_SCALED Then
        RndUp = CDbl(Amount)
        Exit Function
    End If

    ' Scale as a Decimal so the decimal digits are exact
    Dim Multiplier As Variant
    Dim Scaled As Variant
    Dim Whole As Variant
    Multiplier = CDec(10 ^ Digits)
    Scaled = CDec(Amount) * Multiplier

    ' Drop the fraction toward zero, then go one unit away from zero
    ' when anything was dropped
    Whole = Fix(Scaled)
    If Whole <> Scaled Then Whole = Whole + Sgn(Scaled)

    RndUp = CDbl(Whole / Multiplier)
    Exit Function
    
ErrorHandler:
    RndUp = CVErr(XL_ERR_VALUE)
End Function

'-------------------------------------------------------------------------------
' Function: RoundUpx
' Purpose: Round a number up to the nearest multiple of X
'
' Parameters:
'   n - The number to round
'   X - The multiple to round to (default 10)
'
' Returns:
'   Single - The number rounded up to the nearest multiple of X (0 on
'            error, e.g. X = 0)
'
' Notes:
'   Calls RndUp(n / X), so it rounds away from zero: an exact multiple
'   stays, a negative number goes to the next multiple below.
'
' Usage:
'   RoundUpx(23, 10) = 30
'   RoundUpx(23, 5) = 25
'   RoundUpx(100, 10) = 100
'   RoundUpx(101, 10) = 110
'   RoundUpx(-101, 10) = -110
'
' Entry Point: Yes (callable from ribbon/UI)
'-------------------------------------------------------------------------------
'@EntryPoint
Function RoundUpx(n As Single, Optional x As Long = 10) As Single
    On Error GoTo ErrorHandler
    
    ' Divide by X, round up, then multiply by X
    RoundUpx = RndUp(n / x) * x
    Exit Function
    
ErrorHandler:
    RoundUpx = 0
End Function

'-------------------------------------------------------------------------------
' Function: RoundDownx
' Purpose: Round a number down to the nearest multiple of X
'
' Parameters:
'   n - The number to round
'   X - The multiple to round to (default 10)
'
' Returns:
'   Single - The number rounded down to the nearest multiple of X
'
' Usage:
'   RoundDownx(27, 10) = 20
'   RoundDownx(27, 5) = 25
'   RoundDownx(100, 10) = 100
'
' Entry Point: Yes (callable from ribbon/UI)
'-------------------------------------------------------------------------------
'@EntryPoint
Function RoundDownx(n As Single, Optional x As Long = 10) As Single
    On Error GoTo ErrorHandler
    
    ' Divide by X, round down, then multiply by X
    RoundDownx = RndDown(n / x) * x
    Exit Function
    
ErrorHandler:
    RoundDownx = 0
End Function

'-------------------------------------------------------------------------------
' Function: Rndx
' Purpose: Round a number with configurable midpoint threshold
'
' Parameters:
'   Amount - The number to round
'   Digits - Number of decimal places to round to (default 0)
'   MidNum - The midpoint threshold for rounding up (default 5). The
'            first Len(MidNum) digits past the rounding position are
'            read as a number: >= MidNum rounds away from zero, less
'            rounds toward zero. 5 is ordinary rounding with a half
'            going away from zero; 25 compares two digits.
'
' Returns:
'   Variant - Rounded value (Double), or #VALUE! on error
'
' Usage:
'   Rndx(3.45, 1, 5) = 3.5   (a half rounds away from zero)
'   Rndx(-3.45, 1) = -3.5
'   Rndx(3.44, 1, 5) = 3.4
'   Rndx(3.43, 1, 4) = 3.4   (digit 3 < 4)
'   Rndx(3.44, 1, 4) = 3.5   (digit 4 >= 4)
'   Rndx(3.47, 1, 4) = 3.5   (digit 7 >= 4)
'   Rndx(3.425, 1, 25) = 3.5 (digits 25 >= 25)
'   Rndx(345, -1) = 350
'
' Notes:
'   - Works on the digits CStr writes (15 significant), read with the
'     system decimal separator, so 3.45 is a half although the Double
'     holds 3.4500000000000002
'   - Handles scientific notation (e.g., 1.5E+10, or 1E-05, which is how
'     CStr writes 0.00001): NormalizeScientificNotation expands it first
'   - When MidNum=5, ApplyStandardRounding scales as a Decimal
'   - When MidNum<>5, ApplyCustomMidpointRounding compares digits
'
' Entry Point: Yes (callable from ribbon/UI)
'-------------------------------------------------------------------------------
'@EntryPoint
Function Rndx(Amount As Double, Optional Digits As Integer = 0, Optional MidNum As Integer = 5) As Variant
    On Error GoTo ErrorHandler
    
    ' Validate input is numeric
    If Not IsNumeric(Amount) Then
        Rndx = CVErr(XL_ERR_VALUE)
        Exit Function
    End If
    
    ' Convert to string and normalize scientific notation if present
    Dim NormalizedStr As String
    NormalizedStr = NormalizeScientificNotation(CStr(Amount))
    
    ' Apply appropriate rounding method
    If MidNum = DEFAULT_MIDPOINT Then
        ' Use standard VBA rounding for efficiency
        Rndx = ApplyStandardRounding(NormalizedStr, Digits)
    Else
        ' Use custom midpoint rounding logic
        Rndx = ApplyCustomMidpointRounding(NormalizedStr, Digits, MidNum)
    End If
    Exit Function
    
ErrorHandler:
    Rndx = CVErr(XL_ERR_VALUE)
End Function

'-------------------------------------------------------------------------------
' Function: Repeat
' Purpose: Generate a string of repeated characters
'
' Parameters:
'   n          - Number of repetitions
'   RepeatText - Text to repeat (default "0")
'
' Returns:
'   String - A string containing n repetitions of RepeatText
'
' Usage:
'   Repeat(5) = "00000"
'   Repeat(3, "Xy") = "XyXyXy"
'   Repeat(0) = ""
'-------------------------------------------------------------------------------
Function Repeat(n As Long, Optional RepeatText As String = "0") As String
    On Error GoTo ErrorHandler
    
    ' Handle edge case of non-positive count
    If n <= 0 Then
        Repeat = vbNullString
        Exit Function
    End If
    
    ' Create string of spaces, then replace with desired character
    Repeat = Replace(Space$(n), " ", RepeatText)
    Exit Function
    
ErrorHandler:
    Repeat = vbNullString
End Function

'===============================================================================
' PRIVATE HELPER FUNCTIONS
'===============================================================================

'-------------------------------------------------------------------------------
' Function: NormalizeScientificNotation
' Purpose: Convert scientific notation string to standard decimal format
'
' Parameters:
'   NumStr - String representation of a number (may contain E notation)
'
' Returns:
'   String - Number in standard decimal format without E notation
'
' Notes:
'   The mantissa's sign is set aside and put back in front of the
'   result. Its digits before the point (all of them when it has no
'   point) plus the exponent give the digits before the point in the
'   result, which BuildDecimalString lays out. CStr writes small and
'   large Doubles this way (CStr(0.00001) is "1E-05"), which is why
'   Rndx calls this. A string that cannot be read is returned as it is.
'   The point is the system decimal separator (SystemDecimalSeparator);
'   the examples below are for a "." system.
'
' Usage:
'   NormalizeScientificNotation("1.5E+3")    = "1500"
'   NormalizeScientificNotation("1.2345E+2") = "123.45"
'   NormalizeScientificNotation("1E-3")      = "0.001"
'   NormalizeScientificNotation("-1.5E-3")   = "-0.0015"
'   NormalizeScientificNotation("123.45")    = "123.45" (unchanged)
'-------------------------------------------------------------------------------
Private Function NormalizeScientificNotation(ByVal NumStr As String) As String
    On Error GoTo ErrorHandler

    ' Find position of scientific notation indicator
    Dim ExpPosition As Long
    ExpPosition = InStr(NumStr, SCIENTIFIC_NOTATION_CHAR)

    ' If no scientific notation, return as-is
    If ExpPosition = 0 Then
        NormalizeScientificNotation = NumStr
        Exit Function
    End If

    ' Extract exponent value
    Dim ExponentValue As Long
    ExponentValue = CLng(Right$(NumStr, Len(NumStr) - ExpPosition))

    ' Extract mantissa (part before E)
    Dim Mantissa As String
    Mantissa = Left$(NumStr, ExpPosition - 1)

    ' Set the sign aside; it goes back in front of the result
    Dim SignStr As String
    If Left$(Mantissa, 1) = "-" Or Left$(Mantissa, 1) = "+" Then
        If Left$(Mantissa, 1) = "-" Then SignStr = "-"
        Mantissa = Mid$(Mantissa, 2)
    End If

    ' Count the digits before the decimal point (all of them when the
    ' mantissa has no point)
    Dim IntDigits As Long
    IntDigits = InStr(Mantissa, SystemDecimalSeparator()) - 1
    If IntDigits < 0 Then IntDigits = Len(Mantissa)

    ' Digits before the point once the exponent is applied
    Dim NewDecimalPos As Long
    NewDecimalPos = IntDigits + ExponentValue

    ' Remove existing decimal point
    Mantissa = Replace(Mantissa, SystemDecimalSeparator(), vbNullString)

    ' Build result string based on new decimal position
    NormalizeScientificNotation = SignStr & BuildDecimalString(Mantissa, NewDecimalPos)
    Exit Function
    
ErrorHandler:
    NormalizeScientificNotation = NumStr
End Function

'-------------------------------------------------------------------------------
' Function: BuildDecimalString
' Purpose: Construct a decimal string by placing decimal point at specified position
'
' Parameters:
'   Mantissa - The digits without decimal point or sign
'   DecimalPosition - How many digits stand before the decimal point:
'                     more than Len(mantissa) pads with zeros, 0 or
'                     less puts that many zeros after "0."
'
' Returns:
'   String - Properly formatted decimal number string (the mantissa as it
'            is on error)
'
' Notes:
'   The point is the system decimal separator (SystemDecimalSeparator);
'   the examples below are for a "." system.
'
' Usage:
'   s = BuildDecimalString("15", 4)      ' "1500"
'   s = BuildDecimalString("12345", 3)   ' "123.45"
'   s = BuildDecimalString("15", 2)      ' "15"
'   s = BuildDecimalString("25", 0)      ' "0.25"
'   s = BuildDecimalString("15", -2)     ' "0.0015"
'-------------------------------------------------------------------------------
Private Function BuildDecimalString(ByVal Mantissa As String, ByVal DecimalPosition As Long) As String
    On Error GoTo ErrorHandler

    If DecimalPosition >= Len(Mantissa) Then
        ' Every digit stands before the point: pad with zeros
        BuildDecimalString = Mantissa & Repeat(DecimalPosition - Len(Mantissa))
    ElseIf DecimalPosition > 0 Then
        ' The point goes inside the digits
        BuildDecimalString = Left$(Mantissa, DecimalPosition) & SystemDecimalSeparator() & _
            Mid$(Mantissa, DecimalPosition + 1)
    Else
        ' The point goes before all digits, after -DecimalPosition zeros
        BuildDecimalString = "0" & SystemDecimalSeparator() & Repeat(-DecimalPosition) & Mantissa
    End If
    Exit Function
    
ErrorHandler:
    BuildDecimalString = Mantissa
End Function

'-------------------------------------------------------------------------------
' Function: SystemDecimalSeparator
' Purpose: Return the decimal separator CStr and CDbl use on this system
'
' Description:
'   Read from CStr(1.5), so it follows the Windows regional settings,
'   which is what CStr writes and CDec / CDbl read - in any host.
'
' Returns:
'   String - "." or "," (whatever the system uses)
'
' Usage:
'   sep = SystemDecimalSeparator()   ' "." on an English system
'-------------------------------------------------------------------------------
Private Function SystemDecimalSeparator() As String
    SystemDecimalSeparator = Mid$(CStr(1.5), 2, 1)
End Function

'-------------------------------------------------------------------------------
' Function: ApplyStandardRounding
' Purpose: Round a numeric string to DecimalPlaces, a half away from zero
'
' Description:
'   Scales the value as a Decimal (exact decimal digits), drops the
'   fraction toward zero, and goes one unit away from zero when the
'   dropped part is a half or more. VBA's Round is not used: it takes
'   a half to the even neighbour. A value whose scaled size reaches
'   MAX_SCALED has nothing left to round and is returned as it is.
'
' Parameters:
'   NumStr - String representation of the number, in the system's
'            decimal format (no E notation)
'   DecimalPlaces - Number of decimal places to round to (negative
'                   rounds to tens, hundreds...)
'
' Returns:
'   Variant - Rounded value (Double), or #VALUE! if NumStr is not a number
'
' Usage:
'   v = ApplyStandardRounding("3.45", 1)    ' 3.5
'   v = ApplyStandardRounding("-3.45", 1)   ' -3.5
'   v = ApplyStandardRounding("3.44", 1)    ' 3.4
'-------------------------------------------------------------------------------
Private Function ApplyStandardRounding(ByVal NumStr As String, ByVal DecimalPlaces As Integer) As Variant
    On Error GoTo ErrorHandler

    Dim Multiplier As Variant
    Dim Scaled As Variant
    Dim Whole As Variant

    ' Too large to have a digit below the rounding position
    If Abs(CDbl(NumStr)) * 10 ^ DecimalPlaces >= MAX_SCALED Then
        ApplyStandardRounding = CDbl(NumStr)
        Exit Function
    End If

    Multiplier = CDec(10 ^ DecimalPlaces)
    Scaled = CDec(NumStr) * Multiplier
    Whole = Fix(Scaled)
    If Abs(Scaled - Whole) >= 0.5 Then Whole = Whole + Sgn(Scaled)

    ApplyStandardRounding = CDbl(Whole / Multiplier)
    Exit Function

ErrorHandler:
    ApplyStandardRounding = CVErr(XL_ERR_VALUE)
End Function

'-------------------------------------------------------------------------------
' Function: ApplyCustomMidpointRounding
' Purpose: Apply rounding with a custom midpoint threshold
'
' Description:
'   Sets the sign aside, takes the number's digits without the decimal
'   separator, keeps the digits up to the rounding position, and reads
'   the next Len(midpoint) digits as a number: when it is >= midpoint
'   the kept value goes one unit up, i.e. away from zero once the sign
'   is put back. A number with no digit past the rounding position is
'   returned as it is.
'
' Parameters:
'   NumStr - String representation of the number, in the system's
'            decimal format (no E notation)
'   DecimalPlaces - Number of decimal places to round to (negative
'                   rounds to tens, hundreds...)
'   Midpoint - Custom Midpoint threshold (digits >= Midpoint round up)
'
' Returns:
'   Variant - Rounded value (Double), or #VALUE! on error
'
' Usage:
'   v = ApplyCustomMidpointRounding("3.47", 1, 4)    ' 3.5
'   v = ApplyCustomMidpointRounding("3.43", 1, 4)    ' 3.4
'   v = ApplyCustomMidpointRounding("-3.47", 1, 4)   ' -3.5
'   v = ApplyCustomMidpointRounding("343", -1, 4)    ' 340
'-------------------------------------------------------------------------------
Private Function ApplyCustomMidpointRounding(ByVal NumStr As String, _
    ByVal DecimalPlaces As Integer, _
    ByVal Midpoint As Integer) As Variant
    On Error GoTo ErrorHandler

    Dim IsNegative As Boolean
    Dim AllDigits As String
    Dim KeptCount As Long
    Dim BaseValue As Double
    Dim Result As Double

    ' Set the sign aside; it goes back on the result
    NumStr = Trim$(NumStr)
    If Left$(NumStr, 1) = "-" Then
        IsNegative = True
        NumStr = Mid$(NumStr, 2)
    End If

    ' The digits, and how many of them are kept
    AllDigits = Replace(NumStr, SystemDecimalSeparator(), vbNullString)
    KeptCount = CalculateRoundingPosition(NumStr, DecimalPlaces)

    ' No digit past the rounding position: nothing to round
    If KeptCount >= Len(AllDigits) Then
        ApplyCustomMidpointRounding = CDbl(IIf(IsNegative, "-", "") & NumStr)
        Exit Function
    End If

    ' Truncate, then go one unit up when the next digits reach midpoint
    BaseValue = ExtractBaseValue(AllDigits, KeptCount)
    If ShouldRoundUp(ExtractComparisonDigits(AllDigits, KeptCount, Midpoint), Midpoint) Then
        BaseValue = BaseValue + 1
    End If

    ' Put the decimal point and the sign back
    If DecimalPlaces >= 0 Then
        Result = BaseValue / 10 ^ DecimalPlaces
    Else
        Result = BaseValue * 10 ^ (-DecimalPlaces)
    End If
    If IsNegative And Result <> 0 Then Result = -Result

    ApplyCustomMidpointRounding = Result
    Exit Function

ErrorHandler:
    ApplyCustomMidpointRounding = CVErr(XL_ERR_VALUE)
End Function

'-------------------------------------------------------------------------------
' Function: CalculateRoundingPosition
' Purpose: Count the digits kept when rounding to DecimalPlaces
'
' Parameters:
'   NumStr - The number string, without sign, in the system's decimal
'            format
'   DecimalPlaces - Number of decimal places to round to
'
' Returns:
'   Long - The digits before the separator (all of them when it has
'          none) plus DecimalPlaces; 0 or less when every digit is
'          dropped
'
' Usage:
'   n = CalculateRoundingPosition("3.43", 1)   ' 2 ("34" kept)
'   n = CalculateRoundingPosition("343", -1)   ' 2 ("34" kept)
'   n = CalculateRoundingPosition("343", -4)   ' -1
'-------------------------------------------------------------------------------
Private Function CalculateRoundingPosition(ByVal NumStr As String, _
    ByVal DecimalPlaces As Integer) As Long
    Dim IntDigits As Long
    IntDigits = InStr(NumStr, SystemDecimalSeparator()) - 1
    If IntDigits < 0 Then IntDigits = Len(NumStr)
    CalculateRoundingPosition = IntDigits + DecimalPlaces
End Function

'-------------------------------------------------------------------------------
' Function: ExtractBaseValue
' Purpose: Read the kept digits as a whole number
'
' Parameters:
'   AllDigits - The number's digits, no sign or separator
'   KeptCount - How many leading digits are kept (CalculateRoundingPosition)
'
' Returns:
'   Double - The kept digits as a number; 0 when none is kept or on error
'
' Usage:
'   v = ExtractBaseValue("343", 2)   ' 34
'   v = ExtractBaseValue("343", 0)   ' 0
'-------------------------------------------------------------------------------
Private Function ExtractBaseValue(ByVal AllDigits As String, _
    ByVal KeptCount As Long) As Double
    On Error GoTo ErrorHandler

    If KeptCount > 0 Then
        ExtractBaseValue = CDbl(Left$(AllDigits, KeptCount))
    Else
        ExtractBaseValue = 0
    End If
    Exit Function

ErrorHandler:
    ExtractBaseValue = 0
End Function

'-------------------------------------------------------------------------------
' Function: ExtractComparisonDigits
' Purpose: Extract the digits to compare against midpoint
'
' Description:
'   The Len(midpoint) digits just past the kept ones. Missing digits are
'   zeros: at the end ("3.4" past 1 place with midpoint 25 gives "00"),
'   and in front when KeptCount is negative (rounding 343 to -4 places
'   reads the digit before the "3", a 0).
'
' Parameters:
'   AllDigits - The number's digits, no sign or separator
'   KeptCount - How many leading digits are kept (CalculateRoundingPosition)
'   Midpoint  - The Midpoint; its length is how many digits are read
'
' Returns:
'   String - The digits to compare against midpoint ("" on error)
'
' Usage:
'   s = ExtractComparisonDigits("343", 2, 4)     ' "3"
'   s = ExtractComparisonDigits("3425", 2, 25)   ' "25"
'   s = ExtractComparisonDigits("34", 2, 25)     ' "00"
'-------------------------------------------------------------------------------
Private Function ExtractComparisonDigits(ByVal AllDigits As String, _
    ByVal KeptCount As Long, _
    ByVal Midpoint As Integer) As String
    On Error GoTo ErrorHandler

    Dim DigitsNeeded As Long
    DigitsNeeded = Len(CStr(Midpoint))

    ' Zeros in front when the rounding position is left of every digit
    If KeptCount < 0 Then
        AllDigits = Repeat(-KeptCount) & AllDigits
        KeptCount = 0
    End If

    ' Zeros at the end when there are too few digits
    If KeptCount + DigitsNeeded > Len(AllDigits) Then
        AllDigits = AllDigits & Repeat(KeptCount + DigitsNeeded - Len(AllDigits))
    End If

    ExtractComparisonDigits = Mid$(AllDigits, KeptCount + 1, DigitsNeeded)
    Exit Function

ErrorHandler:
    ExtractComparisonDigits = vbNullString
End Function

'-------------------------------------------------------------------------------
' Function: ShouldRoundUp
' Purpose: Determine if the value should be rounded up based on comparison digits
'
' Parameters:
'   ComparisonDigits - The digits extracted for comparison
'   Midpoint - The Midpoint threshold
'
' Returns:
'   Boolean - True if the value should be rounded up (False for empty
'             digits or on error)
'
' Usage:
'   If ShouldRoundUp("7", 4) Then ...   ' True
'-------------------------------------------------------------------------------
Private Function ShouldRoundUp(ByVal ComparisonDigits As String, _
    ByVal Midpoint As Integer) As Boolean
    On Error GoTo ErrorHandler
    
    If ComparisonDigits = vbNullString Then
        ShouldRoundUp = False
        Exit Function
    End If
    
    ' Compare extracted digits against midpoint
    ShouldRoundUp = (Val(ComparisonDigits) >= Midpoint)
    Exit Function
    
ErrorHandler:
    ShouldRoundUp = False
End Function

'===============================================================================
' END OF MODULE
'===============================================================================



