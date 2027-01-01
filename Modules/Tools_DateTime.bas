Attribute VB_Name = "Tools_DateTime"
Option Explicit

'=======================================================
' Module: Tools_DateTime
' Library: VBA-Utilities
' Purpose: Dates and times: Unix/UTC/ISO 8601, local formats, durations, weeks
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows, Mac (untested; on Mac UtcToLocal returns its input
'             unchanged, NowUtc raises 5, and GetDateFormat reads
'             Format's Short Date instead of the registry)
'
' Description:
'   Stand-alone date/time utilities; all types, constants and API
'   declarations are self-contained in this module.
'     - UnixMsToDate: a Unix timestamp in milliseconds to a VBA Date (UTC).
'     - UtcToLocal: a UTC date/time to local time through the Windows
'       time-zone API, daylight saving included.
'     - NowUtc: the current date and time in UTC (Windows GetSystemTime).
'     - DateToIso: a Date to ISO 8601 text with a +/-hh:00 offset.
'     - TimeFromTFormat: ISO 8601 text to a Date; a +/-hh:mm offset is
'       taken off, so the result is UTC.
'     - ExtractTimezoneDiff: the +/-hh:mm offset of ISO 8601 text, in hours.
'     - ParseDate: date/time text laid out by a format string.
'     - GetDateFormat / GetDateValue: the user's short-date pattern, and a
'       date read in its day/month/year order with any separator.
'     - GetTime / TimeFormat: "1:30 PM" or "13:30" as hours, and back.
'     - FormatPeriod: seconds, or the time between two dates, as readable
'       text, English or Norwegian.
'     - WeekOneStart / WeeksInYear / WeekNumber: weeks by VBA's FirstDay
'       and FirstWeek rules, ISO 8601 by default.
'   The time-zone conversion calls the Windows kernel32 API
'   (GetTimeZoneInformation, SystemTimeToTzSpecificLocalTime), so it is
'   Windows only; on Mac UtcToLocal returns its input unchanged.
'   Errors are raised as 10012 (UTC conversion) and 10013 (ISO format),
'   and as 5 (logged as a warning first) for text or arguments the date,
'   time, period and week functions cannot take.
'
'   Partly derived from Tim Hall's VBA-UTC
'   (https://github.com/VBA-tools/VBA-UtcConverter, MIT): the utc_ API
'   declarations and types and the local/UTC conversion.
'
' Usage:
'   Dim d As Date, s As String, h As Single
'   d = UnixMsToDate(1727170000000#)                 ' 2024-09-24 09:26:40 (UTC)
'   d = UtcToLocal(UnixMsToDate(1727170000000#))    ' 12:26:40 in UTC+3
'   d = NowUtc                                       ' Now, in UTC
'   s = DateToIso(Now, 3)                            ' "2026-09-25T10:27:28+03:00"
'   d = TimeFromTFormat("2025-02-13T15:37:00.000Z")  ' 2025-02-13 15:37:00
'   d = TimeFromTFormat("2024-10-17T10:27:28+03:00") ' 2024-10-17 07:27:28
'   h = ExtractTimezoneDiff("2024-10-17T10:27:28-07:30")  ' -7.5
'   s = Format$(Date, GetDateFormat)                 ' e.g. "17/11/2026"
'   d = GetDateValue("17.11.2026")                   ' any separator
'   h = GetTime("12:15 AM")                          ' 0.25
'   s = TimeFormat("13:30")                          ' "1:30 PM"
'   s = FormatPeriod(90061)                          ' "01:01:01 hours and 1 day"
'   n = WeekNumber(DateSerial(2025, 12, 29))         ' 1 (ISO week 1 of 2026)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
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
'
' Third-party license (MIT):
'   Copyright (c) 2017-2019 Tim Hall (VBA-UtcConverter)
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
'   v2.1 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v2.0 - 26-11-17
'       * GetDateFormat, GetDateValue, GetTime, TimeFormat and FormatPeriod
'         added from DatesModule (Pending Tools_Xl_Dates), host-neutral and
'         fixed; bad input raises 5. GetDateFormat is UserForm_Calendar's,
'         with a Mac branch. FormatPeriod(Start, Finish, RoundTo, ...) also
'         takes two dates, or one (the time since then): RoundTo moved to
'         third (breaking for DatesModule callers).
'       * WeekOneStart, WeeksInYear and WeekNumber added (rewrite of
'         DatesModule's commented-out week code).
'   v1.6 - 26-11-12
'       * NowUtc added: the current date and time in UTC.
'   v1.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.4 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.3 - 26-10-21
'       * ParseDate (+ UnifySeparators) moved here from Tools_Utilities 3.6; its
'         format is matched case-insensitively as before (Frmt lowered; now ByVal)
'       * LogIt: logs through Tools_Log (ParseDate's warnings and errors)
'   v1.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.1 - 26-09-25
'       * ANTIConvertToUtc renamed UtcToLocal and rewritten: it converted
'         UTC -> local, not local -> UTC, and was an hour out around DST
'         changes. TzSpecificLocalTimeToSystemTime Declare kept, unused.
'   v1.0 - 26-09-25
'       * Docs: module banner and a comment block on every procedure.
'       * Commented-out UTC / ISO 8601 code restored (ANTIConvertToUtc,
'         DateToIso, TimeFromTFormat, ExtractTimezoneDiff and helpers),
'         with its Declares, Types and constants.
'       * The three VBA7 Declares' lost parameter lists restored.
'       * Declarations moved above the first procedure.
'   Full wording and older entries: ChangeLogs/Tools_DateTime.txt (VBA-Utilities repo)
'=======================================================

' ============================================================================
' PRIVATE TYPES
' ============================================================================

' Windows SYSTEMTIME structure for time zone conversions
Private Type utc_SYSTEMTIME
    utc_wYear As Integer
    utc_wMonth As Integer
    utc_wDayOfWeek As Integer
    utc_wDay As Integer
    utc_wHour As Integer
    utc_wMinute As Integer
    utc_wSecond As Integer
    utc_wMilliseconds As Integer
End Type

' Windows TIME_ZONE_INFORMATION structure
Private Type utc_TIME_ZONE_INFORMATION
    utc_Bias As Long
    utc_StandardName(0 To 31) As Integer
    utc_StandardDate As utc_SYSTEMTIME
    utc_StandardBias As Long
    utc_DaylightName(0 To 31) As Integer
    utc_DaylightDate As utc_SYSTEMTIME
    utc_DaylightBias As Long
End Type

' ============================================================================
' WINDOWS API DECLARATIONS
' ============================================================================
' References:
' - http://msdn.microsoft.com/en-us/library/windows/desktop/ms724421.aspx
' - http://msdn.microsoft.com/en-us/library/windows/desktop/ms724949.aspx
' - http://msdn.microsoft.com/en-us/library/windows/desktop/ms725485.aspx
' - GetSystemTime: https://learn.microsoft.com/windows/win32/api/sysinfoapi/nf-sysinfoapi-getsystemtime
' ============================================================================

#If VBA7 Then
Private Declare PtrSafe Sub utc_GetSystemTime Lib "kernel32" Alias "GetSystemTime" _
    (utc_lpSystemTime As utc_SYSTEMTIME)
Private Declare PtrSafe Function utc_GetTimeZoneInformation Lib "kernel32" Alias "GetTimeZoneInformation" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION) As Long
Private Declare PtrSafe Function utc_SystemTimeToTzSpecificLocalTime Lib "kernel32" Alias "SystemTimeToTzSpecificLocalTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpUniversalTime As utc_SYSTEMTIME, utc_lpLocalTime As utc_SYSTEMTIME) As Long
Private Declare PtrSafe Function utc_TzSpecificLocalTimeToSystemTime Lib "kernel32" Alias "TzSpecificLocalTimeToSystemTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpLocalTime As utc_SYSTEMTIME, utc_lpUniversalTime As utc_SYSTEMTIME) As Long
#Else
Private Declare Sub utc_GetSystemTime Lib "kernel32" Alias "GetSystemTime" _
    (utc_lpSystemTime As utc_SYSTEMTIME)
Private Declare Function utc_GetTimeZoneInformation Lib "kernel32" Alias "GetTimeZoneInformation" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION) As Long
Private Declare Function utc_SystemTimeToTzSpecificLocalTime Lib "kernel32" Alias "SystemTimeToTzSpecificLocalTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpUniversalTime As utc_SYSTEMTIME, utc_lpLocalTime As utc_SYSTEMTIME) As Long
Private Declare Function utc_TzSpecificLocalTimeToSystemTime Lib "kernel32" Alias "TzSpecificLocalTimeToSystemTime" _
    (utc_lpTimeZoneInformation As utc_TIME_ZONE_INFORMATION, utc_lpLocalTime As utc_SYSTEMTIME, utc_lpUniversalTime As utc_SYSTEMTIME) As Long
#End If

' ============================================================================
' PRIVATE CONSTANTS
' ============================================================================

Private Const MODULE_NAME As String = "Tools_DateTime"
Private Const ERR_UTC_CONVERSION As Long = 10012
Private Const ERR_INVALID_ISO_FORMAT As Long = 10013
Private Const ERR_INVALID_TIMEZONE As Long = 10014

' What GetDateFormat returns when the system's pattern cannot be read
Private Const FALLBACK_DATE_FORMAT As String = "m/d/yyyy"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' ============================================================================
' PUBLIC FUNCTIONS - UNIX TIME
' ============================================================================

'=======================================================
' Function: UnixMsToDate
' Purpose: Convert a Unix timestamp in milliseconds to a VBA Date
'
' Description:
'   Adds the timestamp, as a fraction of a day (86,400,000 ms), to
'   1970-01-01 00:00. No time-zone conversion is applied, so the result
'   is in UTC.
'
' Parameters:
'   UnixMs - milliseconds since 1970-01-01 00:00:00 UTC. Required.
'
' Returns:
'   Date - the matching date and time (UTC)
'
' Usage:
'   Cell.Value = UnixMsToDate(Json("createdAt"))
'=======================================================
Function UnixMsToDate(ByVal UnixMs As Double) As Date
    ' 86,400,000 milliseconds = 24 hours * 60 mins * 60 secs * 1000 ms
    UnixMsToDate = #1/1/1970# + (UnixMs / 86400000)
End Function

' ============================================================================
' PUBLIC FUNCTIONS - UTC CONVERSION
' ============================================================================

'=======================================================
' Function: UtcToLocal
' Purpose: Convert a UTC date/time to local time through the Windows time-zone API
'
' Description:
'   Reads the current time-zone information and passes the date to
'   SystemTimeToTzSpecificLocalTime, so the local daylight saving rules
'   apply - including in the hours around each change. The same call
'   VBA-UTC's ParseUtc makes. Whole seconds are kept. Windows only: on
'   Mac the date is returned unchanged.
'   Raises 10012 - UTC conversion error.
'
' Parameters:
'   utc_UtcDate - the UTC date/time to convert. Required.
'
' Returns:
'   Date - the same moment in local time
'
' Usage:
'   LocalTime = UtcToLocal(UnixMsToDate(1727170000000#))
'=======================================================
Public Function UtcToLocal(utc_UtcDate As Date) As Date
    On Error GoTo ErrorHandler

    #If Mac Then
    ' Mac implementation not currently supported
    UtcToLocal = utc_UtcDate
    #Else
    Dim utc_TimeZoneInfo As utc_TIME_ZONE_INFORMATION
    Dim utc_UtcSystemTime As utc_SYSTEMTIME
    Dim utc_LocalSystemTime As utc_SYSTEMTIME

    utc_GetTimeZoneInformation utc_TimeZoneInfo
    utc_UtcSystemTime = utc_DateToSystemTime(utc_UtcDate)
    utc_SystemTimeToTzSpecificLocalTime utc_TimeZoneInfo, utc_UtcSystemTime, utc_LocalSystemTime

    UtcToLocal = utc_SystemTimeToDate(utc_LocalSystemTime)
    #End If

    Exit Function

ErrorHandler:
    Err.Raise ERR_UTC_CONVERSION, MODULE_NAME & ".UtcToLocal", _
        "UTC conversion error: " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: NowUtc
' Purpose: The current date and time in UTC
'
' Description:
'   Reads the system clock with GetSystemTime, which keeps UTC, so no
'   time-zone or daylight saving rule is involved - the value to store
'   when a stamp must mean the same moment whatever the clock does.
'   Whole seconds are kept. Windows only: raises 5 on Mac.
'
' Returns:
'   Date - now, in UTC
'
' Usage:
'   Cell.Value = NowUtc
'=======================================================
Public Function NowUtc() As Date
    #If Mac Then
    Err.Raise 5, MODULE_NAME & ".NowUtc", "Windows only"
    #Else
    Dim utc_Now As utc_SYSTEMTIME

    utc_GetSystemTime utc_Now
    NowUtc = utc_SystemTimeToDate(utc_Now)
    #End If
End Function

' ============================================================================
' PUBLIC FUNCTIONS - ISO 8601 FORMATTING
' ============================================================================

'=======================================================
' Function: DateToIso
' Purpose: Format a Date as ISO 8601 text with a time-zone offset
'
' Description:
'   Formats the date as yyyy-mm-ddTHH:mm:ss and appends the offset as
'   +hh:00 or -hh:00. The date itself is not shifted, and only whole-hour
'   offsets can be expressed.
'   Raises 10013 - ISO format error.
'
' Parameters:
'   Dt       - the date/time to format. Required.
'   Timezone - offset from UTC in whole hours. Default: 0.
'
' Returns:
'   String - ISO 8601 text, e.g. "2024-10-17T10:27:28+03:00"
'
' Usage:
'   Stamp = DateToIso(Now, 3)    ' "2026-09-25T10:27:28+03:00"
'=======================================================
Public Function DateToIso(Dt As Date, Optional Timezone As Long = 0) As String
    On Error GoTo ErrorHandler

    Dim FormattedDate As String
    Dim TimezoneSign As String
    Dim TimezoneFormatted As String

    ' Format the date portion
    FormattedDate = Format(Dt, "yyyy-mm-ddTHH:mm:ss")

    ' Format the timezone offset
    If Timezone < 0 Then
        TimezoneSign = "-"
    Else
        TimezoneSign = "+"
    End If
    TimezoneFormatted = TimezoneSign & Format(Abs(Timezone), "00") & ":00"

    DateToIso = FormattedDate & TimezoneFormatted

    Exit Function

ErrorHandler:
    Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".DateToIso", _
        "Error formatting date to ISO: " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: TimeFromTFormat
' Purpose: Parse an ISO 8601 date/time string to a VBA Date
'
' Description:
'   Splits the text at "T" and parses the date and time portions. A
'   +hh:mm or -hh:mm offset is taken off, so the result is UTC; "Z" and
'   offset-less times are returned as written. Fractional seconds are
'   dropped. Supported formats:
'     "2024-10-14T10:43:32.798988"
'     "2024-10-17T10:27:28.361473-07:00"
'     "2024-10-17T10:27:28.361473+03:00"
'     "2025-02-13T15:37:00.000Z"
'   Raises 10013 when the text is empty, has no "T", or cannot be parsed.
'
' Parameters:
'   IsoDateTime - the ISO 8601 text. Required.
'
' Returns:
'   Date - the parsed date/time (UTC when an offset is given)
'
' Usage:
'   d = TimeFromTFormat("2024-10-17T10:27:28+03:00")   ' 2024-10-17 07:27:28
'=======================================================
Public Function TimeFromTFormat(IsoDateTime As String) As Date
    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(IsoDateTime)) = 0 Then
        Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".TimeFromTFormat", _
            "ISO date string cannot be empty"
    End If

    If InStr(IsoDateTime, "T") = 0 Then
        Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".TimeFromTFormat", _
            "Invalid ISO format: missing 'T' separator"
    End If

    Dim DatePart As Date
    Dim TimePart As Date
    Dim Parts() As String

    ' Split into date and time portions
    Parts = Split(IsoDateTime, "T")

    ' Parse date portion
    DatePart = ParseIsoDatePart(Parts(0))

    ' Parse time portion with timezone handling
    TimePart = ParseIsoTimePart(Parts(1))

    TimeFromTFormat = DatePart + TimePart

    Exit Function

ErrorHandler:
    Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".TimeFromTFormat", _
        "Error parsing ISO date '" & IsoDateTime & "': " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: ExtractTimezoneDiff
' Purpose: Read the time-zone offset of ISO 8601 text, in hours
'
' Description:
'   Looks for a +hh:mm or -hh:mm pattern in the last six characters.
'   Returns 0 when there is none (including "Z"), when the text is
'   shorter than six characters, or on any error.
'
' Parameters:
'   IsoDateTime - ISO 8601 text ending in an offset. Required.
'
' Returns:
'   Single - the offset in hours, e.g. -7.5 for -07:30
'
' Usage:
'   h = ExtractTimezoneDiff("2024-10-17T10:27:28-07:30")   ' -7.5
'=======================================================
Public Function ExtractTimezoneDiff(IsoDateTime As String) As Single
    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(IsoDateTime)) < 6 Then
        ExtractTimezoneDiff = 0
        Exit Function
    End If

    Dim SignChar As String
    Dim HoursStr As String
    Dim MinutesStr As String
    Dim SignMultiplier As Integer
    Dim HoursValue As Double
    Dim MinutesValue As Double
    Dim StrLen As Long

    StrLen = Len(IsoDateTime)

    ' Check if string ends with timezone offset pattern (+/-HH:MM)
    SignChar = Mid$(IsoDateTime, StrLen - 5, 1)

    If SignChar <> "+" And SignChar <> "-" Then
        ' No timezone offset found
        ExtractTimezoneDiff = 0
        Exit Function
    End If

    ' Determine sign multiplier
    If SignChar = "-" Then
        SignMultiplier = -1
    Else
        SignMultiplier = 1
    End If

    ' Extract hours and minutes
    HoursStr = Mid$(IsoDateTime, StrLen - 4, 2)
    MinutesStr = Mid$(IsoDateTime, StrLen - 1, 2)

    ' Validate and convert
    If IsNumeric(HoursStr) And IsNumeric(MinutesStr) Then
        HoursValue = CDbl(HoursStr)
        MinutesValue = CDbl(MinutesStr) / 60
        ExtractTimezoneDiff = SignMultiplier * (HoursValue + MinutesValue)
    Else
        ExtractTimezoneDiff = 0
    End If

    Exit Function

ErrorHandler:
    ExtractTimezoneDiff = 0
End Function

' ============================================================================
' PRIVATE HELPER FUNCTIONS - DATE/TIME CONVERSION
' ============================================================================

'=======================================================
' Function: utc_DateToSystemTime
' Purpose: Convert a VBA Date to a utc_SYSTEMTIME structure
'
' Description:
'   Fills year to second; milliseconds are set to 0 and the day of the
'   week is left at 0.
'   Raises 10012 - UTC conversion error.
'
' Parameters:
'   utc_Value - the date to convert. Required.
'
' Returns:
'   utc_SYSTEMTIME - the populated structure
'
' Usage:
'   utc_LocalSystemTime = utc_DateToSystemTime(utc_LocalDate)
'=======================================================
Private Function utc_DateToSystemTime(utc_Value As Date) As utc_SYSTEMTIME
    On Error GoTo ErrorHandler

    With utc_DateToSystemTime
        .utc_wYear = VBA.Year(utc_Value)
        .utc_wMonth = VBA.Month(utc_Value)
        .utc_wDay = VBA.Day(utc_Value)
        .utc_wHour = VBA.Hour(utc_Value)
        .utc_wMinute = VBA.Minute(utc_Value)
        .utc_wSecond = VBA.Second(utc_Value)
        .utc_wMilliseconds = 0
    End With

    Exit Function

ErrorHandler:
    Err.Raise ERR_UTC_CONVERSION, MODULE_NAME & ".utc_DateToSystemTime", _
        "Error converting Date to SYSTEMTIME: " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: utc_SystemTimeToDate
' Purpose: Convert a utc_SYSTEMTIME structure to a VBA Date
'
' Description:
'   Uses year to second; milliseconds are ignored.
'   Raises 10012 - UTC conversion error.
'
' Parameters:
'   utc_Value - the structure to convert. Required.
'
' Returns:
'   Date - the matching date and time
'
' Usage:
'   UtcToLocal = utc_SystemTimeToDate(utc_LocalSystemTime)
'=======================================================
Private Function utc_SystemTimeToDate(utc_Value As utc_SYSTEMTIME) As Date
    On Error GoTo ErrorHandler

    utc_SystemTimeToDate = DateSerial(utc_Value.utc_wYear, utc_Value.utc_wMonth, utc_Value.utc_wDay) + _
        TimeSerial(utc_Value.utc_wHour, utc_Value.utc_wMinute, utc_Value.utc_wSecond)

    Exit Function

ErrorHandler:
    Err.Raise ERR_UTC_CONVERSION, MODULE_NAME & ".utc_SystemTimeToDate", _
        "Error converting SYSTEMTIME to Date: " & Err.Number & " - " & Err.Description
End Function

' ============================================================================
' PRIVATE HELPER FUNCTIONS - ISO PARSING
' ============================================================================

'=======================================================
' Function: ParseIsoDatePart
' Purpose: Parse the date portion (yyyy-mm-dd) of an ISO 8601 string
'
' Description:
'   Raises 10013 when there are fewer than three "-"-separated parts or a
'   part is not a number.
'
' Parameters:
'   DatePortion - date text in the form yyyy-mm-dd. Required.
'
' Returns:
'   Date - the date, with no time component
'
' Usage:
'   DatePart = ParseIsoDatePart("2024-10-17")
'=======================================================
Private Function ParseIsoDatePart(ByVal DatePortion As String) As Date
    On Error GoTo ErrorHandler

    Dim DateParts() As String
    Dim YearVal As Integer
    Dim MonthVal As Integer
    Dim DayVal As Integer

    DateParts = Split(DatePortion, "-")

    If UBound(DateParts) < 2 Then
        Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".ParseIsoDatePart", _
            "Invalid date format: " & DatePortion
    End If

    YearVal = CInt(DateParts(0))
    MonthVal = CInt(DateParts(1))
    DayVal = CInt(DateParts(2))

    ParseIsoDatePart = DateSerial(YearVal, MonthVal, DayVal)

    Exit Function

ErrorHandler:
    Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".ParseIsoDatePart", _
        "Error parsing date portion '" & DatePortion & "': " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Function: ParseIsoTimePart
' Purpose: Parse the time portion of an ISO 8601 string, applying any offset
'
' Description:
'   Splits at ":" and reads hours, minutes and whole seconds. A "+"
'   offset is subtracted and a "-" offset added, giving UTC; "Z" and no
'   offset leave the time as written. When the offset crosses midnight
'   the result falls outside 0-24 h, which moves the date when it is
'   added to one.
'   Raises 10013 when there are fewer than three ":"-separated parts.
'
' Parameters:
'   TimePortion - time text with an optional offset or "Z". Required.
'
' Returns:
'   Date - the time of day (a day fraction), adjusted for the offset
'
' Usage:
'   TimePart = ParseIsoTimePart("10:27:28.361473+03:00")   ' 07:27:28
'=======================================================
Private Function ParseIsoTimePart(ByVal TimePortion As String) As Date
    On Error GoTo ErrorHandler

    Dim TimeParts() As String
    Dim HourVal As Double
    Dim MinuteVal As Double
    Dim SecondVal As Double
    Dim TzHourOffset As Double
    Dim TzMinuteOffset As Double

    TimeParts = Split(TimePortion, ":")

    If UBound(TimeParts) < 2 Then
        Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".ParseIsoTimePart", _
            "Invalid time format: " & TimePortion
    End If

    HourVal = CDbl(TimeParts(0))
    MinuteVal = CDbl(TimeParts(1))

    ' Handle timezone in seconds part
    If InStr(TimePortion, "+") > 0 Then
        ' Positive timezone offset (e.g., +03:00)
        ParseTimezoneOffset TimeParts, "+", TzHourOffset, TzMinuteOffset
        HourVal = HourVal - TzHourOffset
        MinuteVal = MinuteVal - TzMinuteOffset
        SecondVal = ExtractSecondsValue(TimeParts(2), "+")

    ElseIf InStr(TimePortion, "-") > 0 Then
        ' Negative timezone offset (e.g., -07:00)
        ParseTimezoneOffset TimeParts, "-", TzHourOffset, TzMinuteOffset
        HourVal = HourVal + TzHourOffset
        MinuteVal = MinuteVal + TzMinuteOffset
        SecondVal = ExtractSecondsValue(TimeParts(2), "-")

    ElseIf InStr(TimePortion, "Z") > 0 Then
        ' Zulu time (UTC)
        SecondVal = ExtractSecondsFromZulu(TimeParts(2))

    Else
        ' No timezone specified
        SecondVal = ExtractSecondsValue(TimeParts(2), "")
    End If

    ParseIsoTimePart = TimeSerial(CInt(HourVal), CInt(MinuteVal), CInt(SecondVal))

    Exit Function

ErrorHandler:
    Err.Raise ERR_INVALID_ISO_FORMAT, MODULE_NAME & ".ParseIsoTimePart", _
        "Error parsing time portion '" & TimePortion & "': " & Err.Number & " - " & Err.Description
End Function

'=======================================================
' Sub: ParseTimezoneOffset
' Purpose: Read the hour and minute offset out of split ISO time parts
'
' Description:
'   The offset hours follow the delimiter in TimeParts(2) (e.g. "28+03");
'   the offset minutes are TimeParts(3). A missing part, or any error,
'   gives 0.
'
' Parameters:
'   TimeParts      - the time text split at ":". Required.
'   TzDelimiter    - the offset sign, "+" or "-". Required.
'   TzHourOffset   - output: the offset hours. Required.
'   TzMinuteOffset - output: the offset minutes. Required.
'
' Usage:
'   ParseTimezoneOffset TimeParts, "+", TzHourOffset, TzMinuteOffset
'=======================================================
Private Sub ParseTimezoneOffset(ByRef TimeParts() As String, _
    ByVal TzDelimiter As String, _
    ByRef TzHourOffset As Double, _
    ByRef TzMinuteOffset As Double)
    On Error GoTo ErrorHandler

    Dim SecondsWithTz() As String

    ' The seconds part contains the timezone start
    SecondsWithTz = Split(TimeParts(2), TzDelimiter)

    If UBound(SecondsWithTz) >= 1 Then
        TzHourOffset = CDbl(SecondsWithTz(1))
    Else
        TzHourOffset = 0
    End If

    ' Minutes offset is in TimeParts(3) if it exists
    If UBound(TimeParts) >= 3 Then
        TzMinuteOffset = CDbl(TimeParts(3))
    Else
        TzMinuteOffset = 0
    End If

    Exit Sub

ErrorHandler:
    TzHourOffset = 0
    TzMinuteOffset = 0
End Sub

'=======================================================
' Function: ExtractSecondsValue
' Purpose: Read whole seconds from text that may carry an offset
'
' Description:
'   Drops everything from the delimiter on, then any fractional part.
'   Returns 0 on any error.
'
' Parameters:
'   SecondsStr - seconds text, e.g. "28.361473+03". Required.
'   Delimiter  - the offset sign to cut at, "+", "-" or "" for none.
'                Required.
'
' Returns:
'   Double - the whole seconds
'
' Usage:
'   SecondVal = ExtractSecondsValue(TimeParts(2), "+")
'=======================================================
Private Function ExtractSecondsValue(ByVal SecondsStr As String, _
    ByVal Delimiter As String) As Double
    On Error GoTo ErrorHandler

    Dim Parts() As String
    Dim SecondsPart As String

    If Len(Delimiter) > 0 And InStr(SecondsStr, Delimiter) > 0 Then
        Parts = Split(SecondsStr, Delimiter)
        SecondsPart = Parts(0)
    Else
        SecondsPart = SecondsStr
    End If

    ' Remove milliseconds if present
    If InStr(SecondsPart, ".") > 0 Then
        SecondsPart = Split(SecondsPart, ".")(0)
    End If

    ExtractSecondsValue = CDbl(SecondsPart)

    Exit Function

ErrorHandler:
    ExtractSecondsValue = 0
End Function

'=======================================================
' Function: ExtractSecondsFromZulu
' Purpose: Read whole seconds from Zulu (UTC) text ending in "Z"
'
' Description:
'   Removes the "Z", then any fractional part. Returns 0 on any error.
'
' Parameters:
'   SecondsStr - seconds text ending in "Z", e.g. "00.000Z". Required.
'
' Returns:
'   Double - the whole seconds
'
' Usage:
'   SecondVal = ExtractSecondsFromZulu(TimeParts(2))
'=======================================================
Private Function ExtractSecondsFromZulu(ByVal SecondsStr As String) As Double
    On Error GoTo ErrorHandler

    Dim CleanedStr As String

    ' Remove the Z suffix
    CleanedStr = Replace(SecondsStr, "Z", "")

    ' Remove milliseconds if present
    If InStr(CleanedStr, ".") > 0 Then
        CleanedStr = Split(CleanedStr, ".")(0)
    End If

    ExtractSecondsFromZulu = CDbl(CleanedStr)

    Exit Function

ErrorHandler:
    ExtractSecondsFromZulu = 0
End Function

'=======================================================
' Function: ParseDate
' Purpose: Parse a date/time string laid out by a format string
'
' Description:
'   Finds the date separator (the character after the first run of y, m
'   or d in Frmt) and the time separator (after h, n or s), then splits
'   Dt and Frmt on spaces and on those separators and reads each part:
'   yy/yyyy, m/mm, d/dd, h/hh, n/nn, s/ss and AM/PM. The space-separated
'   parts are taken in order - date, then time, then AM/PM - and read
'   while both Dt and Frmt have one, so AM/PM is read after a two-part
'   time (hh:nn) as well as a three-part one (hh:nn:ss).
'   Any separator in Dt's date or time part is accepted ("10.5.2026" or
'   "10-5-2026" for "m/d/yyyy"): VBA's Format writes the PC's own
'   separators, so Dt need not use the one Frmt shows.
'   AM/PM is a 12-hour clock: 12 AM is 00:00, 1-11 AM as written, 12 PM
'   is 12:00 and 1-11 PM add 12 hours. Only "PM" (any case) counts as
'   PM; any other text in that part is read as AM.
'
'   FAILURE VALUE - read this before calling: when Dt cannot be parsed
'   the function returns CDate(0), which is 30/12/1899 00:00:00, and
'   does not raise. Callers must treat a result of CDate(0) (30/12/1899)
'   as "could not parse". An empty Dt or Frmt is logged as a warning and
'   any parse error (a non-numeric part, an out-of-range value) is
'   logged as an error; both give CDate(0). A real date of 30/12/1899 at
'   midnight cannot be told apart from a failure.
'
' Parameters:
'   Dt   - the date/time text, e.g. "25/12/2025 02:30 PM". Required.
'   Frmt - its layout, e.g. "dd/mm/yyyy hh:nn AM/PM". Required.
'
' Returns:
'   Date - the parsed date and time, or CDate(0) (30/12/1899) when it
'          could not be parsed
'
' Usage:
'   d = ParseDate("2025-12-25 14:30:00", "yyyy-mm-dd hh:nn:ss")
'   d = ParseDate("25/12/2025 02:30 PM", "dd/mm/yyyy hh:nn AM/PM")
'   If d = CDate(0) Then ...                      ' could not parse
'=======================================================
Function ParseDate(Dt As String, ByVal Frmt As String) As Date
    Const PROC_NAME As String = "ParseDate"
    Dim Seps(0 To 2) As String
    Dim i As Long
    Dim j As Long
    Dim Yr As Integer
    Dim Mo As Integer
    Dim Da As Integer
    Dim Hr As Integer
    Dim MI As Integer
    Dim Se As Integer
    Dim Frmts() As String
    Dim Dts() As String
    Dim FrmtParts() As String
    Dim DtParts() As String
    Dim IsPM As Boolean
    Dim HasAmPm As Boolean
    Dim Result As Date
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Len(Dt) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty date string provided"
        ParseDate = CDate(0)
        Exit Function
    End If
    
    If Len(Frmt) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty format string provided"
        ParseDate = CDate(0)
        Exit Function
    End If
    
    ' This module compares case-sensitively: work on the format in lower case
    Frmt = LCase$(Frmt)

    ' Find date separators
    i = 1
    Do Until i > Len(Frmt)
        Select Case Mid$(Frmt, i, 1)
            Case "y", "m", "d"
                If Len(Seps(0)) = 0 Then
                    j = i
                    Do Until j > Len(Frmt)
                        Select Case Mid$(Frmt, j, 1)
                            Case Mid$(Frmt, i, 1)
                                ' Same character, continue
                            Case Else
                                Seps(0) = Mid$(Frmt, j, 1)
                                Exit Do
                        End Select
                        j = j + 1
                    Loop
                End If
            Case "h", "n", "s"
                If Len(Seps(1)) = 0 Then
                    j = i
                    Do Until j > Len(Frmt)
                        Select Case Mid$(Frmt, j, 1)
                            Case Mid$(Frmt, i, 1)
                                ' Same character, continue
                            Case Else
                                Seps(1) = Mid$(Frmt, j, 1)
                                Exit Do
                        End Select
                        j = j + 1
                    Loop
                End If
        End Select
        If Len(Seps(1)) > 0 And Len(Seps(0)) > 0 Then Exit Do
        i = i + 1
    Loop
    
    ' Parse date/time components: the space-separated parts in order
    ' (0 date, 1 time, 2 AM/PM), while both strings have one. The loop
    ' is bounded by the number of parts, not by the pieces of the last
    ' part read - that stopped it before AM/PM after "hh:nn".
    Seps(2) = ""
    FrmtParts = Split(Frmt, " ")
    DtParts = Split(Dt, " ")
    For j = 0 To UBound(FrmtParts)
        If j > UBound(DtParts) Or j > UBound(Seps) Then Exit For
        Frmts = Split(FrmtParts(j), Seps(j))
        If Len(Seps(j)) > 0 Then
            Dts = Split(UnifySeparators(DtParts(j), Seps(j)), Seps(j))
        Else
            Dts = Split(DtParts(j), Seps(j))
        End If

        For i = LBound(Frmts) To UBound(Frmts)
            Select Case Frmts(i)
                Case "yy", "yyyy"
                    Yr = CInt(Dts(i))
                Case "m", "mm"
                    Mo = CInt(Dts(i))
                Case "d", "dd"
                    Da = CInt(Dts(i))
                Case "h", "hh"
                    Hr = CInt(Dts(i))
                Case "n", "nn"
                    MI = CInt(Dts(i))
                Case "s", "ss"
                    Se = CInt(Dts(i))
                Case "am/pm"
                    HasAmPm = True
                    IsPM = (UCase$(Dts(i)) = "PM")
            End Select
        Next
    Next j

    ' 12-hour clock: 12 AM is 00, 12 PM is 12, 1-11 PM add 12
    If HasAmPm Then
        Hr = Hr Mod 12
        If IsPM Then Hr = Hr + 12
    End If

    ' Create date result
    Result = DateSerial(Yr, Mo, Da) + TimeSerial(Hr, MI, Se)
    ParseDate = Result
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & _
        " (Dt: '" & Dt & "', Frmt: '" & Frmt & "')"
    ' The documented failure value: CDate(0), 30/12/1899
    ParseDate = CDate(0)
End Function

'=======================================================
' Function: UnifySeparators
' Purpose: Gives every separator in a date or time part the one Frmt uses
'
' Description:
'   Replaces each character that is not a letter or a digit with Sep, so
'   "10.5.2026" or "10-5-2026" reads as "10/5/2026". VBA's Format writes
'   the PC's own date and time separators in place of "/" and ":", so text
'   written with Format(d, "m/d/yyyy") carries whatever the PC uses.
'   Letters are kept, so "30PM" still fails as it did.
'
' Parameters:
'   Text - one space-separated part of the date text. Required.
'   Sep  - the separator Frmt uses for that part. Required.
'
' Returns:
'   String - Text with every separator replaced by Sep
'
' Usage:
'   s = UnifySeparators("10.5.2026", "/")          ' "10/5/2026"
'=======================================================
Private Function UnifySeparators(ByVal Text As String, ByVal Sep As String) As String
    Dim i As Long
    Dim Ch As String
    
    For i = 1 To Len(Text)
        Ch = Mid$(Text, i, 1)
        If Not (Ch Like "#" Or Ch Like "[A-Za-z]") Then Mid$(Text, i, 1) = Left$(Sep, 1)
    Next i
    UnifySeparators = Text
End Function

' ============================================================================
' PUBLIC FUNCTIONS - LOCAL DATE FORMAT
' ============================================================================

'=======================================================
' Function: GetDateFormat
' Purpose: The user's short-date pattern, written for VBA's Format
'
' Description:
'   Windows: reads sShortDate under HKCU\Control Panel\International -
'   what Windows' Region settings call "Short date" - and turns it into
'   a pattern VBA's Format reads the same way: a lone y (year without the
'   century) becomes yy, since Format's y is the day of the year; a
'   'quoted' literal becomes a "quoted" one; the era (g, gg) is dropped.
'   Mac: builds the pattern from what Format$ writes for "Short Date"
'   (ShortDateFromFormat). Works in any host: it reads the system, not
'   Application.International, whose index numbers differ between Excel
'   and Word. Falls back to "m/d/yyyy" when the setting cannot be read.
'   UserForm_Calendar keeps its own copy, GetCalendarDateFormat, so the
'   calendar needs no other module.
'
' Returns:
'   String - e.g. "dd/mm/yyyy", "m/d/yyyy", "yyyy-mm-dd"
'
' Usage:
'   f = GetDateFormat
'   Debug.Print Format$(Date, GetDateFormat)
'=======================================================
Public Function GetDateFormat() As String
    Dim Pattern As String
    Dim Result As String
    Dim i As Long
    Dim Ch As String
    Dim Run As Long
    Dim Quote As Long

    On Error GoTo ErrorHandler

#If Mac Then
    Result = ShortDateFromFormat()
    If Len(Result) = 0 Then
        LogIt LOG_WARNING, "GetDateFormat", "Format's Short Date (" & _
            Format$(DateSerial(2033, 11, 22), "Short Date") & ") has no numeric day, month and year"
    End If
#Else
    Pattern = CreateObject("WScript.Shell").RegRead("HKCU\Control Panel\International\sShortDate")
    If Len(Pattern) = 0 Then GoTo Fallback

    i = 1
    Do While i <= Len(Pattern)
        Ch = Mid$(Pattern, i, 1)
        If Ch = "'" Then
            ' a quoted literal: copy it inside double quotes
            Quote = InStr(i + 1, Pattern, "'")
            If Quote = 0 Then Quote = Len(Pattern) + 1
            Result = Result & Chr$(34) & Mid$(Pattern, i + 1, Quote - i - 1) & Chr$(34)
            i = Quote + 1
        Else
            Run = 1
            Do While i + Run <= Len(Pattern)
                If Mid$(Pattern, i + Run, 1) <> Ch Then Exit Do
                Run = Run + 1
            Loop
            Select Case LCase$(Ch)
            Case "y"
                ' Format's lone y is the day of the year
                If Run = 1 Then Result = Result & "yy" Else Result = Result & String$(Run, "y")
            Case "g"
                ' the era: Format has no such token
            Case "m", "d"
                Result = Result & String$(Run, LCase$(Ch))
            Case Else
                Result = Result & String$(Run, Ch)
            End Select
            i = i + Run
        End If
    Loop
#End If

    GetDateFormat = Trim$(Result)
    If Len(GetDateFormat) = 0 Then GoTo Fallback
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "GetDateFormat", "Error " & Err.Number & ": " & Err.Description
Fallback:
    GetDateFormat = FALLBACK_DATE_FORMAT
End Function

'=======================================================
' Function: GetDateValue
' Purpose: Read a date written in the user's short-date order
'
' Description:
'   Takes the day, month and year order from GetDateFormat and reads the
'   first three numbers in d in that order. Any separator is accepted
'   between them ("20.10.2026", "20-10-2026" and "20/10/2026" read the
'   same on a d/m/y system), and a time after a space is ignored. A
'   two-digit year follows DateSerial's window (00-29 is 20xx, 30-99 is
'   19xx). Raises error 5 (and logs a warning) when d is not such a date:
'   not three numbers, letters in the date, a month or day out of range,
'   a date that does not exist (31/02), or a short-date pattern that
'   uses month names.
'
' Parameters:
'   d - the date text, e.g. "20/10/2026" on a d/m/y system. Required.
'
' Returns:
'   Date - the date, without a time
'
' Usage:
'   Dt = GetDateValue(Format$(Date, GetDateFormat))
'=======================================================
Public Function GetDateValue(ByVal d As String) As Date
    Const PROC_NAME As String = "GetDateValue"
    Dim Order As String
    Dim Parts(0 To 2) As String
    Dim Count As Long
    Dim InNumber As Boolean
    Dim i As Long
    Dim Ch As String
    Dim Yr As Long
    Dim Mo As Long
    Dim Da As Long
    Dim Result As Date
    Dim Why As String

    Order = DateOrder(LCase$(GetDateFormat))
    If Len(Order) = 0 Then
        Why = "the short-date pattern """ & GetDateFormat & """ has no numeric day, month and year"
        GoTo Failed
    End If

    d = Trim$(d)
    For i = 1 To Len(d)
        Ch = Mid$(d, i, 1)
        If Ch Like "#" Then
            If Not InNumber Then
                If Count = 3 Then Why = "it holds more than three numbers": GoTo Failed
                Count = Count + 1
                InNumber = True
            End If
            Parts(Count - 1) = Parts(Count - 1) & Ch
        ElseIf Ch = " " And Count = 3 Then
            Exit For                    ' a time follows: not read
        ElseIf UCase$(Ch) <> LCase$(Ch) Then
            Why = "it holds letters"
            GoTo Failed
        ElseIf Count = 0 Then
            Why = "it does not start with a number"
            GoTo Failed
        Else
            InNumber = False            ' a separator
        End If
    Next i
    If Count <> 3 Then Why = "it does not hold three numbers": GoTo Failed

    For i = 0 To 2
        Select Case Mid$(Order, i + 1, 1)
        Case "y"
            If Len(Parts(i)) <> 2 And Len(Parts(i)) <> 4 Then Why = "the year has neither two nor four digits": GoTo Failed
            Yr = CLng(Parts(i))
        Case "m"
            If Len(Parts(i)) > 2 Then Why = "the month has more than two digits": GoTo Failed
            Mo = CLng(Parts(i))
        Case "d"
            If Len(Parts(i)) > 2 Then Why = "the day has more than two digits": GoTo Failed
            Da = CLng(Parts(i))
        End Select
    Next i
    If Mo < 1 Or Mo > 12 Then Why = "there is no month " & Mo: GoTo Failed
    If Da < 1 Or Da > 31 Then Why = "there is no day " & Da: GoTo Failed

    ' DateSerial rolls over (31/02 is 3 March): check the day survived
    Result = DateSerial(Yr, Mo, Da)
    If Day(Result) <> Da Then Why = "month " & Mo & " has no day " & Da: GoTo Failed

    GetDateValue = Result
    Exit Function

Failed:
    Why = "cannot read """ & d & """ as a date (order " & Order & "): " & Why
    LogIt LOG_WARNING, PROC_NAME, Why
    Err.Raise 5, MODULE_NAME & "." & PROC_NAME, PROC_NAME & ": " & Why
End Function

' ============================================================================
' PUBLIC FUNCTIONS - TIME OF DAY
' ============================================================================

'=======================================================
' Function: GetTime
' Purpose: Read a time of day such as "1:30 PM" or "13:30" as hours
'
' Description:
'   Reads "h:mm" or a number of hours ("9", "1.5" - always a point,
'   whatever the system's decimal separator), with an optional AM or PM
'   in any case and spaces anywhere. With AM/PM the 12-hour clock
'   applies: 12 AM is 0, 1-11 AM as written, 12 PM is 12, 1-11 PM add
'   12; the hour must be 1 to 12. Without, the hour must be 0 to 23.
'   Raises error 5 (and logs a warning) when s is not such a time.
'
' Parameters:
'   s - the time text. Required.
'
' Returns:
'   Double - the time in hours, e.g. 13.5
'
' Usage:
'   h = GetTime("1:30 PM")     ' 13.5
'   h = GetTime("12:15 am")    ' 0.25
'=======================================================
Public Function GetTime(ByVal s As String) As Double
    Const PROC_NAME As String = "GetTime"
    Dim Text As String
    Dim IsAm As Boolean
    Dim IsPm As Boolean
    Dim Parts() As String
    Dim Hours As Double
    Dim Why As String

    IsPm = InStr(1, s, "PM", vbTextCompare) > 0
    IsAm = InStr(1, s, "AM", vbTextCompare) > 0
    If IsAm And IsPm Then Why = "it holds both AM and PM": GoTo Failed
    Text = Replace(s, "PM", vbNullString, Compare:=vbTextCompare)
    Text = Replace(Text, "AM", vbNullString, Compare:=vbTextCompare)
    Text = Replace(Text, " ", vbNullString)

    If InStr(Text, ":") > 0 Then
        Parts = Split(Text, ":")
        If UBound(Parts) <> 1 Then Why = "it is not h:mm": GoTo Failed
        If Not IsDigits(Parts(0), 1, 2) Or Not IsDigits(Parts(1), 1, 2) Then
            Why = "h:mm needs one or two digits on each side"
            GoTo Failed
        End If
        If CLng(Parts(1)) > 59 Then Why = "the minutes are over 59": GoTo Failed
        Hours = CLng(Parts(0)) + CLng(Parts(1)) / 60
    ElseIf IsHourNumber(Text) Then
        Hours = Val(Text)
    Else
        Why = "it is neither h:mm nor a number of hours"
        GoTo Failed
    End If

    If IsAm Or IsPm Then
        If Hours < 1 Or Hours >= 13 Then Why = "a 12-hour time runs from 1:00 to 12:59": GoTo Failed
        If Hours >= 12 Then Hours = Hours - 12
        If IsPm Then Hours = Hours + 12
    ElseIf Hours >= 24 Then
        Why = "the hour is over 23"
        GoTo Failed
    End If

    GetTime = Hours
    Exit Function

Failed:
    Why = "cannot read """ & s & """ as a time: " & Why
    LogIt LOG_WARNING, PROC_NAME, Why
    Err.Raise 5, MODULE_NAME & "." & PROC_NAME, PROC_NAME & ": " & Why
End Function

'=======================================================
' Function: TimeFormat
' Purpose: Rewrite a time of day as "h:mm AM/PM"
'
' Description:
'   Reads s with GetTime and writes it in 12-hour form, rounded to the
'   nearest minute (a minute that rounds up carries into the hour; a
'   time that rounds to 24:00 is "12:00 AM"). "AM" and "PM" are written
'   in English whatever the system language. Raises error 5 when s is
'   not a time GetTime reads.
'
' Parameters:
'   s - the time text, as GetTime takes it. Required.
'
' Returns:
'   String - e.g. "1:30 PM", "12:15 AM"
'
' Usage:
'   s = TimeFormat("13:30")    ' "1:30 PM"
'=======================================================
Public Function TimeFormat(ByVal s As String) As String
    Dim Minutes As Long
    Dim Hour24 As Long
    Dim Hour12 As Long

    Minutes = Int(GetTime(s) * 60 + 0.5) Mod 1440
    Hour24 = Minutes \ 60
    Hour12 = Hour24 Mod 12
    If Hour12 = 0 Then Hour12 = 12
    TimeFormat = Hour12 & ":" & Format$(Minutes Mod 60, "00") & IIf(Hour24 >= 12, " PM", " AM")
End Function

' ============================================================================
' PUBLIC FUNCTIONS - DURATIONS
' ============================================================================

'=======================================================
' Function: FormatPeriod
' Purpose: Write a duration - seconds, or the time between two dates - as text
'
' Description:
'   Start is the duration in seconds; or, when Start is a date (a Date,
'   or text IsDate reads that is not a number), the duration is the time
'   from Start to Finish, either way round - to Now when Finish is left
'   out. Pass the dates themselves: in VBA a Date minus a Date is a
'   Double (days), which is read here as seconds. The duration (sign ignored) is rounded to the nearest
'   SmallestUnit, half up, then split into seconds, minutes, hours, days
'   and years (365
'   days), up to the unit RoundTo names; what is above RoundTo is
'   counted in that unit. Hours, minutes and seconds are written
'   "hh:mm:ss" from the largest one that is not zero, without trailing
'   ":00" groups, followed by that unit's name - singular when the whole
'   clock part is exactly one of it ("01 hour"), plural otherwise ("01:30
'   minutes"). Days and years follow as "n day(s)", "n year(s)"; the
'   pieces are joined with ", " and the last with " and " (" og " in
'   Norwegian). Zero gives "". Raises error 5 (and logs a warning) when
'   Start is neither a number nor a date, Finish is given and they are
'   not both dates, or RoundTo or SmallestUnit is out of range. RoundTo was
'   the second argument before 2.0: FormatPeriod(s, 2) now raises 5.
'
' Parameters:
'   Start        - the duration in seconds; or the start date. Required.
'   Finish       - the end date (a Date, or text IsDate reads). Optional;
'                  with a start date, default Now.
'   RoundTo      - the largest unit: 0 seconds, 1 minutes, 2 hours,
'                  3 days, 4 years. Default 4.
'   Lang         - 1 English, 2 Norwegian; any other value English.
'                  Default 1.
'   SmallestUnit - the smallest unit written, as RoundTo counts them;
'                  the duration is rounded to it. 0 to RoundTo. Default 0.
'
' Returns:
'   String - e.g. "02 minutes", "01:01:01 hours and 1 day"
'
' Usage:
'   s = FormatPeriod(120)                       ' "02 minutes"
'   s = FormatPeriod(90061)                     ' "01:01:01 hours and 1 day"
'   s = FormatPeriod(59, , , 2)                 ' "59 sekunder"
'   s = FormatPeriod(11000, SmallestUnit:=1)    ' "03:03 hours"
'   s = FormatPeriod(StartedAt)                 ' the time since StartedAt
'   s = FormatPeriod(StartedAt, EndedAt)        ' the time between them
'=======================================================
Public Function FormatPeriod(ByVal Start As Variant, Optional ByVal Finish As Variant, _
                             Optional ByVal RoundTo As Long = 4, Optional ByVal Lang As Long = 1, _
                             Optional ByVal SmallestUnit As Long = 0) As String
    Const PROC_NAME As String = "FormatPeriod"
    Dim Sizes(0 To 4) As Variant
    Dim Counts(0 To 4) As Variant
    Dim Names(0 To 9) As String
    Dim Pieces(0 To 2) As String
    Dim PieceCount As Long
    Dim Conjunction As String
    Dim Total As Variant
    Dim Clock As String
    Dim Top As Long
    Dim i As Long
    Dim Why As String

    If RoundTo < 0 Or RoundTo > 4 Then Why = "RoundTo is " & RoundTo & "; it must be 0 to 4": GoTo Failed
    If SmallestUnit < 0 Or SmallestUnit > RoundTo Then
        Why = "SmallestUnit is " & SmallestUnit & "; it must be 0 to RoundTo (" & RoundTo & ")"
        GoTo Failed
    End If
    If IsObject(Start) Then Why = "Start is an object": GoTo Failed
    If IsMissing(Finish) Then
        ' a start date alone: the time since then
        If VarType(Start) = vbDate Or (VarType(Start) = vbString And Not IsNumeric(Start) And IsDate(Start)) Then
            Finish = Now
        ElseIf Not IsNumeric(Start) Then
            Why = "Start is neither a number of seconds nor a date"
            GoTo Failed
        End If
    End If
    If Not IsMissing(Finish) Then
        If IsObject(Finish) Then Why = "Finish is an object": GoTo Failed
        If Not IsDateArg(Start) Or Not IsDateArg(Finish) Then
            Why = "Start and Finish must both be dates (RoundTo is the third argument since 2.0)"
            GoTo Failed
        End If
    End If

    If Lang = 2 Then
        Names(0) = " sekund": Names(5) = " sekunder"
        Names(1) = " minutt": Names(6) = " minutter"
        Names(2) = " time": Names(7) = " timer"
        Names(3) = " dag": Names(8) = " dager"
        Names(4) = " " & ChrW$(229) & "r": Names(9) = " " & ChrW$(229) & "r"
        Conjunction = " og "
    Else
        Names(0) = " second": Names(5) = " seconds"
        Names(1) = " minute": Names(6) = " minutes"
        Names(2) = " hour": Names(7) = " hours"
        Names(3) = " day": Names(8) = " days"
        Names(4) = " year": Names(9) = " years"
        Conjunction = " and "
    End If

    Sizes(0) = CDec(1)
    Sizes(1) = CDec(60)
    Sizes(2) = CDec(3600)
    Sizes(3) = CDec(86400)
    Sizes(4) = CDec(31536000)

    If IsMissing(Finish) Then
        Total = Abs(CDec(Start))
    Else
        ' whole days, then the times of day: DateDiff("s") overflows a Long
        ' past 68 years, and before 1900 a Date's time is not its fraction
        Total = Abs(CDec(DateDiff("d", CDate(Start), CDate(Finish))) * 86400 + _
            DateDiff("s", TimeValue(CDate(Start)), TimeValue(CDate(Finish))))
    End If
    Total = Int(Total / Sizes(SmallestUnit) + CDec(0.5)) * Sizes(SmallestUnit)
    For i = RoundTo To 0 Step -1
        Counts(i) = Int(Total / Sizes(i))
        Total = Total - Counts(i) * Sizes(i)
    Next i

    ' The clock part: from the largest clock unit that is not zero
    Top = -1
    For i = IIf(RoundTo < 2, RoundTo, 2) To 0 Step -1
        If Counts(i) > 0 Then Top = i: Exit For
    Next i
    If Top >= 0 Then
        For i = Top To 0 Step -1
            Clock = Clock & ":" & Format$(Counts(i), "00")
        Next i
        Clock = Mid$(Clock, 2)
        Do While Right$(Clock, 3) = ":00"
            Clock = Left$(Clock, Len(Clock) - 3)
        Loop
        If Clock = "01" Then Clock = Clock & Names(Top) Else Clock = Clock & Names(Top + 5)
        Pieces(PieceCount) = Clock
        PieceCount = PieceCount + 1
    End If

    For i = 3 To RoundTo
        If Counts(i) = 1 Then
            Pieces(PieceCount) = Counts(i) & Names(i)
            PieceCount = PieceCount + 1
        ElseIf Counts(i) > 1 Then
            Pieces(PieceCount) = Counts(i) & Names(i + 5)
            PieceCount = PieceCount + 1
        End If
    Next i

    Select Case PieceCount
    Case 1: FormatPeriod = Pieces(0)
    Case 2: FormatPeriod = Pieces(0) & Conjunction & Pieces(1)
    Case 3: FormatPeriod = Pieces(0) & ", " & Pieces(1) & Conjunction & Pieces(2)
    End Select
    Exit Function

Failed:
    LogIt LOG_WARNING, PROC_NAME, Why
    Err.Raise 5, MODULE_NAME & "." & PROC_NAME, PROC_NAME & ": " & Why
End Function

' ============================================================================
' PUBLIC FUNCTIONS - WEEKS
' ============================================================================

'=======================================================
' Function: WeekOneStart
' Purpose: The first day of week 1 of a year
'
' Description:
'   Week 1 is set by FirstWeek, as VBA's DatePart takes it:
'   vbFirstFourDays (ISO 8601) the week holding at least four days of
'   the new year - the one with the first Thursday when weeks start on
'   Monday; vbFirstJan1 the week holding 1 January; vbFirstFullWeek the
'   first week wholly in the new year. vbUseSystem / vbUseSystemDayOfWeek
'   take the system's setting. Week 1 can start in the previous December.
'   Uses day numbers, not day names, so it works in any language.
'   Raises error 5 (and logs a warning) for a year outside 100-9998 or a
'   FirstDay or FirstWeek VBA does not define.
'
' Parameters:
'   Yr        - the year, four digits. Default (0): the current year.
'   FirstDay  - the day weeks start on. Default vbMonday.
'   FirstWeek - which week is week 1. Default vbFirstFourDays.
'
' Returns:
'   Date - the first day of week 1
'
' Usage:
'   d = WeekOneStart(2025)                          ' 30/12/2024 (ISO)
'   d = WeekOneStart(2025, vbSunday, vbFirstJan1)   ' 29/12/2024
'=======================================================
Public Function WeekOneStart(Optional ByVal Yr As Long, Optional ByVal FirstDay As VbDayOfWeek = vbMonday, _
                             Optional ByVal FirstWeek As VbFirstWeekOfYear = vbFirstFourDays) As Date
    Dim Jan1 As Date
    Dim Offset As Long

    If Yr = 0 Then Yr = Year(Date)
    CheckWeekRules "WeekOneStart", Yr, FirstDay, FirstWeek

    Jan1 = DateSerial(Yr, 1, 1)
    Offset = Weekday(Jan1, FirstDay) - 1        ' days of that week before 1 January
    WeekOneStart = Jan1 - Offset
    Select Case FirstWeek
    Case vbFirstFourDays
        If 7 - Offset < 4 Then WeekOneStart = WeekOneStart + 7
    Case vbFirstFullWeek
        If Offset > 0 Then WeekOneStart = WeekOneStart + 7
    End Select
End Function

'=======================================================
' Function: WeeksInYear
' Purpose: How many weeks a year has
'
' Description:
'   The days from this year's week 1 to next year's, divided by 7: 52 or
'   53. Takes the same rules as WeekOneStart, and raises error 5 for the
'   same bad arguments.
'
' Parameters:
'   Yr        - the year. Default (0): the current year.
'   FirstDay  - the day weeks start on. Default vbMonday.
'   FirstWeek - which week is week 1. Default vbFirstFourDays.
'
' Returns:
'   Long - 52 or 53
'
' Usage:
'   n = WeeksInYear(2026)    ' 53 (ISO)
'=======================================================
Public Function WeeksInYear(Optional ByVal Yr As Long, Optional ByVal FirstDay As VbDayOfWeek = vbMonday, _
                            Optional ByVal FirstWeek As VbFirstWeekOfYear = vbFirstFourDays) As Long
    If Yr = 0 Then Yr = Year(Date)
    WeeksInYear = CLng((WeekOneStart(Yr + 1, FirstDay, FirstWeek) - WeekOneStart(Yr, FirstDay, FirstWeek)) / 7)
End Function

'=======================================================
' Function: WeekNumber
' Purpose: The week number of a date
'
' Description:
'   Counts from the week 1 the date falls in, by the same rules as
'   WeekOneStart: a date before its year's week 1 is in the previous
'   year's last week, and a date on or after next year's week 1 is in
'   week 1 - so 29/12/2025 is ISO week 1 (of 2026). With the ISO
'   defaults it agrees with DatePart("ww", d, vbMonday, vbFirstFourDays)
'   on every day 2000-2040 (measured in Excel and Word, 26-11-17). With
'   vbFirstJan1, DatePart gives 53 or 54 to the last days of December in
'   the week of 1 January, where this gives 1. The time is ignored.
'
' Parameters:
'   Dt        - the date. Required.
'   FirstDay  - the day weeks start on. Default vbMonday.
'   FirstWeek - which week is week 1. Default vbFirstFourDays.
'
' Returns:
'   Long - 1 to 53
'
' Usage:
'   n = WeekNumber(Date)                     ' ISO week
'   n = WeekNumber(Date, vbSunday, vbFirstJan1)
'=======================================================
Public Function WeekNumber(ByVal Dt As Date, Optional ByVal FirstDay As VbDayOfWeek = vbMonday, _
                           Optional ByVal FirstWeek As VbFirstWeekOfYear = vbFirstFourDays) As Long
    Dim Day1 As Date
    Dim Start As Date

    Day1 = DateSerial(Year(Dt), Month(Dt), Day(Dt))
    Start = WeekOneStart(Year(Day1) + 1, FirstDay, FirstWeek)
    If Day1 < Start Then
        Start = WeekOneStart(Year(Day1), FirstDay, FirstWeek)
        If Day1 < Start Then Start = WeekOneStart(Year(Day1) - 1, FirstDay, FirstWeek)
    End If
    WeekNumber = CLng(Day1 - Start) \ 7 + 1
End Function

' ============================================================================
' PRIVATE HELPER FUNCTIONS - LOCAL FORMATS, TIMES AND WEEKS
' ============================================================================

'=======================================================
' Function: ShortDateFromFormat
' Purpose: GetDateFormat's pattern built from Format$'s "Short Date"
'
' Description:
'   GetDateFormat's Mac branch, where there is no registry: formats
'   22/11/2033 and 02/01/2033 as "Short Date" and reads the numbers.
'   2033 is yyyy, 33 yy, 11 the month and 22 the day; whether 02/01
'   comes out as "01" and "02" or "1" and "2" sets mm/m and dd/d. The
'   text between the numbers is copied as it is. Returns "" when the
'   output holds letters (month names) or not exactly a day, a month
'   and a year. Runs on Windows too, where it is tested against the
'   registry pattern.
'
' Returns:
'   String - e.g. "dd/mm/yyyy", or "" when it cannot tell
'
' Usage:
'   s = ShortDateFromFormat()
'=======================================================
Private Function ShortDateFromFormat() As String
    Dim Sample As String
    Dim Early As String
    Dim Result As String
    Dim Number As String
    Dim Found As String
    Dim Index As Long
    Dim i As Long
    Dim Ch As String

    Sample = Format$(DateSerial(2033, 11, 22), "Short Date") & " "
    Early = Format$(DateSerial(2033, 1, 2), "Short Date")

    For i = 1 To Len(Sample)
        Ch = Mid$(Sample, i, 1)
        If Ch Like "#" Then
            Number = Number & Ch
        Else
            If Len(Number) > 0 Then
                Index = Index + 1
                Select Case Number
                Case "2033"
                    Result = Result & "yyyy": Found = Found & "y"
                Case "33"
                    Result = Result & "yy": Found = Found & "y"
                Case "11"
                    If Len(NumberAt(Early, Index)) = 2 Then Result = Result & "mm" Else Result = Result & "m"
                    Found = Found & "m"
                Case "22"
                    If Len(NumberAt(Early, Index)) = 2 Then Result = Result & "dd" Else Result = Result & "d"
                    Found = Found & "d"
                Case Else
                    Exit Function               ' not a day, month or year of the sample
                End Select
                Number = vbNullString
            End If
            If UCase$(Ch) <> LCase$(Ch) Then Exit Function      ' a month or day name
            If i < Len(Sample) Then Result = Result & Ch
        End If
    Next i

    If Len(Found) = 3 And InStr(Found, "y") > 0 And InStr(Found, "m") > 0 And InStr(Found, "d") > 0 Then
        ShortDateFromFormat = Trim$(Result)
    End If
End Function

'=======================================================
' Function: NumberAt
' Purpose: The Index-th run of digits in Text (ShortDateFromFormat's helper)
'
' Parameters:
'   Text  - the text. Required.
'   Index - which run, 1 first. Required.
'
' Returns:
'   String - the digits, or "" when Text has fewer runs
'
' Usage:
'   s = NumberAt("2/1/2033", 2)    ' "1"
'=======================================================
Private Function NumberAt(ByVal Text As String, ByVal Index As Long) As String
    Dim Count As Long
    Dim InNumber As Boolean
    Dim i As Long
    Dim Ch As String

    For i = 1 To Len(Text)
        Ch = Mid$(Text, i, 1)
        If Ch Like "#" Then
            If Not InNumber Then Count = Count + 1: InNumber = True
            If Count = Index Then NumberAt = NumberAt & Ch
        Else
            InNumber = False
            If Count = Index Then Exit Function
        End If
    Next i
End Function

'=======================================================
' Function: IsDateArg
' Purpose: Whether a value is a date FormatPeriod can take: a Date, or text IsDate reads
'
' Parameters:
'   Value - the value. Required.
'
' Returns:
'   Boolean - True when it is
'
' Usage:
'   If IsDateArg(Finish) Then ...
'=======================================================
Private Function IsDateArg(ByVal Value As Variant) As Boolean
    If VarType(Value) = vbDate Then
        IsDateArg = True
    ElseIf VarType(Value) = vbString Then
        IsDateArg = IsDate(Value)
    End If
End Function

'=======================================================
' Function: DateOrder
' Purpose: The order of day, month and year in a Format pattern
'
' Description:
'   Reads the first d, m and y outside "quoted" literals. Returns "" when
'   one is missing or the pattern names the month or the day (mmm, ddd),
'   which GetDateValue cannot read as numbers.
'
' Parameters:
'   Pattern - the pattern in lower case, e.g. "dd/mm/yyyy". Required.
'
' Returns:
'   String - "dmy", "mdy", "ymd" (or another order), or ""
'
' Usage:
'   Order = DateOrder(LCase$(GetDateFormat))
'=======================================================
Private Function DateOrder(ByVal Pattern As String) As String
    Dim InQuote As Boolean
    Dim i As Long
    Dim Ch As String

    For i = 1 To Len(Pattern)
        Ch = Mid$(Pattern, i, 1)
        If Ch = Chr$(34) Then
            InQuote = Not InQuote
        ElseIf Not InQuote Then
            Select Case Ch
            Case "d", "m", "y"
                If InStr(DateOrder, Ch) = 0 Then DateOrder = DateOrder & Ch
            End Select
        End If
    Next i
    If Len(DateOrder) <> 3 Or InStr(Pattern, "mmm") > 0 Or InStr(Pattern, "ddd") > 0 Then
        DateOrder = vbNullString
    End If
End Function

'=======================================================
' Function: IsDigits
' Purpose: Whether Text is only digits, MinLen to MaxLen of them
'
' Parameters:
'   Text   - the text. Required.
'   MinLen - the fewest digits allowed. Required.
'   MaxLen - the most digits allowed. Required.
'
' Returns:
'   Boolean - True when it is
'
' Usage:
'   If IsDigits(Parts(1), 1, 2) Then ...
'=======================================================
Private Function IsDigits(ByVal Text As String, ByVal MinLen As Long, ByVal MaxLen As Long) As Boolean
    If Len(Text) < MinLen Or Len(Text) > MaxLen Then Exit Function
    IsDigits = Not (Text Like "*[!0-9]*")
End Function

'=======================================================
' Function: IsHourNumber
' Purpose: Whether Text is a plain number of hours ("9", "1.5")
'
' Description:
'   Digits with at most one point, at least one digit, up to 10
'   characters - what Val reads the same on every system.
'
' Parameters:
'   Text - the text, spaces removed. Required.
'
' Returns:
'   Boolean - True when it is
'
' Usage:
'   If IsHourNumber(Text) Then Hours = Val(Text)
'=======================================================
Private Function IsHourNumber(ByVal Text As String) As Boolean
    If Len(Text) = 0 Or Len(Text) > 10 Then Exit Function
    If Text Like "*[!0-9.]*" Then Exit Function
    If Len(Text) - Len(Replace(Text, ".", vbNullString)) > 1 Then Exit Function
    IsHourNumber = (Text Like "*#*")
End Function

'=======================================================
' Sub: CheckWeekRules
' Purpose: Check the week functions' arguments, and resolve "use system"
'
' Description:
'   Replaces vbUseSystemDayOfWeek and vbUseSystem by the system's day and
'   week-1 rule (SystemFirstDay, SystemFirstWeek). Raises error 5 (and
'   logs a warning) for a year outside 100-9998 or a value VBA does not
'   define.
'
' Parameters:
'   ProcName  - the calling function, for the message. Required.
'   Yr        - the year. Required.
'   FirstDay  - (ByRef) the day weeks start on; 0 comes back resolved.
'   FirstWeek - (ByRef) the week-1 rule; 0 comes back resolved.
'
' Usage:
'   CheckWeekRules "WeekOneStart", Yr, FirstDay, FirstWeek
'=======================================================
Private Sub CheckWeekRules(ByVal ProcName As String, ByVal Yr As Long, _
                           ByRef FirstDay As VbDayOfWeek, ByRef FirstWeek As VbFirstWeekOfYear)
    Dim Why As String

    If Yr < 100 Or Yr > 9998 Then
        Why = "the year is " & Yr & "; it must be 100 to 9998"
    ElseIf FirstDay < vbUseSystemDayOfWeek Or FirstDay > vbSaturday Then
        Why = "FirstDay is " & FirstDay & "; it must be vbUseSystemDayOfWeek (0) or vbSunday to vbSaturday (1-7)"
    ElseIf FirstWeek < vbUseSystem Or FirstWeek > vbFirstFullWeek Then
        Why = "FirstWeek is " & FirstWeek & "; it must be vbUseSystem (0), vbFirstJan1, vbFirstFourDays or vbFirstFullWeek (1-3)"
    End If
    If Len(Why) > 0 Then
        LogIt LOG_WARNING, ProcName, Why
        Err.Raise 5, MODULE_NAME & "." & ProcName, ProcName & ": " & Why
    End If

    If FirstDay = vbUseSystemDayOfWeek Then FirstDay = SystemFirstDay()
    If FirstWeek = vbUseSystem Then FirstWeek = SystemFirstWeek(FirstDay)
End Sub

'=======================================================
' Function: SystemFirstDay
' Purpose: The day the system's weeks start on
'
' Description:
'   Where Sunday 1 January 2023 falls in the system's week tells which
'   day comes first.
'
' Returns:
'   VbDayOfWeek - vbSunday to vbSaturday
'
' Usage:
'   FirstDay = SystemFirstDay()
'=======================================================
Private Function SystemFirstDay() As VbDayOfWeek
    Dim Position As Long

    Position = Weekday(DateSerial(2023, 1, 1), vbUseSystemDayOfWeek)
    SystemFirstDay = ((8 - Position) Mod 7) + 1
End Function

'=======================================================
' Function: SystemFirstWeek
' Purpose: The system's week-1 rule
'
' Description:
'   Finds the rule under which DatePart numbers 1 January the same as
'   it does with vbUseSystem, over 2015-2022 - eight years whose
'   1 January falls on every day of the week. vbFirstJan1 if none does.
'
' Parameters:
'   FirstDay - the day weeks start on (resolved, 1-7). Required.
'
' Returns:
'   VbFirstWeekOfYear - vbFirstJan1, vbFirstFourDays or vbFirstFullWeek
'
' Usage:
'   FirstWeek = SystemFirstWeek(FirstDay)
'=======================================================
Private Function SystemFirstWeek(ByVal FirstDay As VbDayOfWeek) As VbFirstWeekOfYear
    Dim Rule As Long
    Dim Yr As Long
    Dim Same As Boolean

    For Rule = vbFirstJan1 To vbFirstFullWeek
        Same = True
        For Yr = 2015 To 2022
            If DatePart("ww", DateSerial(Yr, 1, 1), FirstDay, vbUseSystem) <> _
               DatePart("ww", DateSerial(Yr, 1, 1), FirstDay, Rule) Then
                Same = False
                Exit For
            End If
        Next Yr
        If Same Then
            SystemFirstWeek = Rule
            Exit Function
        End If
    Next Rule
    SystemFirstWeek = vbFirstJan1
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
