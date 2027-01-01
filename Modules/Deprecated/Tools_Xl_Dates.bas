Attribute VB_Name = "Tools_Xl_Dates"
Option Explicit

'=======================================================
' Module: Tools_Xl_Dates
' Library: VBA-Utilities
' Purpose: Deprecated - moved into Tools_DateTime
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows, Mac (no code left)
'
' Description:
'   Was DatesModule (Modules.xlsb archive). Deprecated on 26-11-17 and
'   emptied: GetDateFormat, GetDateValue, getTime (now GetTime),
'   TimeFormat and FormatPeriod moved into Tools_DateTime 2.0, fixed and
'   host-neutral, and its commented-out Year1StWeekStart / LastWeekNum
'   became Tools_DateTime's WeekOneStart, WeeksInYear and WeekNumber.
'   Kept so that files still carrying DatesModule update: manifest.json
'   maps each procedure to Tools_DateTime, and Tools_DateTime supersedes
'   this one.
'
' Dependencies:
'   None
'
' Change Log:
'   v2.0 - 26-11-17
'       * Deprecated and emptied: everything moved into Tools_DateTime 2.0
'         (GetDateFormat, GetDateValue, GetTime, TimeFormat, FormatPeriod;
'         week functions rewritten). An update replaces it with
'         Tools_DateTime (manifest.json).
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was DatesModule); house
'         documentation added
'   Full wording and older entries: ChangeLogs/Tools_Xl_Dates.txt (VBA-Utilities repo)
'=======================================================
