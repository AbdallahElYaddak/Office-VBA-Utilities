Attribute VB_Name = "UserForm_Calendar"
Option Explicit
'=======================================================
' Module: UserForm_Calendar
' Library: VBA-Utilities
' Purpose: Theme enum and date helpers for frmETRcalendar
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 5.0
' Platforms: Windows, Mac (untested; GetCalendarDateFormat reads Windows'
'            regional settings through WScript.Shell, and Format's Short
'            Date on Mac)
'
' Description:
'   The parts of the calendar that have to live in a standard module:
'   the CalendarThemes enum the form's Caltheme property returns, and two
'   helpers - GetCalendarDateFormat, the user's short-date pattern written
'   for VBA's Format, and IsLoaded, whether a UserForm is loaded. The
'   form's clock runs on its own SafeTimer (frmETRcalendar 3.1).
'   Tools_DateTime has the same function as GetDateFormat; this copy
'   keeps the calendar free of other modules.
'
' Usage:
'   f = GetCalendarDateFormat               ' e.g. "dd/mm/yyyy"
'   If IsLoaded("frmETRcalendar") Then ...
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
' Change Log:
'   v5.0 - 26-11-17
'       * GetDateFormat renamed GetCalendarDateFormat: Tools_DateTime 2.0
'         has a Public GetDateFormat, and the two in one project do not
'         compile. On a Mac it reads Format's Short Date.
'   v4.1 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v4.0 - 26-10-24
'       * StartTimer, EndTimer and TimerProc removed with the user32 timer:
'         frmETRcalendar 3.1 runs its clock on a SafeTimer.
'   v3.0 - 26-10-24
'       * Into VBA-Utilities. The calendar's shared state moved into the
'         form and CalendarButtons: CurMonth, CurYear, frmYr, ToYr,
'         MyBackColor, MyForeColor, CurDateColor, CurDateForeColor,
'         NotCurDateColor and the Day_* / Mo_* constants are no longer
'         Public here; tim (unused) is gone; TimerSeconds is Private.
'       * GetDateFormat reads the Windows short-date pattern
'         (sShortDate) instead of Application.International, whose
'         index numbers are Excel's and wrong in Word.
'       * The clock timer: StartTimer replaces a timer already running,
'         EndTimer forgets the id, TimerProc has Windows' TIMERPROC header
'         (one for 32- and 64-bit), and TimerProcA finds the calendar in
'         VBA.UserForms instead of through its default instance, so it
'         never loads an unloaded one.
'       * Errors go to LogIt (NO_TOOLS_LOG pattern) instead of
'         Debug.Print.
'   v2.1 - Oct 2026
'       * Declares every type, no behaviour change: Day_* and Mo_* constants
'         typed: the Ymax ones As Double, the rest As Integer
'   v2.0 - Nov 2025
'       * Removed commented-out dead code (Win32 API declarations)
'       * Enabled Option Explicit
'       * Added comprehensive error handling
'       * Added module and procedure documentation
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/UserForm_Calendar.txt (VBA-Utilities repo)
'=======================================================

'===============================================================================
' MODULE-LEVEL CONSTANTS AND VARIABLES
'===============================================================================

Private Const MODULE_NAME As String = "UserForm_Calendar"

' Log levels for LogIt (Tools_Log's LogLevel values)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' What GetCalendarDateFormat returns when the system's pattern cannot be read
Private Const FALLBACK_DATE_FORMAT As String = "m/d/yyyy"

'===============================================================================
' CALENDAR THEMES ENUMERATION
'===============================================================================
' The colour themes frmETRcalendar offers (its Caltheme property)
'===============================================================================
Public Enum CalendarThemes
    Venom = 0
    MartianRed = 1
    ArcticBlue = 2
    Greyscale = 3
End Enum

'===============================================================================
' UTILITY FUNCTIONS
'===============================================================================

'-------------------------------------------------------------------------------
' Function: GetCalendarDateFormat
' Purpose: The user's short-date pattern, written for VBA's Format
'
' Description:
'   Reads sShortDate under HKCU\Control Panel\International - what
'   Windows' Region settings call "Short date" - and turns it into a
'   pattern VBA's Format reads the same way: a lone y (year without the
'   century) becomes yy, since Format's y is the day of the year; a
'   'quoted' literal becomes a "quoted" one; the era (g, gg) is dropped.
'   Works in any host: it reads Windows, not Application.International,
'   whose index numbers differ between Excel and Word. Falls back to
'   "m/d/yyyy" when the setting cannot be read. On a Mac, where there is
'   no registry, it builds the pattern from what Format$ writes for
'   "Short Date" (ShortDateFromFormat). Tools_DateTime's GetDateFormat is
'   the same function; this copy keeps the calendar free of other modules.
'
' Returns:
'   String - e.g. "dd/mm/yyyy", "m/d/yyyy", "yyyy-mm-dd"
'
' Usage:
'   f = GetCalendarDateFormat
'   Debug.Print Format(Date, GetCalendarDateFormat)
'-------------------------------------------------------------------------------
Public Function GetCalendarDateFormat() As String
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
        LogIt LOG_WARNING, "GetCalendarDateFormat", "Format's Short Date (" & _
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

    GetCalendarDateFormat = Trim$(Result)
    If Len(GetCalendarDateFormat) = 0 Then GoTo Fallback
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, "GetCalendarDateFormat", "Error " & Err.Number & ": " & Err.Description
Fallback:
    GetCalendarDateFormat = FALLBACK_DATE_FORMAT
End Function

'-------------------------------------------------------------------------------
' Function: IsLoaded
' Purpose: Checks if a UserForm is currently loaded in memory
'
' Parameters:
'   FormName - String name of the UserForm to check
'
' Returns:
'   Boolean - True if the form is loaded, False otherwise
'
' Description:
'   Iterates through the VBA.UserForms collection to find a form
'   matching the specified name. Used to prevent errors when
'   accessing form controls that may have been unloaded.
'
' Usage:
'   If IsLoaded("frmETRcalendar") Then
'       frmETRcalendar.lblClock.Caption = Time
'   End If
'-------------------------------------------------------------------------------
Public Function IsLoaded(FormName As String) As Boolean
    On Error GoTo ErrorHandler
    
    Dim Frm As Object
    
    IsLoaded = False
    
    For Each Frm In VBA.UserForms
        If Frm.Name = FormName Then
            IsLoaded = True
            Exit Function
        End If
    Next Frm
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "IsLoaded", "Error " & Err.Number & ": " & Err.Description
    IsLoaded = False
End Function


'-------------------------------------------------------------------------------
' Function: ShortDateFromFormat
' Purpose: GetCalendarDateFormat's pattern built from Format$'s "Short Date"
'
' Description:
'   GetCalendarDateFormat's Mac branch, where there is no registry: formats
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
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in cannot answer it.
'   A project without Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional
'   compilation in the banner) and the entries go to the Immediate window.
'   There is no error trap: WriteLog handles its own errors. Read Err
'   before calling, as the usual "Error " & Err.Number argument does.
'   Its entries are marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "StartTimer", "Error " & Err.Number & ": " & Err.Description
'-------------------------------------------------------------------------------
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

'===============================================================================
' END OF MODULE
'===============================================================================
