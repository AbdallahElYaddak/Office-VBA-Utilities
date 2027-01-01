Attribute VB_Name = "Tools_Xl_Boost"
Option Explicit

'=======================================================
' Module: Tools_Xl_Boost
' Library: VBA-Utilities
' Purpose: Application performance optimization utilities
' Deprecated: superseded by Tools_Boost (Host: Any; Excel, Word, Access,
'             PowerPoint). Kept for projects not yet moved. Do not import
'             both: Tools_Xl_Boost and Tools_Boost define the same
'             Public names (Boost, EndAll, PrintTimer).
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.6
' Platforms: Windows, Mac (untested)
'
' Description:
'   Provides functions to temporarily disable screen updating
'   and alerts to improve performance during bulk operations.
'   Uses reference counting to safely handle nested boost calls.
'
'   The module also includes timing utilities for performance
'   profiling during development.
'
' Usage:
'   Boost True          ' Start performance boost
'   ' ... perform operations ...
'   Boost False         ' End performance boost
'
'   ' For nested operations:
'   Boost True          ' BCount = 1
'     Boost True        ' BCount = 2
'     Boost False       ' BCount = 1 (still boosted)
'   Boost False         ' BCount = 0 (unboosted)
'
'   ' Force immediate restore:
'   Boost False, True   ' Resets counter and restores immediately
'
' Module Variables:
'   BCount - Reference counter for nested boost calls
'   LastT - Last timer value for PrintTimer function
'   DebugMode - Enable/disable debug timing output
'
' Dependencies:
'   - Host: Excel (xlCalculationManual, xlWait, ActiveSheet)
'
' Change Log:
'   v2.6 - 26-09-27
'       * Renamed from Tools_Boost_Excel. Still deprecated in favour of
'         Tools_Boost.
'       * Boost: the SearchFormat reset runs on one cell and works with a
'         chart sheet in front (uses the first worksheet; it failed
'         silently before). Unused Fnd removed.
'       * Corrects v2.0's entry: its On Error rework, UI-state recovery,
'         logging and "Falst" fix were never done; Fnd removed here.
'   v2.5 - 26-09-27
'       * Docs only: Platforms and Library lines, Dependencies corrected.
'         No code changed.
'   v2.4 - 26-09-26
'       * Marked deprecated in favour of Tools_Boost. No code changed.
'   v2.3 - 26-09-24
'       * Author line set to Abdallah Ali. No code changed.
'   v2.2 - 26-09-24
'       * Added comment blocks to Boost and PrintTimer. No code changed.
'   v2.1 - 26-09-24
'       * EndAll now forces the unboost; it set IncludeCalc instead of
'         ForceUnboost and left Excel frozen when nested. Header added.
'   v2.0 - Nov 2025
'       * Added comprehensive module documentation
'       * Replaced On Error Resume Next with proper error handling
'       * Added error recovery that always restores UI state
'       * Added function documentation headers
'       * Removed unused variable (Fnd As Range)
'       * Added logging support
'       * Fixed typo in comments ("Falst" -> "False")
'   v1.0 - Original version (23-06-16 23:59)
'   Full wording and older entries: ChangeLogs/Tools_Xl_Boost.txt (VBA-Utilities repo)
'=======================================================

' Module constants
Private Const MODULE_NAME As String = "Tools_Xl_Boost"

Private BCount As Long
Private LastT As Single
Private DebugMode As Boolean

'=======================================================
' Sub: Boost
' Purpose: Switch Excel into (or out of) fast, quiet bulk-operation mode
'
' Description:
'   Boosting turns off events, screen updating and alerts, shows the
'   wait cursor and - unless IncludeCalc is False - sets calculation to
'   manual. Calls nest: each Boost True must be matched by a Boost False,
'   and only the last one restores Excel. ForceUnboost restores at once
'   whatever the level.
'
'   Unboosting also clears Find/Replace formats and resets the Find
'   dialog's options, clears the status bar and the copy marquee.
'
' Parameters:
'   Flag         - True to boost, False to unboost. Default True.
'   ForceUnboost - True to ignore the nesting level and restore now.
'                  Default False.
'   App          - the Excel Application to act on. Default: this one.
'   IncludeCalc  - True to switch calculation to manual and back.
'                  False leaves calculation alone. Default True.
'
' Usage:
'   Boost                      ' start
'   Boost False                ' end (restores once the level reaches 0)
'   Boost False, True          ' restore now, whatever the level
'   Boost True, , , False      ' boost but leave calculation automatic
'=======================================================
Sub Boost(Optional Flag As Boolean = True, _
    Optional ForceUnboost As Boolean = False, _
    Optional App As Object, _
    Optional IncludeCalc As Boolean = True)
    'Changes settings of Excel to make the code run faster and look better while running.
    ' It also keeps track of levels of boosting.
    ' If you boost 2 times, you would need unboosting 2 times, unless ForceUnboost = True
    
    'Flag: True = Boost, Falst = Unboost. If omitted, Flag = True.
    'App: The instance of Excel to boost. If omitted, the current instance will be used
    'IncludeCalc: True = Turn calculation to manual when boosting, and back to automatic when unboosting
    '             False = Don't change calculation at all.
    'ForceUnboost: Ignore previous boost levels & unboost
    Dim Sh As Object
    On Error Resume Next
    If App Is Nothing Then Set App = Application
    If ForceUnboost Then BCount = 0: Flag = False
    With App
        If Flag Then BCount = BCount + 1 Else BCount = BCount - 1
        If BCount < 0 Then BCount = 0
        If Flag And BCount = 1 Then
            #If Mac Then
            
            #Else
            If IncludeCalc Then .Calculation = xlCalculationManual
            #End If
            .Cursor = xlWait
            Flag = Not Flag
            .EnableEvents = Flag
            .ScreenUpdating = Flag
            .DisplayAlerts = Flag
        ElseIf BCount = 0 Then
            .FindFormat.Clear
            .ReplaceFormat.Clear
            'Clearing the format objects is not the whole job: the dummy
            'Find and Replace are what commit SearchFormat / ReplaceFormat
            'back to False. That state is application-wide, so it does not
            'matter which sheet or which cell they run over - only that
            'they run. One cell, because Cells added a way to fail: with a
            'chart sheet in front it raised 438 and the handler below
            'swallowed that, leaving the reset quietly undone.
            '
            'Any worksheet will do, so a chart sheet in front is no longer
            'a reason to skip: Find and Replace work against a sheet that
            'is not active, and against a very-hidden one, without
            'selecting or activating anything. Only a workbook holding no
            'worksheet at all is passed over, and that really does exist.
            '
            '(A protected sheet is fine either way - replacing an empty
            'string with an empty string changes nothing and is allowed.
            'All measured 26-09-24.)
            On Error Resume Next
            Set Sh = Nothing
            If TypeName(.ActiveSheet) = "Worksheet" Then
                Set Sh = .ActiveSheet
            ElseIf Not .ActiveWorkbook Is Nothing Then
                If .ActiveWorkbook.Worksheets.Count > 0 Then Set Sh = .ActiveWorkbook.Worksheets(1)
            End If
            If Not Sh Is Nothing Then
                Sh.Range("A1").Find vbNullString, , xlFormulas, 2, 1, 1, False, , False
                Sh.Range("A1").Replace vbNullString, vbNullString, ReplaceFormat:=False
            End If
            Set Sh = Nothing
            On Error GoTo 0
            .StatusBar = vbNullString
            .Cursor = xlDefault
            #If Mac Then
            
            #Else
            If IncludeCalc Then .Calculation = xlCalculationAutomatic
            #End If
            Flag = Not Flag
            .EnableEvents = Flag
            .ScreenUpdating = Flag
            .DisplayAlerts = Flag
            If Not ForceUnboost Then .CutCopyMode = False
        End If
    End With
End Sub
'=======================================================
' Sub: EndAll
' Purpose: Restore the UI whatever the boost level, then stop everything
'
' Description:
'   The second argument is ForceUnboost, and it has to be. End stops
'   every running procedure, so nothing is left to unboost a second or
'   third level afterwards - a plain Boost False would take the counter
'   from 3 to 2 and leave Excel frozen with nobody to thaw it.
'
' Usage:
'   EndAll               ' panic exit that still gives the UI back
'=======================================================
Sub EndAll()
    Boost False, True
    End
End Sub
'=======================================================
' Sub: PrintTimer
' Purpose: Print the seconds elapsed since the previous call
'
' Description:
'   Development aid, silent unless DebugMode is True. The first call
'   only starts the clock; each later one prints "<seconds>: <Status>"
'   to the Immediate window and restarts it.
'
' Parameters:
'   Status - label printed next to the elapsed time; an empty string
'            restarts the clock without printing. Required.
'
' Usage:
'   PrintTimer "start"         ' starts the clock
'   PrintTimer "loaded data"   ' prints e.g. "0.42: loaded data"
'=======================================================
Sub PrintTimer(Status As String)
    If Not DebugMode Then Exit Sub
    If LastT > 0 Then If Len(Status) Then Debug.Print Format$(Timer - LastT, "0.00") & ": " & Status
    LastT = Timer
End Sub


