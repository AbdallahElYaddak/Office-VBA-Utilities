Attribute VB_Name = "Tools_Xl_Charts"
Option Explicit

'=======================================================
' Module: Tools_Xl_Charts
' Library: VBA-Utilities
' Purpose: Save a chart's look as a chart template, and apply a template to a chart
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows, Mac (untested; SaveTemplate needs TEMP, which Mac
'            does not set, so there it returns "")
'
' Description:
'   SaveTemplate saves a chart's formatting as a chart template (.crtx)
'   under %TEMP%, with a free, time-stamped name, and returns the path.
'   ApplyChartStyle applies a chart template file to a chart. Together
'   they copy one chart's look onto others. Both log an error through
'   LogIt (Tools_Log) instead of raising it.
'
' Usage:
'   f = SaveTemplate(wsA.ChartObjects(1).Chart)      ' %TEMP%\26-11-22 10-15-03.crtx
'   f = SaveTemplate(Ch, "Sales")                     ' %TEMP%\Sales 26-11-22 10-15-03.crtx
'   If Len(f) > 0 Then ApplyChartStyle wsB.ChartObjects(1).Chart, f
'
' Dependencies:
'   - Tools_FileFolder: GetTempFilePath, version 4.2 or later
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Excel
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
'   v2.0 - 26-11-22
'       * Promoted from Pending (was AAAAGraphs); house header added.
'       * SaveTemplate and ApplyChartStyle Public (were Private, so
'         nothing outside the module could call them).
'       * SaveTemplate names the file through GetTempFilePath: its
'         index parameter is replaced by an optional FName, and a name
'         already taken gets " (2)", " (3)".
'       * Both log an error and carry on: SaveTemplate returns "".
'   v1.0 - Original version, from Modules.xlsb (was AAAAGraphs)
'   Full wording and older entries: ChangeLogs/Tools_Xl_Charts.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Xl_Charts"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
'=======================================================
' Function: SaveTemplate
' Purpose: Save a chart's formatting as a chart template under %TEMP%
'
' Description:
'   Saves Ch with Chart.SaveChartTemplate to
'   %TEMP%\<FName> <yy-mm-dd hh-nn-ss>.crtx, the first free name
'   (GetTempFilePath).
'
' Parameters:
'   Ch    - the chart whose look to save. Required.
'   FName - text to start the file name with. Default "" (the time
'           stamp alone).
'
' Returns:
'   String - the template's full path; "" when TEMP is not set or on an
'            error (logged)
'
' Usage:
'   f = SaveTemplate(ActiveSheet.ChartObjects(1).Chart, "Sales")
'=======================================================
Public Function SaveTemplate(ByVal Ch As Chart, Optional ByVal FName As String = "") As String
    Const PROC_NAME As String = "SaveTemplate"
    Dim Path As String

    On Error GoTo ErrorHandler
    Path = GetTempFilePath("crtx", FName)
    If Len(Path) = 0 Then Exit Function          ' logged by GetTempFilePath
    Ch.SaveChartTemplate Path
    SaveTemplate = Path
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    SaveTemplate = ""
End Function
'=======================================================
' Sub: ApplyChartStyle
' Purpose: Apply a chart template file to a chart
'
' Description:
'   Calls Chart.ApplyChartTemplate. An error (a missing or unreadable
'   file) is logged and the chart is left as it was.
'
' Parameters:
'   Ch    - the chart to restyle. Required.
'   FDir  - full path of the .crtx file, such as SaveTemplate returns.
'           Required.
'
' Usage:
'   ApplyChartStyle ActiveSheet.ChartObjects(2).Chart, f
'=======================================================
Public Sub ApplyChartStyle(ByVal Ch As Chart, ByVal FDir As String)
    Const PROC_NAME As String = "ApplyChartStyle"

    On Error GoTo ErrorHandler
    Ch.ApplyChartTemplate FDir
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & " on """ & FDir & """: " & Err.Description
End Sub
'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_ERROR
'   ProcName - Procedure the line is about
'   Text     - Message
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, Err.Description
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " ERROR " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
