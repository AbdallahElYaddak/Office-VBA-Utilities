Attribute VB_Name = "Tools_Boost"
Option Explicit

'=======================================================
' Module: Tools_Boost
' Library: VBA-Utilities
' Purpose: Speed up and quieten any Office host while code runs, per instance
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows, Mac (untested; on Mac the instance key falls back to
'             ObjPtr)
'
' Description:
'   One Boost for Excel, Word, Access and PowerPoint, replacing
'   Tools_Xl_Boost and Tools_Wd_Boost (formerly Tools_Boost_Excel and
'   Tools_Boost_Word). It reads App.Name and runs
'   that host's own settings, unchanged from the two modules it replaces:
'     Excel      - calculation manual (optional), events, screen updating
'                  and alerts off, wait cursor; on the last unboost the
'                  Find / Replace formats and cut-copy mode are reset.
'     Word       - screen updating and alerts off; status bar cleared.
'     Access     - Echo off, hourglass on, SetWarnings off; status bar
'                  cleared on the last unboost.
'     PowerPoint - alerts off only: PowerPoint has no screen-updating
'                  switch, so a boost there does not make code faster.
'
'   Boosts nest. Each application instance keeps its own level, so
'   boosting Word from Excel, or a second Excel instance, does not
'   count against this one; only the unboost that takes an instance back
'   to 0 restores it, unless ForceUnboost is passed. An instance is known
'   by its process ID, found from any of its window handles - the key is
'   the same whichever reference to the instance is passed, and whichever
'   of Word's document windows is active. Without a window (or on Mac)
'   the object pointer stands in, remembered for that reference.
'
'   Every host-specific property, method and constant goes through App,
'   late-bound, with constants written as their values: the module
'   compiles in any host. Logs through Tools_Log when the project has it.
'   Do not import it into a project that still has Tools_Xl_Boost
'   (formerly Tools_Boost_Excel): both define Boost and EndAll.
'   The timers that were here (PrintTimer, EnableDebugMode,
'   DisableDebugMode) are Tools_Log's LogLap, EnableLogTimers and
'   DisableLogTimers since 2.0: a project without Tools_Log has none.
'
' Usage:
'   Boost                          ' this application, level +1
'   ...                            ' work
'   Boost False                    ' level -1; restored when it reaches 0
'
'   Boost App:=Wrd                 ' a Word instance driven from here
'   Boost False, App:=Wrd
'
'   Boost IncludeCalc:=False       ' Excel: leave calculation alone
'   EndAll                         ' restore every instance, then End
'
' Module Variables:
'   mLevels    - boost level per instance key (Collection of Long)
'   mApps      - the application object per instance key, for EndAll
'   mKeyOfPtr  - instance key per ObjPtr of a passed reference, so a
'                reference keeps its key while its instance is boosted
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: none - user32 GetWindowThreadProcessId and kernel32
'     GetCurrentProcessId (Windows only)
'   - Host: Any (Excel, Word, Access, PowerPoint)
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
'   v2.1 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.0 - 26-10-23
'       * Removed PrintTimer, EnableDebugMode, DisableDebugMode: moved to
'         Tools_Log 2.15 as LogLap, EnableLogTimers, DisableLogTimers.
'   v1.5 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.4 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v1.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v1.2 - 26-09-27
'       * Fixed: Excel unboost silently skipped the Find / Replace reset
'         with a chart sheet active; it now runs over A1 of the active
'         sheet or the first worksheet. Same fix as Tools_Xl_Boost 2.6.
'       * Docs: banner names Tools_Xl_Boost and Tools_Wd_Boost; LOG_*
'         comments name llInfo, llWarning, llError.
'   v1.1 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.0 - 26-09-26
'       * Original version: Tools_Boost_Excel 2.3 and Tools_Boost_Word 2.3
'         merged into one Host: Any module; per-host behaviour kept.
'       * Excel gains Word's logging and error handling (UI restored on
'         any error); Access and PowerPoint branches added.
'       * One level per application instance, not one shared counter;
'         EndAll restores every instance it has seen, Word included.
'   Full wording and older entries: ChangeLogs/Tools_Boost.txt (VBA-Utilities repo)
'=======================================================

#If Mac Then
#ElseIf VBA7 Then
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" ( _
    ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
#Else
Private Declare Function GetWindowThreadProcessId Lib "user32" ( _
    ByVal hWnd As Long, ByRef lpdwProcessId As Long) As Long
Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
#End If

Private Const MODULE_NAME As String = "Tools_Boost"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private mLevels As Collection
Private mApps As Collection
Private mKeyOfPtr As Collection

'=======================================================
' Sub: Boost
' Purpose: Raise or lower an application's boost level, applying the host's settings at the edges
'
' Description:
'   Level 0 -> 1 applies the boost; 1 -> 0 restores the application.
'   Levels in between only count. ForceUnboost drops the instance
'   straight to 0 and restores it. Any error restores that instance and
'   clears its level, so a failure never leaves an application frozen.
'
' Parameters:
'   Flag         - True to boost, False to unboost. Default: True.
'   ForceUnboost - restore now, whatever the level. Default: False.
'   App          - the application to boost. Default: the one running
'                  this code (Application).
'   IncludeCalc  - Excel only: switch calculation to manual and back.
'                  Default: True.
'
' Usage:
'   Boost                  ' boost this application
'   Boost False            ' unboost it
'   Boost False, True      ' restore it now, whatever the level
'   Boost App:=Wrd         ' boost another instance
'=======================================================
Public Sub Boost(Optional ByVal Flag As Boolean = True, _
    Optional ByVal ForceUnboost As Boolean = False, _
    Optional ByVal App As Object, _
    Optional ByVal IncludeCalc As Boolean = True)
    Const PROC_NAME As String = "Boost"

    Dim Key As String
    Dim Level As Long
    Dim HostName As String

    On Error GoTo ErrorHandler

    If App Is Nothing Then Set App = Application
    HostName = App.Name
    Key = InstanceKey(App)
    Level = GetLevel(Key)

    If ForceUnboost Then
        Level = 0
        Flag = False
        LogIt LOG_INFO, PROC_NAME, HostName & " [" & Key & "]: force unboost"
    ElseIf Flag Then
        Level = Level + 1
    ElseIf Level > 0 Then
        Level = Level - 1
    End If
    SetLevel Key, Level, App
    LogIt LOG_INFO, PROC_NAME, HostName & " [" & Key & "]: boost level " & Level

    If Flag And Level = 1 Then
        ApplyBoost App, HostName, IncludeCalc
        LogIt LOG_INFO, PROC_NAME, HostName & ": boost applied"
    ElseIf Level = 0 Then
        RestoreApp App, HostName, IncludeCalc, ForceUnboost
        ForgetReference App
        LogIt LOG_INFO, PROC_NAME, HostName & ": restored"
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " - restoring " & HostName
    On Error Resume Next
    RestoreApp App, HostName, IncludeCalc, True
    SetLevel Key, 0, App
End Sub

'=======================================================
' Sub: EndAll
' Purpose: Restore every boosted application, then stop all code
'
' Description:
'   Force-unboosts each instance Boost has seen - End stops every
'   running procedure, so nothing would be left to unboost them later -
'   and then runs End.
'
' Usage:
'   EndAll               ' panic exit that still gives every UI back
'=======================================================
Public Sub EndAll()
    Const PROC_NAME As String = "EndAll"

    Dim i As Long
    Dim Apps As New Collection

    On Error Resume Next
    LogIt LOG_WARNING, PROC_NAME, "Emergency stop - restoring every boosted application"
    If Not mApps Is Nothing Then
        For i = 1 To mApps.Count
            Apps.Add mApps(i)
        Next i
    End If
    For i = 1 To Apps.Count
        Boost False, True, Apps(i)
    Next i
    Boost False, True
    End
End Sub

'=======================================================
' Sub: ApplyBoost
' Purpose: Apply one host's boost settings (level 0 -> 1)
'
' Parameters:
'   App         - the application. Required.
'   HostName    - App.Name. Required.
'   IncludeCalc - Excel: switch calculation to manual. Required.
'
' Usage:
'   ApplyBoost App, HostName, IncludeCalc
'=======================================================
Private Sub ApplyBoost(ByVal App As Object, ByVal HostName As String, _
    ByVal IncludeCalc As Boolean)

    Select Case HostName
    Case "Microsoft Excel"
        #If Not Mac Then
        If IncludeCalc Then
            On Error Resume Next            ' fails with no workbook open
            App.Calculation = -4135         'xlCalculationManual
            On Error GoTo 0
        End If
        #End If
        App.Cursor = 2                      'xlWait
        App.EnableEvents = False
        App.ScreenUpdating = False
        App.DisplayAlerts = False

    Case "Microsoft Word"
        App.ScreenUpdating = False
        App.DisplayAlerts = 0               'wdAlertsNone

    Case "Microsoft Access"
        App.Echo False
        App.DoCmd.Hourglass True
        On Error Resume Next                ' refused while no database is open
        App.DoCmd.SetWarnings False
        On Error GoTo 0

    Case "Microsoft PowerPoint"
        App.DisplayAlerts = 1               'ppAlertsNone
    End Select
End Sub

'=======================================================
' Sub: RestoreApp
' Purpose: Undo one host's boost settings (level 1 -> 0, or forced)
'
' Description:
'   Each step is tolerant of failure, so a restore after an error gets
'   as far as it can.
'
' Parameters:
'   App          - the application. Required.
'   HostName     - App.Name. Required.
'   IncludeCalc  - Excel: switch calculation back to automatic. Required.
'   ForceUnboost - Excel: leave cut-copy mode alone, as the forced path
'                  always has. Required.
'
' Usage:
'   RestoreApp App, HostName, IncludeCalc, ForceUnboost
'=======================================================
Private Sub RestoreApp(ByVal App As Object, ByVal HostName As String, _
    ByVal IncludeCalc As Boolean, ByVal ForceUnboost As Boolean)
    Dim Sh As Object

    On Error Resume Next
    Select Case HostName
    Case "Microsoft Excel"
        ' Find / Replace remember their last formats and options; reset them.
        ' Clearing the format objects is not the whole job: the dummy Find
        ' and Replace commit SearchFormat / ReplaceFormat back to False. That
        ' state is application-wide, so any worksheet and one cell will do.
        ' ActiveSheet.Cells raised 438 with a chart sheet in front and the
        ' handler swallowed it, leaving the reset undone; Find and Replace
        ' work on a sheet that is not active without selecting anything.
        ' Only a workbook holding no worksheet at all is passed over.
        ' (Measured 26-09-24 on Tools_Boost_Excel, now Tools_Xl_Boost.)
        App.FindFormat.Clear
        App.ReplaceFormat.Clear
        Set Sh = Nothing
        If TypeName(App.ActiveSheet) = "Worksheet" Then
            Set Sh = App.ActiveSheet
        ElseIf Not App.ActiveWorkbook Is Nothing Then
            If App.ActiveWorkbook.Worksheets.Count > 0 Then Set Sh = App.ActiveWorkbook.Worksheets(1)
        End If
        If Not Sh Is Nothing Then
            Sh.Range("A1").Find vbNullString, , -4123, 2, 1, 1, False, , False   'xlFormulas, xlPart, xlByRows, xlNext
            Sh.Range("A1").Replace vbNullString, vbNullString, ReplaceFormat:=False
        End If
        Set Sh = Nothing
        App.StatusBar = vbNullString
        App.Cursor = -4143                  'xlDefault
        #If Not Mac Then
        If IncludeCalc Then App.Calculation = -4105   'xlCalculationAutomatic
        #End If
        App.EnableEvents = True
        App.ScreenUpdating = True
        App.DisplayAlerts = True
        If Not ForceUnboost Then App.CutCopyMode = False

    Case "Microsoft Word"
        App.StatusBar = vbNullString
        App.ScreenUpdating = True
        App.DisplayAlerts = -1              'wdAlertsAll

    Case "Microsoft Access"
        App.DoCmd.SetWarnings True
        App.DoCmd.Hourglass False
        App.SysCmd 5                        'acSysCmdClearStatus
        App.Echo True

    Case "Microsoft PowerPoint"
        App.DisplayAlerts = 2               'ppAlertsAll
    End Select
End Sub

'=======================================================
' Function: InstanceKey
' Purpose: A key naming one application instance, stable across references
'
' Description:
'   The process ID: GetCurrentProcessId for the application running this
'   code, otherwise the process that owns one of its windows - Excel
'   Hwnd, Word's active window, Access hWndAccessApp, PowerPoint HWND.
'   A reference already seen keeps the key it had. With no window to ask,
'   or on Mac, ObjPtr stands in.
'
' Parameters:
'   App - the application. Required.
'
' Returns:
'   String - "pid:1234", or "obj:<pointer>"
'
' Usage:
'   Key = InstanceKey(App)
'=======================================================
Private Function InstanceKey(ByVal App As Object) As String
    Dim Ptr As String
    Dim PID As Long
    #If VBA7 Then
    Dim WindowHandle As LongPtr
    #Else
    Dim WindowHandle As Long
    #End If

    Ptr = "obj:" & ObjPtr(App)
    If mKeyOfPtr Is Nothing Then Set mKeyOfPtr = New Collection
    On Error Resume Next
    InstanceKey = mKeyOfPtr(Ptr)
    On Error GoTo 0
    If Len(InstanceKey) > 0 Then Exit Function

    #If Not Mac Then
    On Error Resume Next
    If App Is Application Then
        PID = GetCurrentProcessId()
    Else
        Select Case App.Name
        Case "Microsoft Excel": WindowHandle = App.Hwnd
        Case "Microsoft Word": WindowHandle = App.ActiveWindow.Hwnd
        Case "Microsoft Access": WindowHandle = App.hWndAccessApp()
        Case "Microsoft PowerPoint": WindowHandle = App.HWND
        End Select
        If WindowHandle <> 0 Then GetWindowThreadProcessId WindowHandle, PID
    End If
    On Error GoTo 0
    #End If

    If PID <> 0 Then InstanceKey = "pid:" & PID Else InstanceKey = Ptr
    mKeyOfPtr.Add InstanceKey, Ptr
End Function

'=======================================================
' Sub: ForgetReference
' Purpose: Drop the remembered key of a reference once its instance is restored
'
' Description:
'   InstanceKey remembers a key per object pointer. After the instance
'   is back at level 0 the pointer is forgotten, so an object created
'   later at the same address does not inherit a dead instance's key.
'
' Parameters:
'   App - the reference just restored. Required.
'
' Usage:
'   ForgetReference App
'=======================================================
Private Sub ForgetReference(ByVal App As Object)
    If mKeyOfPtr Is Nothing Then Exit Sub
    On Error Resume Next
    mKeyOfPtr.Remove "obj:" & ObjPtr(App)
End Sub

'=======================================================
' Function: GetLevel
' Purpose: The current boost level of an instance
'
' Parameters:
'   Key - InstanceKey of the application. Required.
'
' Returns:
'   Long - the level, 0 when the instance has not been boosted
'
' Usage:
'   Level = GetLevel(Key)
'=======================================================
Private Function GetLevel(ByVal Key As String) As Long
    If mLevels Is Nothing Then Exit Function
    On Error Resume Next
    GetLevel = mLevels(Key)
End Function

'=======================================================
' Sub: SetLevel
' Purpose: Store an instance's level, and its application while boosted
'
' Description:
'   A Collection item cannot be changed in place, so the entry is
'   removed and added again. At level 0 the entry and the application
'   reference are dropped, so an external instance is not kept alive.
'
' Parameters:
'   Key   - InstanceKey of the application. Required.
'   Level - the new level. Required.
'   App   - the application. Required.
'
' Usage:
'   SetLevel Key, Level, App
'=======================================================
Private Sub SetLevel(ByVal Key As String, ByVal Level As Long, ByVal App As Object)
    If mLevels Is Nothing Then Set mLevels = New Collection
    If mApps Is Nothing Then Set mApps = New Collection
    On Error Resume Next
    mLevels.Remove Key
    mApps.Remove Key
    On Error GoTo 0
    If Level > 0 Then
        mLevels.Add Level, Key
        mApps.Add App, Key
    End If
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
