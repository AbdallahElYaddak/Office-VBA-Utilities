Attribute VB_Name = "Tools_VbaTrust"
Option Explicit

'=======================================================
' Module: Tools_VbaTrust
' Library: VBA-Utilities
' Purpose: Check, read and turn on "Trust access to the VBA project object model"
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested; on Mac only IsVBProjectTrusted works:
'            the setting is neither read nor written)
'
' Description:
'   Code that reads or changes VBA projects (VBProject, VBComponents)
'   needs the Trust Center option "Trust access to the VBA project
'   object model". IsVBProjectTrusted tells whether this application can
'   reach VBA projects now. VBProjectTrustSetting reads the option from
'   the registry, policy included. EnableVBProjectTrust turns it on for
'   this application, asking the user first unless Ask is False.
'
'   The option is the DWORD AccessVBOM under
'   HKEY_CURRENT_USER\Software\Microsoft\Office\<version>\<app>\Security,
'   one per application (Excel, Word, PowerPoint, MS Project). A Group
'   Policy value under ...\Software\Policies\Microsoft\Office\... wins
'   over it, and then EnableVBProjectTrust writes nothing.
'
'   A running application keeps the value it started with: it does not
'   see a change to AccessVBOM, and when it exits it writes that value
'   back, undoing any change made meanwhile (measured in Excel 16,
'   26-11-23). So EnableVBProjectTrust does not write at once: it starts
'   a hidden helper (cmd.exe) that waits until no copy of the
'   application runs for this user, then writes AccessVBOM = 1 with
'   reg.exe. The option is on from the next start. Nothing here restarts
'   the application or closes any file.
'
'   On a Mac the option is the preference VBAObjectModelIsTrusted in
'   com.microsoft.office (Office for Mac 16.21 and later), which VBA in
'   Office's sandbox cannot read or write: VBProjectTrustSetting returns
'   vtNotSet and EnableVBProjectTrust tells the user (when Ask is True)
'   and returns False.
'
' Usage:
'   If Not IsVBProjectTrusted() Then                 ' True: VBProject can be used now
'       EnableVBProjectTrust                         ' asks; on Yes it is on after the app closes
'       Exit Sub
'   End If
'   Select Case VBProjectTrustSetting()              ' what the registry says
'   Case vtPolicyOff: Debug.Print "blocked by policy"
'   End Select
'   EnableVBProjectTrust Ask:=False                  ' no questions; for a setup routine
'
' Dependencies:
'   - Tools_Reg: GetReg (Windows only; not needed on a Mac, where the
'     call is not compiled)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any (Excel, Word, PowerPoint, Project)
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
'   v1.0 - 26-11-23
'       * Original version: rewrite of AutoEnableProgramaticallyAccessToVBA
'         (from Pending), which turned the option on without asking and
'         restarted Excel through a .vbs, saving and closing workbooks.
'   Full wording and older entries: ChangeLogs/Tools_VbaTrust.txt (VBA-Utilities repo)
'=======================================================

' What the registry says about the option for this application
Public Enum VbaTrustState
    vtNotSet = 0        ' no value (Office's default: off); always on a Mac
    vtOff = 1           ' AccessVBOM = 0
    vtOn = 2            ' AccessVBOM = 1
    vtPolicyOff = 3     ' set off by Group Policy; the user's value is ignored
    vtPolicyOn = 4      ' set on by Group Policy
End Enum

Private Const MODULE_NAME As String = "Tools_VbaTrust"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private Const VALUE_NAME As String = "AccessVBOM"
'=======================================================
' Function: IsVBProjectTrusted
' Purpose: Tell whether this application can reach VBA projects now
'
' Description:
'   Reads Application.VBE.VBProjects.Count. Without the option the
'   application refuses with an error (1004 in Excel, 6068 in Word),
'   which is the answer: False. Unlike VBProjectTrustSetting this is what
'   the running application does, whatever the registry says.
'
' Returns:
'   Boolean - True when VBA projects can be read and changed
'
' Usage:
'   If Not IsVBProjectTrusted() Then Exit Sub
'=======================================================
Public Function IsVBProjectTrusted() As Boolean
    Dim App As Object
    Dim Projects As Long

    On Error Resume Next
    Set App = Application
    Projects = App.VBE.VBProjects.Count
    IsVBProjectTrusted = (Err.Number = 0)
End Function
'=======================================================
' Function: VBProjectTrustSetting
' Purpose: Read the option for this application from the registry
'
' Description:
'   Reads AccessVBOM from the policy key first, then from the user's
'   key. Gives vtNotSet on a Mac and for an application with no such
'   option (Access, Outlook). Errors are logged and give vtNotSet.
'
' Returns:
'   VbaTrustState - vtNotSet, vtOff, vtOn, vtPolicyOff or vtPolicyOn
'
' Usage:
'   If VBProjectTrustSetting() = vtPolicyOff Then MsgBox "Blocked by your administrator"
'=======================================================
Public Function VBProjectTrustSetting() As VbaTrustState
    Const PROC_NAME As String = "VBProjectTrustSetting"
#If Mac Then
    VBProjectTrustSetting = vtNotSet
#Else
    Dim AppKey As String

    On Error GoTo ErrorHandler
    AppKey = OfficeAppKey(Application.Name)
    If Len(AppKey) = 0 Then Exit Function
    VBProjectTrustSetting = TrustStateFrom( _
        GetReg(VALUE_NAME, SecurityKey(True, AppKey)), _
        GetReg(VALUE_NAME, SecurityKey(False, AppKey)))
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    VBProjectTrustSetting = vtNotSet
#End If
End Function
'=======================================================
' Function: EnableVBProjectTrust
' Purpose: Turn the option on for this application
'
' Description:
'   This application can already reach VBA projects: does nothing,
'   returns True. On by policy but not here yet: tells the user to
'   restart (Ask), returns True. Off by policy: tells the user (Ask),
'   returns False. Otherwise, with Ask, asks the user (Yes/No, No the
'   default) and on Yes starts the helper (StartHelper) that writes
'   AccessVBOM = 1 once the last copy of the application has closed;
'   the question says so. A registry value already 1 is treated the
'   same way, since the running application writes its own value back
'   when it exits. Nothing is restarted or closed. On a Mac, or in an
'   application with no such option, does nothing and returns False.
'   Every helper started and every refusal is logged.
'
' Parameters:
'   Ask - True (default): ask first, and show a refusal or failure in a
'         message box. False: no message box at all.
'
' Returns:
'   Boolean - True when this application is trusted now or will be from
'             its next start (helper started, or policy sets it on);
'             False when the user said No, policy blocks it, or the
'             helper could not be started
'
' Usage:
'   If Not IsVBProjectTrusted() Then EnableVBProjectTrust
'   ok = EnableVBProjectTrust(Ask:=False)
'=======================================================
Public Function EnableVBProjectTrust(Optional ByVal Ask As Boolean = True) As Boolean
    Const PROC_NAME As String = "EnableVBProjectTrust"
    Const TITLE As String = "VBA project access"
#If Mac Then
    LogIt LOG_INFO, PROC_NAME, "Not on a Mac: the option cannot be set from VBA"
    If Ask Then
        MsgBox "This macro needs ""Trust access to the VBA project object model"", " & _
            "which is off. On a Mac it cannot be turned on from a macro: ask your " & _
            "administrator (Office preference VBAObjectModelIsTrusted).", vbExclamation, TITLE
    End If
    EnableVBProjectTrust = False
#Else
    Dim AppKey As String
    Dim ExeName As String

    On Error GoTo ErrorHandler
    If IsVBProjectTrusted() Then
        EnableVBProjectTrust = True
        Exit Function
    End If
    AppKey = OfficeAppKey(Application.Name)
    If Len(AppKey) = 0 Then
        LogIt LOG_INFO, PROC_NAME, Application.Name & " has no such option"
        Exit Function
    End If
    ExeName = AppExeName(AppKey)

    Select Case VBProjectTrustSetting()
    Case vtPolicyOn
        If Ask Then
            MsgBox """Trust access to the VBA project object model"" is turned on by your " & _
                "administrator. Restart " & Application.Name & " for it to take effect.", _
                vbInformation, TITLE
        End If
        EnableVBProjectTrust = True

    Case vtPolicyOff
        LogIt LOG_INFO, PROC_NAME, "Off by policy: nothing written"
        If Ask Then
            MsgBox """Trust access to the VBA project object model"" is turned off by " & _
                "your administrator and cannot be changed here.", vbExclamation, TITLE
        End If

    Case Else
        If Ask Then
            If MsgBox("This macro needs ""Trust access to the VBA project object model"" " & _
                "(File > Options > Trust Center > Trust Center Settings > Macro Settings), " & _
                "which is off for " & Application.Name & ". It lets macros read and " & _
                "change VBA code." & vbNewLine & vbNewLine & _
                Application.Name & " keeps its current setting while it runs, so the option " & _
                "is turned on just after you close every " & Application.Name & " window, " & _
                "and works from the next start." & vbNewLine & vbNewLine & "Turn it on?", _
                vbQuestion Or vbYesNo Or vbDefaultButton2, TITLE) <> vbYes Then
                LogIt LOG_INFO, PROC_NAME, "The user said No: nothing done"
                Exit Function
            End If
        End If
        If StartHelper(SecurityKey(False, AppKey), VALUE_NAME, ExeName) Then
            LogIt LOG_INFO, PROC_NAME, "Helper started: " & VALUE_NAME & " = 1 for " & AppKey & _
                " once no " & ExeName & " runs"
            EnableVBProjectTrust = True
        Else
            LogIt LOG_ERROR, PROC_NAME, "The helper could not be started for " & AppKey
            If Ask Then
                MsgBox "The option could not be turned on. Turn it on in File > Options > " & _
                    "Trust Center > Trust Center Settings > Macro Settings.", vbExclamation, TITLE
            End If
        End If
    End Select
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    EnableVBProjectTrust = False
#End If
End Function
'-------------------------------------------------------
' Function: TrustStateFrom
' Purpose: Turn the two registry readings into a VbaTrustState
'
' Description:
'   A policy value, when there is one, decides; otherwise the user's.
'   GetReg gives "" for a missing value and a Long for a DWORD.
'
' Parameters:
'   PolicyValue - AccessVBOM under the policy key ("" when missing)
'   UserValue   - AccessVBOM under the user's key ("" when missing)
'
' Returns:
'   VbaTrustState - the state they describe
'
' Usage:
'   State = TrustStateFrom(GetReg(VALUE_NAME, PolicyKey), GetReg(VALUE_NAME, UserKey))
'-------------------------------------------------------
Private Function TrustStateFrom(ByVal PolicyValue As Variant, ByVal UserValue As Variant) As VbaTrustState
    If IsNumeric(PolicyValue) And Len(CStr(PolicyValue)) > 0 Then
        If CLng(PolicyValue) = 0 Then TrustStateFrom = vtPolicyOff Else TrustStateFrom = vtPolicyOn
    ElseIf IsNumeric(UserValue) And Len(CStr(UserValue)) > 0 Then
        If CLng(UserValue) = 0 Then TrustStateFrom = vtOff Else TrustStateFrom = vtOn
    Else
        TrustStateFrom = vtNotSet
    End If
End Function
'-------------------------------------------------------
' Function: OfficeAppKey
' Purpose: The registry key name of an Office application
'
' Parameters:
'   AppName - Application.Name, such as "Microsoft Excel"
'
' Returns:
'   String - Excel, Word, PowerPoint or MS Project; "" for any other
'            application (it has no such option)
'
' Usage:
'   AppKey = OfficeAppKey(Application.Name)
'-------------------------------------------------------
Private Function OfficeAppKey(ByVal AppName As String) As String
    Select Case AppName
    Case "Microsoft Excel"
        OfficeAppKey = "Excel"
    Case "Microsoft Word"
        OfficeAppKey = "Word"
    Case "Microsoft PowerPoint"
        OfficeAppKey = "PowerPoint"
    Case "Microsoft Project"
        OfficeAppKey = "MS Project"
    Case Else
        OfficeAppKey = vbNullString
    End Select
End Function
'-------------------------------------------------------
' Function: AppExeName
' Purpose: The program file of an Office application, as tasklist shows it
'
' Parameters:
'   AppKey - OfficeAppKey's result
'
' Returns:
'   String - EXCEL.EXE, WINWORD.EXE, POWERPNT.EXE or WINPROJ.EXE; ""
'            for any other
'
' Usage:
'   ExeName = AppExeName("Excel")
'-------------------------------------------------------
Private Function AppExeName(ByVal AppKey As String) As String
    Select Case AppKey
    Case "Excel"
        AppExeName = "EXCEL.EXE"
    Case "Word"
        AppExeName = "WINWORD.EXE"
    Case "PowerPoint"
        AppExeName = "POWERPNT.EXE"
    Case "MS Project"
        AppExeName = "WINPROJ.EXE"
    Case Else
        AppExeName = vbNullString
    End Select
End Function
'-------------------------------------------------------
' Function: HelperCommand
' Purpose: The command line of the helper that writes a DWORD 1 once a
'          program has stopped running
'
' Description:
'   cmd.exe loops: while tasklist shows ExeName running for this user
'   (%USERDOMAIN%\%USERNAME%), it waits 5 seconds (ping, which works in
'   a hidden window); then reg.exe writes ValueName = 1 under KeyPath
'   and cmd exits.
'
' Parameters:
'   KeyPath   - key to write under, with its HKEY_CURRENT_USER root
'   ValueName - DWORD value to set to 1
'   ExeName   - program file to wait for, such as EXCEL.EXE
'
' Returns:
'   String - the command line, for Shell
'
' Usage:
'   Shell HelperCommand(SecurityKey(False, "Excel"), VALUE_NAME, "EXCEL.EXE"), vbHide
'-------------------------------------------------------
Private Function HelperCommand(ByVal KeyPath As String, ByVal ValueName As String, _
    ByVal ExeName As String) As String
    Const DQ As String = """"
    Dim Inner As String

    Inner = "for /l %i in (0,0,1) do @(tasklist /nh /fi " & DQ & "imagename eq " & ExeName & DQ & _
        " /fi " & DQ & "username eq %USERDOMAIN%\%USERNAME%" & DQ & " | find /i " & DQ & ExeName & DQ & _
        " >nul && (ping -n 6 127.0.0.1 >nul) || (reg add " & DQ & KeyPath & DQ & " /v " & ValueName & _
        " /t REG_DWORD /d 1 /f >nul & exit))"
    HelperCommand = "cmd.exe /s /c " & DQ & Inner & DQ
End Function
'-------------------------------------------------------
' Function: StartHelper
' Purpose: Start HelperCommand in a hidden window
'
' Parameters:
'   KeyPath   - as HelperCommand
'   ValueName - as HelperCommand
'   ExeName   - as HelperCommand; "" is refused
'
' Returns:
'   Boolean - True when the helper started; False when it could not
'             (logged)
'
' Usage:
'   ok = StartHelper(SecurityKey(False, "Excel"), VALUE_NAME, "EXCEL.EXE")
'-------------------------------------------------------
Private Function StartHelper(ByVal KeyPath As String, ByVal ValueName As String, _
    ByVal ExeName As String) As Boolean
    Const PROC_NAME As String = "StartHelper"

    On Error GoTo ErrorHandler
    If Len(ExeName) = 0 Then Exit Function
    StartHelper = (Shell(HelperCommand(KeyPath, ValueName, ExeName), vbHide) <> 0)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    StartHelper = False
End Function
'-------------------------------------------------------
' Function: SecurityKey
' Purpose: The Security key that holds AccessVBOM for this application
'
' Parameters:
'   Policy - True: the Group Policy key; False: the user's key
'   AppKey - OfficeAppKey's result
'
' Returns:
'   String - HKEY_CURRENT_USER\Software\[Policies\]Microsoft\Office\
'            <Application.Version>\<AppKey>\Security
'
' Usage:
'   GetReg VALUE_NAME, SecurityKey(True, "Excel")
'-------------------------------------------------------
Private Function SecurityKey(ByVal Policy As Boolean, ByVal AppKey As String) As String
    SecurityKey = "HKEY_CURRENT_USER\Software\" & IIf(Policy, "Policies\", vbNullString) & _
        "Microsoft\Office\" & Application.Version & "\" & AppKey & "\Security"
End Function
'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_INFO or LOG_ERROR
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
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & IIf(Level = LOG_ERROR, " ERROR ", " INFO ") & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
