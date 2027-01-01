Attribute VB_Name = "Tools_RibbonRefresh"
Option Explicit
Option Private Module

'=======================================================
' Module: Tools_RibbonRefresh
' Library: VBA-Utilities
' Purpose: Invalidate a ribbon group together with the controls inside it
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   IRibbonUI.InvalidateControl on a group re-asks the group's own callbacks and never
'   those of the controls inside it: a control that answered getVisible False while its
'   group was hidden stays hidden after the group comes back, until it is invalidated by
'   name or the whole ribbon is (measured 26-12-02, Word 16.0.20326).
'   InvalidateRibbonGroup invalidates the group and then each control the project lists
'   for it: RibbonGroupChildren by id (InvalidateControl), RibbonGroupChildrenMso by
'   idMso (InvalidateControlMso). InvalidateRibbonGroups does it for several groups, or
'   for every group RibbonGroupIds lists. The three lists come from the ribbon XML,
'   never by hand: either a module that scripts/gen_ribbon_map.py writes (--kind map),
'   or Tools_RibbonXml, which parses the XML at run time from a module the same script
'   writes (--kind xml). An id the ribbon does not know is logged and skipped; the rest
'   are still invalidated.
'
' Usage:
'   InvalidateRibbonGroup mRibbon, "IdGroupMSP"        ' group + its controls
'   InvalidateRibbonGroup mRibbon, "IdGroupMSP", False ' its controls only
'   InvalidateRibbonGroups mRibbon                     ' every group
'   InvalidateRibbonGroups mRibbon, Array("IdGroupRFP", "IdGroupScope")
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Office Object Library (IRibbonUI)
'   - Host: Any (Word, Excel, PowerPoint: any host with a customUI ribbon)
'   - Project supplies: RibbonGroupIds, RibbonGroupChildren and
'     RibbonGroupChildrenMso, each a Function returning a String array -
'     from a module written by gen_ribbon_map.py --kind map, or from
'     Tools_RibbonXml (with a module written by --kind xml)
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
'   v1.0 - 26-12-08
'       * Original version.
'   Full wording and older entries: ChangeLogs/Tools_RibbonRefresh.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_RibbonRefresh"
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'-------------------------------------------------------
' Sub: InvalidateRibbonGroup
' Purpose: Invalidate a group and every control the project lists for it
' Description:
'   The group first (unless IncludeGroup is False), then its controls by
'   id, then its built-in controls by idMso. Office calls the callbacks
'   again when it next draws the ribbon.
' Parameters:
'   Ribbon - the IRibbonUI the ribbon's onLoad callback received
'   GroupID - the group's id in the ribbon XML
'   IncludeGroup - also invalidate the group itself (default True)
' Usage:
'   InvalidateRibbonGroup mRibbon, "IdGroupMSP"
'-------------------------------------------------------
Public Sub InvalidateRibbonGroup(ByVal Ribbon As IRibbonUI, ByVal GroupID As String, _
    Optional ByVal IncludeGroup As Boolean = True)
    Const PROC_NAME As String = "InvalidateRibbonGroup"
    Dim Ids As Variant
    Dim i As Long

    If Ribbon Is Nothing Then
        LogIt LOG_WARNING, PROC_NAME, "No ribbon (Nothing): " & GroupID & " not invalidated"
        Exit Sub
    End If
    If IncludeGroup Then InvalidateOne Ribbon, GroupID, False

    Ids = RibbonGroupChildren(GroupID)
    For i = LBound(Ids) To UBound(Ids)
        InvalidateOne Ribbon, CStr(Ids(i)), False
    Next i

    Ids = RibbonGroupChildrenMso(GroupID)
    For i = LBound(Ids) To UBound(Ids)
        InvalidateOne Ribbon, CStr(Ids(i)), True
    Next i
End Sub

'-------------------------------------------------------
' Sub: InvalidateRibbonGroups
' Purpose: InvalidateRibbonGroup for several groups, or for all of them
' Parameters:
'   Ribbon - the IRibbonUI the ribbon's onLoad callback received
'   GroupIDs - an array of group ids (optional; every group RibbonGroupIds
'              lists when left out)
' Usage:
'   InvalidateRibbonGroups mRibbon
'   InvalidateRibbonGroups mRibbon, Array("IdGroupRFP", "IdGroupScope")
'-------------------------------------------------------
Public Sub InvalidateRibbonGroups(ByVal Ribbon As IRibbonUI, Optional ByVal GroupIDs As Variant)
    Dim Groups As Variant
    Dim i As Long

    If IsMissing(GroupIDs) Then
        Groups = RibbonGroupIds()
    Else
        Groups = GroupIDs
    End If
    For i = LBound(Groups) To UBound(Groups)
        InvalidateRibbonGroup Ribbon, CStr(Groups(i))
    Next i
End Sub

'-------------------------------------------------------
' Sub: InvalidateOne
' Purpose: Invalidate one control by id or idMso, logging a failure
' Parameters:
'   Ribbon - the IRibbonUI
'   ControlID - the control's id, or its idMso when IsMso
'   IsMso - True for a built-in control placed with idMso
'-------------------------------------------------------
Private Sub InvalidateOne(ByVal Ribbon As IRibbonUI, ByVal ControlID As String, _
    ByVal IsMso As Boolean)
    Const PROC_NAME As String = "InvalidateOne"

    On Error GoTo ErrorHandler
    If IsMso Then
        Ribbon.InvalidateControlMso ControlID
    Else
        Ribbon.InvalidateControl ControlID
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Could not invalidate " & IIf(IsMso, "idMso ", "") & _
        ControlID & ": " & Err.Number & " " & Err.Description
End Sub

'-------------------------------------------------------
' Sub: LogIt
' Purpose: Write a log line through Tools_Log, or to the Immediate
'          window when the project sets NO_TOOLS_LOG = 1
' Parameters:
'   Level - LOG_INFO, LOG_WARNING or LOG_ERROR
'   ProcName - the procedure writing the line
'   Text - the message
'-------------------------------------------------------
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
