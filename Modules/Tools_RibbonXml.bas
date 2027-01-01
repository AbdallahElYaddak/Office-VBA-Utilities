Attribute VB_Name = "Tools_RibbonXml"
Option Explicit
Option Private Module

'=======================================================
' Module: Tools_RibbonXml
' Library: VBA-Utilities
' Purpose: Read a ribbon's groups and their controls from its XML at run time
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.1
' Platforms: Windows (MSXML2.DOMDocument.6.0, Scripting.Dictionary)
'
' Description:
'   Parses the ribbon XML the project holds (RibbonXmlText, from a module that
'   scripts/gen_ribbon_map.py --kind xml writes) on first use, and answers what
'   Tools_RibbonRefresh asks a project for: RibbonGroupIds, RibbonGroupChildren and
'   RibbonGroupChildrenMso. A child is a control inside the group, at any depth, that
'   has a state callback (getVisible, getEnabled, getLabel or getPressed): by its id, or
'   by its idMso for a built-in control without an id. Groups and controls named by idQ
'   are left out. The same lists as the --kind map module, worked out at run time
'   instead of written into the code. The XML is parsed once and kept; ResetRibbonXml
'   drops it so the next call parses again. A parse failure is logged, and every list is
'   then empty, so InvalidateRibbonGroup invalidates the group alone. Parse time
'   measured for a large ribbon (1,064 lines, 13 groups), inside the ribbon's onLoad of
'   an add-in loaded from Word's Startup path: 10-12 ms the first time, about 2.5 ms
'   after (Word 16.0.20326, 26-12-08).
'
' Usage:
'   Ids = RibbonGroupChildren("IdGroupMSP")      ' String array, may be empty
'   For i = LBound(Ids) To UBound(Ids): Debug.Print Ids(i): Next i
'   ResetRibbonXml                               ' parse again next time
'
' Module Variables:
'   mParsed - True once the XML was parsed (or failed to parse)
'   mGroupOrder - Collection of the group ids, in document order
'   mChildren - Scripting.Dictionary: group id -> comma list of child ids
'   mChildrenMso - Scripting.Dictionary: group id -> comma list of idMso
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
'   - Project supplies: RibbonXmlText (a Function returning the ribbon XML
'     as a String), from a module written by gen_ribbon_map.py --kind xml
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
'   v1.1 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v1.0 - 26-12-08
'       * Original version.
'   Full wording and older entries: ChangeLogs/Tools_RibbonXml.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_RibbonXml"
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError
' The state callbacks that make a control a child to invalidate; the same
' as gen_ribbon_map.py's default --getters
Private Const CHILD_FILTER As String = _
    "@getVisible or @getEnabled or @getLabel or @getPressed"

Private mParsed As Boolean
Private mGroupOrder As Collection
Private mChildren As Object
Private mChildrenMso As Object

'-------------------------------------------------------
' Function: RibbonGroupIds
' Purpose: Every group of the ribbon that has its own id, in order
' Returns: Variant - a String array (0-based; empty if there are none)
' Usage:
'   Groups = RibbonGroupIds()
'-------------------------------------------------------
Public Function RibbonGroupIds() As Variant
    Dim Ids As String
    Dim Item As Variant

    EnsureParsed
    For Each Item In mGroupOrder
        Ids = Ids & IIf(Len(Ids) > 0, ",", "") & Item
    Next Item
    RibbonGroupIds = Split(Ids, ",")
End Function

'-------------------------------------------------------
' Function: RibbonGroupChildren
' Purpose: The controls inside a group that have their own state callbacks
' Parameters:
'   GroupID - the group's id in the ribbon XML
' Returns: Variant - a String array of ids (0-based; empty for a group
'          with none, or an id that is not a group)
' Usage:
'   Ids = RibbonGroupChildren("IdGroupMSP")
'-------------------------------------------------------
Public Function RibbonGroupChildren(ByVal GroupID As String) As Variant
    EnsureParsed
    If mChildren.Exists(GroupID) Then
        RibbonGroupChildren = Split(mChildren(GroupID), ",")
    Else
        RibbonGroupChildren = Split(vbNullString, ",")
    End If
End Function

'-------------------------------------------------------
' Function: RibbonGroupChildrenMso
' Purpose: The built-in controls (idMso) inside a group that have their
'          own state callbacks
' Parameters:
'   GroupID - the group's id in the ribbon XML
' Returns: Variant - a String array of idMso (0-based; empty for a group
'          with none, or an id that is not a group)
' Usage:
'   Ids = RibbonGroupChildrenMso("IdGroupPlanning")
'-------------------------------------------------------
Public Function RibbonGroupChildrenMso(ByVal GroupID As String) As Variant
    EnsureParsed
    If mChildrenMso.Exists(GroupID) Then
        RibbonGroupChildrenMso = Split(mChildrenMso(GroupID), ",")
    Else
        RibbonGroupChildrenMso = Split(vbNullString, ",")
    End If
End Function

'-------------------------------------------------------
' Sub: ResetRibbonXml
' Purpose: Forget the parsed XML, so the next call parses it again
' Usage:
'   ResetRibbonXml
'-------------------------------------------------------
Public Sub ResetRibbonXml()
    mParsed = False
    Set mGroupOrder = Nothing
    Set mChildren = Nothing
    Set mChildrenMso = Nothing
End Sub

'-------------------------------------------------------
' Sub: EnsureParsed
' Purpose: Parse RibbonXmlText once and fill the module's lists
' Description:
'   The customUI namespace (2006 or 2009) is read from the root element:
'   XPath finds no element of a default namespace without
'   SelectionNamespaces (measured 26-12-08: 0 groups without it, 13 with
'   it). On any failure the lists stay empty and the error is logged once.
'-------------------------------------------------------
Private Sub EnsureParsed()
    Const PROC_NAME As String = "EnsureParsed"
    Dim Dom As Object
    Dim Groups As Object
    Dim Kids As Object
    Dim g As Long
    Dim k As Long
    Dim GroupID As String
    Dim Ids As String
    Dim MsoIds As String

    If mParsed Then Exit Sub
    mParsed = True
    Set mGroupOrder = New Collection
    Set mChildren = CreateObject("Scripting.Dictionary")
    Set mChildrenMso = CreateObject("Scripting.Dictionary")

    On Error GoTo ErrorHandler
    Set Dom = CreateObject("MSXML2.DOMDocument.6.0")
    Dom.async = False
    Dom.validateOnParse = False
    Dom.resolveExternals = False
    If Not Dom.LoadXML(RibbonXmlText()) Then
        LogIt LOG_ERROR, PROC_NAME, "The ribbon XML did not parse: " & _
            Dom.parseError.reason & " (line " & Dom.parseError.Line & ")"
        Exit Sub
    End If
    Dom.setProperty "SelectionLanguage", "XPath"
    Dom.setProperty "SelectionNamespaces", "xmlns:c='" & Dom.documentElement.namespaceURI & "'"

    Set Groups = Dom.selectNodes("//c:group[@id]")
    For g = 0 To Groups.Length - 1
        GroupID = Groups(g).getAttribute("id")
        mGroupOrder.Add GroupID
        Ids = vbNullString
        MsoIds = vbNullString
        Set Kids = Groups(g).selectNodes(".//c:*[" & CHILD_FILTER & "]")
        For k = 0 To Kids.Length - 1
            If Not IsNull(Kids(k).getAttribute("id")) Then
                Ids = Ids & IIf(Len(Ids) > 0, ",", "") & Kids(k).getAttribute("id")
            ElseIf Not IsNull(Kids(k).getAttribute("idMso")) Then
                MsoIds = MsoIds & IIf(Len(MsoIds) > 0, ",", "") & Kids(k).getAttribute("idMso")
            End If
        Next k
        If Len(Ids) > 0 Then mChildren(GroupID) = Ids
        If Len(MsoIds) > 0 Then mChildrenMso(GroupID) = MsoIds
    Next g
    LogIt LOG_INFO, PROC_NAME, "Ribbon XML parsed: " & mGroupOrder.Count & " groups"
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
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
