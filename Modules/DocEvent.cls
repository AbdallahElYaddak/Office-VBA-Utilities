VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocEvent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: DocEvent
' Library: VBA-Utilities
' Purpose: Watches one Word document's content-control events for its DocEvents
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   One DocEvent is made by DocEvents.Add for each document watched. It
'   holds the document WithEvents and hands each of its six content-control
'   events to the DocEvents, which raises it to the owner.
'   With ExclusiveGroups on, it also keeps checkboxes one per group: when
'   a box is ticked, the other boxes of its group are unticked. A box's
'   group is its tag up to GroupSeparator ("BudgetCat_3" is in group
'   "BudgetCat"); a box whose tag has no separator is in no group.
'   Only boxes bound to a custom XML node take part, either way: Word
'   raises ContentControlBeforeStoreUpdate for bound controls alone, and
'   inside that event it refuses to walk the document's stories or change
'   another control (error 6197, "This object model command is not
'   available while in the current event"). So the boxes are mapped
'   beforehand, outside any event: setting ExclusiveGroups to True, or
'   calling RefreshGroups, walks every story (text boxes, headers and
'   footers included) and keeps each bound box's XML node by group. A tick
'   then writes "false" to the nodes of the rest of its group, which
'   Word allows in the event. A box added after the map was made takes
'   part only once RefreshGroups has run again. This runs before the
'   event goes to the owner.
'
'   An error the owner's handler does not trap is not passed back here:
'   VBA shows its run-time error box (measured, see DocEvents). Every
'   handler traps its own errors.
'
' Usage:
'   ' Made by DocEvents.Add; a caller sets the options it returns.
'   With Docs.Add(ActiveDocument)
'       .GroupSeparator = "_"                    ' the default; set it first
'       .ExclusiveGroups = True                  ' maps the boxes
'   End With
'   Docs(Doc).RefreshGroups                      ' after adding boxes
'
' Module Variables:
'   mDoc - the document watched (WithEvents)
'   mParent - the DocEvents that raises the events; Nothing once detached
'   mExclusive - ExclusiveGroups
'   mSeparator - GroupSeparator
'   mGroups - group name -> Collection of Array(control ID, XML node),
'             one per bound box of the group, made by RefreshGroups
'   mBusy - True while the group rule writes nodes, so a store it causes
'           is not taken for a tick
'
' Dependencies:
'   - DocEvents: the owner; RaiseOnEnter, RaiseOnExit,
'     RaiseBeforeStoreUpdate, RaiseBeforeContentUpdate, RaiseAfterAdd,
'     RaiseBeforeDelete
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Word
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). Set it in Tools >
'                     <project> Properties > General > Conditional
'                     Compilation Arguments; it needs no reference.
'
' Change Log:
'   v1.0 - Original version (26-12-17)
'   Full wording and older entries: ChangeLogs/DocEvent.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "DocEvent"

' Log levels, numbered as Tools_Log's LogLevel enum - named here so the class
' compiles without Tools_Log (NO_TOOLS_LOG = 1)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' WdContentControlType.wdContentControlCheckBox, named so the class reads
' the same in any project
Private Const CC_CHECKBOX As Long = 8

Private WithEvents mDoc As Word.Document
Attribute mDoc.VB_VarHelpID = -1
Private mParent As DocEvents
Private mExclusive As Boolean
Private mSeparator As String
Private mGroups As Collection
Private mBusy As Boolean

'=======================================================
' Sub: Class_Initialize
' Purpose: Sets the default group separator
'=======================================================
Private Sub Class_Initialize()
    mSeparator = "_"
End Sub

'=======================================================
' Sub: Init
' Purpose: Links this object to its DocEvents and starts watching a document
' Parameters:
'   Parent - the DocEvents that raises the events. Required.
'   Doc - the document to watch. Required.
' Usage:
'   Ev.Init Me, Doc                               ' done by DocEvents.Add
'=======================================================
Friend Sub Init(ByVal Parent As DocEvents, ByVal Doc As Document)
    Set mParent = Parent
    Set mDoc = Doc
End Sub

'=======================================================
' Sub: Detach
' Purpose: Stops watching and breaks the link back to the DocEvents
' Usage:
'   Ev.Detach                                     ' done by DocEvents.Remove and Clear
'=======================================================
Friend Sub Detach()
    Set mDoc = Nothing
    Set mParent = Nothing
    Set mGroups = Nothing
End Sub

'=======================================================
' Property Get: Doc
' Purpose: Returns the document watched
' Returns:
'   Document - Nothing once it has closed or this object is detached
' Usage:
'   If Ev.Doc Is Nothing Then ...
'=======================================================
Public Property Get Doc() As Document
    Dim DocName As String

    If mDoc Is Nothing Then Exit Property
    On Error Resume Next
    DocName = mDoc.Name
    If Err.Number = 0 Then Set Doc = mDoc
End Property

'=======================================================
' Property: ExclusiveGroups (Let/Get)
' Purpose: Whether ticking a checkbox unticks the others of its group
' Parameters:
'   Value - (Let) True to keep bound checkboxes one per group; setting it
'           True maps the boxes (RefreshGroups), so call it outside a
'           content-control event. Default False.
' Returns:
'   Boolean - (Get) the setting
' Usage:
'   Docs.Add(Doc).ExclusiveGroups = True
'=======================================================
Public Property Let ExclusiveGroups(ByVal Value As Boolean)
    mExclusive = Value
    If Value Then
        RefreshGroups
    Else
        Set mGroups = Nothing
    End If
End Property

'=======================================================
' Property: ExclusiveGroups (Get)
' Purpose: The setting made with ExclusiveGroups (Let); see the block above
' Returns: Boolean - True when ticking a box unticks the rest of its group
'=======================================================
Public Property Get ExclusiveGroups() As Boolean
    ExclusiveGroups = mExclusive
End Property

'=======================================================
' Property: GroupSeparator (Let/Get)
' Purpose: The text that ends a checkbox's group name in its tag
' Parameters:
'   Value - (Let) the separator; an empty one is ignored. Default "_".
' Returns:
'   String - (Get) the separator in use
' Usage:
'   Docs.Add(Doc).GroupSeparator = "-"
'=======================================================
Public Property Let GroupSeparator(ByVal Value As String)
    If Len(Value) > 0 Then mSeparator = Value
End Property

'=======================================================
' Property: GroupSeparator (Get)
' Purpose: The setting made with GroupSeparator (Let); see the block above
' Returns: String - the separator in use, "_" by default
'=======================================================
Public Property Get GroupSeparator() As String
    GroupSeparator = mSeparator
End Property

'=======================================================
' Word's events, handed to the DocEvents
'   Each does nothing once detached (mParent Nothing).
'=======================================================

'=======================================================
' Sub: mDoc_ContentControlOnEnter
' Purpose: Hands ContentControlOnEnter to the DocEvents
' Parameters:
'   ContentControl - the control entered
'=======================================================
Private Sub mDoc_ContentControlOnEnter(ByVal ContentControl As ContentControl)
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseOnEnter mDoc, ContentControl
End Sub

'=======================================================
' Sub: mDoc_ContentControlOnExit
' Purpose: Hands ContentControlOnExit to the DocEvents
' Parameters:
'   ContentControl - the control left
'   Cancel - (ByRef) set by the owner's handler to keep the caret there
'=======================================================
Private Sub mDoc_ContentControlOnExit(ByVal ContentControl As ContentControl, Cancel As Boolean)
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseOnExit mDoc, ContentControl, Cancel
End Sub

'=======================================================
' Sub: mDoc_ContentControlBeforeStoreUpdate
' Purpose: Applies the group rule to a tick, then hands the event on
' Parameters:
'   ContentControl - the bound control writing to its node
'   Content - (ByRef) the text it is about to store ("true" for a tick)
'=======================================================
Private Sub mDoc_ContentControlBeforeStoreUpdate(ByVal ContentControl As ContentControl, _
    Content As String)
    If mBusy Then Exit Sub
    If mExclusive Then
        If Content = "true" Then UntickGroup ContentControl
    End If
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseBeforeStoreUpdate mDoc, ContentControl, Content
End Sub

'=======================================================
' Sub: mDoc_ContentControlBeforeContentUpdate
' Purpose: Hands ContentControlBeforeContentUpdate to the DocEvents
' Parameters:
'   ContentControl - the bound control taking a value from its node
'   Content - (ByRef) the text about to be shown
'=======================================================
Private Sub mDoc_ContentControlBeforeContentUpdate(ByVal ContentControl As ContentControl, _
    Content As String)
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseBeforeContentUpdate mDoc, ContentControl, Content
End Sub

'=======================================================
' Sub: mDoc_ContentControlAfterAdd
' Purpose: Hands ContentControlAfterAdd to the DocEvents
' Parameters:
'   NewContentControl - the control added
'   InUndoRedo - True when an undo or redo added it
'=======================================================
Private Sub mDoc_ContentControlAfterAdd(ByVal NewContentControl As ContentControl, _
    ByVal InUndoRedo As Boolean)
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseAfterAdd mDoc, NewContentControl, InUndoRedo
End Sub

'=======================================================
' Sub: mDoc_ContentControlBeforeDelete
' Purpose: Hands ContentControlBeforeDelete to the DocEvents
' Parameters:
'   OldContentControl - the control about to be deleted
'   InUndoRedo - True when an undo or redo deletes it
'=======================================================
Private Sub mDoc_ContentControlBeforeDelete(ByVal OldContentControl As ContentControl, _
    ByVal InUndoRedo As Boolean)
    If mParent Is Nothing Then Exit Sub
    mParent.RaiseBeforeDelete mDoc, OldContentControl, InUndoRedo
End Sub

'=======================================================
' Group rule
'=======================================================

'=======================================================
' Function: GroupOf
' Purpose: Returns a tag's group name: the text before GroupSeparator
' Parameters:
'   Tag - the content control's tag. Required.
' Returns:
'   String - the group name, or "" when the tag has no separator or starts with it
' Usage:
'   g = GroupOf("BudgetCat_3")                    ' "BudgetCat"
'=======================================================
Private Function GroupOf(ByVal Tag As String) As String
    Dim p As Long

    p = InStr(1, Tag, mSeparator, vbBinaryCompare)
    If p > 1 Then GroupOf = Left$(Tag, p - 1)
End Function

'=======================================================
' Sub: RefreshGroups
' Purpose: Maps the document's bound checkboxes by group, for the group rule
' Description:
'   Walks every story of the document, linked stories included, so boxes
'   in text boxes, headers and footers are found, and keeps each bound
'   checkbox's control ID and XML node under its group. Unbound boxes and
'   boxes in no group are left out. Must run outside a content-control
'   event: Word refuses to walk stories inside one (error 6197). Setting
'   ExclusiveGroups to True runs it; run it again after adding boxes.
' Usage:
'   Docs(Doc).RefreshGroups
'=======================================================
Public Sub RefreshGroups()
    Const PROC_NAME As String = "RefreshGroups"
    Dim Story As Range
    Dim CC As ContentControl
    Dim Group As String
    Dim Members As Collection
    Dim Boxes As Long

    On Error GoTo ErrorHandler
    Set mGroups = New Collection
    If mDoc Is Nothing Then Exit Sub

    For Each Story In mDoc.StoryRanges
        Do While Not Story Is Nothing
            For Each CC In Story.ContentControls
                If CC.Type = CC_CHECKBOX Then
                    Group = GroupOf(CC.Tag)
                    If Len(Group) > 0 And CC.XMLMapping.IsMapped Then
                        Set Members = GroupMembers(Group)
                        If Members Is Nothing Then
                            Set Members = New Collection
                            mGroups.Add Members, Group
                        End If
                        Members.Add Array(CC.ID, CC.XMLMapping.CustomXMLNode)
                        Boxes = Boxes + 1
                    End If
                End If
            Next CC
            Set Story = Story.NextStoryRange
        Loop
    Next Story

    LogIt LOG_INFO, PROC_NAME, mDoc.Name & ": " & Boxes & " bound box(es) in " & _
        mGroups.Count & " group(s)"
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: GroupMembers
' Purpose: Returns one group's mapped boxes
' Parameters:
'   Group - the group name. Required.
' Returns:
'   Collection - Array(control ID, XML node) per box, or Nothing when the
'                group is not mapped
'=======================================================
Private Function GroupMembers(ByVal Group As String) As Collection
    If mGroups Is Nothing Then Exit Function
    On Error Resume Next
    Set GroupMembers = mGroups(Group)
End Function

'=======================================================
' Sub: UntickGroup
' Purpose: Unticks every other mapped box of a ticked box's group
' Description:
'   Runs inside ContentControlBeforeStoreUpdate, so it touches no other
'   control and walks no story: it writes "false" to the XML node of each
'   other box in the group's map (RefreshGroups), skipping nodes that
'   already read "false" or "0". A box that is not in the map (unbound,
'   in no group, or added after the map was made) is left alone. mBusy
'   keeps a store the writes may cause from being taken for a tick.
' Parameters:
'   Ticked - the checkbox just ticked. Required.
'=======================================================
Private Sub UntickGroup(ByVal Ticked As ContentControl)
    Const PROC_NAME As String = "UntickGroup"
    Dim Group As String
    Dim TickedId As String
    Dim Members As Collection
    Dim Member As Variant
    Dim Found As Boolean
    Dim Node As Office.CustomXMLNode
    Dim Cleared As Long

    On Error GoTo ErrorHandler
    Group = GroupOf(Ticked.Tag)
    If Len(Group) = 0 Then Exit Sub
    Set Members = GroupMembers(Group)
    If Members Is Nothing Then Exit Sub
    TickedId = Ticked.ID

    For Each Member In Members
        If Member(0) = TickedId Then Found = True
    Next Member
    If Not Found Then
        LogIt LOG_WARNING, PROC_NAME, "'" & Ticked.Tag & "' is not in the map " & _
            "(added after RefreshGroups?): group '" & Group & "' left as it is"
        Exit Sub
    End If

    mBusy = True
    For Each Member In Members
        If Member(0) <> TickedId Then
            Set Node = Member(1)
            If Node.Text <> "false" And Node.Text <> "0" Then
                Node.Text = "false"
                Cleared = Cleared + 1
            End If
        End If
    Next Member
    mBusy = False

    LogIt LOG_INFO, PROC_NAME, "'" & Ticked.Tag & "' ticked; " & Cleared & _
        " other box(es) of group '" & Group & "' unticked"
    Exit Sub

ErrorHandler:
    mBusy = False
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in this
'   project, so a WriteLog in another loaded add-in can never answer it. A
'   project without Tools_Log defines NO_TOOLS_LOG = 1 (see Conditional
'   compilation in the banner) and the entries go to the Immediate window.
'   No error trap: WriteLog handles its own errors. Read Err before calling.
'   Entries are marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "UntickGroup", "Error " & Err.Number & ": " & Err.Description
'=======================================================
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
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
