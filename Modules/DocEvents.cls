VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DocEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: DocEvents
' Library: VBA-Utilities
' Purpose: Content-control events of several Word documents, raised as one set of typed events
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   Holds one DocEvent per document added, and raises each document's content-control
'   events as its own events, with the document as the first argument. The owner
'   declares it WithEvents and handles only the events it needs; an event nobody handles
'   costs nothing. The owner decides which documents are watched (Add / Remove): this
'   class does not follow Word's open and close events itself. Every handler traps its
'   own errors: an error a handler lets out does not come back to RaiseEvent here, and
'   VBA shows its run-time error box to the user (measured 26-12-17, Word 16, run
'   230230: an On Error in the raising procedure did not catch it). Each DocEvent can
'   also keep checkboxes one per group (DocEvent.ExclusiveGroups), which needs no
'   handler at all. The DocEvents and its DocEvents hold each other, so a DocEvents the
'   owner drops is not freed until Clear has run: call Clear first.
'
' Usage:
'   Private WithEvents Docs As DocEvents          ' module level in a class
'   Set Docs = New DocEvents
'   Docs.Add(ActiveDocument).ExclusiveGroups = True  ' watch it; one box per group
'   Docs.Remove Doc                               ' when Doc closes
'   Docs.Clear: Set Docs = Nothing                ' when done
'   Private Sub Docs_ContentControlOnEnter(ByVal Doc As Document, _
'       ByVal ContentControl As ContentControl)
'       Debug.Print Doc.Name, ContentControl.Title
'   End Sub
'
' Events:
'   Each of Word's six Document content-control events, with the document
'   first and the same arguments after it; a ByRef argument set by the
'   handler goes back to Word (Cancel, Content):
'   ContentControlOnEnter(Doc, ContentControl)
'   ContentControlOnExit(Doc, ContentControl, Cancel)
'   ContentControlBeforeStoreUpdate(Doc, ContentControl, Content)
'   ContentControlBeforeContentUpdate(Doc, ContentControl, Content)
'   ContentControlAfterAdd(Doc, NewContentControl, InUndoRedo)
'   ContentControlBeforeDelete(Doc, OldContentControl, InUndoRedo)
'
' Module Variables:
'   mColl - the DocEvent objects, one per document, in the order added
'
' Dependencies:
'   - DocEvent: one per document; Init, Detach, Doc, ExclusiveGroups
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
'   Full wording and older entries: ChangeLogs/DocEvents.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "DocEvents"

' Log levels, numbered as Tools_Log's LogLevel enum - named here so the class
' compiles without Tools_Log (NO_TOOLS_LOG = 1)
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private mColl As Collection

Public Event ContentControlOnEnter(ByVal Doc As Document, ByVal ContentControl As ContentControl)
Public Event ContentControlOnExit(ByVal Doc As Document, ByVal ContentControl As ContentControl, _
    Cancel As Boolean)
Public Event ContentControlBeforeStoreUpdate(ByVal Doc As Document, _
    ByVal ContentControl As ContentControl, Content As String)
Public Event ContentControlBeforeContentUpdate(ByVal Doc As Document, _
    ByVal ContentControl As ContentControl, Content As String)
Public Event ContentControlAfterAdd(ByVal Doc As Document, _
    ByVal NewContentControl As ContentControl, ByVal InUndoRedo As Boolean)
Public Event ContentControlBeforeDelete(ByVal Doc As Document, _
    ByVal OldContentControl As ContentControl, ByVal InUndoRedo As Boolean)

'=======================================================
' Sub: Class_Initialize
' Purpose: Creates the empty collection
'=======================================================
Private Sub Class_Initialize()
    Set mColl = New Collection
End Sub

'=======================================================
' Function: NewEnum
' Purpose: Returns the enumerator that lets For Each walk the DocEvent objects
'
' Description:
'   Hidden member (VB_UserMemId = -4, VB_MemberFlags "40"). Those Attribute lines
'   live only in the exported file, so export with VBComponent.Export, not CodeModule.Lines.
'
' Returns:
'   IUnknown - enumerator over the internal collection
'
' Usage:
'   Dim Ev As DocEvent
'   For Each Ev In Docs: Debug.Print Ev.Doc.Name: Next Ev
'=======================================================
Public Function NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
Attribute NewEnum.VB_MemberFlags = "40"
    Set NewEnum = mColl.[_NewEnum]
End Function

'=======================================================
' Property Get: Count
' Purpose: Returns the number of documents watched
'
' Returns:
'   Long - number of DocEvent objects held, closed documents included until
'          the next Add, Item or Remove drops them
'
' Usage:
'   Debug.Print Docs.Count
'=======================================================
Public Property Get Count() As Long
    Count = mColl.Count
End Property

'=======================================================
' Function: Add
' Purpose: Starts watching a document, or returns the DocEvent already watching it
'
' Description:
'   Entries whose document has closed are dropped on the way. Adding a
'   document twice gives back the same DocEvent, so a caller can call Add
'   on every open, new and activate without checking first.
'
' Parameters:
'   Doc - the document to watch. Required.
'
' Returns:
'   DocEvent - the document's DocEvent, or Nothing when Doc is Nothing or on error
'
' Usage:
'   Docs.Add(Doc).ExclusiveGroups = True
'=======================================================
Public Function Add(ByVal Doc As Document) As DocEvent
    Const PROC_NAME As String = "Add"
    Dim Ev As DocEvent

    On Error GoTo ErrorHandler
    If Doc Is Nothing Then Exit Function

    Set Ev = Item(Doc)
    If Ev Is Nothing Then
        Set Ev = New DocEvent
        Ev.Init Me, Doc
        mColl.Add Ev
        LogIt LOG_INFO, PROC_NAME, "Watching " & Doc.Name
    End If
    Set Add = Ev
    Exit Function

ErrorHandler:
    Set Add = Nothing
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: Item
' Purpose: Returns the DocEvent watching a document
'
' Description:
'   The class's default member, so Docs(Doc) is Docs.Item(Doc). Entries
'   whose document has closed are dropped on the way.
'
' Parameters:
'   Doc - the document to look up. Required.
'
' Returns:
'   DocEvent - its DocEvent, or Nothing when it is not watched
'
' Usage:
'   If Not Docs(Doc) Is Nothing Then Docs(Doc).ExclusiveGroups = False
'=======================================================
Public Function Item(ByVal Doc As Document) As DocEvent
Attribute Item.VB_UserMemId = 0
    Const PROC_NAME As String = "Item"
    Dim Ev As DocEvent
    Dim Watched As Document
    Dim i As Long

    On Error GoTo ErrorHandler
    If Doc Is Nothing Then Exit Function

    For i = mColl.Count To 1 Step -1
        Set Ev = mColl(i)
        Set Watched = Ev.Doc
        If Watched Is Nothing Then
            Ev.Detach
            mColl.Remove i
        ElseIf Watched Is Doc Then
            Set Item = Ev
        End If
    Next i
    Exit Function

ErrorHandler:
    Set Item = Nothing
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: Remove
' Purpose: Stops watching a document
'
' Description:
'   Call it when the document closes (Application.DocumentBeforeClose).
'   A document that is not watched is ignored. Entries whose document has
'   closed are dropped too.
'
' Parameters:
'   Doc - the document to stop watching. Required.
'
' Usage:
'   Docs.Remove Doc
'=======================================================
Public Sub Remove(ByVal Doc As Document)
    Const PROC_NAME As String = "Remove"
    Dim Ev As DocEvent
    Dim Watched As Document
    Dim i As Long

    On Error GoTo ErrorHandler
    For i = mColl.Count To 1 Step -1
        Set Ev = mColl(i)
        Set Watched = Ev.Doc
        If Watched Is Nothing Then
            Ev.Detach
            mColl.Remove i
        ElseIf Watched Is Doc Then
            Ev.Detach
            mColl.Remove i
        End If
    Next i
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: Clear
' Purpose: Stops watching every document
'
' Description:
'   Breaks each DocEvent's link back to this object, so both can be freed.
'   Call it before dropping the DocEvents.
'
' Usage:
'   Docs.Clear
'=======================================================
Public Sub Clear()
    Const PROC_NAME As String = "Clear"
    Dim i As Long

    On Error GoTo ErrorHandler
    For i = mColl.Count To 1 Step -1
        mColl(i).Detach
        mColl.Remove i
    Next i
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Raise procedures
'   Called by DocEvent only (Friend), one per event. Each raises the
'   event; an error the owner's handler lets out is not seen here.
'=======================================================

'=======================================================
' Sub: RaiseOnEnter
' Purpose: Raises ContentControlOnEnter for a watched document
' Parameters:
'   Doc - the document. Required.
'   ContentControl - the control entered. Required.
'=======================================================
Friend Sub RaiseOnEnter(ByVal Doc As Document, ByVal ContentControl As ContentControl)
    RaiseEvent ContentControlOnEnter(Doc, ContentControl)
End Sub

'=======================================================
' Sub: RaiseOnExit
' Purpose: Raises ContentControlOnExit for a watched document
' Parameters:
'   Doc - the document. Required.
'   ContentControl - the control left. Required.
'   Cancel - (ByRef) True from the handler keeps the caret in the control.
'=======================================================
Friend Sub RaiseOnExit(ByVal Doc As Document, ByVal ContentControl As ContentControl, _
    Cancel As Boolean)
    RaiseEvent ContentControlOnExit(Doc, ContentControl, Cancel)
End Sub

'=======================================================
' Sub: RaiseBeforeStoreUpdate
' Purpose: Raises ContentControlBeforeStoreUpdate for a watched document
' Parameters:
'   Doc - the document. Required.
'   ContentControl - the bound control writing to its XML node. Required.
'   Content - (ByRef) the text about to be stored; the handler may change it.
'=======================================================
Friend Sub RaiseBeforeStoreUpdate(ByVal Doc As Document, ByVal ContentControl As ContentControl, _
    Content As String)
    RaiseEvent ContentControlBeforeStoreUpdate(Doc, ContentControl, Content)
End Sub

'=======================================================
' Sub: RaiseBeforeContentUpdate
' Purpose: Raises ContentControlBeforeContentUpdate for a watched document
' Parameters:
'   Doc - the document. Required.
'   ContentControl - the bound control taking a new value from its XML node. Required.
'   Content - (ByRef) the text about to be shown; the handler may change it.
'=======================================================
Friend Sub RaiseBeforeContentUpdate(ByVal Doc As Document, ByVal ContentControl As ContentControl, _
    Content As String)
    RaiseEvent ContentControlBeforeContentUpdate(Doc, ContentControl, Content)
End Sub

'=======================================================
' Sub: RaiseAfterAdd
' Purpose: Raises ContentControlAfterAdd for a watched document
' Parameters:
'   Doc - the document. Required.
'   NewContentControl - the control added. Required.
'   InUndoRedo - True when an undo or redo added it. Required.
'=======================================================
Friend Sub RaiseAfterAdd(ByVal Doc As Document, ByVal NewContentControl As ContentControl, _
    ByVal InUndoRedo As Boolean)
    RaiseEvent ContentControlAfterAdd(Doc, NewContentControl, InUndoRedo)
End Sub

'=======================================================
' Sub: RaiseBeforeDelete
' Purpose: Raises ContentControlBeforeDelete for a watched document
' Parameters:
'   Doc - the document. Required.
'   OldContentControl - the control about to be deleted. Required.
'   InUndoRedo - True when an undo or redo deletes it. Required.
'=======================================================
Friend Sub RaiseBeforeDelete(ByVal Doc As Document, ByVal OldContentControl As ContentControl, _
    ByVal InUndoRedo As Boolean)
    RaiseEvent ContentControlBeforeDelete(Doc, OldContentControl, InUndoRedo)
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
'   LogIt LOG_ERROR, "Add", "Error " & Err.Number & ": " & Err.Description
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
