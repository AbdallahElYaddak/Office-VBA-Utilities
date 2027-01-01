Attribute VB_Name = "Tools_Wd_Utilities"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_Wd_Utilities
' Library: VBA-Utilities
' Purpose: Word helpers - document protection, tables, ranges, views
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.5
' Platforms: Windows; Mac partly (untested; all but GetActiveFName,
'            which reaches Scripting.FileSystemObject through
'            GetFileName)
'
' Description:
'   Word-specific helpers split out of Tools_Utilities, plus the
'   protection and range-copy helpers of an earlier Word
'   project:
'     - Documents: GetActiveFName, RemoveSpecificCommandButton,
'       SetPrintLayout (call it before closing a document saved as HTML)
'     - Protection: Protect / Unprotect, which remember each document's
'       EnforceStyle setting between the two calls
'     - Tables and ranges: GetTableByTitle, CellText, HyperlinkWord,
'       InsertRng (and its private RangeLines)
'   The module compares text case-insensitively (Option Compare Text).
'
' Usage:
'   Unprotect Doc                                  ' remembers EnforceStyle
'   ...edit...
'   Protect Doc                                    ' restores it
'   Set Tbl = GetTableByTitle("Deliverables")      ' active document
'   s = CellText(Tbl.Cell(1, 1))                   ' no end-of-cell mark
'   InsertRng TempDoc, Doc.Sections(2).Range, 2, Nothing
'   SetPrintLayout Doc: Doc.Close False         ' after a SaveAs2 to HTML
'
' Module Variables:
'   EnforcedStyleColl - each document's EnforceStyle setting, keyed by
'                       Doc.Name: filled by Unprotect, read by Protect
'
' Dependencies:
'   - Tools_FileFolder: GetFileName (GetActiveFName)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: Tools_Arrays (through Tools_FileFolder)
'   - Indirectly: Tools_FileSystem (through Tools_FileFolder)
'   - Indirectly: Dictionary (through Tools_Arrays)
'   - Reference: Microsoft Word Object Library (Document, Range, Table,
'     Shape and the wd* constants; built in when the host is Word)
'   - Host: Word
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
'   v2.5 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v2.4 - 26-12-30
'       * Unprotect leaves a document alone that is not protected, with
'         an INFO line. Word raised 4605 and it was logged as an ERROR.
'         The style lock is still recorded for Protect
'   v2.3 - 26-12-15
'       * HyperlinkWord searches first and changes a control only when it
'         holds the word: a plain-text control is no longer converted
'         for "Teamsters Hall" (new private FindWord)
'       * HyperlinkWord skips a control showing its placeholder text (Word
'         raised 4103 linking it) and unlocks a locked control for the
'         link, locking it again after (the link failed with 4605)
'   v2.2 - 26-12-03
'       * HyperlinkWord matches whole words only: "Teams" was linked
'         inside "Teamsters" and "Steamship", "Zoom" inside "Zoomers"
'   v2.1 - 26-12-03
'       * HyperlinkWord links a range whose whole text is the word (a
'         content control holding just "Zoom"); Find never matched it, so
'         no link was added and "Word not found" was logged
'       * HyperlinkWord makes a plain-text content control holding the word
'         rich text first (new private MakeRichTextControl: unmapped, text,
'         tag, title and locks kept, XML node and value kept); Word
'         refused the link there with error 4605
'   v2.0 - 26-11-22
'       * GetAsHTML removed: Tools_ToHtml's RangetoHTML takes a Word document or range
'         (and never closes it). One project's InsertRng copy stays in that project.
'   v1.8 - 26-11-04
'       * InsertRng mode 2 (main section): list numbers become text set to
'         the source's, as modes 1 and 3 already did. A section starting
'         mid-list was renumbered from 1 in the copy (4. 5. 6. read 1. 2. 3.)
'       * New private FreezeListNumber, shared by the three modes
'   v1.7 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.6 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.5 - 26-10-22
'       * GetAsHTML puts its temporary document back in Print Layout before
'         closing it: it was left in Web Layout, and Word then opened every
'         new document in Web Layout
'       * New SetPrintLayout, for any caller that closes a document saved
'         as HTML
'   Full wording and older entries: ChangeLogs/Tools_Wd_Utilities.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONSTANTS
'=======================================================

Private Const MODULE_NAME As String = "Tools_Wd_Utilities"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Break marker InsertRng puts beside a neighbouring section - same value
' as the project's Global_Constants.BRKwrd
Private Const BRKwrd As String = "zxzxzxz"

' Lines of a neighbouring section InsertRng copies - same value as the
' project's Global_Constants.HighlightLines
Private Const HighlightLines As Long = 10

' Office constant, as a number so the module needs no Office library
' reference: msoOLEControlObject (RemoveSpecificCommandButton)
Private Const SHAPE_OLE_CONTROL As Long = 12         'msoOLEControlObject

'=======================================================
' MODULE VARIABLES
'=======================================================

' EnforceStyle per document, keyed by Doc.Name (Unprotect fills it,
' Protect reads it)
Private EnforcedStyleColl As Collection

'=======================================================
' DOCUMENTS
'=======================================================

'=======================================================
' Sub: SetPrintLayout
' Purpose: Put a document's window in Print Layout, errors ignored
'
' Description:
'   Called on a document saved as HTML just before it closes. Saving as HTML switches
'   the window to Web Layout, and Word opens the next new document - any document at all
'   - in the view of the last window closed. Measured 26-10-22. A document with no
'   window, or one already closed, is skipped silently: this must never stop the
'   caller's export.
'
' Parameters:
'   Doc - the document. Required.
'
' Usage:
'   SetPrintLayout TempDoc
'   TempDoc.Close False
'=======================================================
Public Sub SetPrintLayout(ByVal Doc As Document)
    On Error Resume Next
    Doc.ActiveWindow.View.Type = wdPrintView
End Sub

'=======================================================
' Function: GetActiveFName
' Purpose: Name a document, telling an unsaved one apart
'
' Description:
'   Uses ActiveDocument when Doc is not given (and, Doc being ByRef,
'   sets the caller's variable to it). Returns "Nothing" when no
'   document is open, "Blank" when the name has no extension (a new,
'   never-saved document such as "Document1"), and the document's file
'   name otherwise. An error is logged and gives "Nothing".
'
' Parameters:
'   Doc - the document. Optional, default ActiveDocument.
'
' Returns:
'   String - Doc.Name, "Blank" or "Nothing"
'
' Usage:
'   If GetActiveFName = "Blank" Then MsgBox "Save the document first"
'=======================================================
Function GetActiveFName(Optional Doc As Document) As String
    Const PROC_NAME As String = "GetActiveFName"
    Dim FileName As String
    
    On Error GoTo ErrorHandler
    ' Validate input
    If Documents.Count = 0 Then
        GetActiveFName = "Nothing"
        Exit Function
    ElseIf Doc Is Nothing Then
        Set Doc = ActiveDocument
    End If
    
    ' Get file name
    FileName = GetFileName(Doc.Name, False)
    
    If FileName = Doc.Name Then
        GetActiveFName = "Blank"
    Else
        GetActiveFName = Doc.Name
    End If
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    GetActiveFName = "Nothing"
End Function

'=======================================================
' Sub: RemoveSpecificCommandButton
' Purpose: Delete an ActiveX control, inline or floating, by its alternative text
'
' Description:
'   Looks first among Doc's inline shapes for an OLE control whose
'   AlternativeText is BtnName; the first found is converted to a
'   floating shape and deleted. When no inline one matches, looks among
'   Doc's floating shapes (Doc.Shapes) for an OLE control
'   (msoOLEControlObject) with that AlternativeText and deletes the
'   first found. Only one control is removed. The main story's shapes
'   only - headers and footers are not searched. Nothing, an empty name
'   and errors are logged; a button that is not found is not reported.
'
' Parameters:
'   BtnName - the control's alternative text. Required.
'   Doc     - the document holding it. Required.
'
' Usage:
'   RemoveSpecificCommandButton "btnSubmit", ActiveDocument
'=======================================================
Sub RemoveSpecificCommandButton(BtnName As String, Doc As Document)
    Const PROC_NAME As String = "RemoveSpecificCommandButton"
    Dim i As Long
    Dim Shp As Shape
    
    On Error GoTo ErrorHandler
    
    ' Validate inputs
    If Doc Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Document is Nothing"
        Exit Sub
    End If
    
    If Len(BtnName) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Button name is empty"
        Exit Sub
    End If
    
    ' Search for and remove button: inline controls first
    For i = 1 To Doc.InlineShapes.Count
        If Doc.InlineShapes(i).Type = wdInlineShapeOLEControlObject Then
            If Doc.InlineShapes(i).AlternativeText = BtnName Then
                Set Shp = Doc.InlineShapes(i).ConvertToShape
                Shp.Delete
                LogIt LOG_INFO, PROC_NAME, "Removed button: " & BtnName
                Exit Sub
            End If
        End If
    Next

    ' Then floating ones
    For i = 1 To Doc.Shapes.Count
        If Doc.Shapes(i).Type = SHAPE_OLE_CONTROL Then
            If Doc.Shapes(i).AlternativeText = BtnName Then
                Doc.Shapes(i).Delete
                LogIt LOG_INFO, PROC_NAME, "Removed floating button: " & BtnName
                Exit Sub
            End If
        End If
    Next
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' PROTECTION
'=======================================================

'=======================================================
' Sub: Protect
' Purpose: Protect a document read-only, restoring its style lock
'
' Description:
'   Does nothing when no document is open. Unprotects Doc first if it
'   is already protected, then protects it for reading only
'   (wdAllowOnlyReading) with Password and with the EnforceStyle value
'   Unprotect recorded for it (False if none was recorded). Hides the
'   editable-range shading and the Restrict Editing pane. Errors are
'   logged.
'
' Parameters:
'   Doc      - the document. Optional, default ActiveDocument.
'   Password - protection password. Optional, default "".
'
' Usage:
'   Protect                          ' active document, no password
'   Protect Doc, "secret"
'=======================================================
Sub Protect(Optional ByVal Doc As Document = Nothing, _
    Optional ByVal Password As String = "")
    Const PROC_NAME As String = "Protect"
    
    Dim EnforceStyleBool As Boolean
    
    On Error GoTo ErrorHandler
    If Documents.Count = 0 Then Exit Sub
    ' Use active document if none specified
    If Doc Is Nothing Then Set Doc = ActiveDocument
    
    ' Validate document
    If Doc Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No document to protect"
        Exit Sub
    End If
    
    LogIt LOG_INFO, PROC_NAME, "Protecting document: " & Doc.Name
    
    ' Unprotect first if already protected
    If Doc.protectionType <> wdNoProtection Then
        Unprotect Doc, Password
    End If
    
    ' Get enforce style setting
    On Error Resume Next
    EnforceStyleBool = EnforcedStyleColl(Doc.Name)
    On Error GoTo ErrorHandler
    
    ' Protect the document
    Doc.Protect wdAllowOnlyReading, False, Password, False, EnforceStyleBool
    Doc.Windows(1).View.ShadeEditableRanges = False
    Application.TaskPanes(wdTaskPaneDocumentProtection).Visible = False
    
    LogIt LOG_INFO, PROC_NAME, "Document protected successfully"
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: Unprotect
' Purpose: Unprotect a document, remembering its style lock
'
' Description:
'   Does nothing when no document is open. Records Doc.EnforceStyle in
'   EnforcedStyleColl under Doc.Name, for Protect to restore, then
'   unprotects Doc with Password. A document that is not protected is
'   left as it is. Errors (a wrong password among them) are logged.
'
' Parameters:
'   Doc      - the document. Optional, default ActiveDocument.
'   Password - protection password. Optional, default "".
'
' Usage:
'   Unprotect                        ' active document, no password
'   Unprotect Doc, "secret"
'=======================================================
Sub Unprotect(Optional ByVal Doc As Document = Nothing, _
    Optional ByVal Password As String = "")
    Const PROC_NAME As String = "Unprotect"
    
    On Error GoTo ErrorHandler
    If Documents.Count = 0 Then Exit Sub
    ' Use active document if none specified
    If Doc Is Nothing Then Set Doc = ActiveDocument
    
    ' Validate document
    If Doc Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No document to unprotect"
        Exit Sub
    End If
    
    LogIt LOG_INFO, PROC_NAME, "Unprotecting document: " & Doc.Name
    
    ' Initialize collection if needed
    If EnforcedStyleColl Is Nothing Then
        Set EnforcedStyleColl = New Collection
    End If
    
    ' Save enforce style setting
    On Error Resume Next
    EnforcedStyleColl.Remove Doc.Name
    EnforcedStyleColl.Add Doc.EnforceStyle, Doc.Name
    On Error GoTo ErrorHandler
    
    ' Nothing to take off: Word raises 4605 on an unprotected document
    If Doc.ProtectionType = wdNoProtection Then
        LogIt LOG_INFO, PROC_NAME, "Not protected: " & Doc.Name
        Exit Sub
    End If

    ' Unprotect the document
    Doc.Unprotect Password
    
    LogIt LOG_INFO, PROC_NAME, "Document unprotected successfully"
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' TABLES AND RANGES
'=======================================================

'=======================================================
' Function: GetTableByTitle
' Purpose: Find a table by its Title (alt text title)
'
' Description:
'   Returns the first table in Doc.Tables whose Title equals Title
'   (case-insensitive). Nested tables are not searched. Returns Nothing
'   when no document is open; a table not found is logged as a warning
'   and an error as an error, both returning Nothing.
'
' Parameters:
'   Title - the table title to look for. Required.
'   Doc   - the document. Optional, default ActiveDocument.
'
' Returns:
'   Table - the table, or Nothing
'
' Usage:
'   Set Tbl = GetTableByTitle("Deliverables")
'   If Not Tbl Is Nothing Then ...
'=======================================================
Function GetTableByTitle(Title As String, Optional Doc As Document) As Table
    Const PROC_NAME As String = "GetTableByTitle"
    Dim Tbl As Table
    
    On Error GoTo ErrorHandler
    If Documents.Count = 0 Then Exit Function
    ' Use active document if none specified
    If Doc Is Nothing Then Set Doc = ActiveDocument
    
    ' Validate document
    If Doc Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No document available"
        Set GetTableByTitle = Nothing
        Exit Function
    End If
    
    ' Search for table by title
    For Each Tbl In Doc.Tables
        If Tbl.Title = Title Then
            Set GetTableByTitle = Tbl
            Exit Function
        End If
    Next
    
    ' Not found
    LogIt LOG_WARNING, PROC_NAME, "Table not found: " & Title
    Set GetTableByTitle = Nothing
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (Title: " & Title & ")"
    Set GetTableByTitle = Nothing
End Function

'=======================================================
' Function: CellText
' Purpose: Extract clean text from a table cell
'
' Description:
'   Takes a Cell, a Range or text, strips the trailing end-of-cell
'   marks (CR, LF, BEL) and trims spaces. Cell and Range are read late
'   bound, by TypeName. An error is logged as a warning and gives "".
'
' Parameters:
'   CellRange - a Cell, a Range or the cell's text. Required.
'
' Returns:
'   String - the cell's text without end-of-cell marks
'
' Usage:
'   s = CellText(Tbl.Cell(1, 1))
'   s = CellText(Tbl.Cell(1, 1).Range.Text)
'=======================================================
Public Function CellText(ByVal CellRange As Variant) As String
    Const PROC_NAME As String = "CellText"
    
    Dim Txt As String
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' Handle different input types
    Select Case TypeName(CellRange)
        Case "Cell"
            Txt = CellRange.Range.Text
        Case "Range"
            Txt = CellRange.Text
        Case "String"
            Txt = CellRange
        Case Else
            Txt = CStr(CellRange)
    End Select
    
    ' Remove trailing control characters
    For i = Len(Txt) To 1 Step -1
        Select Case Asc(Mid$(Txt, i, 1))
            Case 10, 13, 7  ' LF, CR, BEL
                Txt = Left$(Txt, Len(Txt) - 1)
            Case Else
                Exit For
        End Select
    Next
    
    CellText = Trim$(Txt)
    Exit Function
    
ErrorHandler:
    CellText = ""
    LogIt LOG_WARNING, PROC_NAME, "Error extracting cell text: " & Err.Description
End Function

'=======================================================
' Sub: HyperlinkWord
' Purpose: Turn the first occurrence of a word in a range into a link
'
' Description:
'   Finds Wrd in Rng (no wrap) and adds a hyperlink to URL over it,
'   with ScreenTip as its screen tip. When Rng's whole text is Wrd
'   (a content control holding just "Zoom"), Rng itself is linked:
'   Word's Find never matches there. The search comes first; only a
'   control that holds the word is changed:
'     - a control showing its placeholder text is left alone (it holds
'       no value; Word raised error 4103 linking placeholder text)
'     - a locked control is unlocked for the link and locked again
'       after (Word refuses a link in it, error 4605)
'     - a plain-text control is made rich text first
'       (MakeRichTextControl; Word refuses a link there too, error 4605)
'       and the word is found again in it
'   The search runs on a duplicate of Rng, so the caller's Rng is not
'   moved: calling it twice on the same range (say "Zoom", then "Teams")
'   searches the whole range both times. The search is plain text,
'   forward, not case-sensitive and whole word only (so "Teams" is not
'   linked inside "Teamsters" or "Steamship"), with no formatting or
'   wildcards - set each time, not left from earlier searches (Find
'   keeps its settings between calls). Nothing, empty arguments, a word
'   not found, a placeholder skipped and errors are logged.
'
' Parameters:
'   Rng       - the range to search; not moved. Required.
'   Wrd       - the text to link. Required.
'   URL       - the link address. Required.
'   ScreenTip - the link's screen tip. Optional, default "Click to join".
'
' Usage:
'   HyperlinkWord Rng, "Zoom", URL
'   HyperlinkWord Rng, "Teams", URL                 ' same Rng, searched again
'   HyperlinkWord Doc.Content, "here", URL, "Open the agenda"
'=======================================================
Sub HyperlinkWord(Rng As Range, Wrd As String, URL As String, _
    Optional ByVal ScreenTip As String = "Click to join")
    Const PROC_NAME As String = "HyperlinkWord"
    Dim FindRng As Range
    Dim CC As ContentControl
    Dim LockCC As Boolean
    Dim LockText As Boolean
    Dim Unlocked As Boolean

    On Error GoTo ErrorHandler

    ' Validate inputs
    If Rng Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Range is Nothing"
        Exit Sub
    End If

    If Len(Wrd) = 0 Or Len(URL) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Word or URL is empty"
        Exit Sub
    End If

    ' Find the word first: a control is changed only when it holds it
    If Not FindWord(Rng, Wrd, FindRng) Then
        LogIt LOG_WARNING, PROC_NAME, "Word not found: " & Wrd
        Exit Sub
    End If

    Set CC = FindRng.ParentContentControl
    If Not CC Is Nothing Then
        ' Placeholder text is no value: nothing to link
        If CC.ShowingPlaceholderText Then
            LogIt LOG_INFO, PROC_NAME, "Not linked: '" & Wrd & _
                "' is in the placeholder text of '" & CC.Title & "'"
            Exit Sub
        End If

        ' A locked control refuses a link (error 4605): unlock it for
        ' the link, and lock it again below
        LockCC = CC.LockContentControl
        LockText = CC.LockContents
        If LockCC Or LockText Then
            CC.LockContents = False
            CC.LockContentControl = False
            Unlocked = True
        End If

        ' A plain-text control refuses a link (error 4605): make it rich
        ' text, then find the word again in it
        If CC.Type = wdContentControlText Then
            If MakeRichTextControl(CC) Is Nothing Then GoTo Relock
            If Not FindWord(CC.Range, Wrd, FindRng) Then
                LogIt LOG_WARNING, PROC_NAME, "Word not found after converting '" & _
                    CC.Title & "': " & Wrd
                GoTo Relock
            End If
        End If
    End If

    FindRng.Document.Hyperlinks.Add FindRng, URL, , ScreenTip
    LogIt LOG_INFO, PROC_NAME, "Hyperlinked word: " & Wrd

Relock:
    If Unlocked Then
        CC.LockContentControl = LockCC
        CC.LockContents = LockText
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    If Unlocked Then
        On Error Resume Next
        CC.LockContentControl = LockCC
        CC.LockContents = LockText
    End If
End Sub

'=======================================================
' Function: FindWord
' Purpose: HyperlinkWord's search: the first whole-word match in a range
'
' Description:
'   When SearchRng's whole text is Wrd, the match is SearchRng itself:
'   Word's Find never matches a range whose whole text is the word, and
'   can run on past the range (it matched the next control's "Zoom").
'   Otherwise Find runs on a duplicate of SearchRng with every option
'   this search relies on stated (Find keeps its settings between
'   searches). Option Compare Text: the whole-text test is not
'   case-sensitive, as the search is.
'
' Parameters:
'   SearchRng - the range to search; not moved. Required.
'   Wrd       - the word. Required.
'   FindRng   - set to the match (a duplicate range). ByRef.
'
' Returns:
'   Boolean - True when the word was found
'
' Usage:
'   If FindWord(Rng, "Zoom", FindRng) Then ...
'=======================================================
Private Function FindWord(ByVal SearchRng As Range, ByVal Wrd As String, _
    ByRef FindRng As Range) As Boolean
    Set FindRng = SearchRng.Duplicate
    If SearchRng.Text = Wrd Then
        FindWord = True
        Exit Function
    End If
    With FindRng.Find
        .ClearFormatting
        .Text = Wrd
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = True
        .MatchWildcards = False
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        FindWord = .Execute
    End With
End Function

'=======================================================
' Function: MakeRichTextControl
' Purpose: Make a plain-text content control rich text
'
' Description:
'   Word refuses a hyperlink in a plain-text content control (error
'   4605, "...partially covers a plain text content control"). Its XML
'   mapping is removed and it becomes a rich-text control, keeping its
'   text, tag and title. The custom XML node it was mapped to stays as
'   it was, value included, so another control mapped to it, or code
'   reading it, still finds it. The caller unlocks the control first and
'   locks it again after (HyperlinkWord does, around the link). Any
'   other kind of control is left alone. Logs one INFO line for a
'   control converted, an ERROR line for a failure.
'
' Parameters:
'   CC - the control, unlocked. Required.
'
' Returns:
'   ContentControl - the converted control; Nothing when CC is not a
'   plain-text control, or the conversion failed
'
' Usage:
'   If MakeRichTextControl(CC) Is Nothing Then Exit Sub
'=======================================================
Private Function MakeRichTextControl(ByVal CC As ContentControl) As ContentControl
    Const PROC_NAME As String = "MakeRichTextControl"
    Dim Txt As String
    Dim Placeholder As Boolean
    Dim XPath As String
    Dim PartID As String
    Dim Others As Long
    Dim Story As Range
    Dim Other As ContentControl

    On Error GoTo ErrorHandler

    If CC Is Nothing Then Exit Function
    If CC.Type <> wdContentControlText Then Exit Function

    Txt = CC.Range.Text
    Placeholder = CC.ShowingPlaceholderText

    ' Unmap it. The node is kept with its value; the other controls
    ' mapped to it are only counted, for the log line
    If CC.XMLMapping.IsMapped Then
        XPath = CC.XMLMapping.XPath
        PartID = CC.XMLMapping.CustomXMLPart.ID
        For Each Story In CC.Range.Document.StoryRanges
            Do While Not Story Is Nothing
                For Each Other In Story.ContentControls
                    If Other.ID <> CC.ID Then
                        If Other.XMLMapping.IsMapped Then
                            If Other.XMLMapping.XPath = XPath Then
                                If Other.XMLMapping.CustomXMLPart.ID = PartID Then Others = Others + 1
                            End If
                        End If
                    End If
                Next Other
                Set Story = Story.NextStoryRange
            Loop
        Next Story
        CC.XMLMapping.Delete
    End If

    CC.Type = wdContentControlRichText
    If Not Placeholder And CC.Range.Text <> Txt Then CC.Range.Text = Txt

    LogIt LOG_INFO, PROC_NAME, "Converted plain-text control '" & _
        CC.Title & "' (tag '" & CC.Tag & "') to rich text" & _
        IIf(Len(XPath) > 0, ", unmapped from " & XPath & _
        " (node and its value kept; " & Others & _
        " other control(s) mapped to it)", "")
    Set MakeRichTextControl = CC
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    Set MakeRichTextControl = Nothing
End Function

'=======================================================
' Sub: InsertRng
' Purpose: Append a range, or the start of a neighbouring section, to a document
'
' Description:
'   Appends to the end of Doc, after a new paragraph when Doc is not
'   empty:
'     - Mode 2 (main section): SRng with its formatting. When
'       HighlightedRng is given, the copy's highlight is cleared and
'       HighlightedRng's highlight colour put back at the matching place.
'       Then every list number in the copy, bullets included, becomes
'       plain text set to the source paragraph's ListString, as in modes
'       1 and 3 below: pasted into a new document, a section that starts
'       mid-list would otherwise be numbered from 1.
'     - Mode 1 / 3 (previous / next section): SRng's first paragraph,
'       labelled "Previous section (...)" or "Next section (...)", then
'       following paragraphs up to HighlightLines lines (RangeLines of
'       each source paragraph, counted before it is pasted; the one that
'       goes past the budget is still pasted), all greyed with no
'       highlight. In those following paragraphs list numbers become
'       plain text: each pasted copy is converted (ConvertNumbersToText)
'       and its number text set to the source paragraph's ListString, so
'       the copy reads as the source does. The source document is only
'       read - its numbering is not touched. A BRKwrd marker goes after
'       the block for mode 1 and before it for mode 3. When the first
'       paragraph cannot be pasted nothing is greyed; the marker is
'       still added. Errors while pasting are skipped (On Error Resume
'       Next) and do not stop the block.
'   Doc or SRng Nothing does nothing; errors are logged.
'
' Parameters:
'   Doc            - the document to append to. Required.
'   SRng           - the source range. Required.
'   Mode           - 1 previous section, 2 main section, 3 next
'                    section. Required.
'   HighlightedRng - in mode 2, a part of SRng whose highlight to keep;
'                    Nothing for none. Required.
'
' Usage:
'   InsertRng TempDoc, PrevRng, 1, Nothing
'   InsertRng TempDoc, SecRng, 2, HiRng
'   InsertRng TempDoc, NextRng, 3, Nothing
'=======================================================
Sub InsertRng(ByVal Doc As Document, _
    ByVal SRng As Range, _
    ByVal Mode As Long, _
    ByVal HighlightedRng As Range)
    Const PROC_NAME As String = "InsertRng"
    
    Dim Rng As Range
    Dim SrcPara As Range
    Dim PastedRng As Range
    Dim Para As Paragraph
    Dim i As Long
    Dim x As Long
    Dim l As Long
    Dim ParaStart As Long
    Dim PastedEnd As Long
    Dim ParaCount As Long
    Dim Pasted As Boolean
    Dim SrcListString As String
    Dim SrcListStrings() As String

    On Error GoTo ErrorHandler

    LogIt LOG_INFO, PROC_NAME, "Mode: " & Mode
    ' Validate inputs
    If Doc Is Nothing Then Exit Sub
    If SRng Is Nothing Then Exit Sub
    
    ' Get target range
    Set Rng = Doc.Range
    Rng.Collapse wdCollapseEnd
    
    If Rng.start > 0 Then
        Rng.Text = vbNewLine
        Rng.Collapse wdCollapseEnd
    End If
    
    Select Case Mode
        Case 1, 3  ' Previous or Next section
            On Error Resume Next
            Rng.FormattedText = SRng.Paragraphs(1).Range
            
            If Err.Number = 0 Then
                Rng.Move wdParagraph, 10
                Set Rng = Rng.Previous(wdParagraph, 1)
                Rng.Collapse wdCollapseStart
                x = Rng.start
                Pasted = True

                ' Add section label
                If Mode = 1 Then
                    Rng.Text = "Previous section ("
                Else
                    Rng.Text = "Next section ("
                End If
                
                Rng.MoveUntil vbNewLine
                Rng.Text = ")" & vbNewLine
                
                ' Add highlighted lines
                l = HighlightLines
                For i = 2 To HighlightLines + 1
                    If SRng.Paragraphs.Count < i Then Exit For
                    Rng.Collapse wdCollapseEnd
                    Set SrcPara = SRng.Paragraphs(i).Range
                    l = l - RangeLines(SrcPara)
                    ' The source is only read: its list number as shown
                    SrcListString = SrcPara.ListFormat.ListString
                    Rng.FormattedText = SrcPara

                    FreezeListNumber Doc, Rng, SrcListString
                    If l < 0 Then Exit For
                Next i
            End If
            On Error GoTo ErrorHandler
            
            ' Format as gray - only when the first paragraph was pasted:
            ' otherwise x is still 0 and the range would run from the
            ' start of the document
            If Pasted Then
                Rng.SetRange x, Rng.End
                Rng.Font.ColorIndex = wdGray25
                Rng.HighlightColorIndex = wdNoHighlight
            End If

            ' Add break markers
            If Mode = 1 Then
                Rng.Collapse wdCollapseEnd
                Rng.Text = Chr(11) & BRKwrd
            ElseIf Mode = 3 Then
                i = Rng.start
                Rng.SetRange i, i
                Rng.Text = BRKwrd & Chr(11)
            End If
            
        Case 2  ' Main section
            ' The source is only read: its list numbers as shown
            ParaCount = SRng.Paragraphs.Count
            If ParaCount > 0 Then
                ReDim SrcListStrings(1 To ParaCount)
                x = 0
                For Each Para In SRng.Paragraphs
                    x = x + 1
                    SrcListStrings(x) = Para.Range.ListFormat.ListString
                Next Para
            End If

            i = Rng.start - SRng.start
            ParaStart = Rng.start
            Rng.FormattedText = SRng
            PastedEnd = Rng.End

            ' Apply highlighting if specified
            If Not HighlightedRng Is Nothing Then
                x = HighlightedRng.HighlightColorIndex
                Rng.HighlightColorIndex = wdNoHighlight
                Rng.SetRange HighlightedRng.start + i, HighlightedRng.End + i
                Rng.HighlightColorIndex = x
            End If

            ' List numbers into text, after the highlighting: the number
            ' text moves every later character, and so the offsets above
            If ParaCount > 0 Then
                Set PastedRng = Doc.Range(ParaStart, PastedEnd)
                x = 0
                For Each Para In PastedRng.Paragraphs
                    x = x + 1
                    If x > ParaCount Then Exit For
                    FreezeListNumber Doc, Para.Range, SrcListStrings(x)
                Next Para
            End If
    End Select
    
    LogIt LOG_INFO, PROC_NAME, "Completed"
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' PRIVATE HELPERS
'=======================================================

'=======================================================
' Sub: FreezeListNumber
' Purpose: Turn a pasted paragraph's list number into text, as the source shows it
'
' Description:
'   When Para is in a list (numbers or bullets), converts its number to
'   plain text (ConvertNumbersToText). Pasted on its own, the copy may
'   number differently from the source (a list that restarts at 1 in
'   the new document), so when the copy's number text differs from
'   SrcListString it is replaced by SrcListString - only when the text
'   found at the paragraph's start is the copy's number. The copy's
'   number is read just before converting, so converting an earlier
'   paragraph of the same list first does no harm. Not in a list does
'   nothing; errors are logged.
'
' Parameters:
'   Doc           - the document Para is in. Required.
'   Para          - the pasted paragraph (its first paragraph is used).
'                   Required.
'   SrcListString - the source paragraph's ListString. Required.
'
' Usage:
'   FreezeListNumber Doc, Rng, SrcPara.ListFormat.ListString
'=======================================================
Private Sub FreezeListNumber(ByVal Doc As Document, _
    ByVal Para As Range, _
    ByVal SrcListString As String)
    Const PROC_NAME As String = "FreezeListNumber"

    Dim NumRng As Range
    Dim ParaStart As Long
    Dim CopyListString As String

    On Error GoTo ErrorHandler

    If Para.ListFormat.ListType = wdListNoNumbering Then Exit Sub

    ParaStart = Para.Paragraphs(1).Range.start
    CopyListString = Para.Paragraphs(1).Range.ListFormat.ListString
    Para.ListFormat.ConvertNumbersToText
    If Len(CopyListString) > 0 And CopyListString <> SrcListString Then
        Set NumRng = Doc.Range(ParaStart, ParaStart + Len(CopyListString))
        If NumRng.Text = CopyListString Then NumRng.Text = SrcListString
    End If
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: RangeLines
' Purpose: Count the lines a range spans
'
' Description:
'   Returns Rng.ComputeStatistics(wdStatisticLines), the number of laid-
'   out lines in the range, and at least 1 (an empty paragraph still
'   takes a line). ComputeStatistics is used rather than comparing the
'   wdFirstCharacterLineNumber of the range's start and end: that
'   number counts from the top of the page, so it goes wrong for a
'   range that crosses a page break, and it needs the document's window
'   in print layout - this is called on ranges in other documents.
'   Nothing gives 0; an error gives 1.
'
' Parameters:
'   Rng - the range to measure. Required.
'
' Returns:
'   Long - the number of lines, at least 1; 0 for Nothing
'
' Usage:
'   n = RangeLines(Para.Range)
'=======================================================
Private Function RangeLines(ByVal Rng As Range) As Long
    Dim n As Long

    On Error GoTo ErrorHandler

    If Rng Is Nothing Then
        RangeLines = 0
        Exit Function
    End If

    n = Rng.ComputeStatistics(wdStatisticLines)
    If n < 1 Then n = 1
    RangeLines = n
    Exit Function

ErrorHandler:
    RangeLines = 1
End Function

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

'=======================================================
' END OF MODULE
'=======================================================
