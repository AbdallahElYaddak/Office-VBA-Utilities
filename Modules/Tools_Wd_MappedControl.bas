Attribute VB_Name = "Tools_Wd_MappedControl"
Option Explicit

'=======================================================
' Module: Tools_Wd_MappedControl
' Library: VBA-Utilities
' Purpose: Content Control and Custom XML Part mapping utilities
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 3.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   Provides functions for creating, finding, and managing
'   Word Content Controls mapped to Custom XML Parts.
'   Enables data binding between document controls and XML data.
'   Searches the main body, shapes with text frames, and every
'   section header and footer.
'   The document worked on is the Doc passed; without one, the active
'   document of App; without App, of Application when the host is
'   Word. From another host (Excel with the Word reference) pass Doc or
'   App: with neither, nothing is read or changed (ResolveDoc).
'
' Key Functions:
'   Public:
'     - AddContentControlAndMap: Create/map content controls to XML
'     - FindCC: Locate single content control by name
'     - FindCCs: Locate All content controls by name
'     - GetContentControl: Read content control value
'     - SetContentControl: Write content control value
'     - GetControlsViaXML: Read value directly from XML
'     - SetControlsViaXML: Write value directly to XML
'
'   Private Helpers:
'     - CleanCCName: Sanitize control name for XML
'     - GetCustomXMLPartByName: Find XML part by root element
'     - GetOrCreateCustomXMLPart: Get or create XML part
'     - EnsureXMLNodeExists: Ensure child node exists in XML
'     - FindCCXml: Find XML node for content control
'     - FindCCsInRange: Find controls within a range
'     - ShapeHasTextFrame: Check if shape has text
'     - AddCCsFromHeadersFooters: Collect controls from headers/footers
'     - MapContentControlToXML: Map one control to its XML node
'     - SetCC: Set value on single content control
'     - ExtractControlValue: Read value from single content control
'     - PlaceholderOf: Placeholder text of a control, "" when it has none
'     - ResolveDoc: The document to work on (Doc, App or Word's Application)
'     - LogIt, LogErr: Log through Tools_Log (or the Immediate window)
'     - ControlLabel: A control's title or tag for a log line
'
' Usage:
'   (remove the ' when you copy the line to the immediate window)
'   'AddContentControlAndMap "Name", "CustomMap", wdContentControlText  ' create + map
'   'SetContentControl "Name", "Alice"                  ' write every "Name" control
'   'Debug.Print GetContentControl("Name")              ' read first "Name" value
'   'SetControlsViaXML "Name", "Alice"                  ' write via the CustomMap XML part
'
' Module Variables:
'   DEFAULT_CUSTOM_MAP_NAME - Const "CustomMap": default XML part of every procedure
'   MODULE_NAME             - Const "Tools_Wd_MappedControl": the module in log lines
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Office Object Library (Office.CustomXMLPart, CustomXMLNode)
'   - Reference: Microsoft Word Object Library (Document, ContentControl, Range, Section, Shape, HeaderFooter)
'   - Host: Word (from another host: pass Doc or App)
'
' Conditional compilation:
'   NO_TOOLS_LOG = 1  The project has no Tools_Log: LogIt writes to the
'                     Immediate window instead of calling WriteLog.
'                     Left undefined (the default), the project needs
'                     Tools_Log, or it does not compile ("Sub or
'                     Function not defined" on WriteLog). Set it in
'                     Tools > <project> Properties > General >
'                     Conditional Compilation Arguments.
'
' Change Log:
'   v3.0 - 27-01-01
'       * FindCC (XML mode), SetControlsViaXML and GetControlsViaXML look in the XML
'         part "CustomMap" by default, the one AddContentControlAndMap writes; it was
'         one project's own name. A caller that relied on it passes XMLPatrName.
'   v2.10 - 26-12-31
'       * GetContentControl reads a control whose placeholder Word cannot
'         supply (error 5852): it logged an error and returned Empty
'   v2.9 - 26-12-23
'       * MapContentControlToXML gives a drop-down, combo box or date
'         picker a bounding box whatever its name; it hid every control
'         without "Date" in its name, and a hidden picker's list never opens.
'   v2.8 - 26-12-11
'       * SetContentControl logs a warning naming the control and the
'         document when no control matches; it wrote nothing silently.
'   v2.7 - 26-12-03
'       * Errors are logged (LogIt, Tools_Log's WriteLog or, with
'         NO_TOOLS_LOG = 1, the Immediate window) with the control's
'         title; every handler was empty. A control that cannot be
'         written (locked, wrong type) now shows in the log.
'       * MapContentControlToXML logs a failed restore of the control's
'         text; EnsureXMLNodeExists logs a failed delete or AddNode.
'       * FindCC returns Nothing for no match without raising error 5.
'       * MODULE_NAME, LOG_* constants, LogIt, LogErr and ControlLabel
'         added (private).
'   v2.6 - 26-10-25
'       * Works from Excel: Range and Shape are declared Word.Range /
'         Word.Shape. In an Excel project the bare names are Excel's, and
'         FindCCs, GetContentControl and SetContentControl found nothing.
'   v2.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.4 - 26-10-23
'       * Optional App (a Word.Application) on every public procedure; a
'         Doc passed is used as given. Documents / ActiveDocument are no
'         longer called unqualified, so from another host the document
'         comes from the caller's Word.
'       * ResolveDoc added (private).
'   v2.3 - 26-09-27
'       * Renamed from Tools_Word_MappedControl (host-prefix naming rule).
'         No code changed.
'   v2.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_Wd_MappedControl.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' MODULE CONSTANTS
'=======================================================

' Default XML part name, for the writing and the reading procedures alike
Private Const DEFAULT_CUSTOM_MAP_NAME As String = "CustomMap"

' Module name for log lines
Private Const MODULE_NAME As String = "Tools_Wd_MappedControl"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' PUBLIC PROCEDURES - Content Control Mapping
'=======================================================

'=======================================================
' Sub: AddContentControlAndMap
' Purpose: Creates or updates a content control and maps it to
'          a Custom XML Part for data binding
'
' Description:
'   - If XML part doesn't exist, creates it with the control node
'   - If XML part exists, ensures the control node exists
'   - If content control doesn't exist, creates it (at the ActiveDocument)
'   - Maps All matching controls to the XML node
'   - Preserves existing formatting when possible
'   - Drop-downs, combo boxes, date pickers and controls whose name
'     contains "Date" get bounding box appearance; other controls get
'     hidden appearance (a hidden picker's list never opens)
'   - Works on the active document (of App, or of Word's Application);
'     exits if no document is open. Errors are logged.
'
' Parameters:
'   ContentName - Name/title for the content control. Default: "".
'   XMLPatrName - Root element name for the XML part. Default: "CustomMap".
'   ContentType - Type of content control to create. Default: 0 (wdContentControlRichText).
'   App         - Word.Application whose active document is used.
'                 Default: Application when the host is Word.
'
' Usage:
'   AddContentControlAndMap "Client Name", "CustomMap", wdContentControlText
'=======================================================
Sub AddContentControlAndMap(Optional ByVal ContentName As String, _
    Optional ByVal XMLPatrName As String = DEFAULT_CUSTOM_MAP_NAME, _
    Optional ByVal ContentType As WdContentControlType, _
    Optional ByVal App As Object)
    Dim OCustomPart As Office.CustomXMLPart
    Dim OCC As Word.ContentControl
    Dim OCCs As Collection
    Dim OVal As String
    Dim OFormat As Word.Range
    Dim CleanName As String
    Dim Doc As Document

    On Error GoTo ErrorHandler

    ' Get clean name for XML operations
    CleanName = CleanCCName(ContentName)
    Set Doc = ResolveDoc(Nothing, App)
    If Doc Is Nothing Then Exit Sub
    ' Get or create the Custom XML Part
    Set OCustomPart = GetOrCreateCustomXMLPart(Doc, XMLPatrName, ContentName)

    ' Find existing content controls with this name
    Set OCCs = FindCCs(ContentName, Doc)

    ' Create content control if none exist
    If OCCs.Count = 0 Then
        Set OCC = Doc.ContentControls.Add(ContentType)
        OCC.Title = ContentName
        OCCs.Add OCC
    End If
    
    ' Map each content control to the XML node
    For Each OCC In OCCs
        MapContentControlToXML OCC, OCustomPart, XMLPatrName, CleanName, ContentName
    Next OCC
    
    Exit Sub
    
ErrorHandler:
    LogErr "AddContentControlAndMap", "Control: " & ContentName & ", part: " & XMLPatrName
End Sub

'=======================================================
' PUBLIC FUNCTIONS - Content Control Retrieval
'=======================================================

'=======================================================
' Function: FindCC
' Purpose: Finds a single content control by name using
'          specified search mode
'
' Description:
'   - "Ccs" mode returns first matching ContentControl
'   - "XML" mode looks up the CustomXMLNode (for direct XML access)
'
' Parameters:
'   ControlName - Title or tag of the content control. Required.
'   Doc         - Document to search. Default: ActiveDocument.
'   XMLPatrName - XML part name for XML mode. Default: "CustomMap".
'   Mode        - Search mode: "Ccs" or "XML". Default: "Ccs".
'   App         - Word.Application whose active document is used when
'                 Doc is not given. Default: Application when the host is Word.
'
' Returns:
'   ContentControl - the first match in Ccs mode; Nothing if not found
'   or on error
'
' Usage:
'   Set cc = FindCC("Client Name")
'=======================================================
Function FindCC(ByVal ControlName As String, _
    Optional Doc As Document, _
    Optional ByVal XMLPatrName As String = DEFAULT_CUSTOM_MAP_NAME, _
    Optional Mode As String = "CCs", _
    Optional ByVal App As Object) As ContentControl
    Dim OCCs As Collection

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Function

    Select Case Mode
        Case "CCs"
            Set OCCs = FindCCs(ControlName, Doc)
            If OCCs.Count > 0 Then Set FindCC = OCCs(1)
        Case "XML"
            Set FindCC = FindCCXml(ControlName, Doc, XMLPatrName)
        Case Else
            Set FindCC = Nothing
    End Select
    
    Exit Function
    
ErrorHandler:
    LogErr "FindCC", "Control: " & ControlName & ", mode: " & Mode
    Set FindCC = Nothing
End Function

'=======================================================
' Function: FindCCs
' Purpose: Finds All content controls matching the specified name
'          throughout the entire document
'
' Description:
'   Search locations: main document body, shapes with text frames,
'   All section headers, All section footers.
'
' Parameters:
'   ControlName - Title or tag to match (empty = All controls). Default: "".
'   Doc         - Document to search. Default: ActiveDocument.
'   App         - Word.Application whose active document is used when
'                 Doc is not given. Default: Application when the host is Word.
'
' Returns:
'   Collection - ContentControl objects (empty on error; Nothing if no
'   document is open)
'
' Usage:
'   For Each cc In FindCCs("Client Name"): Debug.Print cc.Range.Text: Next
'=======================================================
Function FindCCs(Optional ByVal ControlName As String, _
    Optional Doc As Document, _
    Optional ByVal App As Object) As Collection
    Dim Sec As Section
    Dim cc As ContentControl
    Dim Shp As Word.Shape

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Function
    Set FindCCs = New Collection
    
    ' Search main document body
    For Each cc In FindCCsInRange(ControlName, Doc.Range)
        FindCCs.Add cc
    Next cc
    
    ' Search shapes with text frames
    For Each Shp In Doc.Shapes
        If ShapeHasTextFrame(Shp) Then
            For Each cc In FindCCsInRange(ControlName, Shp.TextFrame.TextRange)
                FindCCs.Add cc
            Next cc
        End If
    Next Shp
    
    ' Search headers and footers in All sections
    For Each Sec In Doc.Sections
        AddCCsFromHeadersFooters FindCCs, Sec, ControlName
    Next Sec
    
    Exit Function
    
ErrorHandler:
    LogErr "FindCCs", "Control: " & ControlName
    ' Return what was collected (empty collection at worst)
    If FindCCs Is Nothing Then Set FindCCs = New Collection
End Function

'=======================================================
' PUBLIC FUNCTIONS - XML-Based Access
'=======================================================

'=======================================================
' Sub: SetControlsViaXML
' Purpose: Sets content control value directly through XML mapping
'
' Description:
'   - Changes propagate to All mapped content controls
'   - Faster than iterating through controls directly
'
' Parameters:
'   ControlName - Name of the content control/XML node. Required.
'   NewValue    - Value to set. Required.
'   Doc         - Document to modify. Default: ActiveDocument.
'   XMLPatrName - XML part name. Default: "CustomMap".
'   App         - Word.Application whose active document is used when
'                 Doc is not given. Default: Application when the host is Word.
'
' Usage:
'   SetControlsViaXML "Client Name", "Alice Smith"
'=======================================================
Sub SetControlsViaXML(ByVal ControlName As String, _
    ByVal NewValue As String, _
    Optional Doc As Document, _
    Optional ByVal XMLPatrName As String = DEFAULT_CUSTOM_MAP_NAME, _
    Optional ByVal App As Object)
    Dim ONode As CustomXMLNode

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Sub

    Set ONode = FindCCXml(ControlName, Doc, XMLPatrName)
    If Not ONode Is Nothing Then
        ONode.Text = NewValue
    End If
    
    Exit Sub
    
ErrorHandler:
    LogErr "SetControlsViaXML", "Control: " & ControlName & ", part: " & XMLPatrName
End Sub

'=======================================================
' Function: GetControlsViaXML
' Purpose: Gets content control value directly from XML mapping
'
' Parameters:
'   ControlName - Name of the content control/XML node. Required.
'   Doc         - Document to read. Default: ActiveDocument.
'   XMLPatrName - XML part name. Default: "CustomMap".
'   App         - Word.Application whose active document is used when
'                 Doc is not given. Default: Application when the host is Word.
'
' Returns:
'   String - value from XML node, empty string if not found
'
' Usage:
'   s = GetControlsViaXML("Client Name")
'=======================================================
Function GetControlsViaXML(ByVal ControlName As String, _
    Optional Doc As Document, _
    Optional ByVal XMLPatrName As String = DEFAULT_CUSTOM_MAP_NAME, _
    Optional ByVal App As Object) As String
    Dim ONode As CustomXMLNode

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Function

    Set ONode = FindCCXml(ControlName, Doc, XMLPatrName)
    If Not ONode Is Nothing Then
        GetControlsViaXML = ONode.Text
    Else
        GetControlsViaXML = vbNullString
    End If
    
    Exit Function
    
ErrorHandler:
    LogErr "GetControlsViaXML", "Control: " & ControlName & ", part: " & XMLPatrName
    GetControlsViaXML = vbNullString
End Function

'=======================================================
' PUBLIC FUNCTIONS - Direct Content Control Access
'=======================================================

'=======================================================
' Function: GetContentControl
' Purpose: Gets the value from a content control by title
'
' Description:
'   - For checkboxes, returns Checked state (Boolean)
'   - For other types, returns text content
'   - Returns Empty if only placeholder text is present
'   - Returns the first non-empty value among matching controls
'
' Parameters:
'   Title - Title (or tag) of the content control. Required.
'   Doc   - Document to search. Default: ActiveDocument.
'   App   - Word.Application whose active document is used when Doc is
'           not given. Default: Application when the host is Word.
'
' Returns:
'   Variant - Boolean for checkboxes, String for other types;
'   Empty if control not found or has placeholder text
'
' Usage:
'   v = GetContentControl("Client Name")
'   v = GetContentControl("Client Name", WordDoc)   ' from Excel
'=======================================================
Function GetContentControl(Title As String, _
    Optional ByRef Doc As Document, _
    Optional ByVal App As Object) As Variant
    Dim cc As ContentControl
    Dim OCCs As Collection

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Function

    Set OCCs = FindCCs(Title, Doc)
    
    For Each cc In OCCs
        GetContentControl = ExtractControlValue(cc)
        ' Return first found value
        If Not IsEmpty(GetContentControl) Then Exit Function
    Next cc
    
    Exit Function
    
ErrorHandler:
    LogErr "GetContentControl", "Control: " & Title
    GetContentControl = Empty
End Function

'=======================================================
' Sub: SetContentControl
' Purpose: Sets the value of All content controls matching title
'
' Description:
'   - Sets value on All controls matching the title
'   - No control matching: logs a warning (LogIt) and writes nothing
'   - For checkboxes, expects Boolean value
'   - For other types, converts value to string
'
' Parameters:
'   Title - Title (or tag) of the content control(s). Required.
'   Value - Value to set (Boolean for checkboxes, String for others). Required.
'   Doc   - Document to modify. Default: ActiveDocument.
'   App   - Word.Application whose active document is used when Doc is
'           not given. Default: Application when the host is Word.
'
' Usage:
'   SetContentControl "Client Name", "Alice Smith"
'=======================================================
Sub SetContentControl(Title As String, _
    ByVal Value As Variant, _
    Optional ByRef Doc As Document, _
    Optional ByVal App As Object)
    Dim cc As ContentControl
    Dim OCCs As Collection

    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, App)
    If Doc Is Nothing Then Exit Sub

    Set OCCs = FindCCs(Title, Doc)
    If OCCs.Count = 0 Then
        LogIt LOG_WARNING, "SetContentControl", "No content control titled or tagged """ & _
            Title & """ in " & Doc.Name & "; nothing written"
        Exit Sub
    End If
    
    For Each cc In OCCs
        SetCC cc, Value
    Next cc
    
    Exit Sub
    
ErrorHandler:
    LogErr "SetContentControl", "Control: " & Title
End Sub

'=======================================================
' PRIVATE FUNCTIONS - XML Part Helpers
'=======================================================

'=======================================================
' Function: GetCustomXMLPartByName
' Purpose: Finds a CustomXMLPart by its root element name
'
' Description:
'   Compares PartName with the characters straight after the first "<"
'   of each part's XML.
'
' Parameters:
'   Doc      - Document to search. Required.
'   PartName - Root element name to find. Required.
'
' Returns:
'   CustomXMLPart - the part if found, Nothing otherwise
'
' Usage:
'   Set OPart = GetCustomXMLPartByName(ActiveDocument, "CustomMap")
'=======================================================
Private Function GetCustomXMLPartByName(ByRef Doc As Document, _
    ByVal PartName As String) As CustomXMLPart
    Dim OCustomPart As Office.CustomXMLPart
    
    On Error GoTo ErrorHandler
    
    For Each OCustomPart In Doc.CustomXMLParts
        If Mid(OCustomPart.XML, 2, Len(PartName)) = PartName Then
            Set GetCustomXMLPartByName = OCustomPart
            Exit Function
        End If
    Next OCustomPart
    
    Set GetCustomXMLPartByName = Nothing
    Exit Function
    
ErrorHandler:
    LogErr "GetCustomXMLPartByName", "Part: " & PartName
    Set GetCustomXMLPartByName = Nothing
End Function

'=======================================================
' Function: GetOrCreateCustomXMLPart
' Purpose: Gets existing or creates new CustomXMLPart for mapping
'
' Parameters:
'   Doc      - Document to work with. Required.
'   PartName - Root element name for the XML part. Required.
'   NodeName - Child node name to ensure exists (cleaned with CleanCCName). Required.
'
' Returns:
'   CustomXMLPart - part ready for content control mapping; Nothing on error
'
' Usage:
'   Set OPart = GetOrCreateCustomXMLPart(ActiveDocument, "CustomMap", "Client Name")
'=======================================================
Private Function GetOrCreateCustomXMLPart(ByRef Doc As Document, _
    ByVal PartName As String, _
    ByVal NodeName As String) As CustomXMLPart
    Dim OCustomPart As Office.CustomXMLPart
    Dim CleanNodeName As String
    
    On Error GoTo ErrorHandler
    
    CleanNodeName = CleanCCName(NodeName)
    Set OCustomPart = GetCustomXMLPartByName(Doc, PartName)
    
    If OCustomPart Is Nothing Then
        ' Create new XML part with root and child node
        Set OCustomPart = Doc.CustomXMLParts.Add( _
            "<" & PartName & "><" & CleanNodeName & ">" & _
            "</" & CleanNodeName & "></" & PartName & ">")
    Else
        ' Ensure node exists in existing part
        EnsureXMLNodeExists OCustomPart, PartName, CleanNodeName
    End If
    
    Set GetOrCreateCustomXMLPart = OCustomPart
    Exit Function
    
ErrorHandler:
    LogErr "GetOrCreateCustomXMLPart", "Part: " & PartName & ", node: " & NodeName
    Set GetOrCreateCustomXMLPart = Nothing
End Function

'=======================================================
' Sub: EnsureXMLNodeExists
' Purpose: Ensures a child node exists in the CustomXMLPart,
'          removing any existing node first
'
' Parameters:
'   OPart    - CustomXMLPart to modify. Required.
'   PartName - Root element name. Required.
'   NodeName - Child node name to ensure exists. Required.
'
' Usage:
'   EnsureXMLNodeExists OPart, "CustomMap", "ClientName"
'=======================================================
Private Sub EnsureXMLNodeExists(ByRef OPart As CustomXMLPart, _
    ByVal PartName As String, _
    ByVal NodeName As String)
    Dim ONode As CustomXMLNode
    
    On Error Resume Next
    
    ' Try to delete existing node
    Set ONode = OPart.SelectSingleNode("//" & NodeName)
    If Not ONode Is Nothing Then
        ONode.Delete
    End If
    If Err.Number <> 0 Then
        LogErr "EnsureXMLNodeExists", "Deleting node " & NodeName & " of part " & PartName
        Err.Clear
    End If
    
    ' Add fresh node
    OPart.AddNode OPart.SelectSingleNode("/" & PartName), NodeName
    If Err.Number <> 0 Then
        LogErr "EnsureXMLNodeExists", "Adding node " & NodeName & " to part " & PartName
        Err.Clear
    End If
    On Error GoTo 0
End Sub

'=======================================================
' Function: FindCCXml
' Purpose: Finds the CustomXMLNode for a content control
'
' Parameters:
'   ControlName - Name of the control/node (cleaned with CleanCCName). Required.
'   Doc         - Document to search. Default: ActiveDocument.
'   XMLPatrName - XML part name. Default: "CustomMap".
'
' Returns:
'   CustomXMLNode - the node if found, Nothing otherwise
'
' Usage:
'   Set ONode = FindCCXml("Client Name", ActiveDocument, "CustomMap")
'=======================================================
Private Function FindCCXml(ByVal ControlName As String, _
    Optional Doc As Document, _
    Optional ByVal XMLPatrName As String = DEFAULT_CUSTOM_MAP_NAME) As CustomXMLNode
    Dim OCustomPart As Office.CustomXMLPart
    Dim CleanName As String
    
    On Error GoTo ErrorHandler
    Set Doc = ResolveDoc(Doc, Nothing)
    If Doc Is Nothing Then Exit Function

    CleanName = CleanCCName(ControlName)
    Set OCustomPart = GetCustomXMLPartByName(Doc, XMLPatrName)
    
    If Not OCustomPart Is Nothing Then
        Set FindCCXml = OCustomPart.SelectSingleNode("//" & CleanName)
    Else
        Set FindCCXml = Nothing
    End If
    
    Exit Function
    
ErrorHandler:
    LogErr "FindCCXml", "Control: " & ControlName & ", part: " & XMLPatrName
    Set FindCCXml = Nothing
End Function

'=======================================================
' PRIVATE FUNCTIONS - Content Control Helpers
'=======================================================

'=======================================================
' Function: FindCCsInRange
' Purpose: Finds content controls within a specific range
'
' Parameters:
'   ControlName - Title or tag to match (empty = All controls). Default: "".
'   Rng         - Range to search within. Default: Nothing (empty result).
'
' Returns:
'   Collection - matching ContentControl objects
'
' Usage:
'   Set OColl = FindCCsInRange("Client Name", ActiveDocument.Range)
'=======================================================
Private Function FindCCsInRange(Optional ByVal ControlName As String, _
    Optional Rng As Word.Range) As Collection
    Dim cc As ContentControl
    
    Set FindCCsInRange = New Collection
    
    On Error GoTo ErrorHandler
    
    If Rng Is Nothing Then Exit Function
    
    For Each cc In Rng.ContentControls
        If Len(ControlName) = 0 Then
            ' No filter - add All controls
            FindCCsInRange.Add cc
        Else
            ' Filter by tag or title
            Select Case ControlName
                Case cc.Tag, cc.Title
                    FindCCsInRange.Add cc
            End Select
        End If
    Next cc
    
    Exit Function
    
ErrorHandler:
    LogErr "FindCCsInRange", "Control: " & ControlName
    ' Return whatever was collected
End Function

'=======================================================
' Function: ShapeHasTextFrame
' Purpose: Safely checks if a shape has a text frame with text
'
' Parameters:
'   Shp - Shape to check. Required.
'
' Returns:
'   Boolean - True if shape has text frame with text, False otherwise
'
' Usage:
'   If ShapeHasTextFrame(Shp) Then Set Rng = Shp.TextFrame.TextRange
'=======================================================
Private Function ShapeHasTextFrame(ByRef Shp As Word.Shape) As Boolean
    On Error Resume Next
    ShapeHasTextFrame = Shp.TextFrame.HasText
    If Err.Number <> 0 Then ShapeHasTextFrame = False
    On Error GoTo 0
End Function

'=======================================================
' Sub: AddCCsFromHeadersFooters
' Purpose: Adds content controls from section headers and footers
'          to the specified collection
'
' Parameters:
'   OColl       - Collection to add controls to. Required.
'   Sec         - Section to search. Required.
'   ControlName - Control name filter (empty = All). Required.
'
' Usage:
'   AddCCsFromHeadersFooters OColl, ActiveDocument.Sections(1), "Client Name"
'=======================================================
Private Sub AddCCsFromHeadersFooters(ByRef OColl As Collection, _
    ByRef Sec As Section, _
    ByVal ControlName As String)
    Dim HF As HeaderFooter
    Dim cc As ContentControl
    
    On Error Resume Next
    
    ' Search All headers
    For Each HF In Sec.Headers
        For Each cc In FindCCsInRange(ControlName, HF.Range)
            OColl.Add cc
        Next cc
    Next HF
    
    ' Search All footers
    For Each HF In Sec.Footers
        For Each cc In FindCCsInRange(ControlName, HF.Range)
            OColl.Add cc
        Next cc
    Next HF
    
    ' The last error, if any (the loops go on past each one)
    If Err.Number <> 0 Then
        LogErr "AddCCsFromHeadersFooters", "Control: " & ControlName & ", section " & Sec.Index
        Err.Clear
    End If
    On Error GoTo 0
End Sub

'=======================================================
' Sub: MapContentControlToXML
' Purpose: Maps a content control to an XML node, preserving formatting
'
' Description:
'   Sets the appearance (bounding box for a drop-down, combo box or date
'   picker, whose list or calendar never opens when hidden, and when
'   ContentName contains "Date"; hidden otherwise), sets the XPath
'   mapping /XMLPartName/CleanName[1], then restores the control's
'   previous formatted text and value.
'
' Parameters:
'   OCC         - Content control to map. Required.
'   OCustomPart - Custom XML part containing the node. Required.
'   XMLPartName - Root element name. Required.
'   CleanName   - Sanitized node name. Required.
'   ContentName - Original content name (for appearance logic). Required.
'
' Usage:
'   MapContentControlToXML OCC, OPart, "CustomMap", "ClientName", "Client Name"
'=======================================================
Private Sub MapContentControlToXML(ByRef OCC As ContentControl, _
    ByRef OCustomPart As CustomXMLPart, _
    ByVal XMLPartName As String, _
    ByVal CleanName As String, _
    ByVal ContentName As String)
    Dim OFormat As Word.Range
    Dim OVal As String
    
    On Error GoTo ErrorHandler
    
    ' Preserve existing formatting and value
    Set OFormat = OCC.Range.FormattedText
    OVal = OCC.Range.Text
    
    ' A picker keeps its box: hidden, Word never opens its list or calendar
    If OCC.Type = wdContentControlDropdownList Or OCC.Type = wdContentControlComboBox _
        Or OCC.Type = wdContentControlDate Or InStr(ContentName, "Date") > 0 Then
        OCC.Appearance = wdContentControlBoundingBox
    Else
        OCC.Appearance = wdContentControlHidden
    End If
    
    ' Map to XML
    OCC.XMLMapping.SetMapping "/" & XMLPartName & "/" & CleanName & "[1]"
    
    ' Restore formatting if possible
    If Not OFormat Is Nothing Then
        On Error Resume Next
        OCC.Range.FormattedText = OFormat
        OCC.Range.Text = OVal
        If Err.Number <> 0 Then
            LogErr "MapContentControlToXML", "Restoring the text of " & ContentName & _
                " (was """ & OVal & """)"
            Err.Clear
        End If
        On Error GoTo 0
    End If
    
    Exit Sub
    
ErrorHandler:
    ' Logged; the caller goes on with the next control
    LogErr "MapContentControlToXML", "Control: " & ContentName & ", part: " & XMLPartName
End Sub

'=======================================================
' Sub: SetCC
' Purpose: Sets the value on a single content control
'
' Description:
'   - For checkboxes, sets Checked property
'   - For other types, sets Range.Text
'
' Parameters:
'   cc    - Content control to modify. Required.
'   Value - Value to set. Required.
'
' Usage:
'   SetCC OCC, "Alice Smith"
'=======================================================
Private Sub SetCC(cc As ContentControl, Value As Variant)
    Dim ErrNumber As Long
    Dim ErrDesc As String

    On Error GoTo ErrorHandler
    
    If cc Is Nothing Then Exit Sub
    
    If cc.Type = wdContentControlCheckBox Then
        cc.Checked = CBool(Value)
    Else
        cc.Range.Text = CStr(Value)
    End If
    
    Exit Sub
    
ErrorHandler:
    ' Logged; SetContentControl goes on with the next control. Err is
    ' read first: ControlLabel's On Error resets it.
    ErrNumber = Err.Number
    ErrDesc = Err.Description
    LogIt LOG_ERROR, "SetCC", "Error " & ErrNumber & ": " & ErrDesc & _
        " | Control: " & ControlLabel(cc)
End Sub

'=======================================================
' Function: ExtractControlValue
' Purpose: Extracts the value from a content control
'
' Parameters:
'   cc - Content control to read. Required.
'
' Returns:
'   Variant - Boolean for checkboxes, String for others, Empty if placeholder only
'
' Usage:
'   v = ExtractControlValue(OCC)
'=======================================================
Private Function ExtractControlValue(ByRef cc As ContentControl) As Variant
    Dim Text As String
    Dim ErrNumber As Long
    Dim ErrDesc As String

    On Error GoTo ErrorHandler
    
    If cc.Type = wdContentControlCheckBox Then
        ExtractControlValue = cc.Checked
    Else
        Text = cc.Range.Text
        ' A placeholder is no value. Some templates' controls hold their
        ' placeholder's text (a space) as if typed, with
        ' ShowingPlaceholderText False: the texts are compared too
        If cc.ShowingPlaceholderText Or Len(Text) = 0 Then
            ExtractControlValue = Empty
        ElseIf Text = PlaceholderOf(cc) Then
            ExtractControlValue = Empty
        Else
            ExtractControlValue = Text
        End If
    End If
    
    Exit Function
    
ErrorHandler:
    ' Err is read first: ControlLabel's On Error resets it
    ErrNumber = Err.Number
    ErrDesc = Err.Description
    LogIt LOG_ERROR, "ExtractControlValue", "Error " & ErrNumber & ": " & ErrDesc & _
        " | Control: " & ControlLabel(cc)
    ExtractControlValue = Empty
End Function

'=======================================================
' Function: PlaceholderOf
' Purpose: The placeholder text of a content control
'
' Description:
'   A control can name a placeholder Word cannot supply: reading
'   PlaceholderText then raises 5852, "Requested object is not
'   available". Such a control has no placeholder to compare with, so
'   this is not logged; any other error is.
'
' Parameters:
'   cc - Content control to read. Required.
'
' Returns:
'   String - The placeholder text, "" when there is none
'
' Usage:
'   If cc.Range.Text = PlaceholderOf(cc) Then ...
'=======================================================
Private Function PlaceholderOf(ByVal cc As ContentControl) As String
    Const ERR_NOT_AVAILABLE As Long = 5852
    Dim ErrNumber As Long
    Dim ErrDesc As String

    On Error GoTo ErrorHandler
    If Not cc.PlaceholderText Is Nothing Then PlaceholderOf = cc.PlaceholderText.Value
    Exit Function

ErrorHandler:
    ' Err is read first: ControlLabel's On Error resets it
    ErrNumber = Err.Number
    ErrDesc = Err.Description
    PlaceholderOf = vbNullString
    If ErrNumber <> ERR_NOT_AVAILABLE Then
        LogIt LOG_ERROR, "PlaceholderOf", "Error " & ErrNumber & ": " & ErrDesc & _
            " | Control: " & ControlLabel(cc)
    End If
End Function

'=======================================================
' Function: ResolveDoc
' Purpose: The document a procedure works on
'
' Description:
'   - Doc when one is passed, as it is
'   - otherwise the active document of App
'   - without App, of Application when the host is Word
'   - Nothing when there is no such Word (another host and no App)
'     or it has no document open
'
' Parameters:
'   Doc - Document passed by the caller, or Nothing. Required.
'   App - Word.Application, or Nothing. Required.
'
' Returns:
'   Document - the document to use; Nothing when there is none
'
' Usage:
'   Set Doc = ResolveDoc(Doc, App)
'   If Doc Is Nothing Then Exit Function
'=======================================================
Private Function ResolveDoc(ByVal Doc As Document, ByVal App As Object) As Document
    On Error GoTo ErrorHandler

    If Not Doc Is Nothing Then
        Set ResolveDoc = Doc
        Exit Function
    End If
    If App Is Nothing Then
        If Application.Name = "Microsoft Word" Then Set App = Application
    End If
    If App Is Nothing Then Exit Function
    If App.Documents.Count = 0 Then Exit Function
    Set ResolveDoc = App.ActiveDocument
    Exit Function

ErrorHandler:
    LogErr "ResolveDoc", vbNullString
    Set ResolveDoc = Nothing
End Function

'=======================================================
' PRIVATE PROCEDURES - Logging
'=======================================================

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in cannot answer
'   it. A project without Tools_Log defines NO_TOOLS_LOG = 1 (see
'   Conditional compilation in the banner) and the entries go to the
'   Immediate window. No error trap: WriteLog handles its own errors.
'   Entries are marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, "SetCC", "Error " & Err.Number & ": " & Err.Description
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

'=======================================================
' Sub: LogErr
' Purpose: Log the current error (Err) at LOG_ERROR with its context
'
' Description:
'   Reads Err.Number and Err.Description itself, so it has no On Error
'   of its own; the Context passed must not call anything that has one
'   (ControlLabel does: read Err into locals first and call LogIt).
'
' Parameters:
'   ProcName - name of the calling procedure. Required.
'   Context  - what was being done, e.g. "Control: Project Name"; ""
'              for none. Required.
'
' Usage:
'   LogErr "SetContentControl", "Control: " & Title
'=======================================================
Private Sub LogErr(ByVal ProcName As String, ByVal Context As String)
    Dim Text As String

    Text = "Error " & Err.Number & ": " & Err.Description
    If Len(Context) > 0 Then Text = Text & " | " & Context
    LogIt LOG_ERROR, ProcName, Text
End Sub

'=======================================================
' Function: ControlLabel
' Purpose: A content control's title (or tag) for a log line
'
' Parameters:
'   cc - the content control, or Nothing. Required.
'
' Returns:
'   String - its title; its tag when it has no title; "(none)" for
'   Nothing; "(unknown)" when neither can be read
'
' Usage:
'   LogIt LOG_ERROR, "SetCC", "Control: " & ControlLabel(cc)
'=======================================================
Private Function ControlLabel(ByVal cc As ContentControl) As String
    On Error Resume Next
    If cc Is Nothing Then
        ControlLabel = "(none)"
        Exit Function
    End If
    ControlLabel = cc.Title
    If Len(ControlLabel) = 0 Then ControlLabel = cc.Tag
    If Len(ControlLabel) = 0 Then ControlLabel = "(unknown)"
End Function

'=======================================================
' PRIVATE FUNCTIONS - String Utilities
'=======================================================

'=======================================================
' Function: CleanCCName
' Purpose: Sanitizes a content control name for use in XML
'
' Description:
'   - Spaces are removed (not valid in XML element names)
'   - Ampersands are replaced with 'n' (reserved in XML)
'
' Parameters:
'   CCName - Original control name. Required.
'
' Returns:
'   String - name with spaces removed and ampersands replaced with 'n'
'
' Usage:
'   s = CleanCCName("Terms & Conditions")   ' -> "TermsnConditions"
'=======================================================
Private Function CleanCCName(CCName As String) As String
    CleanCCName = Replace(Replace(CCName, " ", ""), "&", "n")
End Function




