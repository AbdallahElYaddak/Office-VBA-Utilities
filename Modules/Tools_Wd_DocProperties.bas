Attribute VB_Name = "Tools_Wd_DocProperties"
Option Explicit
'===============================================================================
' Module: Tools_Wd_DocProperties
' Library: VBA-Utilities
' Purpose: Provides utility functions for reading, writing, and managing
'          Word document properties (both built-in and custom).
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.7
' Platforms: Windows, Mac (untested)
'
' Description:
'   This module provides a unified interface for working with document
'   properties. It abstracts the differences between built-in and custom
'   properties, providing automatic type detection and consistent error
'   handling.
'
'   Every procedure takes an optional Doc, ByVal: when it is Nothing the
'   procedure uses ActiveDocument, and the caller's own variable is left
'   as it was. With no Doc given and no document open the getters return
'   Empty and the others do nothing. A Doc that is given is used even
'   when no document is open: an add-in template passes ThisDocument.
'
'   Errors in the getters, and a failed write in SetDocProperty, go to
'   LogModuleError, which logs them as errors through LogIt: to Tools_Log's WriteLog when the project has
'   it, else to the Immediate window.
'
' Usage:
'   ' Get a property (auto-detect type)
'   Dim author As String
'   author = GetDocProperty("Author")
'
'   ' Set a custom property
'   SetDocProperty "MyCustomProp", "MyValue", ActiveDocument, msoPropertyTypeString
'
'   ' Check property type ("custom", "builtin" or "")
'   If GetPropertyType("Title") = "builtin" Then ...
'
' Module Variables:
'   None (constants only)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: Microsoft Office Object Library(Office.MsoDocProperties
'     and msoPropertyTypeString in SetDocProperty; built in when the
'     host is Word)
'   - Host: Word (Document, Documents, ActiveDocument)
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
'   v2.7 - 26-12-24
'       * A Doc that is passed is used also when no document is open (an
'         add-in template's ThisDocument). Before, every procedure gave
'         up, and a getter returned Empty for a property that is there.
'   v2.6 - 26-12-03
'       * SetDocProperty is a Function returning True when the value was
'         written; a failed write is logged at LOG_ERROR with the name
'         and value (was dropped silently, leaving a custom property
'         deleted). Statement calls work as before.
'       * DescribeValue added (private).
'   v2.5 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v2.4 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v2.3 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v2.2 - 26-10-10
'       * Unused LOG_LEVEL_INFO, LOG_LEVEL_WARNING and LOG_LEVEL_ERROR
'         constants removed.
'       * Every Doc parameter is ByVal: a caller passing Nothing keeps
'         Nothing; each procedure still falls back to ActiveDocument.
'       * LogModuleError logs at LOG_ERROR through a private LogIt
'         (Tools_Log optional); ENABLE_DEBUG_LOG removed; LOG_INFO /
'         LOG_WARNING / LOG_ERROR added.
'   v2.1 - 26-10-08
'       * Renamed from Tools_DocProperties (host-prefix naming rule);
'         MODULE_NAME follows.
'       * Docs: house banner sections added; procedure blocks completed.
'   v2.0 - Added documentation, error handling, and helper functions
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_Wd_DocProperties.txt (VBA-Utilities repo)
'===============================================================================

'-------------------------------------------------------------------------------
' MODULE CONSTANTS
'-------------------------------------------------------------------------------

' Property type identifiers returned by GetPropertyType
Private Const PROP_TYPE_CUSTOM As String = "custom"
Private Const PROP_TYPE_BUILTIN As String = "builtin"
Private Const PROP_TYPE_NONE As String = ""

' Module name for error logging
Private Const MODULE_NAME As String = "Tools_Wd_DocProperties"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'-------------------------------------------------------------------------------
' PRIVATE HELPER FUNCTIONS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Function: TryGetValidDocument
' Purpose: Validates and retrieves a document reference for property operations.
'          If no document is provided, attempts to use ActiveDocument.
'
' Parameters:
'   Doc - (ByRef) Document reference to validate. If Nothing, will be set to
'         ActiveDocument if available. Callers pass their own ByVal Doc
'         parameter, so only that local copy changes, never the
'         variable of whoever called them.
'
' Returns:
'   Boolean - True if a valid document reference is available, False otherwise.
'
' Notes:
'   - Returns False if no Doc is given and no document is open
'   - Documents.Count leaves add-in templates out, so it is asked only
'     when there is no Doc
'   - Sets Doc to ActiveDocument if Doc is Nothing and documents exist
'
' Usage:
'   If Not TryGetValidDocument(Doc) Then Exit Function
'-------------------------------------------------------------------------------
Private Function TryGetValidDocument(ByRef Doc As Document) As Boolean
    TryGetValidDocument = False
    
    ' Use ActiveDocument if no document provided
    If Doc Is Nothing Then
        If Documents.Count = 0 Then Exit Function
        Set Doc = ActiveDocument
    End If
    
    TryGetValidDocument = True
End Function

'-------------------------------------------------------------------------------
' Sub: LogModuleError
' Purpose: Logs errors that occur within this module for debugging purposes.
'
' Parameters:
'   ProcedureName - Name of the procedure where error occurred
'   ErrNumber     - The error number (Err.Number)
'   ErrDesc       - The error description (Err.Description)
'   AdditionalInfo - (Optional) Additional context about the error
'
' Notes:
'   - Logs at LOG_ERROR through LogIt: Tools_Log's WriteLog when the
'     project has it, else the Immediate window
'   - LogIt adds the time, level and module, so the message holds only
'     the error and its context
'
' Usage:
'   LogModuleError "GetDocProperty", Err.Number, Err.Description, "Property: " & pPName
'-------------------------------------------------------------------------------
Private Sub LogModuleError(ByVal ProcedureName As String, _
    ByVal ErrNumber As Long, _
    ByVal ErrDesc As String, _
    Optional ByVal AdditionalInfo As String = "")

    Dim LogMessage As String
    LogMessage = "Error " & ErrNumber & ": " & ErrDesc

    If Len(AdditionalInfo) > 0 Then
        LogMessage = LogMessage & " | Context: " & AdditionalInfo
    End If

    LogIt LOG_ERROR, ProcedureName, LogMessage
End Sub

'-------------------------------------------------------------------------------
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
'-------------------------------------------------------------------------------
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

'-------------------------------------------------------------------------------
' PUBLIC FUNCTIONS
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' Function: GetDocProperty
' Purpose: Retrieves a document property value by name, automatically detecting
'          whether it is a built-in or custom property.
'
' Parameters:
'   pPName - The name of the property to retrieve
'   Doc    - (Optional, ByVal) The document to read from. Defaults to
'            ActiveDocument; the caller's variable is not changed.
'
' Returns:
'   Variant - The property value, or Empty if property not found or error occurs.
'
' Notes:
'   - Automatically detects property type (built-in vs custom)
'   - Returns Empty if no documents are open
'   - Returns Empty if property does not exist
'
' Usage:
'   v = GetDocProperty("Author")
'   v = GetDocProperty("MyCustomProp", ThisDocument)
'-------------------------------------------------------------------------------
Public Function GetDocProperty(ByVal pPName As String, _
    Optional ByVal Doc As Document) As Variant
    On Error GoTo ErrorHandler
    
    ' Validate document reference
    If Not TryGetValidDocument(Doc) Then
        Exit Function
    End If
    
    ' Retrieve property based on its type
    Select Case GetPropertyType(pPName, Doc)
        Case PROP_TYPE_CUSTOM
            GetDocProperty = Doc.CustomDocumentProperties(pPName).value
        Case PROP_TYPE_BUILTIN
            GetDocProperty = Doc.BuiltInDocumentProperties(pPName).value
        Case Else
            ' Property not found - return Empty (default)
    End Select
    
    Exit Function
    
ErrorHandler:
    LogModuleError "GetDocProperty", Err.Number, Err.Description, "Property: " & pPName
End Function

'-------------------------------------------------------------------------------
' Function: GetCustomDocProperty
' Purpose: Retrieves a custom document property value by name.
'
' Parameters:
'   pPName - The name of the custom property to retrieve
'   Doc    - (Optional, ByVal) The document to read from. Defaults to
'            ActiveDocument; the caller's variable is not changed.
'
' Returns:
'   Variant - The property value, or Empty if property not found or error occurs.
'
' Notes:
'   - Only searches custom properties (not built-in)
'   - Returns Empty if no documents are open
'   - Returns Empty if property does not exist
'
' Usage:
'   v = GetCustomDocProperty("MyCustomProp")
'-------------------------------------------------------------------------------
Public Function GetCustomDocProperty(ByVal pPName As String, _
    Optional ByVal Doc As Document) As Variant
    On Error GoTo ErrorHandler
    
    ' Validate document reference
    If Not TryGetValidDocument(Doc) Then
        Exit Function
    End If
    
    GetCustomDocProperty = Doc.CustomDocumentProperties(pPName).value
    
    Exit Function
    
ErrorHandler:
    LogModuleError "GetCustomDocProperty", Err.Number, Err.Description, "Property: " & pPName
End Function

'-------------------------------------------------------------------------------
' Function: GetBuiltInDocProperty
' Purpose: Retrieves a built-in document property value by name.
'
' Parameters:
'   pPName - The name of the built-in property to retrieve
'   Doc    - (Optional, ByVal) The document to read from. Defaults to
'            ActiveDocument; the caller's variable is not changed.
'
' Returns:
'   Variant - The property value, or Empty if property not found or error occurs.
'
' Notes:
'   - Only searches built-in properties (not custom)
'   - Returns Empty if no documents are open
'   - Returns Empty if property does not exist
'   - Common built-in properties: "Author", "Title", "Subject", "Last Author"
'
' Usage:
'   v = GetBuiltInDocProperty("Title")
'-------------------------------------------------------------------------------
Public Function GetBuiltInDocProperty(ByVal pPName As String, _
    Optional ByVal Doc As Document) As Variant
    On Error GoTo ErrorHandler
    
    ' Validate document reference
    If Not TryGetValidDocument(Doc) Then
        Exit Function
    End If
    
    GetBuiltInDocProperty = Doc.BuiltInDocumentProperties(pPName).value
    
    Exit Function
    
ErrorHandler:
    LogModuleError "GetBuiltInDocProperty", Err.Number, Err.Description, "Property: " & pPName
End Function

'-------------------------------------------------------------------------------
' Sub: DeleteDocProperty
' Purpose: Deletes a document property by name from both built-in and custom
'          property collections.
'
' Parameters:
'   pPName - The name of the property to delete
'   Doc    - (Optional, ByVal) The document to modify.
'            Defaults to ActiveDocument; the caller's variable is not changed.
'
' Notes:
'   - Attempts to delete from both built-in and custom collections
'   - Silently ignores errors if property doesn't exist
'   - Built-in properties may not be deletable (operation will be ignored)
'
' Usage:
'   DeleteDocProperty "MyCustomProp"
'-------------------------------------------------------------------------------
Public Sub DeleteDocProperty(ByVal pPName As String, _
    Optional ByVal Doc As Document)
On Error Resume Next
    If Not TryGetValidDocument(Doc) Then Exit Sub
    
    ' Attempt to delete from both collections
    Doc.BuiltInDocumentProperties(pPName).Delete
    Doc.CustomDocumentProperties(pPName).Delete
    
    Err.Clear
End Sub

'-------------------------------------------------------------------------------
' Sub: SetDocProperty
' Purpose: Sets a document property value, creating it if it doesn't exist.
'          Automatically handles both built-in and custom properties.
'
' Parameters:
'   pPName  - The name of the property to set
'   PPValue - The value to assign to the property
'   Doc     - (Optional, ByVal) The document to modify.
'             Defaults to ActiveDocument; the caller's variable is not changed.
'   PPType  - (Optional) The property type for new custom properties.
'             Defaults to msoPropertyTypeString (4).
'             Valid values:
'               msoPropertyTypeBoolean (2)
'               msoPropertyTypeDate (3)
'               msoPropertyTypeFloat (5)
'               msoPropertyTypeNumber (1)
'               msoPropertyTypeString (4)
'
' Returns:
'   Boolean - True when the value was written; False when no document is
'   open or the write failed. A failed write is logged at LOG_ERROR with
'   the name and value; a custom property is then left deleted.
'
' Notes:
'   - Deletes existing property before setting new value
'   - Creates custom property if property doesn't exist
'   - PPType parameter only applies when creating new custom properties
'   - Can be called as a statement, as before (the result is then ignored)
'
' Usage:
'   SetDocProperty "MyCustomProp", "MyValue"
'   SetDocProperty "Revision", 3, ActiveDocument, msoPropertyTypeNumber
'   If Not SetDocProperty("DocType", s) Then MsgBox "Not saved"
'-------------------------------------------------------------------------------
Public Function SetDocProperty(ByVal pPName As String, _
    ByVal PPValue As Variant, _
    Optional ByVal Doc As Document, _
    Optional ByVal PPType As Office.MsoDocProperties = msoPropertyTypeString) As Boolean
    Dim ErrNumber As Long
    Dim ErrDesc As String

    On Error Resume Next
    If Not TryGetValidDocument(Doc) Then Exit Function
    
    ' Remove existing property first
    DeleteDocProperty pPName, Doc
    
    ' Set property based on its type
    Err.Clear
    Select Case GetPropertyType(pPName, Doc)
        Case PROP_TYPE_CUSTOM
            Doc.CustomDocumentProperties(pPName).value = PPValue
            
        Case PROP_TYPE_BUILTIN
            Doc.BuiltInDocumentProperties(pPName).value = PPValue

        Case Else
            ' Property doesn't exist - create as custom property
            Doc.CustomDocumentProperties.Add pPName, False, PPType, PPValue
    End Select
    
    If Err.Number <> 0 Then
        ' Read Err first: DescribeValue's On Error resets it
        ErrNumber = Err.Number
        ErrDesc = Err.Description
        Err.Clear
        LogModuleError "SetDocProperty", ErrNumber, ErrDesc, _
            "Property: " & pPName & ", value: " & DescribeValue(PPValue)
        Exit Function
    End If
    SetDocProperty = True
End Function

'-------------------------------------------------------------------------------
' Function: DescribeValue
' Purpose: A value as text for a log line, whatever its type
'
' Parameters:
'   Value - any value. Required.
'
' Returns:
'   String - the value as text, or "Null", "Empty", "(object)", "(array)"
'   or "(" & TypeName & ")" when it cannot be shown as text
'
' Usage:
'   LogIt LOG_ERROR, "SetDocProperty", "Value: " & DescribeValue(v)
'-------------------------------------------------------------------------------
Private Function DescribeValue(ByVal Value As Variant) As String
    On Error GoTo Fallback
    If IsObject(Value) Then
        DescribeValue = "(object)"
    ElseIf IsArray(Value) Then
        DescribeValue = "(array)"
    ElseIf IsNull(Value) Then
        DescribeValue = "Null"
    ElseIf IsEmpty(Value) Then
        DescribeValue = "Empty"
    Else
        DescribeValue = """" & CStr(Value) & """ (" & TypeName(Value) & ")"
    End If
    Exit Function
Fallback:
    DescribeValue = "(" & TypeName(Value) & ")"
End Function

'-------------------------------------------------------------------------------
' Function: GetPropertyType
' Purpose: Determines whether a document property is built-in or custom.
'
' Parameters:
'   pPName - The name of the property to check
'   Doc    - (Optional, ByVal) The document to check.
'            Defaults to ActiveDocument; the caller's variable is not changed.
'
' Returns:
'   String - "custom" if property is custom
'            "builtin" if property is built-in
'            "" (empty string) if property doesn't exist
'
' Notes:
'   - Uses error trapping to detect property existence
'   - Checks custom properties first, then built-in
'
' Usage:
'   If GetPropertyType("Title") = "builtin" Then ...
'-------------------------------------------------------------------------------
Public Function GetPropertyType(ByVal pPName As String, _
    Optional ByVal Doc As Document) As String
    On Error Resume Next
    
    ' Initialize return value
    GetPropertyType = PROP_TYPE_NONE
    If Not TryGetValidDocument(Doc) Then Exit Function
    
    ' Check if property exists in custom properties
    Doc.CustomDocumentProperties(pPName).Name = pPName
    If Err.Number = 0 Then
        GetPropertyType = PROP_TYPE_CUSTOM
        Exit Function
    End If
    Err.Clear
    
    ' Check if property exists in built-in properties
    Doc.BuiltInDocumentProperties(pPName).Name = pPName
    If Err.Number = 0 Then
        GetPropertyType = PROP_TYPE_BUILTIN
        Exit Function
    End If
    Err.Clear
End Function

'===============================================================================
' END OF MODULE
'===============================================================================



