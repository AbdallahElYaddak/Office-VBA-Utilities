Attribute VB_Name = "Tools_FileFolder"
Option Explicit
Option Compare Text
Option Private Module

'=======================================================
' Module: Tools_FileFolder
' Library: VBA-Utilities
' Purpose: File and folder operations
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 4.5
' Platforms: Windows; Mac partly (the file pickers and path helpers have Mac
'             branches; most procedures use Scripting.FileSystemObject,
'             which Mac lacks)
'
' Description:
'   Provides file system operations including file selection,
'   folder creation, file operations, and Path utilities.
'   Supports both Windows and Mac platforms.
'
' Critical Improvements Applied:
'   - Added comprehensive error handling to All procedures
'   - Added proper resource cleanup (FSO objects)
'   - Added input validation for Paths and parameters
'   - Removed On Error Resume Next without proper handling
'   - Added detailed logging
'
' Usage:
'   If Not FolderExists(p) Then CreateDir p         ' make a folder tree
'   target = GetAValidFileName(p & "\Report.xlsx")  ' "Report (2).xlsx" if taken
'   Set picked = GetFile("Pick a file", , True, ExcelAndCSVFiles)
'   short = EncodePath(fullPath)                    ' %USERPROFILE%\...
'   here = GetProjectPath()                         ' folder of this project
'   found = FindInFolder(root, "*.xlsx")            ' every workbook under root
'   Debug.Print FormatFileSize(GetFileSize(f))      ' "1.25 MB"
'   tmp = GetTempFilePath("csv", "Export")          ' %TEMP%\Export <stamp>.csv
'
' Module Variables:
'   m_FSO   - shared Scripting.FileSystemObject, created on first use
'   m_FailedCallback - a progress callback that failed (Notify skips it)
'   PthSep  - path separator for the platform ("\" or "/")
'
' Dependencies:
'   - Reference: none - Scripting.FileSystemObject is late-bound
'     (CreateObject)
'   - Tools_Arrays: CollToArr (GetFolderContents, FindInFolder)
'   - Tools_FileSystem: IsFolder (FolderToGhost), FileExists (GetFileContents),
'     ListFolder, ListedCount, FolderItem, FILE_ATTRIBUTE_REPARSE_POINT
'     (GetFolderContents, FindInFolder)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any (Excel, Word, Access, PowerPoint; Windows and Mac)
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
'   v4.5 - 27-01-01
'       * Mac: GetFile's and SelectFolder's pickers are new code (the AppleScript
'         ran on a Mac; not yet tried inside Mac Office). The title shows as the prompt, a start folder that does not
'         exist means the desktop, and an error other than Cancel is logged.
'       * MACPathToAlias removed (Private, no longer used).
'   v4.4 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v4.3 - 26-12-26
'       * IsWritable returns False for a folder it cannot write to; it
'         raised an error to its caller instead.
'   v4.2 - 26-11-17
'       * New FindInFolder: files and/or folders under a folder whose name
'         matches a pattern (* and ? wildcards), recursively.
'       * New GetFileSize (bytes, -1 when there is no such file),
'         FormatFileSize ("1.25 MB") and GetTempFilePath (a free,
'         time-stamped path under %TEMP%).
'   v4.1 - 26-11-17
'       * FolderToGhost on an empty Src creates the empty Dest and stops; it
'         raised an error from FileToGhost "".
'       * ConvertMappedDriveToUNC's and FolderToGhost's comment blocks
'         corrected (no LogError call; IsFolder from Tools_FileSystem).
'   v4.0 - 26-11-13
'       * MACPathToAlias and MACAliasToPath are Private (were Public), so they
'         no longer clash with another module's copy. Both now convert
'         through MacScript (they returned their input); MACAliasToPath
'         leaves a POSIX path alone.
'       * MACFileFormat lists the Mac types of every FileType flag set (it
'         returned ""), so GetFileMAC filters by type.
'   v3.18 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v3.17 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v3.16 - 26-10-21
'       * ReadFromText moved here from Tools_Utilities 3.6
'   v3.15 - 26-10-20
'       * Types spelled out: CopyAll's Srcs and Destins As Variant (arrays or
'         a Range's values), GetDomain's Const n As Long.
'   Full wording and older entries: ChangeLogs/Tools_FileFolder.txt (VBA-Utilities repo)
'=======================================================

#If VBA7 Then
    Private Declare PtrSafe Function PathIsDirectoryEmptyW Lib "shlwapi.dll" _
        (ByVal pszPath As LongPtr) As Long
#Else
    Private Declare Function PathIsDirectoryEmptyW Lib "shlwapi.dll" _
        (ByVal pszPath As Long) As Long
#End If

Private Const MODULE_NAME As String = "Tools_FileFolder"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Module-level FSO - properly cleaned up
Private m_FSO As Object

' A progress callback that failed once - Notify stops calling it
Private m_FailedCallback As String

#If Mac Then
Const PthSep As String = "/"
#Else
Const PthSep As String = "\"
#End If

'=======================================================
' ENUMERATIONS
'=======================================================

Public Enum FileType
    FTInvalid = 0
    ExcelFiles = 2 ^ 0
    CSVFiles = 2 ^ 1
    ExcelAndCSVFiles = 2 ^ 2
    WordFiles = 2 ^ 3
    PDFFiles = 2 ^ 4
    PPTFiles = 2 ^ 5
    AllFiles = 2 ^ 6
    TxtFiles = 2 ^ 7
End Enum

Public Enum CompareType
    ecOR = 0
    ecAnd = 1
End Enum

Public Enum SearchType
    esAll = 0
    esFiles = 1
    esFolders = 2
End Enum

'=======================================================
' FSO MANAGEMENT
'=======================================================

'=======================================================
' Function: GetFSO
' Purpose: Get or create FSO object with proper management
'
' Returns:
'   FileSystemObject reference
'
' Usage:
'   Set FSO = GetFSO()
'=======================================================
Public Function GetFSO() As Object
    Const PROC_NAME As String = "GetFSO"

    On Error GoTo ErrorHandler

    If m_FSO Is Nothing Then
        Set m_FSO = CreateObject("Scripting.FileSystemObject")
        LogIt LOG_INFO, PROC_NAME, "FSO created"
    End If

    Set GetFSO = m_FSO
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    Set GetFSO = Nothing
End Function

'=======================================================
' Function: ProjectContainer
' Purpose: The document object that holds the running VBA project, per host
'
' Description:
'   Excel ThisWorkbook, Word MacroContainer (the template or document the
'   macro lives in, so an add-in answers for itself), Access
'   CurrentProject, PowerPoint ActivePresentation - PowerPoint has no way to
'   name the presentation that holds the running code, so an add-in there
'   gets the user's active file. Read through CallByName: the members are
'   host-specific, and naming them directly would stop the module
'   compiling in the other hosts. Returns Nothing when there is none, e.g.
'   PowerPoint with no presentation open.
'
' Returns:
'   Object - the container, or Nothing
'
' Usage:
'   Set Container = ProjectContainer()
'=======================================================
Private Function ProjectContainer() As Object
    On Error Resume Next
    Select Case Application.Name
    Case "Microsoft Excel": Set ProjectContainer = CallByName(Application, "ThisWorkbook", VbGet)
    Case "Microsoft Word": Set ProjectContainer = CallByName(Application, "MacroContainer", VbGet)
    Case "Microsoft Access": Set ProjectContainer = CallByName(Application, "CurrentProject", VbGet)
    Case "Microsoft PowerPoint": Set ProjectContainer = CallByName(Application, "ActivePresentation", VbGet)
    End Select
End Function

'=======================================================
' Function: GetProjectPath
' Purpose: The folder of the file that holds the running VBA project
'
' Description:
'   ProjectContainer's Path, with no trailing separator. When there is no
'   saved file to ask - a workbook or document never saved, PowerPoint
'   with no presentation open - falls back to %APPDATA%\VBA-Utilities
'   (not created here). "" only when APPDATA is unset too (Mac).
'
' Returns:
'   String - the folder, or "" when it cannot be told
'
' Usage:
'   InitialFileName = GetProjectPath()
'=======================================================
Public Function GetProjectPath() As String
    Dim Container As Object

    On Error Resume Next
    Set Container = ProjectContainer()
    If Not Container Is Nothing Then GetProjectPath = Container.Path
    On Error GoTo 0

    If Len(GetProjectPath) = 0 Then
        If Len(Environ$("APPDATA")) > 0 Then
            GetProjectPath = Environ$("APPDATA") & PthSep & "VBA-Utilities"
        End If
    End If
End Function

'=======================================================
' Function: GetProjectName
' Purpose: The file name of the file that holds the running VBA project
'
' Description:
'   ProjectContainer's Name - e.g. "Budget.xlsm", "Letters.dotm",
'   "Tracker.accdb". "" when there is none (PowerPoint with no
'   presentation open).
'
' Returns:
'   String - the file name, or ""
'
' Usage:
'   Debug.Print GetProjectName()
'=======================================================
Public Function GetProjectName() As String
    Dim Container As Object

    On Error Resume Next
    Set Container = ProjectContainer()
    If Not Container Is Nothing Then GetProjectName = Container.Name
End Function

'=======================================================
' Sub: CleanupFSO
' Purpose: Release FSO object (on shutdown)
'
' Usage:
'   CleanupFSO                        ' on shutdown
'=======================================================
Public Sub CleanupFSO()
    On Error Resume Next
    Set m_FSO = Nothing
End Sub

'=======================================================
' ENUM HELPER FUNCTIONS
'=======================================================

'=======================================================
' Function: EnumCompare
' Purpose: Compare enum flags
'
' Parameters:
'   TheEnum - Enum value to test
'   EnumMember - Member to test against
'   CType - Comparison type (OR or AND)
'
' Returns:
'   True if comparison succeeds
'
' Usage:
'   If EnumCompare(FileType, PDFFiles + AllFiles) Then ...
'   If EnumCompare(flags, a + b, ecAnd) Then ...   ' both set
'=======================================================
Public Function EnumCompare(ByVal TheEnum As Variant, _
    ByVal EnumMember As Variant, _
    Optional ByVal CType As CompareType = CompareType.ecOR) As Boolean
    Dim c As Long

    On Error GoTo ErrorHandler

    c = TheEnum And EnumMember
    EnumCompare = IIf(CType = CompareType.ecOR, c <> 0, c = EnumMember)
    Exit Function

ErrorHandler:
    EnumCompare = False
End Function

'=======================================================
' FOLDER OPERATIONS
'=======================================================

'=======================================================
' Function: FolderExists
' Purpose: Check if folder exists
'
' Parameters:
'   FolderPath - Path to check
'
' Returns:
'   True if folder exists
'
' Error Handling:
'   - Validates input Path
'   - Returns False on error
'
' Usage:
'   If FolderExists("C:\Data") Then ...
'=======================================================
Function FolderExists(ByVal FolderPath As String) As Boolean
    Const PROC_NAME As String = "FolderExists"
    Dim FSO As Object
    Set FSO = GetFSO

    On Error GoTo ErrorHandler
    If Not FSO Is Nothing Then
        FolderExists = FSO.FolderExists(FolderPath)
    Else
        ' Validate input
        If Len(Trim$(FolderPath)) = 0 Then
            LogIt LOG_ERROR, PROC_NAME, "Empty folder Path provided"
            FolderExists = False
            Exit Function
        End If
    
        ' Ensure Path ends with separator
        If Right$(FolderPath, 1) <> PthSep Then
            FolderPath = FolderPath & PthSep
        End If
    
        ' Check if folder exists
        FolderExists = (Dir(FolderPath, vbDirectory) <> vbNullString)
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (Path: " & FolderPath & ")"
    FolderExists = False
End Function

'=======================================================
' Function: CreateDir
' Purpose: Create directory and All Parent directories
'
' Parameters:
'   DirStr - Directory Path to create
'   n - Numbering for duplicate names (optional)
'
' Returns:
'   Created directory Path (also when it already existed); "" when the
'   folder could not be created
'
' Description:
'   Creates directory recursively, creating Parent
'   directories as needed. Handles duplicate names by
'   adding numbers in Parentheses.
'
' Error Handling:
'   - Validates input Path
'   - Handles permission errors
'   - Cleans up FSO
'   - Creating the immediate parent is tried at most CREATE_PARENT_TRIES
'     (3) times; a failure there is left to the recursive parent
'     creation that follows
'   - Any other failure is logged and returns ""
'
' Usage:
'   CreateDir "C:\Data\2026\Sept"          ' creates every level
'   p = CreateDir("C:\Data\Out", 1)         ' "Out (2)" if Out exists
'=======================================================
Function CreateDir(ByVal DirStr As String, Optional n As Long = 0) As String
    Const PROC_NAME As String = "CreateDir"
    Const CREATE_PARENT_TRIES As Long = 3

    Dim ParentDir As String
    Dim FSO As Object
    Dim FoName As String
    Dim i As Long
    Dim Tries As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(DirStr)) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Empty directory Path provided"
        CreateDir = ""
        Exit Function
    End If
    
    ' Get FSO
    Set FSO = GetFSO()

    If FSO Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to create FSO"
        CreateDir = ""
        Exit Function
    End If
    If Not FSO.FolderExists(FSO.GetParentFolderName(DirStr)) Then
        On Error Resume Next
        Do
            Err.Clear
            Tries = Tries + 1
            FSO.CreateFolder FSO.GetParentFolderName(DirStr)
        Loop While Err.Number <> 0 And Tries < CREATE_PARENT_TRIES
        Err.Clear
        ' Back to the handler: a later failure must not return the path
        On Error GoTo ErrorHandler
    End If

    ' Remove trailing separator
    If Right$(DirStr, 1) = PthSep Then
        DirStr = Left$(DirStr, Len(DirStr) - 1)
    End If


    ' Check if directory already exists
    If Not FSO.FolderExists(DirStr) Then
        ' Get Parent directory
        ParentDir = Left$(DirStr, InStrRev(DirStr, PthSep))
        If Len(ParentDir) = 0 Then
            LogIt LOG_ERROR, PROC_NAME, "Failed to create Parent directory"
            CreateDir = ""
            Exit Function
        End If
        ' Create Parent if doesn't exist
        If Not FSO.FolderExists(ParentDir) Then
            ParentDir = CreateDir(ParentDir)

            If Len(ParentDir) = 0 Then
                LogIt LOG_ERROR, PROC_NAME, "Failed to create Parent directory"
                CreateDir = ""
                Exit Function
            End If
        End If

        ' Create the directory
        FSO.CreateFolder DirStr
        CreateDir = DirStr
        LogIt LOG_INFO, PROC_NAME, "Created directory: " & DirStr

    ElseIf n > 0 Then
        ' Handle numbered directories
        ParentDir = Left$(DirStr, InStrRev(DirStr, PthSep))
        FoName = Right$(DirStr, Len(DirStr) - Len(ParentDir))

        ' Extract existing number if present
        Do
            If FoName Like "*)" Then
                i = InStrRev(FoName, "(") + 1
            Else
                Exit Do
            End If

            If IsNumeric(Mid$(FoName, i, Len(FoName) - i)) Then
                n = Mid$(FoName, i, Len(FoName) - i)
                FoName = Trim$(Left$(FoName, i - 2))
            Else
                Exit Do
            End If
        Loop

        ' Create with next available number
        If n = 1 And Not FSO.FolderExists(ParentDir & FoName) Then
            FSO.CreateFolder ParentDir & FoName
            CreateDir = ParentDir & FoName
        Else
            Do While FSO.FolderExists(ParentDir & FoName & " (" & n + 1 & ")")
                n = n + 1
            Loop
            FSO.CreateFolder ParentDir & FoName & " (" & n + 1 & ")"
            CreateDir = ParentDir & FoName & " (" & n + 1 & ")"
        End If

        LogIt LOG_INFO, PROC_NAME, "Created numbered directory: " & CreateDir
    Else
        CreateDir = DirStr
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (Path: " & DirStr & ")"
    CreateDir = ""
End Function

'=======================================================
' Sub: DeleteFolder
' Purpose: Delete folder and contents
'
' Parameters:
'   FoName - Folder Path to delete
'
' Error Handling:
'   - Validates input
'   - Handles locked files
'   - Logs deletion
'
' Usage:
'   DeleteFolder "C:\Temp\Scratch"
'=======================================================
Sub DeleteFolder(Optional ByVal FoName As String = "")
    Const PROC_NAME As String = "DeleteFolder"

    Dim FSO As Object

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(FoName)) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty folder name provided"
        Exit Sub
    End If

    ' Remove trailing separator
    If Right$(FoName, 1) = PthSep Then
        FoName = Left$(FoName, Len(FoName) - 1)
    End If

    ' Get FSO
    Set FSO = GetFSO()

    If FSO Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to create FSO"
        Exit Sub
    End If

    ' Delete folder if exists
    If FSO.FolderExists(FoName) Then
        FSO.DeleteFolder FoName
        LogIt LOG_INFO, PROC_NAME, "Deleted folder: " & FoName
    Else
        LogIt LOG_WARNING, PROC_NAME, "Folder does not exist: " & FoName
    End If

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (Folder: " & FoName & ")"
End Sub

'=======================================================
' Sub: DeleteEmptyFolder
' Purpose: Delete a folder only if it counts as empty
'
' Description:
'   With EmptySubfoldersCounts True, a folder whose tree holds no file
'   at any depth counts as empty and is deleted with its empty
'   subfolders (IsFileInFolder). With False, only a folder with nothing
'   in it at all - no files and no subfolders - is deleted
'   (IsEmptyFolder, through PathIsDirectoryEmptyW).
'
' Parameters:
'   FoName                - folder path to delete. Required.
'   EmptySubfoldersCounts - True: a tree of empty subfolders counts as
'                           empty. False: only a truly empty folder.
'                           Default: True.
'
' Usage:
'   DeleteEmptyFolder FoName             ' internal
'   DeleteEmptyFolder FoName, False      ' only if nothing at all inside
'=======================================================
Private Sub DeleteEmptyFolder(ByVal FoName As String, _
    Optional ByVal EmptySubfoldersCounts As Boolean = True)
    Const PROC_NAME As String = "DeleteEmptyFolder"

    Dim FSO As Object

    On Error GoTo ErrorHandler

    Set FSO = GetFSO

    If FSO Is Nothing Then Exit Sub

    ' Remove trailing separator
    If Right$(FoName, 1) = PthSep Then
        FoName = Left$(FoName, Len(FoName) - 1)
    End If

    ' Delete only if empty, in the sense the caller asked for
    Dim DeleteIt As Boolean
    If EmptySubfoldersCounts Then
        DeleteIt = Not IsFileInFolder(FoName)
    Else
        DeleteIt = IsEmptyFolder(FoName)
    End If
    If DeleteIt Then
        FSO.DeleteFolder FoName
        LogIt LOG_INFO, PROC_NAME, "Deleted empty folder: " & FoName
    End If

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' FILE OPERATIONS
'=======================================================

'=======================================================
' Sub: DeleteFile
' Purpose: Delete file
'
' Parameters:
'   FName - File Path to delete
'
' Description:
'   Closes file if open before deleting.
'
' Error Handling:
'   - Validates input
'   - Attempts to close if open
'   - Logs deletion
'
' Usage:
'   DeleteFile "C:\Temp\old.xlsx"
'=======================================================
Sub DeleteFile(ByVal FName As String)
    Const PROC_NAME As String = "DeleteFile"

    Dim FSO As Object

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(FName)) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty file name provided"
        Exit Sub
    End If

    Set FSO = GetFSO()

    If FSO Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "Failed to create FSO"
        Exit Sub
    End If

    If FSO.FileExists(FName) Then
        ' Try to close if open
        CloseIfOpen (FName)

        ' Delete file
        FSO.DeleteFile FName
        LogIt LOG_INFO, PROC_NAME, "Deleted file: " & FName
    Else
        LogIt LOG_WARNING, PROC_NAME, "File does not exist: " & FName
    End If

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (File: " & FName & ")"
End Sub

'=======================================================
' Sub: CloseIfOpen
' Purpose: Close file if currently open
'
' Parameters:
'   FName - File Path
'
' Description:
'   Attempts to open file for read. If error 70 (file
'   already open), the file is open elsewhere.
'
' Usage:
'   CloseIfOpen FName                   ' also called by DeleteFile
'=======================================================
Public Sub CloseIfOpen(ByVal FName As String)
    Const PROC_NAME As String = "CloseIfOpen"

    Dim WbName As String

    On Error GoTo ErrorHandler

    WbName = Right$(FName, Len(FName) - InStrRev(FName, PthSep))

    ' Try to open for read
    Open FName For Input Lock Read As #1
    Close #1

    Exit Sub

ErrorHandler:
    If Err.Number = 70 Then
        ' File is open
        LogIt LOG_WARNING, PROC_NAME, "File is open: " & FName
        On Error Resume Next
        Close #1
    Else
        LogIt LOG_ERROR, PROC_NAME, _
            "Error " & Err.Number & ": " & Err.Description
    End If
End Sub

'=======================================================
' Function: GetFileContents
' Purpose: Read entire file contents
'
' Parameters:
'   FName - File Path
'
' Returns:
'   File contents as string
'
' Error Handling:
'   - Validates file exists
'   - Closes file in error handler
'   - Returns empty string on error
'
' Usage:
'   txt = GetFileContents("C:\Data\notes.txt")
'=======================================================
Function GetFileContents(ByVal FName As String) As String
    Const PROC_NAME As String = "GetFileContents"

    Dim FF As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(FName)) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Empty file name provided"
        GetFileContents = ""
        Exit Function
    End If

    ' Validate file exists
    If Not Tools_FileSystem.FileExists(FName) Then
        LogIt LOG_WARNING, PROC_NAME, "File does not exist: " & FName
        GetFileContents = ""
        Exit Function
    End If

    ' Read file
    FF = FreeFile
    Open FName For Input As #FF
    GetFileContents = Input$(LOF(FF), FF)
    Close #FF

    LogIt LOG_INFO, PROC_NAME, "Read file: " & FName
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (File: " & FName & ")"

    ' Cleanup
    On Error Resume Next
    Close #FF
    GetFileContents = ""
End Function

'=======================================================
' PATH UTILITY FUNCTIONS
'=======================================================

'=======================================================
' Function: GetParentDir
' Purpose: Get Parent directory from Path
'
' Parameters:
'   Directory - Directory Path
'   Sep - Path separator (optional)
'
' Returns:
'   Parent directory Path
'
' Usage:
'   GetParentDir("C:\a\b\c.txt")       ' "C:\a\b\"
'=======================================================
Function GetParentDir(ByVal Directory As String, Optional Sep As String = "") As String
    Const PROC_NAME As String = "GetParentDir"

    On Error GoTo ErrorHandler

    ' Validate input
    If Len(Trim$(Directory)) = 0 Then
        GetParentDir = ""
        Exit Function
    End If

    ' Handle both separators if none specified
    If Len(Sep) = 0 Then
        Directory = GetParentDir(Directory, "\")
        Directory = GetParentDir(Directory, "/")
        GetParentDir = Directory
        Exit Function
    End If

    #If Mac Then
    Directory = MACAliasToPath(Directory)
    #End If

    ' Remove trailing separator
    If Right$(Directory, Len(Sep)) = Sep Then
        Directory = Left$(Directory, Len(Directory) - Len(Sep))
    End If

    ' Get Parent
    If InStrRev(Directory, Sep) > 0 Then
        Directory = Left$(Directory, InStrRev(Directory, Sep))
    End If

    GetParentDir = Directory
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    GetParentDir = ""
End Function

'=======================================================
' Function: GetFileName
' Purpose: Extract the file name from a path, and optionally its parts
'
' Parameters:
'   Pth           - file path. Required.
'   KeepExtension - True to keep the extension. Default True.
'   Sep           - separator to split on when FSO is unavailable; empty
'                   means both "\" and "/". Default "".
'   Extension     - out: the extension, with its dot; "" when there is
'                   none. Optional.
'   path          - out: the parent folder of Pth. Optional.
'
' Returns:
'   String - the file name ("" on error)
'
' Usage:
'   GetFileName("C:\a\b.xlsx")                ' "b.xlsx"
'   GetFileName("C:\a\b.xlsx", False, , ext, p) ' "b", ext=".xlsx", p="C:\a"
'=======================================================
Function GetFileName(ByVal Pth As String, _
    Optional ByVal KeepExtension As Boolean = True, _
    Optional Sep As String = "", _
    Optional ByRef Extension As String, _
    Optional ByRef path As String) As String
    Const PROC_NAME As String = "GetFileName"

    On Error GoTo ErrorHandler

    Dim FSO As Object ', File As Object
    Set FSO = GetFSO
    
    If Not FSO Is Nothing Then
        Extension = FSO.GetExtensionName(Pth)
        If Len(Extension) Then Extension = "." & Extension
        path = FSO.GetParentFolderName(Pth)
        If KeepExtension Then GetFileName = FSO.GetFileName(Pth) Else GetFileName = FSO.GetBaseName(Pth)
    Else
        ' Validate input
        If Len(Trim$(Pth)) = 0 Then
            GetFileName = ""
            Extension = ""
            path = ""
            Exit Function
        End If

        ' Parent folder without its trailing separator, as FSO's
        ' GetParentFolderName ("C:\a"; a root keeps it: "C:\");
        ' "" when Pth holds no folder
        Dim Folder As String
        Folder = Pth
        If Right$(Folder, 1) = "\" Or Right$(Folder, 1) = "/" Then
            Folder = Left$(Folder, Len(Folder) - 1)
        End If
        If InStr(Folder, "\") + InStr(Folder, "/") > 0 Then
            path = GetParentDir(Folder)
            If Len(path) > 1 And Not path Like "?:\" Then
                If Right$(path, 1) = "\" Or Right$(path, 1) = "/" Then
                    path = Left$(path, Len(path) - 1)
                End If
            End If
        Else
            path = ""
        End If

        ' Extract filename from Path
        If InStr(Pth, "\") + InStr(Pth, "/") > 0 Then
            If Len(Sep) = 0 Then
                Pth = TrimPath(Pth, "\")
                Pth = TrimPath(Pth, "/")
            Else
                Pth = TrimPath(Pth, Sep)
            End If
        End If
    
        ' Remove extension if requested: everything from the last ".",
        ' as FSO's GetBaseName ("a.txt.txt" -> "a.txt", "file." -> "file")
        Extension = GetFileExtension(Pth)
        If KeepExtension Or InStr(Pth, ".") = 0 Then
            GetFileName = Pth
        Else
            GetFileName = Left$(Pth, InStrRev(Pth, ".") - 1)
        End If
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    GetFileName = ""
End Function

'=======================================================
' Function: GetFileExtension
' Purpose: Extract file extension from filename
'
' Parameters:
'   FName - Filename or Path
'
' Returns:
'   File extension including dot (e.g., ".docx"); "" when there is none
'
' Usage:
'   GetFileExtension("report.docx")      ' ".docx"
'=======================================================
Function GetFileExtension(ByVal FName As String) As String
    Const PROC_NAME As String = "GetFileExtension"

    On Error GoTo ErrorHandler
    
    Dim FSO As Object ', File As Object
    Set FSO = GetFSO
    
    If Not FSO Is Nothing Then
'        Set File = FSO.GetFile(FName)
        GetFileExtension = FSO.GetExtensionName(FName)
        If Len(GetFileExtension) Then GetFileExtension = "." & GetFileExtension
    Else
        ' Validate input
        If Len(Trim$(FName)) = 0 Then
            GetFileExtension = ""
            Exit Function
        End If
    
        ' Extract filename if full Path provided
        If InStr(FName, "\") + InStr(FName, "/") > 0 Then
            FName = GetFileName(FName)
        End If
    
        ' Extract extension; a name ending in "." has none
        If InStr(FName, ".") > 0 Then
            FName = Right$(FName, Len(FName) - InStrRev(FName, ".") + 1)
            If FName = "." Then FName = ""
        Else
            FName = ""
        End If
    
        GetFileExtension = FName
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    GetFileExtension = ""
End Function

'=======================================================
' Function: TrimPath
' Purpose: Remove Path from filename
'
' Parameters:
'   Pth - Full Path
'   Sep - Separator to trim at
'
' Returns:
'   Filename without Path
'
' Usage:
'   name = TrimPath(Pth, "\")            ' internal
'=======================================================
Private Function TrimPath(ByVal Pth As String, ByVal Sep As String) As String
    Dim FSO As Object ', File As Object
    Set FSO = GetFSO
    
    If Not FSO Is Nothing Then
'        Set File = FSO.GetFile(FName)
        TrimPath = FSO.GetFileName(Pth)
    Else
        ' Remove trailing separator
        If Right$(Pth, Len(Sep)) = Sep Then
            Pth = Left$(Pth, Len(Pth) - Len(Sep))
        End If
    
        ' Extract filename
        If Len(Sep) > 0 And InStrRev(Pth, Sep) > 0 Then
            Pth = Right$(Pth, Len(Pth) - InStrRev(Pth, Sep))
        End If
    
        TrimPath = Pth
    End If
End Function

'=======================================================
' Function: GetFileFormat
' Purpose: Get Word file format constant from extension
'
' Parameters:
'   FName - Filename
'
' Returns:
'   WdSaveFormat constant
'
' Usage:
'   doc.SaveAs2 f, GetFileFormat(f)     ' wdFormat for the extension
'=======================================================
Function GetFileFormat(ByVal FName As String) As Long
    Const PROC_NAME As String = "GetFileFormat"

    Dim Ext As String

    On Error GoTo ErrorHandler

    Ext = GetFileExtension(FName)

    Select Case LCase$(Ext)
        Case ".doc": GetFileFormat = 0    ' Word 97-2003 Workbook
        Case ".docm": GetFileFormat = 13  ' Word Macro-Enabled Workbook
        Case ".docx": GetFileFormat = 12  ' Word Workbook
        Case ".dot": GetFileFormat = 1    ' Word 97-2003 Template
        Case ".dotm": GetFileFormat = 15  ' Word Macro-Enabled Template
        Case ".dotx": GetFileFormat = 14  ' Word Template
        Case ".htm", ".html": GetFileFormat = 0
        Case ".mht", ".mhtml": GetFileFormat = 0
        Case ".odt": GetFileFormat = 0
        Case ".pdf": GetFileFormat = 17   ' PDF
        Case ".rtf": GetFileFormat = 0
        Case ".txt": GetFileFormat = 0
        Case ".wps": GetFileFormat = 0
        Case ".xml": GetFileFormat = 11
        Case ".xps": GetFileFormat = 18
        Case Else: GetFileFormat = 12     ' Default to docx
    End Select

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    GetFileFormat = 12 ' Default to docx
End Function

'=======================================================
' FILE DIALOG FUNCTIONS
'=======================================================

'=======================================================
' Function: GetFile
' Purpose: Cross-platform file picker
'
' Parameters:
'   Title - Dialog title
'   InitialFileName - Starting directory
'   MultiSelect - Allow multiple selection
'   FileType - File type filter
'
' Returns:
'   Collection of selected file Paths
'
' Usage:
'   Set files = GetFile("Pick data", , True, ExcelAndCSVFiles)
'   If files.Count Then Debug.Print files(1)
'=======================================================
Function GetFile(Optional Title As String = "Select File", _
    Optional InitialFileName As String = "", _
    Optional MultiSelect As Boolean = False, _
    Optional FileType As FileType = ExcelFiles) As Object
    Const PROC_NAME As String = "GetFile"

    On Error GoTo ErrorHandler

    Set GetFile = New Collection

    #If Mac Then
    Set GetFile = GetFileMAC(Title, InitialFileName, MultiSelect, FileType)
    #Else
    Set GetFile = GetFileWIN(Title, InitialFileName, MultiSelect, FileType)
    #End If

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    Set GetFile = New Collection
End Function
'=======================================================
' Function: GetDomain
' Purpose: Return the scheme and host part of a URL
'
' Parameters:
'   URL - full URL. Required.
'
' Returns:
'   String - e.g. "https://example.com"; "" when the URL has no host part
'
' Usage:
'   GetDomain("https://example.com/a/b")    ' "https://example.com"
'=======================================================
Function GetDomain(ByVal URL As String) As String
    Dim Ss() As String, i As Long
    Const n As Long = 2
    Ss = Split(URL, "/")
    If UBound(Ss) >= n Then
        Do
            GetDomain = GetDomain & "/" & Ss(i)
            i = i + 1
        Loop While i < n + 1
        GetDomain = Right$(GetDomain, Len(GetDomain) - 1)
    End If
    
End Function

'=======================================================
' Function: GetFileWIN
' Purpose: Windows file picker implementation
'
' Parameters:
'   Title - Dialog title
'   InitialFileName - Starting directory
'   MultiSelect - Allow multiple selection
'   FileType - File type filter
'
' Returns:
'   Collection of selected file Paths
'
' Usage:
'   Set GetFile = GetFileWIN(Title, InitialFileName, MultiSelect, FileType)
'=======================================================
Private Function GetFileWIN(Optional Title As String = "Select File", _
    Optional InitialFileName As String = "", _
    Optional MultiSelect As Boolean = False, _
    Optional FileType As FileType = ExcelFiles) As Object
    Const PROC_NAME As String = "GetFileWIN"

    Dim SelectedFormats As String
    Dim SelectedCount As Long
    Dim i As Long

    On Error GoTo ErrorHandler

    LogIt LOG_INFO, PROC_NAME, "Opening file dialog"

    ' Initialize return collection
    Set GetFileWIN = New Collection

    ' Set default initial Path
    If Len(InitialFileName) = 0 Then
        InitialFileName = GetProjectPath()
    End If

    ' Configure and show dialog
    With Application.FileDialog(3) 'msoFileDialogFilePicker
        .Filters.Clear
        .Title = Title
        .InitialFileName = InitialFileName
        .AllowMultiSelect = MultiSelect

        ' Add file type filters
        AddFileFilters .Filters, FileType, SelectedFormats, SelectedCount

        ' Add "All Supported" filter if multiple types
        If SelectedCount > 1 Then
            SelectedFormats = Mid$(SelectedFormats, 3) ' Remove leading "; "
            .Filters.Add "All Supported Files", SelectedFormats, 1
        End If

        ' Show dialog
        If .Show = -1 Then
            ' User clicked OK - collect files
            For i = 1 To .SelectedItems.Count
                GetFileWIN.Add .SelectedItems(i)
                LogIt LOG_INFO, PROC_NAME, "Selected: " & .SelectedItems(i)
            Next i
        Else
            LogIt LOG_INFO, PROC_NAME, "User cancelled"
        End If
    End With

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    Set GetFileWIN = New Collection
End Function

'=======================================================
' Sub: AddFileFilters
' Purpose: Add file type filters to dialog
'
' Parameters:
'   Filters - FileDialogFilters collection (modified)
'   FileType - FileType enum value
'   SelectedFormats - Accumulated format string (output)
'   SelectedCount - Number of filters added (output)
'
' Usage:
'   .Filters.Clear: AddFileFilters .Filters, FileType, fmts, n   ' internal
'=======================================================
Private Sub AddFileFilters(ByRef Filters As Object, _
    ByVal FileType As FileType, _
    ByRef SelectedFormats As String, _
    ByRef SelectedCount As Long)
    ' PowerPoint files
    If EnumCompare(FileType, PPTFiles + AllFiles) Then
        Filters.Add "PowerPoint Files", "*.ppt; *.pptx; *.pptm", 1
        SelectedFormats = SelectedFormats & "; *.ppt; *.pptx; *.pptm"
        SelectedCount = SelectedCount + 1
    End If

    ' PDF files
    If EnumCompare(FileType, PDFFiles + AllFiles) Then
        Filters.Add "PDF Files", "*.pdf", 1
        SelectedFormats = SelectedFormats & "; *.pdf"
        SelectedCount = SelectedCount + 1
    End If

    ' Word files
    If EnumCompare(FileType, WordFiles + AllFiles) Then
        Filters.Add "Word Files", "*.docx; *.docm; *.doc", 1
        SelectedFormats = SelectedFormats & "; *.docx; *.docm; *.doc"
        SelectedCount = SelectedCount + 1
    End If

    ' CSV files
    If EnumCompare(FileType, CSVFiles + AllFiles) Then
        Filters.Add "CSV Files", "*.csv", 1
        SelectedFormats = SelectedFormats & "; *.csv"
        SelectedCount = SelectedCount + 1
    End If

    ' Text files
    If EnumCompare(FileType, TxtFiles + AllFiles) Then
        Filters.Add "Text Files", "*.txt", 1
        SelectedFormats = SelectedFormats & "; *.txt"
        SelectedCount = SelectedCount + 1
    End If

    ' Excel files
    If EnumCompare(FileType, ExcelFiles + AllFiles) Then
        Filters.Add "Excel Files", "*.xlsx; *.xlsm; *.xls; *.xlsb", 1
        SelectedFormats = SelectedFormats & "; *.xlsx; *.xlsm; *.xls; *.xlsb"
        SelectedCount = SelectedCount + 1
    End If

    ' Excel and CSV combined
    If EnumCompare(FileType, ExcelAndCSVFiles + AllFiles) Then
        Filters.Add "Excel & CSV Files", "*.xlsx; *.xlsm; *.xls; *.xlsb; *.csv", 1
        SelectedFormats = SelectedFormats & "; *.xlsx; *.xlsm; *.xls; *.xlsb; *.csv"
        SelectedCount = SelectedCount + 1
    End If

    ' All files
    If EnumCompare(FileType, AllFiles) Then
        Filters.Add "All Files", "*.*", 1
        SelectedCount = -1 ' Flag for "All files"
    End If
End Sub

'=======================================================
' ADDITIONAL HELPER FUNCTIONS
'=======================================================

'=======================================================
' Function: IsEmptyFolder
' Purpose: Check whether a folder has nothing in it
'
' Description:
'   Asks shlwapi's PathIsDirectoryEmptyW, which looks at files and
'   subfolders alike. The older recursive FSO version is kept below the
'   call, commented out.
'
' Parameters:
'   FoName - folder path. Default "".
'
' Returns:
'   Boolean - True when the folder is EMPTY; False when it holds anything,
'             does not exist, or on error
'
' Usage:
'   If IsEmptyFolder(p) Then DeleteFolder p
'=======================================================
Function IsEmptyFolder(Optional ByVal FoName As String = "") As Boolean
    Const PROC_NAME As String = "Not IsEmptyFolder"
    On Error GoTo ErrorHandler
    IsEmptyFolder = (PathIsDirectoryEmptyW(StrPtr(FoName)) <> 0)
    'If Right$(path, 1) <> "\" Then path = path & "\"
'    s = Dir$(path & "*", vbDirectory Or vbHidden Or vbSystem Or vbReadOnly)
'    Do While Len(s) > 0
'        If s <> "." And s <> ".." Then Exit Function   ' found something
'        s = Dir$
'    Loop
'    IsEmptyFolder = True
'    Dim Folder As Object
'    Dim SubFolder As Object
'    Dim FSO As Object
'
'
'    ' Default to current directory
'    If Len(FoName) = 0 Then
'        FoName = CurDir$
'    End If
'
'    ' Ensure trailing separator
'    If Right$(FoName, 1) <> PthSep Then
'        FoName = FoName & PthSep
'    End If
'
'    Set FSO = GetFSO()
'
'    If FSO Is Nothing Then
'        IsEmptyFolder = False
'        Exit Function
'    End If
'
'    Set Folder = FSO.GetFolder(FoName)
'
'    ' Check for files in this folder
'    IsEmptyFolder = (FSO.GetFolder(Folder).Files.Count = 0)
'
'    If Not IsEmptyFolder Then Exit Function
'
'    ' Check subfolders recursively
'    For Each SubFolder In FSO.GetFolder(Folder).SubFolders
'        IsEmptyFolder = IsEmptyFolder(SubFolder.path)
'        If Not IsEmptyFolder Then Exit Function
'    Next
    
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    IsEmptyFolder = False
End Function
'=======================================================
' Function: IsFileInFolder
' Purpose: True when a folder holds at least one file at any depth
'
' Description:
'   Looks at the folder's own files first, then recurses into each
'   subfolder and stops at the first file found. A tree of empty
'   subfolders answers False. Any error is logged and answers False.
'
' Parameters:
'   FoName - folder path. Default: the current directory (CurDir$).
'
' Returns:
'   Boolean - True if any file exists in the folder or below it
'
' Usage:
'   If Not IsFileInFolder(p) Then DeleteFolder p
'=======================================================
Function IsFileInFolder(Optional ByVal FoName As String = "") As Boolean
    Const PROC_NAME As String = "IsFileInFolder"

    Dim Folder As Object
    Dim SubFolder As Object
    Dim FSO As Object

    On Error GoTo ErrorHandler

    ' Default to current directory
    If Len(FoName) = 0 Then
        FoName = CurDir$
    End If

    ' Ensure trailing separator
    If Right$(FoName, 1) <> PthSep Then
        FoName = FoName & PthSep
    End If

    Set FSO = GetFSO()

    If FSO Is Nothing Then
        IsFileInFolder = False
        Exit Function
    End If

    Set Folder = FSO.GetFolder(FoName)

    ' Check for files in this folder
    IsFileInFolder = (FSO.GetFolder(Folder).Files.Count > 0)

    If IsFileInFolder Then Exit Function

    ' Check subfolders recursively
    For Each SubFolder In FSO.GetFolder(Folder).SubFolders
        IsFileInFolder = IsFileInFolder(SubFolder.Path)
        If IsFileInFolder Then Exit Function
    Next

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    IsFileInFolder = False
End Function
'=======================================================
' Function: GetFolderContentsCount
' Purpose: Count the files and subfolders under a folder, recursively
'
' Parameters:
'   FolderPath - folder to count. Required.
'
' Returns:
'   Long - number of files and folders found (GetFolderContents' array is
'          1-based, so its UBound is the count; 0 when empty)
'
' Usage:
'   n = GetFolderContentsCount("C:\Data")
'=======================================================
Function GetFolderContentsCount(FolderPath As String) As Long
    GetFolderContentsCount = UBound(GetFolderContents(FolderPath))
End Function

'=======================================================
' Function: IsWritable
' Purpose: Check if directory is writable
'
' Parameters:
'   Pth - Directory Path
'
' Returns:
'   True if directory is writable
'
' Usage:
'   If Not IsWritable(outDir) Then MsgBox "Cannot write to " & outDir
'=======================================================
Function IsWritable(ByVal Pth As String) As Boolean
    Const PROC_NAME As String = "IsWritable"

    Dim No As Long
    Dim TestFile As String

    On Error GoTo ErrorHandler

    ' Create directory if doesn't exist
    CreateDir (Pth)

    ' Get test filename
    TestFile = GetAValidFileName(Pth & "\Temp.txt")

    ' Try to create file
    No = FreeFile
    Open TestFile For Output As #No
    Close #No

    ' Delete test file
    Kill TestFile

    IsWritable = True
    LogIt LOG_INFO, PROC_NAME, "Directory is writable: " & Pth
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (Path: " & Pth & ")"

    ' Resume ends the handler: On Error Resume Next traps nothing inside it,
    ' and Kill fails when the test file was never made
    Resume CleanUp

CleanUp:
    On Error Resume Next
    Close #No
    Kill TestFile

    IsWritable = False
End Function

'=======================================================
' Function: GetAValidFileName
' Purpose: Get valid filename, incrementing if exists
'
' Parameters:
'   FName - Base filename
'   NewFName - New filename (optional)
'   NewExtension - New extension (optional)
'   Suffix - Suffix to add (optional)
'   Prefix - Prefix to add (optional)
'
' Returns:
'   Valid filename that doesn't exist
'
' Usage:
'   f = GetAValidFileName("C:\Out\Report.xlsx")        ' Report (2).xlsx if taken
'   f = GetAValidFileName(src, "Backup", ".bak", "_v1")   ' Backup_v1.bak
'=======================================================
Function GetAValidFileName(ByVal FName As String, _
    Optional ByVal NewFName As String = "", _
    Optional NewExtension As String = "", _
    Optional Suffix As String = "", _
    Optional Prefix As String = "") As String
    Const PROC_NAME As String = "GetAValidFileName"

    Dim Extension As String, path As String
    Dim FSO As Object
    Dim n As Long

    On Error GoTo ErrorHandler
    ' Normalize Path separators
    FName = Replace(FName, PthSep & PthSep, PthSep)
    NewFName = Replace(NewFName, PthSep & PthSep, PthSep)
    
    NewFName = GetFileName(IIf(Len(NewFName), NewFName, FName), False, , Extension, path)
    
    ' Determine extension
    If Len(NewExtension) = 0 Then NewExtension = Extension
    
    ' Remove existing number suffix
    Do
        If NewFName Like "*)" Then n = InStrRev(NewFName, "(") + 1 Else Exit Do
        If IsNumeric(Mid$(NewFName, n, Len(NewFName) - n)) Then
            NewFName = Trim$(Left$(NewFName, n - 2))
        Else
            Exit Do
        End If
    Loop
    GetFileName FName, False, , Extension, path
    If Len(NewExtension) = 0 Then NewExtension = Extension
    If Left$(NewExtension, 1) <> "." And Len(NewExtension) > 0 Then NewExtension = "." & NewExtension

    ' Build new filename
    FName = path & PthSep & Prefix & IIf(Len(NewFName), NewFName, FName) & Suffix


    GetAValidFileName = FName & NewExtension
    ' Create Parent directory if needed
    CreateDir GetParentDir(GetAValidFileName)


    ' Find next available number
    n = 2
    Set FSO = GetFSO
    Do While FSO.FileExists(GetAValidFileName)
        GetAValidFileName = FName & " (" & n & ")" & NewExtension
        n = n + 1
    Loop
'    GetAValidFileName = GetAValidFileName & NewExtension
    LogIt LOG_INFO, PROC_NAME, "Valid filename: " & GetAValidFileName
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description

    ' Cleanup
    On Error Resume Next

    GetAValidFileName = ""
End Function
'=======================================================
' Function: GetFileSize
' Purpose: The size of a file, in bytes
'
' Description:
'   Through Scripting.FileSystemObject, so a file over 2 GB is measured
'   too (VBA's FileLen returns a Long).
'
' Parameters:
'   FName - full path of the file. Required.
'
' Returns:
'   Double - the size in bytes; -1 when FName is not an existing file
'            (a folder included) or the size cannot be read (logged)
'
' Usage:
'   Bytes = GetFileSize("C:\Data\Big.csv")
'   If GetFileSize(f) < 0 Then Debug.Print "no such file"
'=======================================================
Function GetFileSize(ByVal FName As String) As Double
    Const PROC_NAME As String = "GetFileSize"
    Dim FSO As Object

    GetFileSize = -1
    On Error GoTo ErrorHandler
    Set FSO = GetFSO
    If FSO Is Nothing Then Exit Function
    If Not FSO.FileExists(FName) Then Exit Function
    GetFileSize = CDbl(FSO.GetFile(FName).Size)
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & " (File: " & FName & ")"
    GetFileSize = -1
End Function
'=======================================================
' Function: FormatFileSize
' Purpose: A size in bytes as text with a unit: "1.25 MB"
'
' Description:
'   Divides by 1024 until the whole part is under 1000, so 1000 to 1023
'   bytes read "0.98 KB". Two decimals, with the thousands and decimal
'   separators of the regional settings. Units: Bytes, KB, MB, GB, TB,
'   PB, EB, ZB, YB (anything larger stays in YB).
'
' Parameters:
'   FileSize - the size in bytes, any numeric type. Required.
'
' Returns:
'   String - the formatted size; "" when FileSize is negative (as
'            GetFileSize's -1) or not a number
'
' Usage:
'   Debug.Print FormatFileSize(1310720)             ' 1.25 MB
'   Debug.Print FormatFileSize(GetFileSize(f))
'=======================================================
Function FormatFileSize(ByVal FileSize As Variant) As String
    Const MAX_UNIT As Long = 8
    Dim Unit As Long
    Dim Suffix As String
    Dim Result As Double

    If Not IsNumeric(FileSize) Then Exit Function
    On Error GoTo NotANumber
    Result = CDbl(FileSize)
    On Error GoTo 0
    If Result < 0 Then Exit Function

    Do Until Int(Result) < 1000 Or Unit = MAX_UNIT
        Unit = Unit + 1
        Result = Result / 1024
    Loop
    Select Case Unit
    Case 0: Suffix = "Bytes"
    Case 1: Suffix = "KB"
    Case 2: Suffix = "MB"
    Case 3: Suffix = "GB"
    Case 4: Suffix = "TB"
    Case 5: Suffix = "PB"
    Case 6: Suffix = "EB"
    Case 7: Suffix = "ZB"
    Case Else: Suffix = "YB"
    End Select
    FormatFileSize = Format$(Round(Result, 2), "#,##0.00") & " " & Suffix
NotANumber:
End Function
'=======================================================
' Function: GetTempFilePath
' Purpose: A free, time-stamped file path under %TEMP%
'
' Description:
'   Builds %TEMP%\<FName> <yy-mm-dd hh-nn-ss><.Extension> and, when a
'   file or folder of that name exists, adds " (2)", " (3)" and so on
'   until the name is free. Nothing is created: the path is free when
'   it is returned, and a second call in the same second returns the
'   same path until a file is written there.
'
' Parameters:
'   Extension - the extension, with or without the dot; "" for none.
'               Required.
'   FName     - text to start the file name with. Default "" (the
'               time stamp alone).
'
' Returns:
'   String - the full path; "" when TEMP is not set (Mac) or on an
'            error (logged)
'
' Usage:
'   f = GetTempFilePath("csv", "Export")   ' %TEMP%\Export 26-11-17 14-05-09.csv
'   f = GetTempFilePath(".txt")            ' %TEMP%\26-11-17 14-05-09.txt
'=======================================================
Function GetTempFilePath(ByVal Extension As String, Optional ByVal FName As String = "") As String
    Const PROC_NAME As String = "GetTempFilePath"
    Dim FSO As Object
    Dim TempDir As String, Stem As String, Candidate As String
    Dim n As Long

    On Error GoTo ErrorHandler
    TempDir = Environ$("TEMP")
    If Len(TempDir) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "TEMP is not set"
        Exit Function
    End If
    If Right$(TempDir, 1) <> PthSep Then TempDir = TempDir & PthSep
    If Len(Extension) > 0 And Left$(Extension, 1) <> "." Then Extension = "." & Extension
    If Len(FName) > 0 Then FName = FName & " "
    Stem = TempDir & FName & Format$(Now, "yy-mm-dd hh-nn-ss")

    Set FSO = GetFSO
    Candidate = Stem & Extension
    n = 2
    Do While FSO.FileExists(Candidate) Or FSO.FolderExists(Candidate)
        Candidate = Stem & " (" & n & ")" & Extension
        n = n + 1
    Loop
    GetTempFilePath = Candidate
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    GetTempFilePath = ""
End Function
'=======================================================
' MAC-SPECIFIC FUNCTIONS
' (compiled on Mac only; Private since v4.0)
'=======================================================

#If Mac Then

'=======================================================
' Function: GetFileMAC
' Purpose: Mac file picker, compiled on Mac only
'
' Description:
'   Runs AppleScript's "choose file" (MACChooseScript) through MacScript. An
'   error goes to the caller, which logs it; Cancel is not an error.
'
' Parameters:
'   Title           - text shown in the dialog. Required.
'   InitialFileName - folder to start in; "" for the desktop. Required.
'   MultiSelect     - True to allow several files. Required.
'   FileType        - FileType filter, through MACFileFormat. Required.
'
' Returns:
'   Collection - the chosen files' POSIX paths; empty after Cancel
'
' Usage:
'   Set GetFile = GetFileMAC(Title, InitialFileName, MultiSelect, FileType)
'=======================================================
Private Function GetFileMAC(ByVal Title As String, ByVal InitialFileName As String, _
    ByVal MultiSelect As Boolean, ByVal FileType As FileType) As Collection
    Const PROC_NAME As String = "GetFileMAC"
    Dim Picked As Collection
    Dim Options As String, Utis As String
    Dim Lines() As String
    Dim i As Long

    LogIt LOG_INFO, PROC_NAME, "Opening file dialog"
    Utis = MACFileFormat(FileType)
    If Len(Utis) > 0 Then Options = " of type " & Utis
    Options = Options & " multiple selections allowed " & IIf(MultiSelect, "true", "false")

    Set Picked = New Collection
    Lines = Split(MacScript(MACChooseScript("choose file", Title, InitialFileName, Options)), vbLf)
    For i = LBound(Lines) To UBound(Lines)
        If Len(Lines(i)) > 0 Then Picked.Add Lines(i)
    Next i
    LogIt LOG_INFO, PROC_NAME, Picked.Count & " file(s) selected"
    Set GetFileMAC = Picked
End Function

'=======================================================
' Function: MACChooseScript
' Purpose: The AppleScript that shows a picker and returns the chosen paths, Mac only
'
' Description:
'   One script for files and folders, and for one item or several: the answer
'   is turned into a list and each item's POSIX path goes on its own line.
'   Cancel (error -128) returns "". Written from Apple's AppleScript Language
'   Guide ("choose file", "choose folder").
'
' Parameters:
'   Command - "choose file" or "choose folder". Required.
'   Prompt  - text shown in the dialog. Required.
'   StartIn - folder to start in, POSIX or HFS. "" or one that does not exist
'             means the desktop. Required.
'   Options - further parameters of the command, each with a space in front.
'             Required, "" for none.
'
' Returns:
'   String - the script, for MacScript
'
' Usage:
'   Paths = MacScript(MACChooseScript("choose folder", Title, "", ""))
'=======================================================
Private Function MACChooseScript(ByVal Command As String, ByVal Prompt As String, _
    ByVal StartIn As String, ByVal Options As String) As String
    Dim Script As String

    Script = "set startPlace to path to desktop folder"
    If Len(StartIn) > 0 Then
        Script = Script & vbNewLine & "try" & vbNewLine & _
            "set startPlace to (POSIX file " & MACText(MACAliasToPath(StartIn)) & ") as alias" & vbNewLine & _
            "end try"
    End If
    Script = Script & vbNewLine & "try" & vbNewLine & _
        "set theAnswer to " & Command & " with prompt " & MACText(Prompt) & _
        " default location startPlace invisibles false" & Options & vbNewLine & _
        "on error number -128" & vbNewLine & _
        "return """"" & vbNewLine & _
        "end try" & vbNewLine
    MACChooseScript = Script & "set thePaths to """"" & vbNewLine & _
        "repeat with oneItem in (theAnswer as list)" & vbNewLine & _
        "set thePaths to thePaths & POSIX path of (contents of oneItem) & linefeed" & vbNewLine & _
        "end repeat" & vbNewLine & _
        "return thePaths"
End Function

'=======================================================
' Function: MACText
' Purpose: Text as an AppleScript string literal, quotes included, Mac only
'
' Parameters:
'   Text - any text. Required.
'
' Returns:
'   String - e.g. "Pick \"A\"", with its line breaks as \n
'
' Usage:
'   Script = "display dialog " & MACText(Message)
'=======================================================
Private Function MACText(ByVal Text As String) As String
    Text = Replace(Replace(Text, "\", "\\"), """", "\""")
    Text = Replace(Replace(Replace(Text, vbCrLf, vbLf), vbCr, vbLf), vbLf, "\n")
    MACText = """" & Text & """"
End Function

'=======================================================
' Function: MACFileFormat
' Purpose: Map FileType flags to Mac uniform type identifiers, Mac only
'
' Description:
'   Every flag set adds its types, so ExcelFiles + PDFFiles lists both.
'   AllFiles returns "", which GetFileMAC reads as no filter.
'
' Parameters:
'   FileType - FileType flags. Required.
'
' Returns:
'   String - an AppleScript list, e.g. {"com.adobe.pdf"}; "" for
'            AllFiles or no known flag
'
' Usage:
'   fmt = MACFileFormat(ExcelFiles + CSVFiles)
'=======================================================
Private Function MACFileFormat(FileType As FileType) As String
    Dim Utis As String

    If EnumCompare(FileType, AllFiles) Then Exit Function
    If EnumCompare(FileType, ExcelFiles + ExcelAndCSVFiles) Then
        Utis = Utis & ",""com.microsoft.Excel.xls""" & _
            ",""org.openxmlformats.spreadsheetml.sheet""" & _
            ",""org.openxmlformats.spreadsheetml.sheet.macroenabled""" & _
            ",""com.microsoft.Excel.sheet.binary.macroenabled"""
    End If
    If EnumCompare(FileType, CSVFiles + ExcelAndCSVFiles) Then
        Utis = Utis & ",""public.comma-separated-values-text"""
    End If
    If EnumCompare(FileType, WordFiles) Then
        Utis = Utis & ",""com.microsoft.word.doc""" & _
            ",""org.openxmlformats.wordprocessingml.document""" & _
            ",""org.openxmlformats.wordprocessingml.document.macroenabled"""
    End If
    If EnumCompare(FileType, PDFFiles) Then
        Utis = Utis & ",""com.adobe.pdf"""
    End If
    If EnumCompare(FileType, PPTFiles) Then
        Utis = Utis & ",""com.microsoft.powerpoint.ppt""" & _
            ",""org.openxmlformats.presentationml.presentation""" & _
            ",""org.openxmlformats.presentationml.presentation.macroenabled"""
    End If
    If EnumCompare(FileType, TxtFiles) Then
        Utis = Utis & ",""public.plain-text"""
    End If
    If Len(Utis) > 0 Then MACFileFormat = "{" & Mid$(Utis, 2) & "}"
End Function

'=======================================================
' Function: MACAliasToPath
' Purpose: The POSIX path of an HFS path or alias (MacScript), Mac only
'
' Description:
'   A path that is already POSIX (starts with "/", or has no ":") comes
'   back unchanged, as does any path MacScript cannot convert.
'
' Parameters:
'   Alias - HFS path, e.g. "Macintosh HD:Users:me:a.xlsx". Required.
'
' Returns:
'   String - e.g. "/Users/me/a.xlsx", or Alias
'
' Usage:
'   Directory = MACAliasToPath(Directory)
'=======================================================
Private Function MACAliasToPath(Alias As String) As String
    MACAliasToPath = Alias
    If Left$(Alias, 1) = "/" Or InStr(Alias, ":") = 0 Then Exit Function
    On Error Resume Next
    MACAliasToPath = MacScript("return POSIX path of """ & Replace(Alias, """", "\""") & """")
    If Err.Number <> 0 Then MACAliasToPath = Alias
    On Error GoTo 0
End Function

#End If

'=======================================================
' FOLDER SELECTION
'=======================================================

'=======================================================
' Function: SelectFolder
' Purpose: Let the user pick a folder
'
' Description:
'   Windows uses the Office folder picker; Mac uses AppleScript's
'   "choose folder".
'
' Parameters:
'   Title             - dialog title. Default "Select Folder".
'   InitialFolderName - folder to start in. Default "" (Office's choice;
'                       the desktop on Mac).
'
' Returns:
'   String - the chosen folder with a trailing separator; "" if cancelled
'
' Usage:
'   p = SelectFolder("Where should the reports go?")
'   If Len(p) = 0 Then Exit Sub
'=======================================================
Function SelectFolder(Optional Title As String = "Select Folder", _
    Optional InitialFolderName As String = "") As String
    Const PROC_NAME As String = "SelectFolder"

    Dim FName As String

    On Error GoTo ErrorHandler

    LogIt LOG_INFO, PROC_NAME, "Opening folder dialog"

    #If Mac Then
    ' Mac implementation: a folder's POSIX path ends in "/"
    FName = MacScript(MACChooseScript("choose folder", Title, InitialFolderName, ""))
    SelectFolder = Replace(FName, vbLf, "")
    If Len(SelectFolder) = 0 Then LogIt LOG_INFO, PROC_NAME, "User cancelled"
    #Else
    ' Windows implementation
    With Application.FileDialog(4) 'msoFileDialogFolderPicker
        .Title = Title
        .InitialFileName = InitialFolderName

        If .Show = -1 Then
            FName = .SelectedItems(1) & PthSep
            SelectFolder = FName
            LogIt LOG_INFO, PROC_NAME, "Selected: " & FName
        Else
            LogIt LOG_INFO, PROC_NAME, "User cancelled"
            SelectFolder = ""
        End If
    End With
    #End If

    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    SelectFolder = ""
End Function

'=======================================================
' SHORTCUT CREATION
'=======================================================

'=======================================================
' Sub: CreateShortcut
' Purpose: Create a Windows .lnk shortcut to a file or folder
'
' Parameters:
'   OfWhat  - the target the shortcut points at. Required.
'   ToWhere - folder to put the shortcut in. Required.
'
' Usage:
'   CreateShortcut ThisWorkbook.FullName, Environ("USERPROFILE") & "\Desktop"
'=======================================================
Sub CreateShortcut(ByVal OfWhat As String, ByVal ToWhere As String)
    Const PROC_NAME As String = "CreateShortcut"

    Dim FName As String

    On Error GoTo ErrorHandler

    ' Validate inputs
    If Len(Trim$(OfWhat)) = 0 Or Len(Trim$(ToWhere)) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Invalid input parameters"
        Exit Sub
    End If

    FName = GetFileName(OfWhat)

    ' Ensure trailing backslash
    If Right$(ToWhere, 1) <> "\" Then
        ToWhere = ToWhere & "\"
    End If

    ' Create shortcut
    With CreateObject("WScript.Shell").CreateShortcut(ToWhere & FName & ".lnk")
        .TargetPath = OfWhat
        .Description = "Shortcut to " & FName
        .Save
    End With

    LogIt LOG_INFO, PROC_NAME, "Created shortcut: " & ToWhere & FName & ".lnk"
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: CopyFile
' Purpose: Copy or move one file, creating the destination folder
'
' Description:
'   Without Overwrite, an existing destination is kept and the file goes
'   in under the next free "(n)" name (GetAValidFileName).
'
' Parameters:
'   SFile     - source file. Required.
'   DFile     - destination file path. Required.
'   MoveMode  - True to move instead of copy. Default False.
'   Overwrite - True to replace an existing destination. Default False.
'
' Usage:
'   CopyFile "C:\a\x.xlsx", "D:\b\x.xlsx"          ' x (2).xlsx if taken
'   CopyFile src, dst, True, True                    ' move, replacing dst
'=======================================================
Sub CopyFile(SFile As String, DFile As String, Optional MoveMode As Boolean = False, Optional Overwrite As Boolean = False)
    Dim FSO As Object
    Dim DDir As String

    DDir = GetParentDir(DFile)
    CreateDir DDir
    Set FSO = GetFSO
    If Overwrite Then
        If FSO.FileExists(DFile) Then FSO.DeleteFile DFile
    Else
        DFile = GetAValidFileName(DFile)
    End If
    If MoveMode Then
        FSO.MoveFile SFile, DFile
    Else
        FSO.CopyFile SFile, DFile
    End If
End Sub

'=======================================================
' Sub: CopyAll
' Purpose: Copy or move files and folders
'
' Description:
'   Each source goes to every destination listed against it: copied to
'   all but the last, and to the last one moved when MoveMode is True.
'   A folder whose name already exists at a destination is merged into
'   it (MrgFoldersRnmFiles), a clashing file taking the next free "(n)"
'   name; a file always goes in under a free name (GetAValidFileName).
'   A failure is logged and skips only that source / destination pair;
'   a source that does not exist is logged as a warning.
'
' Parameters:
'   Srcs     - 1D array of source paths. A Range also works: Srcs(i)
'              reads its i-th cell, so index Destins to match. Required.
'   Destins  - 1D array of destinations, one entry per source; several
'              destinations for one source are separated by ", " (comma
'              and space). An empty entry skips its source. Required.
'   MoveMode - True to move to the last destination, False to copy.
'              Default False.
'
' Usage:
'   CopyAll Array("C:\a.txt"), Array("D:\x, E:\y")    ' one source, two targets
'   CopyAll srcs, dests, True                           ' move instead of copy
'=======================================================
Sub CopyAll(Srcs As Variant, Destins As Variant, Optional MoveMode As Boolean = False)
    Const PROC_NAME As String = "CopyAll"
    Dim FSO As Object
    Dim DLocs() As String
    Dim Src As String, Target As String
    Dim MoveNow As Boolean
    Dim i As Long, n As Long

    Set FSO = GetFSO
    For i = LBound(Destins) To UBound(Destins)
        If Len(Destins(i)) > 0 Then
            Src = CStr(Srcs(i))                  ' an array element, or a Range cell's value
            If Right$(Src, 1) = "\" Then Src = Left$(Src, Len(Src) - 1)
            DLocs = Split(Destins(i), ", ")
            For n = LBound(DLocs) To UBound(DLocs)
                MoveNow = MoveMode And (n = UBound(DLocs))
                If Right$(DLocs(n), 1) <> "\" Then DLocs(n) = DLocs(n) & "\"
                On Error GoTo ItemFailed
                If FSO.FolderExists(Src) Then
                    Target = DLocs(n) & GetFileName(Src)
                    If FSO.FolderExists(Target) Then
                        MrgFoldersRnmFiles Src, Target, MoveNow     ' merge, "(n)" on clashes
                    ElseIf MoveNow Then
                        FSO.MoveFolder Src, DLocs(n)
                    Else
                        FSO.CopyFolder Src, DLocs(n)
                    End If
                ElseIf FSO.FileExists(Src) Then
                    Target = GetAValidFileName(DLocs(n) & GetFileName(Src))
                    If MoveNow Then FSO.MoveFile Src, Target Else FSO.CopyFile Src, Target
                Else
                    LogIt LOG_WARNING, PROC_NAME, "Source not found: " & Src
                End If
NextTarget:
                On Error GoTo 0
            Next n
        End If
    Next i
    Exit Sub

ItemFailed:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & " on " & Src & _
        " -> " & DLocs(n) & ": " & Err.Description
    Resume NextTarget
End Sub

'Private Const MODULE_NAME As String = "ModFolderOperations" ' Change to your actual module name

'=======================================================
' Sub: MrgFoldersRnmFiles
' Purpose: Merge one folder tree into another, renaming clashing files
'
' Description:
'   Files are copied or moved one by one (ProcessFile), taking a "(n)"
'   name when the target already has one. A subfolder missing from the
'   target is copied or moved whole; one that exists is merged
'   recursively. In move mode the emptied source folder is deleted.
'
' Parameters:
'   Source   - folder to merge from. Required.
'   Dest     - folder to merge into. Required.
'   MoveMode - True to move, False to copy. Required.
'
' Usage:
'   MrgFoldersRnmFiles Src, Target, MoveNow   ' internal, CopyAll
'=======================================================
Private Sub MrgFoldersRnmFiles(ByVal Source As String, ByVal Dest As String, ByVal MoveMode As Boolean)
    Const PROC_NAME As String = "MrgFoldersRnmFiles"
    Dim FSO As Object
    Set FSO = GetFSO
    
    ' Ensure trailing backslashes
    If Right(Source, 1) <> "\" Then Source = Source & "\"
    If Right(Dest, 1) <> "\" Then Dest = Dest & "\"
    
    LogIt LOG_INFO, PROC_NAME, "Starting operation. Source: " & Source & " | Dest: " & Dest & " | MoveMode: " & MoveMode
    
    ' 1. Handle files in the current source folder
    Dim SrcFile As Object
    For Each SrcFile In FSO.GetFolder(Source).Files
        ProcessFile SrcFile.path, Dest, MoveMode
    Next SrcFile
    
    ' 2. Handle subfolders recursively
    Dim SubFold As Object
    For Each SubFold In FSO.GetFolder(Source).SubFolders
        Dim TargetSubPath As String
        TargetSubPath = Dest & SubFold.Name & "\"
        
        If FSO.FolderExists(TargetSubPath) Then
            LogIt LOG_INFO, PROC_NAME, "Target subfolder exists. Recursing into: " & SubFold.Name
            MrgFoldersRnmFiles SubFold.path & "\", TargetSubPath, MoveMode
        Else
            ' Move or copy the entire folder if target does not exist
            ' No trailing separator: FSO reads "X\" as an existing folder to
            ' copy into, and raises 76 when X is not there yet
            If MoveMode Then
                LogIt LOG_INFO, PROC_NAME, "Moving entire folder: " & SubFold.path & " -> " & TargetSubPath
                FSO.MoveFolder SubFold.path, Dest & SubFold.Name
            Else
                LogIt LOG_INFO, PROC_NAME, "Copying entire folder: " & SubFold.path & " -> " & TargetSubPath
                FSO.CopyFolder SubFold.path, Dest & SubFold.Name
            End If
        End If
    Next SubFold
    
    ' 3. Clean up the source folder if moving
    If MoveMode Then
        On Error Resume Next
        LogIt LOG_INFO, PROC_NAME, "Cleaning up source directory: " & Source
        FSO.DeleteFolder Left$(Source, Len(Source) - 1), True   ' FSO refuses a trailing separator
        If Err.Number <> 0 Then
            LogIt LOG_WARNING, PROC_NAME, "Could not delete source directory: " & Source & " (Error: " & Err.Description & ")"
        End If
        On Error GoTo 0
    End If
End Sub

'=======================================================
' Sub: ProcessFile
' Purpose: Copy or move one file into a folder under a free name
'
' Parameters:
'   FName    - full path of the file. Required.
'   DestDir  - folder to put it in. Required.
'   MoveMode - True to move, False to copy. Required.
'
' Usage:
'   ProcessFile SrcFile.path, Dest, MoveMode      ' internal
'=======================================================
Private Sub ProcessFile(ByVal FName As String, ByVal DestDir As String, ByVal MoveMode As Boolean)
    Const PROC_NAME As String = "ProcessFile"
    Dim FSO As Object: Set FSO = GetFSO
    Dim FinalPath As String: FinalPath = GetAValidFileName(DestDir & FSO.GetFileName(FName))
    Dim WasRenamed As Boolean: WasRenamed = FSO.GetFileName(FName) <> FSO.GetFileName(FinalPath)
    
    ' Execute transfer and log
    Dim ActionWord As String
    
    On Error Resume Next
    If MoveMode Then
        FSO.MoveFile FName, FinalPath
        ActionWord = "Moved"
    Else
        FSO.CopyFile FName, FinalPath
        ActionWord = "Copied"
    End If
    
    If Err.Number = 0 Then
        If WasRenamed Then
            LogIt LOG_INFO, PROC_NAME, ActionWord & " file with renaming: " & FName & " -> " & FinalPath
        Else
            LogIt LOG_INFO, PROC_NAME, ActionWord & " file: " & FName & " -> " & FinalPath
        End If
    Else
        LogIt LOG_ERROR, PROC_NAME, "Failed to " & LCase(ActionWord) & " file: " & FName & " (Error: " & Err.Description & ")"
    End If
    On Error GoTo 0
End Sub

'=======================================================
' Function: GetFolderContents
' Purpose: List the files and/or subfolders under a folder, recursively
'
' Description:
'   Each folder's files come first, then each subfolder followed by
'   its own contents. Subfolders are walked for every SearchType -
'   with esFiles they are searched but not listed - down to Levels.
'
'   The walk goes through Tools_FileSystem.ListFolder (FindFirstFileW),
'   one folder at a time, so names outside the ANSI code page come back
'   intact and paths longer than 259 characters are returned too -
'   though FSO and VBA's own statements cannot open those. Junctions
'   and symbolic links are listed but not walked into.
'
' Parameters:
'   path              - folder to list. Required.
'   SearchType        - esAll, esFiles or esFolders. Default esAll.
'   CollectedElements - collection to add to; used by the recursion.
'                       Optional.
'   Levels            - how many folder levels to gather: 1 is path
'                       itself only, 2 adds its subfolders, and so on;
'                       0 (or less) means all levels. Default 0.
'   OnProgress        - name of a procedure in the calling project, called
'                       after each folder is read (see Notify): Done = items
'                       listed so far, Total = 0 (not known), Item = the
'                       folder. A Function returning True stops the walk,
'                       and the items listed so far are returned. Optional.
'
' Returns:
'   Variant - array of full paths (CollToArr of the collection)
'
' Usage:
'   For Each p In GetFolderContents("C:\Data"): Debug.Print p: Next
'   files = GetFolderContents("C:\Data", esFiles, , 1)   ' top level only
'   all = GetFolderContents(Root, , , , "Module1.ShowProgress")
'=======================================================
Function GetFolderContents(path As String, Optional SearchType As SearchType = esAll, _
    Optional ByRef CollectedElements As Collection, Optional ByVal Levels As Long = 0, _
    Optional ByVal OnProgress As String = "") As Variant
    Dim Coll As Collection
    If CollectedElements Is Nothing Then
        Set Coll = New Collection
    Else
        Set Coll = CollectedElements
    End If
    CollectContents path, SearchType, Coll, Levels, OnProgress
    GetFolderContents = CollToArr(Coll)
End Function
'=======================================================
' Function: Notify
' Purpose: Report progress to the calling project's procedure
'
' Description:
'   Calls OnProgress through Application.Run with (Done, Total, Item), so
'   this module needs nothing from the project and works in any host. A
'   Sub works; a Function returning True asks the caller to stop. A
'   callback that cannot be run (missing, wrong arguments) is logged once
'   and not called again. An error raised INSIDE the callback does not
'   come back here: VBA shows its error box (tested 26-10-13) - a callback
'   handles its own errors.
'
' Parameters:
'   OnProgress - procedure name ("Module1.ShowProgress"); "" = no report
'   Done       - items done so far
'   Total      - items in all, or 0 when not known yet
'   Item       - what is being worked on (a path)
'
' Returns:
'   Boolean - True when the callback asked to stop
'
' Usage:
'   If Notify(OnProgress, i, n, s) Then Exit For   ' internal
'=======================================================
Private Function Notify(ByVal OnProgress As String, ByVal Done As Long, _
    ByVal Total As Long, ByVal Item As String) As Boolean
    Const PROC_NAME As String = "Notify"
    Dim Answer As Variant
    If Len(OnProgress) = 0 Then Exit Function
    If OnProgress = m_FailedCallback Then Exit Function
    On Error GoTo Failed
    Answer = Application.Run(OnProgress, Done, Total, Item)
    If VarType(Answer) = vbBoolean Then Notify = Answer
    Exit Function
Failed:
    m_FailedCallback = OnProgress
    LogIt LOG_WARNING, PROC_NAME, "Progress callback " & OnProgress & _
        " failed and is no longer called: " & Err.Description
End Function
'=======================================================
' Function: CollectContents
' Purpose: The walk behind GetFolderContents
'
' Description:
'   Lists one folder with ListFolder (no recursion there), adds its
'   files, reports through Notify, then each subfolder followed by that
'   subfolder's contents. Kept apart from GetFolderContents so the
'   collection is turned into an array once, at the end, instead of once
'   per folder.
'
' Parameters:
'   FolderPath - folder to list. Required.
'   SearchType - esAll, esFiles or esFolders. Required.
'   Coll       - collection the full paths are added to. Required.
'   Levels     - levels still to gather; 1 is this folder only, 0 (or
'                less) all of them. Required.
'   OnProgress - progress callback name, "" for none. Required.
'
' Returns:
'   Boolean - True when the callback asked to stop
'
' Usage:
'   CollectContents path, SearchType, Coll, Levels, OnProgress   ' internal
'=======================================================
Private Function CollectContents(ByVal FolderPath As String, ByVal SearchType As SearchType, _
    ByVal Coll As Collection, ByVal Levels As Long, ByVal OnProgress As String) As Boolean
    Dim Items() As FolderItem
    Dim Count As Long, i As Long
    Items = Tools_FileSystem.ListFolder(FolderPath, False, True)
    Count = Tools_FileSystem.ListedCount(Items)
    If SearchType = esAll Or SearchType = esFiles Then
        For i = 0 To Count - 1
            If Not Items(i).IsDirectory Then Coll.Add Items(i).path
        Next
    End If
    If Notify(OnProgress, Coll.Count, 0, FolderPath) Then CollectContents = True: Exit Function
    For i = 0 To Count - 1
        If Items(i).IsDirectory Then
            If SearchType = esAll Or SearchType = esFolders Then Coll.Add Items(i).path
            If Levels <> 1 Then
                If (Items(i).Attributes And Tools_FileSystem.FILE_ATTRIBUTE_REPARSE_POINT) = 0 Then
                    If CollectContents(Items(i).path, SearchType, Coll, _
                        IIf(Levels > 1, Levels - 1, 0), OnProgress) Then
                        CollectContents = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next
End Function
'=======================================================
' Function: FindInFolder
' Purpose: Find files and/or folders by name under a folder, recursively
'
' Description:
'   Walks Root as GetFolderContents does (Tools_FileSystem.ListFolder, so
'   long paths and names outside the ANSI code page are found; junctions
'   and symbolic links are listed but not walked into) and keeps the
'   items whose name - the leaf name, not the path - matches Pattern.
'   Pattern takes the wildcards * (any run of characters) and ? (one
'   character) and nothing else: # and [ ] stand for themselves, as in
'   a Windows file name. Letter case is ignored. Subfolders are searched
'   whatever SearchType says; it only chooses what is returned.
'
' Parameters:
'   Root       - folder to search. Required. Error 76 when it is not an
'                existing folder (raised by ListFolder).
'   Pattern    - name to look for, with or without wildcards:
'                "Report.xlsx", "*.xlsx", "report*". "" finds nothing.
'                Required.
'   SearchType - what to return: esFiles, esFolders or esAll.
'                Default esFiles.
'   Levels     - how many folder levels to search: 1 is Root itself
'                only, 2 adds its subfolders, and so on; 0 (or less)
'                means all levels. Default 0.
'
' Returns:
'   Variant - 1-based String array of full paths (CollToArr): each
'             folder's own matches first, then its subfolders'. Nothing
'             found: one empty element, as CollToArr gives for an empty
'             collection - test Len of the first element.
'
' Usage:
'   Found = FindInFolder("C:\Data", "*.xlsx")              ' every workbook
'   Found = FindInFolder(Root, "Report.xlsx", , 1)         ' in Root itself only
'   Found = FindInFolder(Root, "Backup*", esFolders)       ' folders named Backup...
'   If Len(Found(LBound(Found))) = 0 Then Debug.Print "none"
'=======================================================
Function FindInFolder(ByVal Root As String, ByVal Pattern As String, _
    Optional ByVal SearchType As SearchType = esFiles, _
    Optional ByVal Levels As Long = 0) As Variant
    Dim Coll As Collection

    Set Coll = New Collection
    CollectMatches Root, LikePattern(Pattern), SearchType, Coll, Levels
    FindInFolder = CollToArr(Coll)
End Function
'=======================================================
' Sub: CollectMatches
' Purpose: The walk behind FindInFolder
'
' Description:
'   Lists one folder with ListFolder (no recursion there), adds the
'   items whose name matches, then walks each subfolder that is not a
'   junction or symbolic link.
'
' Parameters:
'   FolderPath - folder to list. Required.
'   Pattern    - a Like pattern, as LikePattern returns it. Required.
'   SearchType - esAll, esFiles or esFolders. Required.
'   Coll       - collection the full paths are added to. Required.
'   Levels     - levels still to search; 1 is this folder only, 0 (or
'                less) all of them. Required.
'
' Usage:
'   CollectMatches Root, LikePattern(Pattern), SearchType, Coll, Levels   ' internal
'=======================================================
Private Sub CollectMatches(ByVal FolderPath As String, ByVal Pattern As String, _
    ByVal SearchType As SearchType, ByVal Coll As Collection, ByVal Levels As Long)
    Dim Items() As FolderItem
    Dim Count As Long, i As Long

    Items = Tools_FileSystem.ListFolder(FolderPath, False, True)
    Count = Tools_FileSystem.ListedCount(Items)
    For i = 0 To Count - 1
        If Items(i).ItemName Like Pattern Then
            If Items(i).IsDirectory Then
                If SearchType <> esFiles Then Coll.Add Items(i).path
            ElseIf SearchType <> esFolders Then
                Coll.Add Items(i).path
            End If
        End If
    Next
    If Levels = 1 Then Exit Sub
    For i = 0 To Count - 1
        If Items(i).IsDirectory Then
            If (Items(i).Attributes And Tools_FileSystem.FILE_ATTRIBUTE_REPARSE_POINT) = 0 Then
                CollectMatches Items(i).path, Pattern, SearchType, Coll, _
                    IIf(Levels > 1, Levels - 1, 0)
            End If
        End If
    Next
End Sub
'=======================================================
' Function: LikePattern
' Purpose: Turn a file-name pattern into one for VBA's Like operator
'
' Description:
'   Like gives # (a digit) and [ ] (a set of characters) a meaning that
'   file-name patterns do not have, and both are legal in file names.
'   Each is wrapped in brackets so it matches itself; * and ? keep
'   their meaning.
'
' Parameters:
'   Pattern - the file-name pattern. Required.
'
' Returns:
'   String - the pattern for Like
'
' Usage:
'   If ItemName Like LikePattern("Report #[1]*") Then   ' internal
'=======================================================
Private Function LikePattern(ByVal Pattern As String) As String
    Pattern = Replace(Pattern, "[", "[[]")     ' first: the next line adds brackets
    Pattern = Replace(Pattern, "#", "[#]")
    LikePattern = Pattern
End Function
'=======================================================
' Function: GetEnvs
' Purpose: The environment variables EncodePath / DecodePath substitute
'
' Returns:
'   Collection - variable names, most specific first
'
' Usage:
'   Set Envs = GetEnvs                  ' internal
'=======================================================
Private Function GetEnvs() As Collection
    Dim Envs As New Collection
    Envs.Add "USERPROFILE"
    Envs.Add "USERNAME"
    Envs.Add "USERDOMAIN"
    Envs.Add "USERDOMAIN_ROAMINGPROFILE"
    Envs.Add "ALLUSERSPROFILE"
    Envs.Add "COMMONPROGRAMFILES"
    Envs.Add "PROGRAMDATA"
    Envs.Add "SYSTEMDRIVE"
    Envs.Add "SYSTEMROOT"
    Envs.Add "HOMEDRIVE"
    Envs.Add "HOMEPATH"
    Envs.Add "PROCESSOR_ARCHITECTURE"
    Envs.Add "PROCESSOR_IDENTIFIER"
    Envs.Add "PROCESSOR_LEVEL"
    Envs.Add "COMSPEC"
    Envs.Add "CMDCMDLINE"
    Envs.Add "Path"
    Envs.Add "PATHEXT"
    Set GetEnvs = Envs
End Function

'=======================================================
' Function: EncodePath
' Purpose: Replace machine-specific parts of a path with %VARIABLES%
'
' Parameters:
'   Pth - path to encode. Required.
'
' Returns:
'   String - e.g. "%USERPROFILE%\Documents\a.xlsx"
'
' Usage:
'   saved = EncodePath(ThisWorkbook.FullName)   ' portable between users
'=======================================================
Function EncodePath(ByVal Pth As String) As String
    Dim EnvVal As String, Envs As Collection, i As Long
    Set Envs = GetEnvs
    EncodePath = Pth
    For i = 1 To Envs.Count
        EnvVal = Environ(Envs(i))
        EncodePath = Replace(EncodePath, EnvVal, "%" & Envs(i) & "%")
    Next
End Function
'=======================================================
' Function: DecodePath
' Purpose: Expand the %VARIABLES% EncodePath put into a path
'
' Parameters:
'   Pth - encoded path. Required.
'
' Returns:
'   String - the path for the current user and machine
'
' Usage:
'   Workbooks.Open DecodePath(saved)
'=======================================================
Function DecodePath(ByVal Pth As String) As String
    Dim EnvVal As String, Envs As Collection, i As Long
    Set Envs = GetEnvs
    DecodePath = Pth
    For i = 1 To Envs.Count
        EnvVal = Environ(Envs(i))
        DecodePath = Replace(DecodePath, "%" & Envs(i) & "%", EnvVal)
    Next
End Function


'===============================================================================
' PATH CONVERSION FUNCTIONS
'===============================================================================

'=======================================================
' Function: ConvertMappedDriveToUNC
' Purpose: Convert a mapped-drive path to its UNC equivalent
'
' Parameters:
'   path - path on a local or mapped drive. Required.
'
' Returns:
'   String - "\\server\share\..." for a mapped drive; otherwise, and on
'            error, the path unchanged
'
' Usage:
'   unc = ConvertMappedDriveToUNC("Z:\Projects\a.xlsx")
'=======================================================
Function ConvertMappedDriveToUNC(ByVal path As String) As String
    On Error GoTo ErrorHandler
    
    Dim FSO As Object
    Dim DriveLetter As String
    Dim ShareName As String
    
    Set FSO = CreateObject("Scripting.FileSystemObject")
    
    ' Extract drive letter from Path
    DriveLetter = GetDriveLetterFromPath(FSO, path)
    
    ' Get the network share name if it's a mapped drive
    ShareName = GetShareNameForDrive(FSO, DriveLetter)
    
    ' Build result Path
    If Len(ShareName) > 0 Then
        ConvertMappedDriveToUNC = ShareName & Mid$(path, Len(DriveLetter) + 1)
    Else
        ConvertMappedDriveToUNC = path
    End If
    
Cleanup:
    Set FSO = Nothing
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "ConvertMappedDriveToUNC", "Error " & Err.Number & ": " & Err.Description
    ConvertMappedDriveToUNC = path  ' Return original Path on error
    Resume Cleanup
End Function

'=======================================================
' Function: GetDriveLetterFromPath
' Purpose: Extract the drive part of a path
'
' Parameters:
'   FSO  - a FileSystemObject. Required.
'   path - the path. Required.
'
' Returns:
'   String - e.g. "C:"; "" on error
'
' Usage:
'   DriveLetter = GetDriveLetterFromPath(FSO, path)   ' internal
'=======================================================
Private Function GetDriveLetterFromPath(ByVal FSO As Object, ByVal path As String) As String
    On Error Resume Next
    GetDriveLetterFromPath = FSO.GetDriveName(FSO.GetAbsolutePathName(path))
End Function

'=======================================================
' Function: GetShareNameForDrive
' Purpose: Get the network share behind a drive letter
'
' Parameters:
'   FSO         - a FileSystemObject. Required.
'   DriveLetter - e.g. "Z:". Required.
'
' Returns:
'   String - e.g. "\\server\share"; "" for a local drive or on error
'
' Usage:
'   ShareName = GetShareNameForDrive(FSO, DriveLetter)   ' internal
'=======================================================
Private Function GetShareNameForDrive(ByVal FSO As Object, ByVal DriveLetter As String) As String
    On Error Resume Next
    GetShareNameForDrive = FSO.GetDrive(DriveLetter).ShareName
End Function
'=======================================================
' Sub: FolderToGhost
' Purpose: Recreate a folder tree with zero-byte placeholder files
'
' Description:
'   Every folder under Src is created under Dest and every file becomes
'   an empty file of the same name - a skeleton for testing or for
'   showing a structure without its data. Folders are told from files
'   with Tools_FileSystem's IsFolder. An empty Src gives an empty Dest.
'
' Parameters:
'   Src        - folder tree to copy. Required.
'   Dest       - where to create the skeleton. Required.
'   OnProgress - name of a procedure in the calling project (see Notify):
'                while Src is listed, Total = 0 and Item = the folder
'                read; while the copy is made, Done / Total count the
'                entries and Item is the source path. A Function
'                returning True stops the copy where it is. Optional.
'
' Usage:
'   FolderToGhost "C:\Clients", "D:\ClientsSkeleton"
'   FolderToGhost Src, Dest, "Module1.ShowProgress"
'=======================================================
Sub FolderToGhost(Src As String, Dest As String, Optional ByVal OnProgress As String = "")
    Dim FileArr As Variant, i As Long, Total As Long
    Dim s As String, d As String
    If Right$(Src, 1) <> PthSep Then Src = Src & PthSep
    If Right$(Dest, 1) <> PthSep Then Dest = Dest & PthSep
    CreateDir Dest
    FileArr = GetFolderContents(Src, , , , OnProgress)
    ' An empty folder comes back as one "" entry (CollToArr): nothing to copy
    If Len(FileArr(LBound(FileArr))) = 0 Then Exit Sub
    Total = UBound(FileArr) - LBound(FileArr) + 1
    For i = LBound(FileArr) To UBound(FileArr)
        s = FileArr(i)
        d = Replace(s, Src, Dest, 1, 1, vbTextCompare)
        If Tools_FileSystem.IsFolder(s) Then
            If s & PthSep <> Dest Then CreateDir d
        Else
            FileToGhost d
        End If
        If Notify(OnProgress, i - LBound(FileArr) + 1, Total, s) Then Exit For
    Next
End Sub
'=======================================================
' Sub: FileToGhost
' Purpose: Create (or truncate) a zero-byte file
'
' Description:
'   Created through FSO, which takes the name as UTF-16: VBA's Open
'   statement converts it to the ANSI code page and mangles or rejects
'   a name outside it.
'
' Parameters:
'   FName - full path of the file. Required.
'
' Usage:
'   FileToGhost "D:\Skeleton\a.xlsx"
'=======================================================
Sub FileToGhost(FName As String)
    GetFSO.CreateTextFile(FName, True).Close
End Sub

'=======================================================
' Function: ReadFromText
' Purpose: Read a whole text file in a given character set
'
' Description:
'   Loads the file into a late-bound ADODB.Stream in text mode and
'   returns its content.
'   ERRORS RAISE TO THE CALLER: there is no error handling here and
'   nothing is logged. A missing or unreadable file (or an unknown
'   Charset) raises an ADODB error in the calling procedure, so callers
'   wrap the call in their own On Error.
'
' Parameters:
'   FName   - full path of the file. Required.
'   Charset - the file's encoding. Optional, default "utf-8".
'
' Returns:
'   String - the file's text
'
' Usage:
'   s = ReadFromText("C:\Temp\page.html")
'   s = ReadFromText("C:\Temp\old.txt", "windows-1252")
'=======================================================
Function ReadFromText(FName As String, Optional Charset As String = "utf-8") As String
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = Charset
        .Open
        .LoadFromFile FName
        ReadFromText = .ReadText
        .Close
    End With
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
