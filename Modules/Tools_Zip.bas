Attribute VB_Name = "Tools_Zip"
Option Explicit

'=======================================================
' Module: Tools_Zip
' Library: VBA-Utilities
' Purpose: Create ZIP archives, add files and folders to them, extract them
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.5
' Platforms: Windows (Shell.Application zip folders,
'            Scripting.FileSystemObject, kernel32 Sleep)
'
' Description:
'   Works with ZIP archives through the Windows Shell's built-in zip
'   folders, with no third-party library:
'   - CreateZipFile writes an empty archive (the 22-byte end-of-central-
'     directory record). "Log" and "Att" (exactly, in any case) make a
'     time-stamped archive in the temp folder and remember it in LogZip /
'     AttachZip; anything else is taken as the archive's full path.
'   - ZipFiles and ZipFolders copy files, or each folder's contents, into
'     an archive. Shell copies are asynchronous, so each one waits until
'     the archive's item count has grown, for up to 30 seconds.
'   - UnzipAFile copies the archive to <zip>_Temp.zip and extracts from
'     one folder inside it (default \customUI\images\, so an Office file
'     works as the archive): every item, or the files matching a pattern,
'     optionally renamed to another extension. The copy is deleted once
'     the extracted items have settled (30 s at most).
'   - DeleteZip deletes the LogZip and AttachZip archives.
'
' Usage:
'   ZipPath = "Log"                          ' or "Att", or a full path
'   CreateZipFile ZipPath                    ' ZipPath now holds the full path
'   n = ZipFiles(ZipPath, Array(f1, f2))     ' n = files actually added
'   ZipFolders ZipPath, "C:\Reports"         ' a call statement works too
'   UnzipAFile "C:\Addin.dotm", "C:\Icons\", , "*.png"
'   DeleteZip                                ' delete LogZip and AttachZip
'
' Module Variables:
'   LogZip    - (Public) full path of the log archive CreateZipFile made
'               in the temp folder; "" when none
'   AttachZip - (Public) full path of the attachment archive CreateZipFile
'               made in the temp folder; "" when none
'
' Dependencies:
'   - Tools_FileFolder: CreateDir (UnzipAFile), GetFileName
'     (ExtractWithRename)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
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
'       * UnzipAFile waits for extraction (new WaitForExtraction, 30 s)
'         before deleting <zip>_Temp.zip; a failed delete is logged.
'       * GenerateZipPath treats "Log" / "Att" as a type only when ZipType
'         is exactly that word, any case (Logs\x.zip was misread).
'       * ZipHasItem falls back to a name compare (new ZipListsItem) when
'         ParseName raises.
'       * WriteEmptyZipFile's handler no longer raises on a failing Close;
'         StoreZipPath matches the temp folder's 8.3 form (new SameFolder).
'       * The Sleep Declare switches on #If VBA7, not #If Win64.
'   v2.1 - 26-10-08
'       * Docs: house banner and a block on every procedure.
'       * Logging through a private LogIt; Tools_Log optional. LogError
'         calls (arguments in the wrong order) are LogIt calls now.
'       * WaitForZipOperation is a Function (False after TimeoutSec,
'         default 30 s) and can no longer spin forever.
'       * ZipFiles, ZipFolders return how many items were added;
'         AddFileToZip, AddFolderToZip return WaitForZipOperation's result.
'       * UnzipAFile deletes its temp copy on the error path too.
'       * Archive prefixes renamed: Log_, Attachment_. Check callers.
'       * StoreZipPath sets LogZip / AttachZip only for a temp-folder file
'         whose name starts with the prefix.
'       * Extract procedures add a missing trailing "\" (EnsureTrailingSep).
'       * ExtractWithRename waits for the file to settle before renaming
'         (new WaitForFileStable, 30 s).
'       * ExtractIfNotExists, ExtractWithRename pass the FolderItem to
'         CopyHere (nothing was extracted); target name from item's Path.
'       * AddFileToZip skips (warns, False) a name the archive holds (new
'         ZipHasItem); AddFolderToZip skips the folder on any clash.
'       * ExtractWithRename takes the new name's base from the item's path
'         (a.b.png became a.img).
'   v2.0 - Nov 2025
'       * Added module documentation
'       * Added proper error handling throughout
'       * Split large functions into single-purpose helpers
'       * Added input validation
'       * Removed dead/commented code
'       * Added function-level documentation
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_Zip.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' WINDOWS API DECLARATIONS
'=======================================================

#If VBA7 Then
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)
#Else
Private Declare Sub Sleep Lib "kernel32" (ByVal lngMilliSeconds As Long)
#End If

'=======================================================
' MODULE CONSTANTS
'=======================================================

Private Const MODULE_NAME As String = "Tools_Zip"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Number of null bytes to pad the ZIP header
Private Const ZIP_HEADER_PADDING As Long = 18

' ZIP file naming prefix for log files
Private Const ZIP_LOG_PREFIX As String = "Log_"

' ZIP file naming prefix for attachment files
Private Const ZIP_ATTACH_PREFIX As String = "Attachment_"

' ZIP type identifier for log files
Private Const ZIP_TYPE_LOG As String = "Log"

' ZIP type identifier for attachment files
Private Const ZIP_TYPE_ATTACH As String = "Att"

' Temporary ZIP file suffix for extraction operations
Private Const ZIP_TEMP_SUFFIX As String = "_Temp.zip"

' Timestamp format for ZIP file naming
Private Const ZIP_TIMESTAMP_FORMAT As String = "yy.mm.dd_hh.mm.ss"

' Milliseconds to wait between Shell copy operation checks
Private Const ZIP_COPY_WAIT_MS As Long = 50

' Polling interval and timeout while an extracted file is being written
Private Const EXTRACT_POLL_MS As Long = 100
Private Const EXTRACT_TIMEOUT_SEC As Single = 30

' Seconds in a day - Timer restarts from 0 at midnight
Private Const SECONDS_PER_DAY As Single = 86400

' Shell filter constant for non-folder items
Private Const SHELL_FILTER_NONFOLDERS As Long = &H40

'=======================================================
' MODULE VARIABLES
'=======================================================

' Path to log ZIP file for feedback operations
Public LogZip As String

' Path to attachment ZIP file for user attachments
Public AttachZip As String

'=======================================================
' Function: ZIP_HEADER_BYTES
' Purpose: Return the signature that starts an empty ZIP archive
'
' Description:
'   "PK" & Chr$(5) & Chr$(6) - the end-of-central-directory signature.
'   WriteEmptyZipFile follows it with ZIP_HEADER_PADDING null bytes. A
'   function rather than a constant because Chr$ cannot appear in a Const.
'
' Returns:
'   String - the 4-character signature
'
' Usage:
'   Print #FileNum, ZIP_HEADER_BYTES & String$(ZIP_HEADER_PADDING, 0);
'=======================================================
Private Function ZIP_HEADER_BYTES() As String
    ZIP_HEADER_BYTES = "PK" & Chr$(5) & Chr$(6)
End Function

'=======================================================
' PUBLIC FUNCTIONS - ZIP CREATION
'=======================================================

'=======================================================
' Function: ZipFiles
' Purpose: Add one or more files to an existing ZIP archive
'
' Description:
'   Adds each file through AddFileToZip, which waits for the Shell copy
'   to finish (30 s at most), and logs a warning for each file that was
'   not added. An empty archive path adds nothing. Errors are logged and
'   end the run; the files added up to then are still counted.
'   A call statement (result ignored) works as before.
'
' Parameters:
'   ZipFilePath - full path of the archive; it must exist (CreateZipFile).
'                 Required.
'   Files       - one file path (String) or an array of paths. Required.
'
' Returns:
'   Long - number of files actually added
'
' Usage:
'   ZipFiles "C:\archive.zip", "C:\file.txt"
'   n = ZipFiles("C:\archive.zip", Array("C:\file1.txt", "C:\file2.txt"))
'=======================================================
Public Function ZipFiles(ByVal ZipFilePath As String, ByRef Files As Variant) As Long
    Const PROC_NAME As String = "ZipFiles"

    Dim i As Long
    Dim Added As Long

    On Error GoTo ErrorHandler

    ' Validate ZIP Path
    If Len(ZipFilePath) = 0 Then
        Exit Function
    End If

    ' Handle single file or array
    Select Case TypeName(Files)
        Case "String"
            If AddFileToZip(ZipFilePath, CStr(Files)) Then
                Added = Added + 1
            Else
                LogIt LOG_WARNING, PROC_NAME, "Not added to " & ZipFilePath & ": " & CStr(Files)
            End If
        Case Else
            For i = LBound(Files) To UBound(Files)
                If AddFileToZip(ZipFilePath, CStr(Files(i))) Then
                    Added = Added + 1
                Else
                    LogIt LOG_WARNING, PROC_NAME, "Not added to " & ZipFilePath & ": " & CStr(Files(i))
                End If
            Next i
    End Select

    ZipFiles = Added
    Exit Function

ErrorHandler:
    ZipFiles = Added
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: ZipFolders
' Purpose: Add the contents of one or more folders to an existing ZIP archive
'
' Description:
'   Adds each folder's items (not the folder itself) through
'   AddFolderToZip, which waits for the Shell copy to finish (30 s at
'   most), and logs a warning for each folder whose items were not all
'   added. An empty archive path adds nothing. Errors are logged and end
'   the run; the folders added up to then are still counted.
'   A call statement (result ignored) works as before.
'
' Parameters:
'   ZipFilePath - full path of the archive; it must exist (CreateZipFile).
'                 Required.
'   Folders     - one folder path (String) or an array of paths. Required.
'
' Returns:
'   Long - number of folders whose contents were actually added (not the
'          number of files in them)
'
' Usage:
'   ZipFolders "C:\archive.zip", "C:\MyFolder"
'   n = ZipFolders("C:\archive.zip", Array("C:\Folder1", "C:\Folder2"))
'=======================================================
Public Function ZipFolders(ByVal ZipFilePath As String, ByRef Folders As Variant) As Long
    Const PROC_NAME As String = "ZipFolders"

    Dim i As Long
    Dim Added As Long

    On Error GoTo ErrorHandler

    ' Validate ZIP Path
    If Len(ZipFilePath) = 0 Then
        Exit Function
    End If

    ' Handle single folder or array
    Select Case TypeName(Folders)
        Case "String"
            If AddFolderToZip(ZipFilePath, CStr(Folders)) Then
                Added = Added + 1
            Else
                LogIt LOG_WARNING, PROC_NAME, "Not added to " & ZipFilePath & ": " & CStr(Folders)
            End If
        Case Else
            For i = LBound(Folders) To UBound(Folders)
                If AddFolderToZip(ZipFilePath, CStr(Folders(i))) Then
                    Added = Added + 1
                Else
                    LogIt LOG_WARNING, PROC_NAME, "Not added to " & ZipFilePath & ": " & CStr(Folders(i))
                End If
            Next i
    End Select

    ZipFolders = Added
    Exit Function

ErrorHandler:
    ZipFolders = Added
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: CreateZipFile
' Purpose: Create a new empty ZIP archive
'
' Description:
'   Builds the path with GenerateZipPath, writes an empty archive there
'   unless a file already exists, and records the path in LogZip or
'   AttachZip through StoreZipPath - only for a file in the temp folder
'   whose name starts with Log_ or Attachment_, so a full path given by
'   the caller elsewhere is never deleted by DeleteZip. Errors are
'   logged, not raised.
'
' Parameters:
'   ZipType - (ByRef) what to create; on return it holds the full path:
'             "Log" - %TEMP%\Log_<yy.mm.dd_hh.mm.ss>.zip
'             "Att" - %TEMP%\Attachment_<yy.mm.dd_hh.mm.ss>.zip
'             other - taken as the archive's full path
'             "Log" / "Att" must be the whole argument (any case):
'             "Logs\x.zip" is a path. Required.
'
' Usage:
'   ZipPath = "Log": CreateZipFile ZipPath     ' LogZip = ZipPath
'   CreateZipFile "C:\Out\pack.zip"            ' a literal is fine too
'=======================================================
Public Sub CreateZipFile(ByRef ZipType As String)
    Const PROC_NAME As String = "CreateZipFile"

    Dim FilePath As String

    On Error GoTo ErrorHandler

    ' Generate appropriate Path based on type
    FilePath = GenerateZipPath(ZipType)

    ' Update the ByRef parameter with actual Path
    ZipType = FilePath

    ' Create file if it doesn't exist
    If Not FileExists(FilePath) Then
        WriteEmptyZipFile FilePath
    End If

    ' Store in appropriate module variable
    StoreZipPath FilePath

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: DeleteZip
' Purpose: Delete the log and attachment archives and clear their paths
'
' Description:
'   Kills LogZip and AttachZip when they are set and clears both.
'   Errors are suppressed (a file may already be gone).
'
' Usage:
'   DeleteZip
'=======================================================
Public Sub DeleteZip()
    On Error Resume Next

    If Len(LogZip) > 0 Then
        Kill LogZip
        LogZip = vbNullString
    End If

    If Len(AttachZip) > 0 Then
        Kill AttachZip
        AttachZip = vbNullString
    End If

    On Error GoTo 0
End Sub

'=======================================================
' PUBLIC FUNCTIONS - ZIP EXTRACTION
'=======================================================

'=======================================================
' Sub: UnzipAFile
' Purpose: Extract files from one folder of a ZIP archive
'
' Description:
'   Creates the destination folder, copies the archive to
'   <ZipFilePath>_Temp.zip (so any file that is a ZIP inside, such as an
'   Office document, can be opened as a zip folder) and extracts from
'   SubFolder inside it: every item through ExtractAllFiles, or, with
'   FilesLike, the matching files through ExtractFilteredFiles. CopyHere
'   is asynchronous, so before the temporary copy is deleted
'   WaitForExtraction waits until every extracted item exists and their
'   total size has settled (30 s at most; on timeout a warning is logged
'   and the copy is deleted all the same). The copy is deleted after an
'   error too; one that cannot be deleted is logged. Empty arguments do
'   nothing; errors are logged.
'
' Parameters:
'   ZipFilePath    - path of the archive or Office file. Required.
'   DestFolder     - folder to extract into, with or without a trailing
'                    "\"; created when missing. Required.
'   SubFolder      - folder inside the archive. Default "\customUI\images\"
'   FilesLike      - Shell filter pattern such as "*.png"; "" extracts
'                    every item. Default ""
'   ForceExtension - with FilesLike: rename each extracted file to this
'                    extension ("png" or ".png"). Default ""
'
' Usage:
'   UnzipAFile ThisDocument.FullName, ImagesPath, , "*.png", "img"
'   UnzipAFile "C:\pack.zip", "C:\Out\", "\"
'=======================================================
Public Sub UnzipAFile(ByVal ZipFilePath As Variant, _
    ByVal DestFolder As Variant, _
    Optional ByVal SubFolder As String = "\customUI\images\", _
    Optional ByVal FilesLike As String = "", _
    Optional ByVal ForceExtension As String = "")
    Const PROC_NAME As String = "UnzipAFile"

    Dim TempZipPath As String
    Dim FSO As Object
    Dim ShellApp As Object
    Dim Expected As Collection

    On Error GoTo ErrorHandler

    ' Paths the extraction writes to: waited for before the copy is deleted
    Set Expected = New Collection

    DestFolder = EnsureTrailingSep(CStr(DestFolder))

    ' Validate inputs
    If Len(CStr(ZipFilePath)) = 0 Or Len(CStr(DestFolder)) = 0 Then
        Exit Sub
    End If

    ' Normalize subfolder Path
    SubFolder = NormalizeSubfolderPath(SubFolder)

    ' Normalize extension
    ForceExtension = NormalizeExtension(ForceExtension)

    ' Initialize objects
    Set FSO = CreateObject("Scripting.FileSystemObject")
    Set ShellApp = CreateObject("Shell.Application")

    ' Create destination directory
    CreateDir CStr(DestFolder)

    ' Create temporary copy of ZIP
    TempZipPath = CreateTempZipCopy(CStr(ZipFilePath), FSO)
    If Len(TempZipPath) = 0 Then
        GoTo CleanExit
    End If

    ' Extract files
    If Len(FilesLike) > 0 Then
        ExtractFilteredFiles ShellApp, FSO, TempZipPath, SubFolder, _
            CStr(DestFolder), FilesLike, ForceExtension, Expected
    Else
        ExtractAllFiles ShellApp, TempZipPath, SubFolder, CStr(DestFolder), Expected
    End If

CleanExit:
    ' Clean up temporary ZIP - reached on success and from ErrorHandler
    On Error Resume Next
    ' CopyHere returns before the Shell has finished reading the copy:
    ' wait for the extracted items first (a timeout is logged there)
    If Len(TempZipPath) > 0 And Not (FSO Is Nothing) And Not (Expected Is Nothing) Then
        If Expected.Count > 0 Then WaitForExtraction FSO, Expected
    End If
    If Len(TempZipPath) > 0 Then
        If FileExists(TempZipPath) Then Kill TempZipPath
        If FileExists(TempZipPath) Then
            LogIt LOG_WARNING, PROC_NAME, "Temporary copy not deleted: " & TempZipPath
        End If
    End If
    On Error GoTo 0
    Set Expected = Nothing
    Set ShellApp = Nothing
    Set FSO = Nothing
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Sub

'=======================================================
' PRIVATE FUNCTIONS - ZIP FILE OPERATIONS
'=======================================================

'=======================================================
' Function: AddFileToZip
' Purpose: Add one file to an existing ZIP archive
'
' Description:
'   Copies the file into the archive's Shell namespace and waits for the
'   item count to grow (WaitForZipOperation, 30 s at most). When the
'   archive's top level already holds an item of the file's name
'   (ZipHasItem), the file is not copied - the Shell would raise its
'   "Copy File" conflict dialog and the count would never grow - a
'   warning is logged and False returned. Errors are logged.
'
' Parameters:
'   ZipFilePath - full path of the archive. Required.
'   FilePath    - full path of the file to add. Required.
'
' Returns:
'   Boolean - True when the archive's item count grew by one; False for
'             an empty argument, an archive the Shell cannot open, a
'             name the archive already holds, a timeout, or an error
'
' Usage:
'   If AddFileToZip(ZipPath, "C:\file.txt") Then n = n + 1
'=======================================================
Private Function AddFileToZip(ByVal ZipFilePath As String, _
    ByVal FilePath As String) As Boolean
    Const PROC_NAME As String = "AddFileToZip"

    Dim ShellApp As Object
    Dim ZipNamespace As Object
    Dim InitialCount As Long
    Dim ItemName As String

    On Error GoTo ErrorHandler

    AddFileToZip = False

    ' Validate inputs
    If Len(ZipFilePath) = 0 Or Len(FilePath) = 0 Then
        Exit Function
    End If

    ' Initialize Shell
    Set ShellApp = CreateObject("Shell.Application")
    Set ZipNamespace = ShellApp.Namespace(CStr(ZipFilePath))

    If ZipNamespace Is Nothing Then
        GoTo CleanExit
    End If

    ' A name the archive already holds would raise the Shell's
    ' "Copy File" conflict dialog: skip it
    ItemName = Mid$(FilePath, InStrRev(FilePath, "\") + 1)
    If ZipHasItem(ZipNamespace, ItemName) Then
        LogIt LOG_WARNING, PROC_NAME, ItemName & " is already in " & ZipFilePath & " - skipped"
        GoTo CleanExit
    End If

    ' Get initial count and copy file
    InitialCount = ZipNamespace.Items.Count
    ZipNamespace.CopyHere CStr(FilePath)

    ' Wait for copy to complete
    AddFileToZip = WaitForZipOperation(ZipNamespace, InitialCount, 1)

CleanExit:
    Set ZipNamespace = Nothing
    Set ShellApp = Nothing
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Function

'=======================================================
' Function: AddFolderToZip
' Purpose: Add the contents of a folder to an existing ZIP archive
'
' Description:
'   Copies the folder's items (not the folder itself) into the archive's
'   Shell namespace and waits until the archive holds that many more
'   items (WaitForZipOperation, 30 s at most). When the archive's top
'   level already holds an item of the same name as any of them
'   (ZipHasItem, on the file part of each item's Path), nothing is
'   copied - the Shell would raise its "Copy File" conflict dialog - a
'   warning naming the clashes is logged and False returned. Errors are
'   logged.
'
' Parameters:
'   ZipFilePath - full path of the archive. Required.
'   FolderPath  - full path of the folder whose contents to add. Required.
'
' Returns:
'   Boolean - True when the archive's item count grew by the folder's
'             item count (at once for an empty folder); False for an
'             empty argument, a path the Shell cannot open, an item name
'             the archive already holds, a timeout, or an error
'
' Usage:
'   If AddFolderToZip(ZipPath, "C:\Reports") Then n = n + 1
'=======================================================
Private Function AddFolderToZip(ByVal ZipFilePath As String, _
    ByVal FolderPath As String) As Boolean
    Const PROC_NAME As String = "AddFolderToZip"

    Dim ShellApp As Object
    Dim ZipNamespace As Object
    Dim FolderNamespace As Object
    Dim InitialCount As Long
    Dim FolderItemCount As Long
    Dim FolderItem As Object
    Dim ItemName As String
    Dim Clashes As String

    On Error GoTo ErrorHandler

    AddFolderToZip = False

    ' Validate inputs
    If Len(ZipFilePath) = 0 Or Len(FolderPath) = 0 Then
        Exit Function
    End If

    ' Initialize Shell
    Set ShellApp = CreateObject("Shell.Application")
    Set ZipNamespace = ShellApp.Namespace(CStr(ZipFilePath))
    Set FolderNamespace = ShellApp.Namespace(CStr(FolderPath))

    If ZipNamespace Is Nothing Or FolderNamespace Is Nothing Then
        GoTo CleanExit
    End If

    ' Any item name the archive already holds would raise the Shell's
    ' "Copy File" conflict dialog: skip the whole folder. The file part
    ' of Path keeps the extension that Name lacks when Explorer hides it
    For Each FolderItem In FolderNamespace.Items
        ItemName = Mid$(FolderItem.Path, InStrRev(FolderItem.Path, "\") + 1)
        If ZipHasItem(ZipNamespace, ItemName) Then
            Clashes = Clashes & IIf(Len(Clashes) > 0, ", ", "") & ItemName
        End If
    Next FolderItem
    If Len(Clashes) > 0 Then
        LogIt LOG_WARNING, PROC_NAME, Clashes & " already in " & ZipFilePath & _
            " - skipped " & FolderPath
        GoTo CleanExit
    End If

    ' Get counts
    FolderItemCount = FolderNamespace.Items.Count
    InitialCount = ZipNamespace.Items.Count

    ' Copy folder contents
    ZipNamespace.CopyHere FolderNamespace.Items

    ' Wait for copy to complete
    AddFolderToZip = WaitForZipOperation(ZipNamespace, InitialCount, FolderItemCount)

CleanExit:
    Set FolderItem = Nothing
    Set FolderNamespace = Nothing
    Set ZipNamespace = Nothing
    Set ShellApp = Nothing
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Function

'=======================================================
' Function: ZipHasItem
' Purpose: Tell whether an archive's top level holds an item of a name
'
' Description:
'   Looks the name up with the archive namespace's ParseName, under its
'   own error trap. When ParseName raises an error, the names of the
'   archive's top-level items are compared instead (ZipListsItem,
'   case-insensitive).
'
' Parameters:
'   ZipNamespace - Shell namespace (Folder) of the archive. Required.
'   ItemName     - file or folder name, with its extension. Required.
'
' Returns:
'   Boolean - True when ParseName finds the item, or - after ParseName
'             raised - ZipListsItem does; False when ParseName returns
'             Nothing, neither finds it, or ItemName is empty
'
' Usage:
'   If ZipHasItem(ZipNamespace, "file.txt") Then GoTo CleanExit
'=======================================================
Private Function ZipHasItem(ByRef ZipNamespace As Object, _
    ByVal ItemName As String) As Boolean
    Dim ZipItem As Object
    Dim LookupFailed As Boolean

    ZipHasItem = False
    If Len(ItemName) = 0 Then Exit Function

    On Error Resume Next
    Set ZipItem = ZipNamespace.ParseName(ItemName)
    LookupFailed = (Err.Number <> 0)
    If Not LookupFailed Then ZipHasItem = Not (ZipItem Is Nothing)
    On Error GoTo 0

    Set ZipItem = Nothing

    ' ParseName raised: compare the top-level items' names instead
    If LookupFailed Then ZipHasItem = ZipListsItem(ZipNamespace, ItemName)
End Function

'=======================================================
' Function: ZipListsItem
' Purpose: Look for a name among an archive's top-level items
'
' Description:
'   ZipHasItem's fallback when ParseName raises. Compares ItemName,
'   case-insensitively, with the file part of each top-level item's Path
'   (after the last "\") - not its Name, which lacks the extension when
'   Explorer hides known extensions. When the items cannot be listed a
'   warning is logged and False returned, as ZipHasItem answered before.
'
' Parameters:
'   ZipNamespace - Shell namespace (Folder) of the archive. Required.
'   ItemName     - file or folder name, with its extension. Required.
'
' Returns:
'   Boolean - True when an item of that name is listed
'
' Usage:
'   If LookupFailed Then ZipHasItem = ZipListsItem(ZipNamespace, ItemName)
'=======================================================
Private Function ZipListsItem(ByRef ZipNamespace As Object, _
    ByVal ItemName As String) As Boolean
    Const PROC_NAME As String = "ZipListsItem"

    Dim ZipItem As Object
    Dim ItemPath As String

    On Error GoTo ErrorHandler

    ZipListsItem = False

    For Each ZipItem In ZipNamespace.Items
        ItemPath = ZipItem.Path
        If StrComp(Mid$(ItemPath, InStrRev(ItemPath, "\") + 1), ItemName, vbTextCompare) = 0 Then
            ZipListsItem = True
            Exit For
        End If
    Next ZipItem

    Set ZipItem = Nothing
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Could not list the archive's items to look for " & _
        ItemName & " - Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' Function: WaitForZipOperation
' Purpose: Wait until a Shell copy into an archive has added its items
'
' Description:
'   Polls the archive's item count every ZIP_COPY_WAIT_MS milliseconds
'   (Sleep, then DoEvents) until it has grown by ExpectedItems, for at
'   most TimeoutSec seconds; Timer's wrap to 0 at midnight is allowed
'   for. The count is read under its own error trap: a read that fails
'   counts as "not yet" and the wait still ends at the timeout. On
'   timeout a warning is logged (with the last read error, if any).
'
' Parameters:
'   ZipNamespace  - Shell namespace (Folder) of the archive. Required.
'   InitialCount  - item count before the copy. Required.
'   ExpectedItems - number of items the copy adds. Required.
'   TimeoutSec    - longest wait in seconds. Default 30
'
' Returns:
'   Boolean - True when the item count grew by ExpectedItems; False on
'             timeout
'
' Usage:
'   AddFileToZip = WaitForZipOperation(ZipNamespace, InitialCount, 1)
'=======================================================
Private Function WaitForZipOperation(ByRef ZipNamespace As Object, _
    ByVal InitialCount As Long, _
    ByVal ExpectedItems As Long, _
    Optional ByVal TimeoutSec As Single = 30) As Boolean
    Const PROC_NAME As String = "WaitForZipOperation"

    Dim StartTime As Single
    Dim Elapsed As Single
    Dim CurrentCount As Long
    Dim LastError As String

    WaitForZipOperation = False
    StartTime = Timer

    Do
        ' Read the count under its own trap: -1 = could not be read
        On Error Resume Next
        CurrentCount = -1
        CurrentCount = ZipNamespace.Items.Count
        If Err.Number <> 0 Then LastError = "Error " & Err.Number & ": " & Err.Description
        On Error GoTo 0

        If CurrentCount >= 0 Then
            If CurrentCount - InitialCount >= ExpectedItems Then
                WaitForZipOperation = True
                Exit Function
            End If
        End If

        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + SECONDS_PER_DAY
        If Elapsed >= TimeoutSec Then Exit Do

        Sleep ZIP_COPY_WAIT_MS
        DoEvents
    Loop

    LogIt LOG_WARNING, PROC_NAME, "Timed out after " & TimeoutSec & " s waiting for " & _
        ExpectedItems & " item(s); count " & CurrentCount & ", was " & InitialCount & _
        IIf(Len(LastError) > 0, "; last read failed - " & LastError, "")
End Function

'=======================================================
' PRIVATE FUNCTIONS - PATH GENERATION
'=======================================================

'=======================================================
' Function: GenerateZipPath
' Purpose: Build the archive path for CreateZipFile
'
' Description:
'   "Log" and "Att" give a time-stamped name with ZIP_LOG_PREFIX or
'   ZIP_ATTACH_PREFIX in the temp folder. Only the whole word counts, in
'   any case: "Logs\x.zip" or "Attic.zip" is a path. Anything else is
'   returned unchanged as the full path.
'
' Parameters:
'   ZipType - "Log", "Att" or a full path. Required.
'
' Returns:
'   String - full path of the archive
'
' Usage:
'   FilePath = GenerateZipPath("Log")
'=======================================================
Private Function GenerateZipPath(ByVal ZipType As String) As String
    Dim Prefix As String
    Dim Timestamp As String

    ' The whole argument must be the type word: "Logs\x.zip" is a path
    If StrComp(ZipType, ZIP_TYPE_LOG, vbTextCompare) = 0 Then
        Prefix = ZIP_LOG_PREFIX
    ElseIf StrComp(ZipType, ZIP_TYPE_ATTACH, vbTextCompare) = 0 Then
        Prefix = ZIP_ATTACH_PREFIX
    Else
        ' Assume ZipType is a full Path
        GenerateZipPath = ZipType
        Exit Function
    End If

    Timestamp = Format$(Now, ZIP_TIMESTAMP_FORMAT)
    GenerateZipPath = Environ$("temp") & "\" & Prefix & Timestamp & ".zip"
End Function

'=======================================================
' Sub: StoreZipPath
' Purpose: Record an archive path in LogZip or AttachZip
'
' Description:
'   Only a file directly in the temp folder (Environ$("temp"), compared
'   by SameFolder: case-insensitively, a trailing "\" on either side
'   ignored, an 8.3 short form matching its long form) is recorded: LogZip when its name starts with ZIP_LOG_PREFIX, AttachZip
'   when it starts with ZIP_ATTACH_PREFIX. Any other path is left alone,
'   so DeleteZip never deletes a caller's own archive (such as
'   C:\Catalog_2026\pack.zip, which merely contains "Log_").
'
' Parameters:
'   FilePath - full path of the archive. Required.
'
' Usage:
'   StoreZipPath FilePath
'=======================================================
Private Sub StoreZipPath(ByVal FilePath As String)
    Dim SepPos As Long
    Dim FolderPart As String
    Dim FilePart As String
    Dim TempFolder As String

    SepPos = InStrRev(FilePath, "\")
    If SepPos = 0 Then Exit Sub

    FolderPart = Left$(FilePath, SepPos - 1)
    FilePart = Mid$(FilePath, SepPos + 1)
    TempFolder = Environ$("temp")

    ' Tolerate a trailing "\" (Environ$ or a doubled separator)
    If Right$(FolderPart, 1) = "\" Then FolderPart = Left$(FolderPart, Len(FolderPart) - 1)
    If Right$(TempFolder, 1) = "\" Then TempFolder = Left$(TempFolder, Len(TempFolder) - 1)

    If Len(TempFolder) = 0 Then Exit Sub
    If Not SameFolder(FolderPart, TempFolder) Then Exit Sub

    If StrComp(Left$(FilePart, Len(ZIP_LOG_PREFIX)), ZIP_LOG_PREFIX, vbTextCompare) = 0 Then
        LogZip = FilePath
    ElseIf StrComp(Left$(FilePart, Len(ZIP_ATTACH_PREFIX)), ZIP_ATTACH_PREFIX, vbTextCompare) = 0 Then
        AttachZip = FilePath
    End If
End Sub

'=======================================================
' Function: SameFolder
' Purpose: Tell whether two folder paths name the same folder
'
' Description:
'   True when the paths match as text (case-insensitive) or, failing
'   that, when both folders exist and the FileSystemObject gives them the
'   same ShortPath - so C:\Users\JOHNSM~1\AppData\Local\Temp matches
'   C:\Users\John Smith\AppData\Local\Temp. Where 8.3 names are turned
'   off ShortPath returns the long path, and the comparison still holds.
'   A "\" is added before GetFolder, so "C:" is the drive's root, not its
'   current folder. A missing folder or any error counts as "not the
'   same". Pass both paths without a trailing "\".
'
' Parameters:
'   FolderA - first folder path. Required.
'   FolderB - second folder path. Required.
'
' Returns:
'   Boolean - True when both name the same folder
'
' Usage:
'   If Not SameFolder(FolderPart, TempFolder) Then Exit Sub
'=======================================================
Private Function SameFolder(ByVal FolderA As String, ByVal FolderB As String) As Boolean
    Dim FSO As Object
    Dim ShortA As String
    Dim ShortB As String

    SameFolder = (StrComp(FolderA, FolderB, vbTextCompare) = 0)
    If SameFolder Then Exit Function
    If Len(FolderA) = 0 Or Len(FolderB) = 0 Then Exit Function

    On Error GoTo NotSame
    Set FSO = CreateObject("Scripting.FileSystemObject")
    If Not FSO.FolderExists(FolderA & "\") Then GoTo NotSame
    If Not FSO.FolderExists(FolderB & "\") Then GoTo NotSame
    ShortA = FSO.GetFolder(FolderA & "\").ShortPath
    ShortB = FSO.GetFolder(FolderB & "\").ShortPath
    SameFolder = (Len(ShortA) > 0) And (StrComp(ShortA, ShortB, vbTextCompare) = 0)
    Set FSO = Nothing
    Exit Function

NotSame:
    SameFolder = False
    Set FSO = Nothing
End Function

'=======================================================
' PRIVATE FUNCTIONS - FILE OPERATIONS
'=======================================================

'=======================================================
' Function: WriteEmptyZipFile
' Purpose: Write an empty ZIP archive
'
' Description:
'   Writes the 22-byte end-of-central-directory record ("PK", 5, 6 and
'   18 null bytes), which is a valid empty archive. An existing file is
'   overwritten. Errors are logged; the error path closes the file under
'   its own trap, so a Close that fails there does not raise.
'
' Parameters:
'   FilePath - full path of the new archive. Required.
'
' Returns:
'   Boolean - True when written
'
' Usage:
'   If Not FileExists(FilePath) Then WriteEmptyZipFile FilePath
'=======================================================
Private Function WriteEmptyZipFile(ByVal FilePath As String) As Boolean
    Const PROC_NAME As String = "WriteEmptyZipFile"

    Dim FileNum As Long
    Dim ErrText As String

    On Error GoTo ErrorHandler

    WriteEmptyZipFile = False

    FileNum = FreeFile
    Open FilePath For Output As #FileNum
    Print #FileNum, ZIP_HEADER_BYTES & String$(ZIP_HEADER_PADDING, 0);
    Close #FileNum

    WriteEmptyZipFile = True
    Exit Function

ErrorHandler:
    ErrText = "Error " & Err.Number & ": " & Err.Description
    Resume CloseAfterError

CloseAfterError:
    ' Out of the handler, so this trap holds: the Close may fail too
    On Error Resume Next
    If FileNum > 0 Then Close #FileNum
    On Error GoTo 0
    LogIt LOG_ERROR, PROC_NAME, ErrText
End Function

'=======================================================
' Function: FileExists
' Purpose: Check whether a file exists
'
' Description:
'   Uses Dir$, so it also resets any Dir enumeration in progress.
'   Errors (a bad path) return False.
'
' Parameters:
'   FilePath - full path to check. Required.
'
' Returns:
'   Boolean - True when the file exists
'
' Usage:
'   If Not FileExists(FilePath) Then WriteEmptyZipFile FilePath
'=======================================================
Private Function FileExists(ByVal FilePath As String) As Boolean
    On Error Resume Next
    FileExists = (Len(Dir$(FilePath)) > 0)
    On Error GoTo 0
End Function

'=======================================================
' Function: CreateTempZipCopy
' Purpose: Copy an archive to <path>_Temp.zip for extraction
'
' Description:
'   The copy has a .zip extension, so the Shell opens it as a zip folder
'   whatever the source's extension (.dotm, .xlsm and so on). An existing
'   copy is overwritten. Errors are logged.
'
' Parameters:
'   SourcePath - path of the archive. Required.
'   FSO        - Scripting.FileSystemObject to copy with. Required.
'
' Returns:
'   String - path of the copy; "" on failure
'
' Usage:
'   TempZipPath = CreateTempZipCopy(ZipPath, FSO)
'=======================================================
Private Function CreateTempZipCopy(ByVal SourcePath As String, _
    ByRef FSO As Object) As String
    Const PROC_NAME As String = "CreateTempZipCopy"

    Dim TempPath As String

    On Error GoTo ErrorHandler

    CreateTempZipCopy = vbNullString

    TempPath = SourcePath & ZIP_TEMP_SUFFIX
    FSO.CopyFile SourcePath, TempPath

    CreateTempZipCopy = TempPath
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Function

'=======================================================
' PRIVATE FUNCTIONS - EXTRACTION HELPERS
'=======================================================

'=======================================================
' Function: NormalizeSubfolderPath
' Purpose: Make a folder-inside-the-archive path start with "\"
'
' Parameters:
'   SubFolder - path inside the archive; "" is returned unchanged.
'               Required.
'
' Returns:
'   String - the path with a leading "\"
'
' Usage:
'   SubFolder = NormalizeSubfolderPath("customUI\images\")
'=======================================================
Private Function NormalizeSubfolderPath(ByVal SubFolder As String) As String
    If Len(SubFolder) > 0 Then
        If Left$(SubFolder, 1) <> "\" Then
            SubFolder = "\" & SubFolder
        End If
    End If
    NormalizeSubfolderPath = SubFolder
End Function

'=======================================================
' Function: NormalizeExtension
' Purpose: Make a file extension start with "."
'
' Parameters:
'   Extension - extension with or without the dot; "" is returned
'               unchanged. Required.
'
' Returns:
'   String - the extension with a leading "."
'
' Usage:
'   ForceExtension = NormalizeExtension("png")   ' ".png"
'=======================================================
Private Function NormalizeExtension(ByVal Extension As String) As String
    If Len(Extension) > 0 Then
        If Left$(Extension, 1) <> "." Then
            Extension = "." & Extension
        End If
    End If
    NormalizeExtension = Extension
End Function

'=======================================================
' Function: EnsureTrailingSep
' Purpose: Make a folder path end with "\"
'
' Description:
'   The extract procedures build file paths as DestFolder & name, so the
'   destination folder must end with the separator.
'
' Parameters:
'   FolderPath - folder path; "" is returned unchanged. Required.
'
' Returns:
'   String - the path with a trailing "\"
'
' Usage:
'   DestFolder = EnsureTrailingSep(DestFolder)   ' "C:\Out" -> "C:\Out\"
'=======================================================
Private Function EnsureTrailingSep(ByVal FolderPath As String) As String
    If Len(FolderPath) > 0 Then
        If Right$(FolderPath, 1) <> "\" Then
            FolderPath = FolderPath & "\"
        End If
    End If
    EnsureTrailingSep = FolderPath
End Function

'=======================================================
' Function: WaitForFileStable
' Purpose: Wait until a file exists and its size has stopped changing
'
' Description:
'   The Shell's CopyHere returns before the file is written. This polls
'   every EXTRACT_POLL_MS milliseconds (Sleep, then DoEvents) until the
'   file exists and two reads in a row return the same size as the read
'   before them, for at most TimeoutSec seconds; Timer's wrap to 0 at
'   midnight is allowed for. A size read that fails counts as "not yet".
'   On timeout a warning is logged.
'
' Parameters:
'   FSO        - Scripting.FileSystemObject. Required.
'   FilePath   - full path of the file being written. Required.
'   TimeoutSec - longest wait in seconds. Default EXTRACT_TIMEOUT_SEC (30)
'
' Returns:
'   Boolean - True when the file exists with a settled size; False on
'             timeout
'
' Usage:
'   If WaitForFileStable(FSO, OrigPath) Then FSO.MoveFile OrigPath, NewPath
'=======================================================
Private Function WaitForFileStable(ByRef FSO As Object, _
    ByVal FilePath As String, _
    Optional ByVal TimeoutSec As Single = EXTRACT_TIMEOUT_SEC) As Boolean
    Const PROC_NAME As String = "WaitForFileStable"

    Dim StartTime As Single
    Dim Elapsed As Single
    Dim CurrentSize As Double
    Dim LastSize As Double
    Dim SameReads As Long

    WaitForFileStable = False
    StartTime = Timer
    LastSize = -1

    Do
        ' Read the size under its own trap: -1 = missing or unreadable
        On Error Resume Next
        CurrentSize = -1
        If FSO.FileExists(FilePath) Then CurrentSize = FSO.GetFile(FilePath).Size
        On Error GoTo 0

        If CurrentSize >= 0 And CurrentSize = LastSize Then
            SameReads = SameReads + 1
            If SameReads >= 2 Then
                WaitForFileStable = True
                Exit Function
            End If
        Else
            SameReads = 0
        End If
        LastSize = CurrentSize

        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + SECONDS_PER_DAY
        If Elapsed >= TimeoutSec Then Exit Do

        Sleep EXTRACT_POLL_MS
        DoEvents
    Loop

    LogIt LOG_WARNING, PROC_NAME, "Timed out after " & TimeoutSec & _
        " s waiting for the extracted file: " & FilePath
End Function

'=======================================================
' Function: WaitForExtraction
' Purpose: Wait until the items a Shell extraction writes have settled
'
' Description:
'   CopyHere returns before the Shell has finished copying out of the
'   archive, so UnzipAFile calls this before it deletes the temporary
'   copy. Polls every EXTRACT_POLL_MS milliseconds (Sleep, then DoEvents)
'   until every expected path exists - as a file or a folder - and their
'   total size (ExtractedSize; a folder's counts its contents) has read
'   the same three times in a row, for at most TimeoutSec seconds;
'   Timer's wrap to 0 at midnight is allowed for. A read that fails
'   counts as "not yet". On timeout a warning is logged.
'
' Parameters:
'   FSO        - Scripting.FileSystemObject. Required.
'   Expected   - Collection of the full paths extracted to. Required.
'   TimeoutSec - longest wait in seconds. Default EXTRACT_TIMEOUT_SEC (30)
'
' Returns:
'   Boolean - True when every item exists with a settled total size (at
'             once for an empty Collection); False on timeout
'
' Usage:
'   If Expected.Count > 0 Then WaitForExtraction FSO, Expected
'=======================================================
Private Function WaitForExtraction(ByRef FSO As Object, _
    ByRef Expected As Collection, _
    Optional ByVal TimeoutSec As Single = EXTRACT_TIMEOUT_SEC) As Boolean
    Const PROC_NAME As String = "WaitForExtraction"

    Dim StartTime As Single
    Dim Elapsed As Single
    Dim ItemPath As Variant
    Dim ItemSize As Double
    Dim Missing As Long
    Dim TotalSize As Double
    Dim LastSize As Double
    Dim SameReads As Long

    WaitForExtraction = False
    If Expected.Count = 0 Then
        WaitForExtraction = True
        Exit Function
    End If

    StartTime = Timer
    LastSize = -1

    Do
        ' -1 from ExtractedSize = missing or unreadable, so not yet
        Missing = 0
        TotalSize = 0
        For Each ItemPath In Expected
            ItemSize = ExtractedSize(FSO, CStr(ItemPath))
            If ItemSize < 0 Then
                Missing = Missing + 1
            Else
                TotalSize = TotalSize + ItemSize
            End If
        Next ItemPath
        If Missing > 0 Then TotalSize = -1

        If TotalSize >= 0 And TotalSize = LastSize Then
            SameReads = SameReads + 1
            If SameReads >= 2 Then
                WaitForExtraction = True
                Exit Function
            End If
        Else
            SameReads = 0
        End If
        LastSize = TotalSize

        Elapsed = Timer - StartTime
        If Elapsed < 0 Then Elapsed = Elapsed + SECONDS_PER_DAY
        If Elapsed >= TimeoutSec Then Exit Do

        Sleep EXTRACT_POLL_MS
        DoEvents
    Loop

    LogIt LOG_WARNING, PROC_NAME, "Timed out after " & TimeoutSec & _
        " s waiting for the extraction to finish: " & Missing & " of " & _
        Expected.Count & " item(s) missing, the rest still changing or settled"
End Function

'=======================================================
' Function: ExtractedSize
' Purpose: Size of an extracted file or folder, -1 when it is not there yet
'
' Description:
'   A folder's size is FSO's Folder.Size, which counts its contents. Any
'   error (a file still locked by the copy, say) returns -1.
'
' Parameters:
'   FSO      - Scripting.FileSystemObject. Required.
'   ItemPath - full path of the extracted file or folder. Required.
'
' Returns:
'   Double - size in bytes; -1 when missing or unreadable
'
' Usage:
'   ItemSize = ExtractedSize(FSO, CStr(ItemPath))
'=======================================================
Private Function ExtractedSize(ByRef FSO As Object, ByVal ItemPath As String) As Double
    ExtractedSize = -1

    On Error GoTo NotReady
    If FSO.FileExists(ItemPath) Then
        ExtractedSize = FSO.GetFile(ItemPath).Size
    ElseIf FSO.FolderExists(ItemPath) Then
        ExtractedSize = FSO.GetFolder(ItemPath).Size
    End If
    Exit Function

NotReady:
    ExtractedSize = -1
End Function

'=======================================================
' Sub: ExtractFilteredFiles
' Purpose: Extract the files matching a pattern from a folder in an archive
'
' Description:
'   Filters the folder's items to non-folders matching FilesLike and
'   extracts each one: through ExtractWithRename when ForceExtension is
'   set, otherwise through ExtractIfNotExists, which adds the paths it
'   extracts to to Expected. Does nothing when either namespace cannot
'   be opened; errors are logged.
'
' Parameters:
'   ShellApp       - Shell.Application object. Required.
'   FSO            - Scripting.FileSystemObject. Required.
'   ZipPath        - path of the archive (a .zip). Required.
'   SubFolder      - folder inside the archive, with a leading "\".
'                    Required.
'   DestFolder     - folder to extract into; a missing trailing "\" is
'                    added. Required.
'   FilesLike      - Shell filter pattern such as "*.png". Required.
'   ForceExtension - extension, with its dot, to rename the files to; ""
'                    keeps the names. Required.
'   Expected       - Collection that receives the paths extracted to
'                    without renaming (ExtractWithRename waits for its
'                    own files). Required.
'
' Usage:
'   ExtractFilteredFiles ShellApp, FSO, TempZipPath, SubFolder, _
'       DestFolder, "*.png", ".img", Expected
'=======================================================
Private Sub ExtractFilteredFiles(ByRef ShellApp As Object, _
    ByRef FSO As Object, _
    ByVal ZipPath As String, _
    ByVal SubFolder As String, _
    ByVal DestFolder As String, _
    ByVal FilesLike As String, _
    ByVal ForceExtension As String, _
    ByRef Expected As Collection)
    Const PROC_NAME As String = "ExtractFilteredFiles"

    Dim ZipNamespace As Object
    Dim DestNamespace As Object
    Dim Files As Object
    Dim File As Object

    On Error GoTo ErrorHandler

    DestFolder = EnsureTrailingSep(DestFolder)

    Set ZipNamespace = ShellApp.Namespace(ZipPath & SubFolder)
    Set DestNamespace = ShellApp.Namespace(CStr(DestFolder))

    If ZipNamespace Is Nothing Or DestNamespace Is Nothing Then
        GoTo CleanExit
    End If

    Set Files = ZipNamespace.Items
    Files.Filter SHELL_FILTER_NONFOLDERS, FilesLike

    For Each File In Files
        If Len(ForceExtension) > 0 Then
            ExtractWithRename FSO, DestNamespace, DestFolder, File, ForceExtension
        Else
            ExtractIfNotExists FSO, DestNamespace, DestFolder, File, Expected
        End If
    Next File

CleanExit:
    Set Files = Nothing
    Set DestNamespace = Nothing
    Set ZipNamespace = Nothing
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Sub

'=======================================================
' Sub: ExtractWithRename
' Purpose: Extract one file from an archive and give it another extension
'
' Description:
'   Does nothing when <DestFolder><base name><ForceExtension> already
'   exists. Otherwise extracts the file unless it is already in
'   DestFolder under its own name, waits until it exists and its size
'   has settled (WaitForFileStable - CopyHere returns before the file is
'   written), then renames it with FSO.MoveFile. On timeout a warning is
'   logged and the file is not renamed. The FolderItem itself is passed
'   to CopyHere; CStr(File) would pass only its Name, and nothing would
'   be extracted. Errors are logged.
'
' Parameters:
'   FSO            - Scripting.FileSystemObject. Required.
'   DestNamespace  - Shell namespace of the destination folder. Required.
'   DestFolder     - destination folder; a missing trailing "\" is added.
'                    Required.
'   File           - Shell FolderItem of the file in the archive.
'                    Required.
'   ForceExtension - new extension, with its dot. Required.
'
' Usage:
'   ExtractWithRename FSO, DestNamespace, DestFolder, File, ".img"
'=======================================================
Private Sub ExtractWithRename(ByRef FSO As Object, _
    ByRef DestNamespace As Object, _
    ByVal DestFolder As String, _
    ByRef File As Object, _
    ByVal ForceExtension As String)
    Const PROC_NAME As String = "ExtractWithRename"

    Dim BaseName As String
    Dim OrigPath As String
    Dim NewPath As String

    On Error GoTo ErrorHandler

    DestFolder = EnsureTrailingSep(DestFolder)

    ' From the item's path, not its display name: with known extensions
    ' hidden, Name has already lost the extension and stripping one again
    ' cuts at the next dot (a.b.png -> a)
    BaseName = GetFileName(File.Path, False)
    NewPath = DestFolder & BaseName & ForceExtension

    ' Skip if target already exists
    If FSO.FileExists(NewPath) Then
        Exit Sub
    End If

    OrigPath = DestFolder & GetFileName(File.Path)

    ' Extract if original doesn't exist
    If Not FSO.FileExists(OrigPath) Then
        DestNamespace.CopyHere File
    End If

    ' CopyHere is asynchronous: wait for the file before moving it
    If Not WaitForFileStable(FSO, OrigPath) Then
        LogIt LOG_WARNING, PROC_NAME, "Not renamed to " & NewPath & _
            ": the extracted file did not appear or settle - " & OrigPath
        Exit Sub
    End If

    ' Rename to new extension
    FSO.MoveFile OrigPath, NewPath

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: ExtractIfNotExists
' Purpose: Extract one file from an archive unless it is already there
'
' Description:
'   Builds the target path from DestFolder and the file part of the
'   item's Path (after the last "\") - not its Name, which is the display
'   name and lacks the extension when Explorer hides known extensions -
'   and extracts the file when no file exists there. The FolderItem
'   itself is passed to CopyHere, as ExtractAllFiles passes FolderItems;
'   CStr(File) would pass only its Name. The target path is added to
'   Expected when the file is extracted. Errors are logged.
'
' Parameters:
'   FSO           - Scripting.FileSystemObject. Required.
'   DestNamespace - Shell namespace of the destination folder. Required.
'   DestFolder    - destination folder; a missing trailing "\" is added.
'                   Required.
'   File          - Shell FolderItem of the file in the archive. Required.
'   Expected      - Collection that receives the target path, for
'                   UnzipAFile to wait on. Required.
'
' Usage:
'   ExtractIfNotExists FSO, DestNamespace, DestFolder, File, Expected
'=======================================================
Private Sub ExtractIfNotExists(ByRef FSO As Object, _
    ByRef DestNamespace As Object, _
    ByVal DestFolder As String, _
    ByRef File As Object, _
    ByRef Expected As Collection)
    Const PROC_NAME As String = "ExtractIfNotExists"

    Dim DestPath As String
    Dim ItemPath As String

    On Error GoTo ErrorHandler

    DestFolder = EnsureTrailingSep(DestFolder)

    ' File part of the item's Path keeps the extension
    ItemPath = File.Path
    DestPath = DestFolder & Mid$(ItemPath, InStrRev(ItemPath, "\") + 1)

    If Not FSO.FileExists(DestPath) Then
        DestNamespace.CopyHere File
        Expected.Add DestPath
    End If

    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Sub: ExtractAllFiles
' Purpose: Extract every item of a folder in an archive
'
' Description:
'   Copies all items of the folder inside the archive into DestFolder in
'   one CopyHere call, then adds the path each item is extracted to
'   (DestFolder and the file part of the item's Path) to Expected. Does
'   nothing when either namespace cannot be opened; errors are logged.
'
' Parameters:
'   ShellApp   - Shell.Application object. Required.
'   ZipPath    - path of the archive (a .zip). Required.
'   SubFolder  - folder inside the archive, with a leading "\". Required.
'   DestFolder - folder to extract into; a missing trailing "\" is added.
'                Required.
'   Expected   - Collection that receives the extracted items' paths, for
'                UnzipAFile to wait on. Required.
'
' Usage:
'   ExtractAllFiles ShellApp, TempZipPath, "\customUI\images\", DestFolder, Expected
'=======================================================
Private Sub ExtractAllFiles(ByRef ShellApp As Object, _
    ByVal ZipPath As String, _
    ByVal SubFolder As String, _
    ByVal DestFolder As String, _
    ByRef Expected As Collection)
    Const PROC_NAME As String = "ExtractAllFiles"

    Dim ZipNamespace As Object
    Dim DestNamespace As Object
    Dim ZipItem As Object
    Dim ItemPath As String

    On Error GoTo ErrorHandler

    DestFolder = EnsureTrailingSep(DestFolder)

    Set ZipNamespace = ShellApp.Namespace(ZipPath & SubFolder)
    Set DestNamespace = ShellApp.Namespace(CStr(DestFolder))

    If ZipNamespace Is Nothing Or DestNamespace Is Nothing Then
        GoTo CleanExit
    End If

    DestNamespace.CopyHere ZipNamespace.Items

    ' What UnzipAFile waits for before deleting the archive copy
    For Each ZipItem In ZipNamespace.Items
        ItemPath = ZipItem.Path
        Expected.Add DestFolder & Mid$(ItemPath, InStrRev(ItemPath, "\") + 1)
    Next ZipItem

CleanExit:
    Set ZipItem = Nothing
    Set ZipNamespace = Nothing
    Set DestNamespace = Nothing
    Exit Sub

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Resume CleanExit
End Sub

'=======================================================
' PRIVATE FUNCTIONS - LOGGING
'=======================================================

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
