Attribute VB_Name = "Tools_FileSystem"
Option Explicit

'=======================================================
' Module: Tools_FileSystem
' Library: VBA-Utilities
' Purpose: Unicode-safe folder enumeration and path tests through the Win32 W APIs.
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.5
' Platforms: Windows; Mac partly (IsFolder, FileExists and MovePath only, and
'            FileExistsTimed without its limit; Mac untested)
'
' Description:
'   VBA's native file statements - Dir, MkDir, Kill, Name, GetAttr, Open -
'   convert the path to the system ANSI code page before it reaches the
'   filesystem, so a name holding characters outside that code page is
'   mangled or rejected. Everything here calls the wide (W) API with StrPtr
'   instead, which hands the API VBA's own UTF-16 buffer untouched.
'
'   ListFolder walks a tree with FindFirstFileW / FindNextFileW and returns
'   the size, timestamps and attributes the walk already carried back in
'   WIN32_FIND_DATAW. NTFS keeps those in the directory index, so they arrive
'   with the name and cost nothing; calling FileLen or FSO's .Size afterwards
'   would re-open every file, which over SMB is a network round trip each.
'
'   Paths are extended with the \\?\ prefix internally, lifting the 260
'   character MAX_PATH limit, and the prefix is stripped off the results.
'   A returned path longer than 259 characters has to go back through
'   ExtendedPath before it is opened, and cannot be opened through FSO,
'   ADODB or the Shell at all - those are still MAX_PATH bound.
'
'   Timestamps convert one of two ways, chosen by UseDstRules:
'     False (default) - FileTimeToLocalFileTime, which applies the bias in
'       force today. One cheap call, but a file stamped in the other half of
'       the year reads an hour off what Explorer shows.
'     True - SystemTimeToTzSpecificLocalTime against the zone's transition
'       rules, so it agrees with Explorer. The zone is read once into
'       mTimeZone and passed explicitly; left as Null the API re-reads it for
'       every file, which is the expensive part of that route, not the
'       conversion. Still applies the zone's CURRENT rules, so a file from
'       before a rule change (US 2007, EU 1996) is an hour off either way -
'       GetTimeZoneInformationForYear is the fix if that ever matters.
'   FileModifiedUtc skips the conversion: a file's last-write time in UTC,
'   which no clock change moves - the one to store and compare later. VBA's
'   FileDateTime applies today's bias, so its answer for an untouched file
'   moves by an hour at every DST change.
'
'   On Mac there is no Win32 API: IsFolder and FileExists fall back to
'   GetAttr there, and ListFolder / ExtendedPath are Windows only.
'
'   Requires VBA7 (Office 2010 or later); there is no 32-bit Declare
'   fallback. ListFolder returns an array of a user-defined type, which
'   Application.Run cannot marshal - call it from VBA, not over COM.
'
'   FileExists and IsFolder wait as long as Windows does: on a server that is
'   down they froze Excel for 45 seconds. FileExistsTimed asks with a time
'   limit, and tells "missing" from "no answer".
'
' Usage:
'   Dim Items() As FolderItem
'   Dim i As Long
'
'   ' Everything below a folder, files and folders alike. The folder name may
'   ' hold any characters at all; the examples here are kept to ASCII because
'   ' a .bas file itself travels in the system ANSI code page, which is the
'   ' same problem this module exists to solve.
'   Items = ListFolder(AnyFolderPath)
'
'   ' Files only, this folder only.
'   Items = ListFolder("C:\Temp", False, False)
'
'   ' Files either side of a DST change, times matching Explorer.
'   Items = ListFolder("C:\Temp", True, True, True)
'
'   ' ListedCount is the safe length: an empty folder returns an
'   ' unallocated array, and LBound on that raises error 9.
'   For i = 0 To ListedCount(Items) - 1
'       Debug.Print Items(i).Modified, Items(i).Size, Items(i).Path
'   Next i
'
'   ' Skipping what the walk already told us, at no extra cost.
'   If (Items(i).Attributes And FILE_ATTRIBUTE_HIDDEN) = 0 Then ...
'
'   If IsFolder(SomePath) Then ...      ' replaces GetAttr, FSO.FolderExists
'   If FileExists(SomePath) Then ...    ' replaces Dir()
'   rc = MovePath(OldPath, NewPath)     ' 0, or a Win32 error code
'   If FileExistsTimed("\\server\share\a.xlsx") = feFound Then ...
'   Stamp = FileModifiedUtc(SomePath)   ' last write, UTC; replaces FileDateTime
'
'   ' Re-prefix before opening something the walk found deep in a tree.
'   Set Stream = OpenSomehow(ExtendedPath(Items(i).Path))
'
' Module Variables:
'   mTimeZone - TIME_ZONE_INFORMATION cached on first use of UseDstRules, so
'               the zone is read once per session rather than once per file.
'   mTimeZoneLoaded - True once mTimeZone holds a successful read.
'
' Dependencies:
'   - Reference: no project reference - Win32 API (kernel32) only, no
'     FileSystemObject and no ADODB
'   - Host: Any (Windows; on Mac only IsFolder, FileExists and MovePath,
'     and FileExistsTimed without its time limit)
'
' Change Log:
'   v1.5 - 27-01-02
'       * FileExistsTimed added: FileExists with a time limit, for network
'         paths; answers found, missing or no answer (FileAnswer).
'   v1.4 - 26-11-02
'       * FileModifiedUtc added: a file's last-write time in UTC, unmoved
'         by DST changes (FileDateTime moves an hour).
'   v1.3 - 26-10-11
'       * MovePath added: moves or renames a file or folder (MoveFileExW
'         on \\?\ paths, never overwriting); returns the Win32 error code.
'       * ERROR_FILE_EXISTS and ERROR_ALREADY_EXISTS made Public.
'   v1.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.1 - 26-09-26
'       * IsFolder and FileExists: #If Mac branch through GetAttr.
'       * Docs: Usage on the seven private helpers; Dependencies in the
'         form vbu.py reads.
'   v1.0 - Original version (26-09-26)
'   Full wording and older entries: ChangeLogs/Tools_FileSystem.txt (VBA-Utilities repo)
'=======================================================

'--- Types -------------------------------------------------------------
' cFileName is a Byte array and not String * 260 on purpose: a fixed-length
' string inside a UDT makes VBA marshal the whole structure as ANSI, which
' is the very conversion this module exists to avoid.

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Private Type TIME_ZONE_INFORMATION
    Bias As Long
    StandardName(0 To 63) As Byte       ' 32 WCHARs
    StandardDate As SYSTEMTIME
    StandardBias As Long
    DaylightName(0 To 63) As Byte       ' 32 WCHARs
    DaylightDate As SYSTEMTIME
    DaylightBias As Long
End Type

Private Type WIN32_FIND_DATAW
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName(0 To 519) As Byte         ' 260 WCHARs
    cAlternateFileName(0 To 27) As Byte ' 14 WCHARs
End Type

Private Type WIN32_FILE_ATTRIBUTE_DATA
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
End Type

Public Type FolderItem
    ItemName As String                  ' leaf name only
    Path As String                      ' full path, \\?\ prefix stripped
    IsDirectory As Boolean
    Size As Double                      ' bytes; 0 for a folder
    Modified As Date                    ' local, per UseDstRules
    Created As Date                     ' local, per UseDstRules
    Attributes As Long                  ' raw FILE_ATTRIBUTE_* bits
End Type

' FileExistsTimed's answers. Compare with = feFound: feNoAnswer is not 0, so a
' bare If on the result would take it for True.
Public Enum FileAnswer
    feMissing = 0
    feFound = 1
    feNoAnswer = 2
End Enum

'--- API ---------------------------------------------------------------

Private Declare PtrSafe Function FindFirstFileW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr, _
    ByRef lpFindFileData As WIN32_FIND_DATAW) As LongPtr

Private Declare PtrSafe Function FindNextFileW Lib "kernel32" ( _
    ByVal hFindFile As LongPtr, _
    ByRef lpFindFileData As WIN32_FIND_DATAW) As Long

Private Declare PtrSafe Function FindClose Lib "kernel32" ( _
    ByVal hFindFile As LongPtr) As Long

Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr) As Long

Private Declare PtrSafe Function GetFileAttributesExW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr, _
    ByVal fInfoLevelId As Long, _
    ByRef lpFileInformation As WIN32_FILE_ATTRIBUTE_DATA) As Long

Private Declare PtrSafe Function MoveFileExW Lib "kernel32" ( _
    ByVal lpExistingFileName As LongPtr, _
    ByVal lpNewFileName As LongPtr, _
    ByVal dwFlags As Long) As Long

Private Declare PtrSafe Function GetFullPathNameW Lib "kernel32" ( _
    ByVal lpFileName As LongPtr, _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As LongPtr, _
    ByVal lpFilePart As LongPtr) As Long

Private Declare PtrSafe Function FileTimeToLocalFileTime Lib "kernel32" ( _
    ByRef lpFileTime As FILETIME, _
    ByRef lpLocalFileTime As FILETIME) As Long

Private Declare PtrSafe Function FileTimeToSystemTime Lib "kernel32" ( _
    ByRef lpFileTime As FILETIME, _
    ByRef lpSystemTime As SYSTEMTIME) As Long

Private Declare PtrSafe Function GetTimeZoneInformation Lib "kernel32" ( _
    ByRef lpTimeZoneInformation As TIME_ZONE_INFORMATION) As Long

Private Declare PtrSafe Function SystemTimeToTzSpecificLocalTime Lib "kernel32" ( _
    ByRef lpTimeZone As TIME_ZONE_INFORMATION, _
    ByRef lpUniversalTime As SYSTEMTIME, _
    ByRef lpLocalTime As SYSTEMTIME) As Long

Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As LongPtr, _
    ByVal lpValue As LongPtr) As Long

Private Declare PtrSafe Function OpenProcess Lib "kernel32" ( _
    ByVal dwDesiredAccess As Long, _
    ByVal bInheritHandle As Long, _
    ByVal dwProcessId As Long) As LongPtr

Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" ( _
    ByVal hHandle As LongPtr, _
    ByVal dwMilliseconds As Long) As Long

Private Declare PtrSafe Function TerminateProcess Lib "kernel32" ( _
    ByVal hProcess As LongPtr, _
    ByVal uExitCode As Long) As Long

Private Declare PtrSafe Function CloseHandle Lib "kernel32" ( _
    ByVal hObject As LongPtr) As Long

'--- Constants ---------------------------------------------------------

Public Const FILE_ATTRIBUTE_READONLY As Long = &H1
Public Const FILE_ATTRIBUTE_HIDDEN As Long = &H2
Public Const FILE_ATTRIBUTE_SYSTEM As Long = &H4
Public Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10
Public Const FILE_ATTRIBUTE_REPARSE_POINT As Long = &H400

' MovePath's answers when the destination is taken (Win32 error codes)
Public Const ERROR_FILE_EXISTS As Long = 80
Public Const ERROR_ALREADY_EXISTS As Long = 183

Private Const MOVEFILE_COPY_ALLOWED As Long = &H2

' FileExistsTimed: process rights, wait result and Win32 error codes
Private Const PROCESS_TERMINATE As Long = &H1
Private Const SYNCHRONIZE As Long = &H100000
Private Const WAIT_OBJECT_0 As Long = 0
Private Const ERROR_FILE_NOT_FOUND As Long = 2
Private Const ERROR_PATH_NOT_FOUND As Long = 3
Private Const ERROR_INVALID_PARAMETER As Long = 87
Private Const ERROR_INVALID_NAME As Long = 123
Private Const PROBE_VARIABLE As String = "VBA_FILE_PROBE"

Private Const GET_FILE_EX_INFO_STANDARD As Long = 0

' Declared As Long, not As LongPtr: VBA will not take LongPtr on a Const, and
' the comparison widens correctly against a LongPtr handle either way.
Private Const INVALID_HANDLE_VALUE As Long = -1
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const TIME_ZONE_ID_INVALID As Long = -1

Private Const PATH_BUFFER_CHARS As Long = 32768
Private Const GROWTH_START As Long = 1024

'--- Module variables --------------------------------------------------

Private mTimeZone As TIME_ZONE_INFORMATION
Private mTimeZoneLoaded As Boolean


'-------------------------------------------------------
' Function: ListFolder
' Purpose: Return everything in a folder, optionally recursing, with the
'          metadata the enumeration already carried back.
'
' Description:
'   Walks breadth-first through a queue rather than by recursion, so only one
'   search handle is open at a time however deep the tree goes. The results
'   array grows by doubling: ReDim Preserve on every item would copy the
'   whole array each time, which on a large tree costs more than the walk.
'
'   Reparse points - junctions and symlinks - are listed but never descended
'   into. One pointing at its own ancestor turns the walk into a loop that
'   ends only when the path outgrows even the extended limit.
'
' Parameters:
'   FolderPath   - folder to walk. Any length, any characters. Raises 76 if
'                  it is not an existing folder.
'   Recurse      - descend into subfolders. Default True.
'   IncludeFolders - list folders as well as files. Default True. Folders are
'                  still descended into when False.
'   UseDstRules  - convert timestamps through the zone's DST transition rules
'                  instead of today's bias. Default False; see the module
'                  header for what each costs and what each gets wrong.
'
' Returns:
'   A zero-based FolderItem array. An empty folder returns an UNALLOCATED
'   array - use ListedCount to size it, not LBound.
'
' Usage:
'   Items = ListFolder(Root, True, False)   ' files only, recursive
'-------------------------------------------------------
Public Function ListFolder(ByVal FolderPath As String, _
                           Optional ByVal Recurse As Boolean = True, _
                           Optional ByVal IncludeFolders As Boolean = True, _
                           Optional ByVal UseDstRules As Boolean = False) As FolderItem()

    Dim Results() As FolderItem
    Dim Total As Long
    Dim Pending As Collection
    Dim Current As String
    Dim Root As String
    Dim FindData As WIN32_FIND_DATAW
    Dim Handle As LongPtr
    Dim Leaf As String
    Dim FullPath As String
    Dim IsDir As Boolean

    If Len(Trim$(FolderPath)) = 0 Then
        Err.Raise 5, "Tools_FileSystem.ListFolder", "FolderPath is empty."
    End If

    Root = ExtendedPath(TrimSeparator(FolderPath))
    If Not IsFolder(Root) Then
        Err.Raise 76, "Tools_FileSystem.ListFolder", "Not a folder: " & FolderPath
    End If

    ReDim Results(0 To GROWTH_START - 1)
    Set Pending = New Collection
    Pending.Add Root

    Do While Pending.Count > 0
        Current = Pending(1)
        Pending.Remove 1

        Handle = FindFirstFileW(StrPtr(JoinPath(Current, "*")), FindData)
        If Handle <> INVALID_HANDLE_VALUE Then
            Do
                Leaf = NameFromFindData(FindData)

                If Leaf <> "." And Leaf <> ".." Then
                    FullPath = JoinPath(Current, Leaf)
                    IsDir = (FindData.dwFileAttributes And FILE_ATTRIBUTE_DIRECTORY) <> 0

                    If IncludeFolders Or Not IsDir Then
                        If Total > UBound(Results) Then
                            ReDim Preserve Results(0 To ((UBound(Results) + 1) * 2) - 1)
                        End If

                        With Results(Total)
                            .ItemName = Leaf
                            .Path = NaturalPath(FullPath)
                            .IsDirectory = IsDir
                            .Attributes = FindData.dwFileAttributes
                            If IsDir Then
                                .Size = 0
                            Else
                                .Size = FindDataSize(FindData)
                            End If
                            .Modified = FileTimeToLocalDate(FindData.ftLastWriteTime, UseDstRules)
                            .Created = FileTimeToLocalDate(FindData.ftCreationTime, UseDstRules)
                        End With

                        Total = Total + 1
                    End If

                    If IsDir And Recurse Then
                        If (FindData.dwFileAttributes And FILE_ATTRIBUTE_REPARSE_POINT) = 0 Then
                            Pending.Add FullPath
                        End If
                    End If
                End If
            Loop While FindNextFileW(Handle, FindData) <> 0

            FindClose Handle
        End If
    Loop

    If Total = 0 Then Exit Function     ' returns the unallocated array

    ReDim Preserve Results(0 To Total - 1)
    ListFolder = Results
End Function


'-------------------------------------------------------
' Function: ListedCount
' Purpose: Length of a FolderItem array, including the unallocated one
'          ListFolder returns for an empty folder.
'
' Description:
'   VBA has no way to build a zero-length array of a user-defined type - the
'   Split(vbNullString) trick only works for strings - so an empty result is
'   returned unallocated, and UBound on that raises error 9. This absorbs it.
'
' Parameters:
'   Items - array as returned by ListFolder.
'
' Returns:
'   Number of entries, 0 if the array was never allocated.
'
' Usage:
'   For i = 0 To ListedCount(Items) - 1
'-------------------------------------------------------
Public Function ListedCount(ByRef Items() As FolderItem) As Long
    On Error Resume Next
    ListedCount = UBound(Items) - LBound(Items) + 1
    On Error GoTo 0
End Function


'-------------------------------------------------------
' Function: IsFolder
' Purpose: True when the path is an existing folder.
'
' Description:
'   Replaces GetAttr, which is ANSI bound and additionally raises on a
'   trailing separator and on wildcards. GetFileAttributesW simply reports
'   failure for those, so no guard clauses are needed.
'
' Parameters:
'   Path - any path. Pass it through ExtendedPath first if it may exceed
'          259 characters.
'
' Returns:
'   True only for an existing directory. False for a file, a missing path or
'   one the process cannot see.
'
' Usage:
'   If IsFolder(Candidate) Then ...
'-------------------------------------------------------
Public Function IsFolder(ByVal Path As String) As Boolean
#If Mac Then
    ' No Win32 on Mac. GetAttr raises for a missing path, which leaves False.
    On Error Resume Next
    IsFolder = (GetAttr(Path) And vbDirectory) = vbDirectory
#Else
    Dim Attributes As Long

    Attributes = GetFileAttributesW(StrPtr(Path))
    If Attributes = INVALID_FILE_ATTRIBUTES Then Exit Function

    IsFolder = (Attributes And FILE_ATTRIBUTE_DIRECTORY) = FILE_ATTRIBUTE_DIRECTORY
#End If
End Function


'-------------------------------------------------------
' Function: FileExists
' Purpose: True when the path is an existing file.
'
' Description:
'   Replaces Dir(), which returns names already flattened to ANSI. The
'   directory bit is tested so that a folder of the same name answers False
'   rather than True.
'
' Parameters:
'   Path - any path. Pass it through ExtendedPath first if it may exceed
'          259 characters.
'
' Returns:
'   True only for an existing non-directory entry.
'
' Usage:
'   If FileExists(Target) Then ...
'-------------------------------------------------------
Public Function FileExists(ByVal Path As String) As Boolean
#If Mac Then
    ' No Win32 on Mac. GetAttr raises for a missing path, which leaves False.
    On Error Resume Next
    FileExists = (GetAttr(Path) And vbDirectory) = 0
#Else
    Dim Attributes As Long

    Attributes = GetFileAttributesW(StrPtr(Path))
    If Attributes = INVALID_FILE_ATTRIBUTES Then Exit Function

    FileExists = (Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0
#End If
End Function


'-------------------------------------------------------
' Function: FileExistsTimed
' Purpose: FileExists with a time limit, for a path whose server may be down.
'
' Description:
'   A hidden cmd.exe looks at the path first, so a dead server holds up that
'   process and not Office. If it ends in time, the path answers and Windows
'   is asked directly; if not, it is ended and the answer is feNoAnswer.
'   Starting cmd.exe takes about 0.1 to 0.3 s a call, so use FileExists for
'   local files. Office waits, without DoEvents, until the answer or the
'   limit. On Mac there is no limit: it is FileExists.
'
' Parameters:
'   Path      - any path, without wildcards.
'   TimeoutMs - longest wait for the path, in milliseconds. Default 1000. The
'               first contact with a slow server can need more.
'
' Returns:
'   feFound    - an existing file.
'   feMissing  - no such file, or it is a folder.
'   feNoAnswer - it could not be told: no answer in time, server or share not
'                found, access denied, or cmd.exe could not be started.
'
' Usage:
'   Select Case FileExistsTimed("\\server\share\data.xlsx", 2000)
'       Case feFound: ...
'       Case feMissing: ...
'       Case feNoAnswer: ...
'   End Select
'-------------------------------------------------------
Public Function FileExistsTimed(ByVal Path As String, _
                                Optional ByVal TimeoutMs As Long = 1000) As FileAnswer
#If Mac Then
    If FileExists(Path) Then FileExistsTimed = feFound
#Else
    Dim Attributes As Long

    ' No file name holds a quote, and one would end the quoted path in cmd
    If Len(Path) = 0 Or InStr(Path, """") > 0 Then Exit Function

    If Not PathAnswers(Path, TimeoutMs) Then
        FileExistsTimed = feNoAnswer
        Exit Function
    End If

    Attributes = GetFileAttributesW(StrPtr(Path))
    If Attributes <> INVALID_FILE_ATTRIBUTES Then
        If (Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0 Then FileExistsTimed = feFound
        Exit Function
    End If

    Select Case Err.LastDllError
        Case ERROR_FILE_NOT_FOUND, ERROR_PATH_NOT_FOUND, ERROR_INVALID_NAME
            FileExistsTimed = feMissing
        Case Else
            FileExistsTimed = feNoAnswer
    End Select
#End If
End Function


'-------------------------------------------------------
' Function: PathAnswers
' Purpose: True when a hidden cmd.exe can look at the path within the limit.
'
' Description:
'   Only whether cmd.exe ends in time counts, not what it found: on a share,
'   its "if exist" takes a file for a folder. The path travels in an
'   environment variable, so &, %, ^, ! and Unicode names arrive intact.
'
' Parameters:
'   Path      - the path, without a quote in it.
'   TimeoutMs - longest wait in milliseconds; below 0 counts as 0.
'
' Returns:
'   False on a timeout (cmd.exe is then ended) or when it could not be run.
'
' Usage:
'   If Not PathAnswers(Path, 1000) Then ...
'-------------------------------------------------------
Private Function PathAnswers(ByVal Path As String, ByVal TimeoutMs As Long) As Boolean
    Dim Process As LongPtr
    Dim ProcessId As Long

    If TimeoutMs < 0 Then TimeoutMs = 0     ' -1 would wait for ever

    SetEnvironmentVariableW StrPtr(PROBE_VARIABLE), StrPtr(Path)
    On Error Resume Next
    ProcessId = CLng(Shell("cmd.exe /d /v:off /c if exist ""%" & PROBE_VARIABLE & "%"" exit", vbHide))
    Err.Clear
    On Error GoTo 0
    SetEnvironmentVariableW StrPtr(PROBE_VARIABLE), 0
    If ProcessId = 0 Then Exit Function

    Process = OpenProcess(SYNCHRONIZE Or PROCESS_TERMINATE, 0, ProcessId)
    If Process = 0 Then
        ' Already ended: its id is no longer valid
        PathAnswers = (Err.LastDllError = ERROR_INVALID_PARAMETER)
        Exit Function
    End If

    PathAnswers = (WaitForSingleObject(Process, TimeoutMs) = WAIT_OBJECT_0)
    If Not PathAnswers Then TerminateProcess Process, 1
    CloseHandle Process
End Function


'-------------------------------------------------------
' Function: MovePath
' Purpose: Move or rename a file or folder in one call, never overwriting.
'
' Description:
'   MoveFileExW with both paths in \\?\ form, so any characters and any
'   length work - FSO.MoveFile and VBA's Name are MAX_PATH bound, and Name
'   converts to ANSI as well. On the same volume this is a rename and
'   costs one call whatever the size; across volumes a file is copied
'   and the source deleted (MOVEFILE_COPY_ALLOWED), while a folder cannot
'   cross volumes at all.
'
'   An existing destination is never replaced: the call fails with
'   ERROR_ALREADY_EXISTS or ERROR_FILE_EXISTS, so the caller can pick
'   another name and try again. The destination's folder must exist.
'
'   Errors come back as the return value, not raised, so a loop over
'   thousands of paths needs no error handler. On Mac the move goes
'   through VBA's Name and returns VBA's error number instead.
'
' Parameters:
'   Src  - existing file or folder. Required.
'   Dest - new full path, including the name. Required.
'
' Returns:
'   Long - 0 on success, otherwise the Win32 error code (Err.LastDllError)
'
' Usage:
'   rc = MovePath(OldPath, NewPath)
'   If rc = ERROR_ALREADY_EXISTS Or rc = ERROR_FILE_EXISTS Then ...
'-------------------------------------------------------
Public Function MovePath(ByVal Src As String, ByVal Dest As String) As Long
#If Mac Then
    On Error Resume Next
    Name Src As Dest
    MovePath = Err.Number
#Else
    If MoveFileExW(StrPtr(ExtendedPath(Src)), StrPtr(ExtendedPath(Dest)), _
                   MOVEFILE_COPY_ALLOWED) = 0 Then
        MovePath = Err.LastDllError
    End If
#End If
End Function


'-------------------------------------------------------
' Function: FileModifiedUtc
' Purpose: A file's last-write time in UTC, unmoved by DST changes.
'
' Description:
'   Reads the time with GetFileAttributesExW and converts it with no time
'   zone at all, so the answer for an untouched file is the same in summer
'   and in winter. FileDateTime applies today's bias instead and moves by an
'   hour at every DST change, which makes a stored stamp look changed. Store
'   this value and compare it with this value; show it as UTC.
'
' Parameters:
'   Path - any file or folder. Any length, any characters.
'
' Returns:
'   Date - UTC, to the second. Raises 53 when the path cannot be read, as
'   FileDateTime does. Windows only: raises 5 on Mac.
'
' Usage:
'   If Abs(FileModifiedUtc(Path) - Stored) < 1# / 86400# Then ...
'-------------------------------------------------------
Public Function FileModifiedUtc(ByVal Path As String) As Date
#If Mac Then
    Err.Raise 5, "Tools_FileSystem.FileModifiedUtc", "Windows only"
#Else
    Dim Data As WIN32_FILE_ATTRIBUTE_DATA
    Dim Utc As SYSTEMTIME

    If GetFileAttributesExW(StrPtr(ExtendedPath(Path)), GET_FILE_EX_INFO_STANDARD, Data) = 0 Then
        Err.Raise 53, "Tools_FileSystem.FileModifiedUtc", "File not found: " & Path
    End If
    If FileTimeToSystemTime(Data.ftLastWriteTime, Utc) = 0 Then
        Err.Raise 53, "Tools_FileSystem.FileModifiedUtc", "No modified time: " & Path
    End If
    FileModifiedUtc = DateSerial(Utc.wYear, Utc.wMonth, Utc.wDay) _
                    + TimeSerial(Utc.wHour, Utc.wMinute, Utc.wSecond)
#End If
End Function


'-------------------------------------------------------
' Function: ExtendedPath
' Purpose: Convert a path to \\?\ form so the W APIs accept it past MAX_PATH.
'
' Description:
'   The prefix switches off Win32 path parsing, which is what enforces the
'   260 character limit. Parsing is also what resolves "." and "..", what
'   translates "/" to "\", and what trims trailing dots and spaces, so the
'   path is normalised through GetFullPathNameW first - after the prefix is
'   attached those would all be taken literally. A UNC path takes the
'   \\?\UNC\ form, replacing the leading "\\" rather than keeping it.
'
'   The 255 character limit on a single path component is an NTFS limit, not
'   a Win32 one, and the prefix does nothing about it.
'
' Parameters:
'   Path - absolute or relative. An already-prefixed path is returned
'          unchanged, so this is safe to apply twice.
'
' Returns:
'   \\?\C:\... or \\?\UNC\server\share\...
'
' Usage:
'   Handle = FindFirstFileW(StrPtr(ExtendedPath(Root) & "\*"), FindData)
'-------------------------------------------------------
Public Function ExtendedPath(ByVal Path As String) As String
    Dim Buffer As String
    Dim Written As Long

    If Left$(Path, 4) = "\\?\" Then
        ExtendedPath = Path
        Exit Function
    End If

    Buffer = String$(PATH_BUFFER_CHARS, vbNullChar)
    Written = GetFullPathNameW(StrPtr(Path), PATH_BUFFER_CHARS, StrPtr(Buffer), 0)
    If Written = 0 Or Written > PATH_BUFFER_CHARS Then
        Err.Raise 75, "Tools_FileSystem.ExtendedPath", "Cannot resolve: " & Path
    End If
    Buffer = Left$(Buffer, Written)

    If Left$(Buffer, 2) = "\\" Then
        ExtendedPath = "\\?\UNC\" & Mid$(Buffer, 3)
    Else
        ExtendedPath = "\\?\" & Buffer
    End If
End Function


'-------------------------------------------------------
' Function: NaturalPath
' Purpose: Strip the \\?\ prefix back off a path for storage and display.
'
' Description:
'   The walk runs on prefixed paths so it is not stopped by MAX_PATH, but a
'   prefixed path is not what a caller wants to look at or hand to anything
'   else, so results are stored in ordinary form. ExtendedPath puts it back
'   when such a path has to be opened.
'
' Parameters:
'   Path - a path in either form.
'
' Returns:
'   The same location without the prefix.
'
' Usage:
'   .Path = NaturalPath(FullPath)
'-------------------------------------------------------
Private Function NaturalPath(ByVal Path As String) As String
    If Left$(Path, 8) = "\\?\UNC\" Then
        NaturalPath = "\\" & Mid$(Path, 9)
    ElseIf Left$(Path, 4) = "\\?\" Then
        NaturalPath = Mid$(Path, 5)
    Else
        NaturalPath = Path
    End If
End Function


'-------------------------------------------------------
' Function: JoinPath
' Purpose: Join a parent path and a child name with exactly one separator.
'
' Description:
'   A drive root keeps its trailing backslash - "C:" means the current
'   directory on C:, not the root of it - so the parent in the walk queue
'   sometimes ends in a separator and sometimes does not. Concatenating
'   blindly produces "\\?\C:\\*", which finds nothing.
'
' Parameters:
'   Parent - folder path, with or without a trailing separator.
'   Child  - leaf name, or the "*" search mask.
'
' Returns:
'   Parent and Child separated by a single backslash.
'
' Usage:
'   Handle = FindFirstFileW(StrPtr(JoinPath(Current, "*")), FindData)
'-------------------------------------------------------
Private Function JoinPath(ByVal Parent As String, ByVal Child As String) As String
    If Len(Parent) = 0 Then
        JoinPath = Child
    ElseIf Right$(Parent, 1) = "\" Then
        JoinPath = Parent & Child
    Else
        JoinPath = Parent & "\" & Child
    End If
End Function


'-------------------------------------------------------
' Function: TrimSeparator
' Purpose: Remove trailing separators, leaving a drive root intact.
'
' Parameters:
'   Path - any path.
'
' Returns:
'   The path without trailing backslashes, except that "C:\" stays "C:\".
'
' Usage:
'   Root = ExtendedPath(TrimSeparator(FolderPath))
'-------------------------------------------------------
Private Function TrimSeparator(ByVal Path As String) As String
    TrimSeparator = Path

    Do While Len(TrimSeparator) > 1
        If Right$(TrimSeparator, 1) <> "\" Then Exit Do
        If Right$(TrimSeparator, 2) = ":\" Then Exit Do
        TrimSeparator = Left$(TrimSeparator, Len(TrimSeparator) - 1)
    Loop
End Function


'-------------------------------------------------------
' Function: NameFromFindData
' Purpose: Read the file name out of a filled WIN32_FIND_DATAW.
'
' Description:
'   Assigning a Byte array to a String is a raw copy in VBA - no code page is
'   consulted - and VBA strings are UTF-16 already, so the 520 bytes land as
'   260 characters unchanged. The buffer is null-padded, so it is cut at the
'   first null.
'
' Parameters:
'   FindData - structure filled by FindFirstFileW or FindNextFileW.
'
' Returns:
'   The leaf name, no path.
'
' Usage:
'   Leaf = NameFromFindData(FindData)
'-------------------------------------------------------
Private Function NameFromFindData(ByRef FindData As WIN32_FIND_DATAW) As String
    Dim Buffer As String
    Dim NullAt As Long

    Buffer = FindData.cFileName
    NullAt = InStr(Buffer, vbNullChar)
    If NullAt > 0 Then Buffer = Left$(Buffer, NullAt - 1)

    NameFromFindData = Buffer
End Function


'-------------------------------------------------------
' Function: FindDataSize
' Purpose: Read the file size out of a filled WIN32_FIND_DATAW.
'
' Description:
'   Returned as Double rather than Long because sizes run past 2 ^ 31
'   routinely and past 2 ^ 53 never, so a Double is exact for every real
'   file while a Long overflows at 2GB.
'
'   The value comes from the directory index, which NTFS does not update
'   while another process holds the file open. For a file being written as
'   the walk passes it, this can be stale - that is the one case worth
'   re-reading individually.
'
' Parameters:
'   FindData - structure filled by FindFirstFileW or FindNextFileW.
'
' Returns:
'   Size in bytes.
'
' Usage:
'   .Size = FindDataSize(FindData)
'-------------------------------------------------------
Private Function FindDataSize(ByRef FindData As WIN32_FIND_DATAW) As Double
    FindDataSize = (CDbl(FindData.nFileSizeHigh) * 4294967296#) _
                 + UnsignedLong(FindData.nFileSizeLow)
End Function


'-------------------------------------------------------
' Function: FileTimeToLocalDate
' Purpose: Convert a UTC FILETIME from the walk into a local VBA Date.
'
' Description:
'   Both routes end at SYSTEMTIME and the same DateSerial / TimeSerial pair,
'   so flipping UseDstRules cannot shift a timestamp by a fraction of a
'   second - only by the whole hour it is there to correct.
'
'   The cheap route applies today's bias and is one call. The accurate route
'   evaluates the zone's transition rules for the timestamp's own year, and
'   is given the cached zone explicitly: passing Null there would make the
'   API re-read the zone once per file, which is the cost people attribute
'   to the conversion itself.
'
' Parameters:
'   FileTimeUtc - FILETIME as it comes out of WIN32_FIND_DATAW, UTC.
'   UseDstRules - True to go through SystemTimeToTzSpecificLocalTime, False
'                 to apply the current bias with FileTimeToLocalFileTime.
'
' Returns:
'   Local date and time to the second, or 0 if the timestamp is empty or any
'   step fails.
'
' Usage:
'   .Modified = FileTimeToLocalDate(FindData.ftLastWriteTime, UseDstRules)
'-------------------------------------------------------
Private Function FileTimeToLocalDate(ByRef FileTimeUtc As FILETIME, _
                                     ByVal UseDstRules As Boolean) As Date

    Dim LocalFileTime As FILETIME
    Dim Utc As SYSTEMTIME
    Dim LocalTime As SYSTEMTIME

    If FileTimeUtc.dwLowDateTime = 0 And FileTimeUtc.dwHighDateTime = 0 Then Exit Function

    If UseDstRules Then
        If Not mTimeZoneLoaded Then
            If GetTimeZoneInformation(mTimeZone) = TIME_ZONE_ID_INVALID Then Exit Function
            mTimeZoneLoaded = True
        End If
        If FileTimeToSystemTime(FileTimeUtc, Utc) = 0 Then Exit Function
        If SystemTimeToTzSpecificLocalTime(mTimeZone, Utc, LocalTime) = 0 Then Exit Function
    Else
        If FileTimeToLocalFileTime(FileTimeUtc, LocalFileTime) = 0 Then Exit Function
        If FileTimeToSystemTime(LocalFileTime, LocalTime) = 0 Then Exit Function
    End If

    FileTimeToLocalDate = DateSerial(LocalTime.wYear, LocalTime.wMonth, LocalTime.wDay) _
                        + TimeSerial(LocalTime.wHour, LocalTime.wMinute, LocalTime.wSecond)
End Function


'-------------------------------------------------------
' Function: UnsignedLong
' Purpose: Reinterpret a 32-bit API value held in a signed Long as unsigned.
'
' Parameters:
'   Value - the Long as the API returned it.
'
' Returns:
'   0 to 4294967295 as a Double.
'
' Usage:
'   Size = UnsignedLong(FindData.nFileSizeHigh) * 4294967296# _
'        + UnsignedLong(FindData.nFileSizeLow)
'-------------------------------------------------------
Private Function UnsignedLong(ByVal Value As Long) As Double
    If Value < 0 Then
        UnsignedLong = CDbl(Value) + 4294967296#
    Else
        UnsignedLong = CDbl(Value)
    End If
End Function
