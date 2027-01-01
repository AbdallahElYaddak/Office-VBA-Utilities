Attribute VB_Name = "Tools_PloneTus"
Option Explicit
Option Private Module
Option Compare Text

'=======================================================
' Module: Tools_PloneTus
' Library: VBA-Utilities
' Purpose: Resumable chunked file upload to a Plone 6 site over TUS
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.3
' Platforms: Windows (kernel32 Sleep, WinHttp.WinHttpRequest,
'            MSXML2.DOMDocument)
'
' Description:
'   Implements Plone's TUS Open Protocol endpoints:
'     - @tus-upload  (create a new file in a parent folder)
'     - @tus-replace (replace content of an existing file)
'
'   Unlike the base64-JSON PloneUploadFile / PloneUpdateFile in
'   Tools_Plone, this module streams the file in fixed-size chunks
'   (default 5 MB) as raw bytes, avoiding the ~33% base64 bloat and the
'   memory cost of holding an entire file + its base64 representation +
'   JSON payload simultaneously. Suitable for multi-MB uploads.
'   Tools_Plone sends files of 10 MB and more here by itself.
'
'   Each chunk PATCH is wrapped in a retry loop with exponential backoff.
'   After a PATCH failure, HEAD is used to discover the server's actual
'   received offset; this handles the common case where the PATCH body
'   landed on the server but the response was lost in transit.
'
'   The site URL, user and password are required: nothing is read from
'   the project. Basic authentication only.
'
' Public entry points:
'   PloneTusReplace - replace an existing File (@tus-replace)
'   PloneTusUpload  - create a new File in a folder (@tus-upload)
'
' Return shape:
'   Both return a Dictionary with:
'     success     (Boolean)
'     File_name   (String) - on success
'     size        (Long)   - on success, bytes uploaded
'     folder_path (String) - on success
'     resource_url (String) - on success, when the server sent it: the
'                    File's URL, from the Location header of the last
'                    PATCH
'     error       (String) - on failure
'     status_code (Long)   - on failure (when an HTTP response was seen)
'
' Usage:
'   Dim r As Dictionary
'
'   ' Replace an existing file:
'   Set r = PloneTusReplace("C:\build\setup.exe", "downloads/setup.exe", , _
'       "https://site.example/", "user@example.com", Token)
'   If r("success") Then Debug.Print "Uploaded " & r("size") & " bytes"
'
'   ' Create a new file in a folder:
'   Set r = PloneTusUpload("C:\build\setup.exe", "downloads", "setup-v2.exe", _
'       "https://site.example/", "user@example.com", Token)
'
' Dependencies:
'   - Tools_FileFolder: GetFileName
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Dictionary: the result
'   - Host: Any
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
' Server-side requirements:
'   - Plone 6 with plone.restapi (TUS is built in)
'   - TUS_TMP_FILE_DIR env var if multi-ZEO-client without stickiness
'
' Limitations:
'   - File size is tracked as Long (32-bit), so files > 2 GB are not
'     supported.
'   - Within-session resume only. If VBA terminates mid-upload, the
'     temp upload on the server is garbage-collected after Plone's TUS
'     timeout; the next call starts a fresh session.
'   - No 401 credential-refresh retry (Tools_Plone's PloneRequest has
'     one). The caller supplies valid credentials.
'
' Change Log:
'   v2.3 - 26-12-26
'       * DoTusUpload reports the real error of a failed upload; closing the
'         file cleared it first, and the result said "Unhandled error 0"
'   v2.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.1 - 26-10-24
'       * The result carries resource_url, the File's URL from the
'         Location header of the last PATCH (Tools_Plone's
'         PloneUploadFile read it, but it was never set)
'   v2.0 - 26-10-24
'       * Renamed from one project's API_Plone_TUS into the library: UploadAPIFile_TUS
'         -> PloneTusUpload, UpdateAPIFile_TUS -> PloneTusReplace
'       * URL, user and password are required: the fallback to one project's
'         ProjectURLStr / LoginEmailStr / UserPasswordStr is gone
'       * Logs through LogIt (NO_TOOLS_LOG) instead of calling WriteLog
'   v1.1 - 26-10-10
'       * Calls follow the VBA-Utilities update: Tools_Log's LogLevel
'         names are llInfo / llWarning / llError (were Info / Warning /
'         Error)
'       * Header: Author, Platforms and Change Log added; Dependencies
'         name the modules the code uses
'   v1.0 - Nov 2025
'       * Original version
'   Full wording and older entries: ChangeLogs/Tools_PloneTus.txt (VBA-Utilities repo)
'=======================================================

#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

Private Const MODULE_NAME As String = "Tools_PloneTus"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Defaults (overridable per call)
Private Const DEFAULT_CHUNK_SIZE_MB     As Long = 5
Private Const DEFAULT_MAX_ATTEMPTS      As Long = 4     ' initial + 3 retries
Private Const DEFAULT_RETRY_BACKOFF_SEC As Long = 2
Private Const DEFAULT_TIMEOUT_MS        As Long = 120000 ' per-request
Private Const MAX_BACKOFF_SEC           As Long = 60

'=======================================================
' PUBLIC ENTRY POINTS
'=======================================================

'=======================================================
' Function: PloneTusReplace
' Purpose: Replace the content of an existing file via @tus-replace
'
' Parameters:
'   FilePath        - Local file to upload. Required.
'   FolderPath      - Server path of the EXISTING file to replace
'                     (e.g. "downloads/setup.exe"). Default "".
'   FileName        - Filename metadata. Default "": the local name.
'   BaseURL         - Site URL. Required in practice: "" fails.
'   User            - User name or email. Required in practice.
'   Password        - Password or token. Required in practice.
'   ChunkSizeMB     - Chunk size. Default 0: 5 MB.
'   MaxAttempts     - Tries per chunk. Default 0: 4 (initial + 3 retries).
'   RetryBackoffSec - Base of the exponential backoff. Default 0: 2
'                     (2, 4, 8 s ...).
'   TimeoutMs       - Per-request timeout. Default 0: 120000.
'
' Returns:
'   Dictionary - see "Return shape" in the banner
'
' Usage:
'   Set r = PloneTusReplace(Path, "downloads/setup.exe", , URL, User, Pwd)
'=======================================================
Public Function PloneTusReplace( _
    ByVal FilePath As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal FileName As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString, _
    Optional ByVal ChunkSizeMB As Long = 0, _
    Optional ByVal MaxAttempts As Long = 0, _
    Optional ByVal RetryBackoffSec As Long = 0, _
    Optional ByVal TimeoutMs As Long = 0 _
) As Dictionary

    Set PloneTusReplace = DoTusUpload( _
        FilePath, FolderPath, FileName, _
        BaseURL, User, Password, _
        True, _
        ChunkSizeMB, MaxAttempts, RetryBackoffSec, TimeoutMs)
End Function

'=======================================================
' Function: PloneTusUpload
' Purpose: Create a new file in a folder via @tus-upload
'
' Description:
'   FolderPath is the Parent folder path. The new file's ID is derived
'   by Plone from FileName (or the local name if FileName is blank).
'
' Parameters:
'   FilePath        - Local file to upload. Required.
'   FolderPath      - Server path of the parent folder. Default "": the
'                     site root.
'   FileName        - Filename metadata. Default "": the local name.
'   BaseURL         - Site URL. Required in practice: "" fails.
'   User            - User name or email. Required in practice.
'   Password        - Password or token. Required in practice.
'   ChunkSizeMB     - Chunk size. Default 0: 5 MB.
'   MaxAttempts     - Tries per chunk. Default 0: 4.
'   RetryBackoffSec - Base of the exponential backoff. Default 0: 2.
'   TimeoutMs       - Per-request timeout. Default 0: 120000.
'
' Returns:
'   Dictionary - see "Return shape" in the banner
'
' Usage:
'   Set r = PloneTusUpload(Path, "downloads", "setup-v2.exe", URL, User, Pwd)
'=======================================================
Public Function PloneTusUpload( _
    ByVal FilePath As String, _
    Optional ByVal FolderPath As String = vbNullString, _
    Optional ByVal FileName As String = vbNullString, _
    Optional ByVal BaseURL As String = vbNullString, _
    Optional ByVal User As String = vbNullString, _
    Optional ByVal Password As String = vbNullString, _
    Optional ByVal ChunkSizeMB As Long = 0, _
    Optional ByVal MaxAttempts As Long = 0, _
    Optional ByVal RetryBackoffSec As Long = 0, _
    Optional ByVal TimeoutMs As Long = 0 _
) As Dictionary

    Set PloneTusUpload = DoTusUpload( _
        FilePath, FolderPath, FileName, _
        BaseURL, User, Password, _
        False, _
        ChunkSizeMB, MaxAttempts, RetryBackoffSec, TimeoutMs)
End Function

'=======================================================
' PRIVATE CORE DRIVER
'=======================================================

'=======================================================
' Function: DoTusUpload
' Purpose: Run one TUS upload: session, chunk loop, result
'
' Parameters:
'   FilePath        - local file to upload
'   FolderPath      - the file's path (replace) or the parent folder's
'   FileName        - filename metadata, "" for the local name
'   BaseURL         - site URL
'   User            - user name or email
'   Password        - password or token
'   IsReplace       - True for @tus-replace, False for @tus-upload
'   ChunkSizeMB     - chunk size, 0 for 5 MB
'   MaxAttempts     - tries per chunk, 0 for 4
'   RetryBackoffSec - base of the backoff, 0 for 2
'   TimeoutMs       - per-request timeout, 0 for 120000
'
' Returns:
'   Dictionary - see "Return shape" in the banner
'
' Usage:
'   Set r = DoTusUpload(Path, Folder, "", URL, User, Pwd, False, 0, 0, 0, 0)
'=======================================================
Private Function DoTusUpload( _
    ByVal FilePath As String, _
    ByVal FolderPath As String, _
    ByVal FileName As String, _
    ByVal BaseURL As String, _
    ByVal User As String, _
    ByVal Password As String, _
    ByVal IsReplace As Boolean, _
    ByVal ChunkSizeMB As Long, _
    ByVal MaxAttempts As Long, _
    ByVal RetryBackoffSec As Long, _
    ByVal TimeoutMs As Long _
) As Dictionary

    Const FN As String = "DoTusUpload"

    Dim Result As Dictionary
    Dim FileSize As Long
    Dim FileExt As String
    Dim ContentType As String
    Dim SessionUrl As String
    Dim UploadUrl As String
    Dim AuthHeader As String
    Dim Metadata As String
    Dim ErrorMsg As String
    Dim Offset As Long
    Dim NewOffset As Long
    Dim ServerOffset As Long
    Dim BytesToRead As Long
    Dim Chunk() As Byte
    Dim ChunkBytes As Long
    Dim Attempt As Long
    Dim WaitSec As Long
    Dim ChunkAdvanced As Boolean
    Dim HeadOk As Boolean
    Dim LastStatus As Long
    Dim ItemUrl As String
    Dim ChunkItemUrl As String

    ' File handle + state
    Dim hFile As Integer
    Dim FileOpen As Boolean

    On Error GoTo ErrorHandler

    Set Result = New Dictionary
    Result.Add "success", False

    ' --- Apply defaults -------------------------------------------------
    If ChunkSizeMB <= 0 Then ChunkSizeMB = DEFAULT_CHUNK_SIZE_MB
    If MaxAttempts < 1 Then MaxAttempts = DEFAULT_MAX_ATTEMPTS
    If RetryBackoffSec <= 0 Then RetryBackoffSec = DEFAULT_RETRY_BACKOFF_SEC
    If TimeoutMs <= 0 Then TimeoutMs = DEFAULT_TIMEOUT_MS
    ChunkBytes = ChunkSizeMB * 1024& * 1024&

    ' --- Input validation ----------------------------------------------
    If Len(FilePath) = 0 Then
        ErrorMsg = "FilePath is required."
        GoTo Fail
    End If
    If Dir(FilePath) = vbNullString Then
        ErrorMsg = "File not found: " & FilePath
        GoTo Fail
    End If
    If Len(BaseURL) = 0 Then
        ErrorMsg = "BaseURL is required."
        GoTo Fail
    End If
    If Len(User) = 0 Then
        ErrorMsg = "User is required."
        GoTo Fail
    End If
    If Len(Password) = 0 Then
        ErrorMsg = "Password is required."
        GoTo Fail
    End If

    ' --- Derive metadata -----------------------------------------------
    If Len(FileName) = 0 Then FileName = GetFileName(FilePath)
    FileExt = LCase$(Mid$(FileName, InStrRev(FileName, ".") + 1))
    ContentType = TUS_GetContentType(FileExt)

    FileSize = FileLen(FilePath)
    If FileSize <= 0 Then
        ErrorMsg = "File is empty or size could not be determined: " & FilePath
        GoTo Fail
    End If

    AuthHeader = "Basic " & TUS_Base64EncodeString(User & ":" & Password)
    Metadata = "filename " & TUS_Base64EncodeString(FileName) & _
               ",content-type " & TUS_Base64EncodeString(ContentType)

    SessionUrl = BuildTusSessionUrl(BaseURL, FolderPath, IsReplace)

    LogIt LOG_INFO, FN, _
        "TUS " & IIf(IsReplace, "replace", "upload") & _
        " start: " & FileName & " (" & FileSize & " bytes) -> " & SessionUrl

    ' --- Step 1: create the upload session -----------------------------
    If Not TUS_CreateSession(SessionUrl, AuthHeader, Metadata, FileSize, _
                             TimeoutMs, UploadUrl, ErrorMsg, LastStatus) Then
        GoTo Fail
    End If
    If Len(UploadUrl) = 0 Then
        ErrorMsg = "Server did not return an upload Location header."
        GoTo Fail
    End If
    LogIt LOG_INFO, FN, "Session URL: " & UploadUrl

    ' --- Step 2: open local file for binary streaming reads ------------
    hFile = FreeFile
    Open FilePath For Binary Access Read As #hFile
    FileOpen = True

    ' --- Step 3: chunk loop with per-chunk retry + HEAD reconcile ------
    Offset = 0
    Do While Offset < FileSize
        ' Determine how much to send for this chunk
        BytesToRead = ChunkBytes
        If (FileSize - Offset) < BytesToRead Then
            BytesToRead = FileSize - Offset
        End If

        ' Read the chunk from the current offset. VBA binary Seek is 1-based.
        ReDim Chunk(0 To BytesToRead - 1)
        Seek #hFile, Offset + 1
        Get #hFile, , Chunk

        Attempt = 0
        ChunkAdvanced = False

        Do While Not ChunkAdvanced
            Attempt = Attempt + 1

            If TUS_SendChunk(UploadUrl, Offset, Chunk, AuthHeader, _
                             TimeoutMs, NewOffset, ChunkItemUrl, ErrorMsg, _
                             LastStatus) Then
                Offset = NewOffset
                ChunkAdvanced = True
                ' Only the PATCH that completes the upload names the File
                If Len(ChunkItemUrl) > 0 Then ItemUrl = ChunkItemUrl
            Else
                If Attempt >= MaxAttempts Then
                    ErrorMsg = "TUS chunk PATCH permanently failed at offset " & _
                               Offset & " after " & Attempt & " attempts: " & ErrorMsg
                    GoTo Fail
                End If

                WaitSec = RetryBackoffSec * CLng(2 ^ (Attempt - 1))
                If WaitSec > MAX_BACKOFF_SEC Then WaitSec = MAX_BACKOFF_SEC

                LogIt LOG_WARNING, FN, _
                    "Chunk at offset " & Offset & " failed (attempt " & _
                    Attempt & "/" & MaxAttempts & "): " & ErrorMsg & _
                    ". Retrying in " & WaitSec & "s..."

                Sleep WaitSec * 1000&

                ' Ask server where it actually is.
                HeadOk = TUS_GetOffset(UploadUrl, AuthHeader, TimeoutMs, _
                                       ServerOffset, ErrorMsg)
                If HeadOk Then
                    If ServerOffset > Offset Then
                        ' PATCH (or part of it) did land; advance past this chunk.
                        LogIt LOG_INFO, FN, _
                            "Server reports offset " & ServerOffset & _
                            " (client had " & Offset & "). Resuming from server offset."
                        Offset = ServerOffset
                        ChunkAdvanced = True    ' outer loop re-reads from new offset
                    ElseIf ServerOffset < Offset Then
                        ' Defensive: server somehow lost bytes it had ACKed.
                        LogIt LOG_WARNING, FN, _
                            "Server offset (" & ServerOffset & _
                            ") is behind client (" & Offset & "). Rolling back."
                        Offset = ServerOffset
                        ChunkAdvanced = True
                    Else
                        ' ServerOffset == offset -> PATCH genuinely didn't land;
                        ' inner loop iterates and retries the same chunk.
                    End If
                Else
                    LogIt LOG_WARNING, FN, _
                        "HEAD to query server offset also failed: " & ErrorMsg & _
                        ". Will retry same chunk."
                End If
            End If
        Loop

        LogIt LOG_INFO, FN, _
            "Progress: " & Offset & "/" & FileSize & _
            " (" & Int((Offset * 100) / FileSize) & "%)"
    Loop

    ' --- Cleanup on success --------------------------------------------
    Close #hFile
    FileOpen = False

    Set Result = New Dictionary
    Result.Add "success", True
    Result.Add "file_name", FileName
    Result.Add "size", FileSize
    Result.Add "folder_path", FolderPath
    If Len(ItemUrl) > 0 Then
        Result.Add "resource_url", ItemUrl
    Else
        ' The last PATCH's answer was lost (a HEAD found the upload
        ' complete) or the server sent no Location
        LogIt LOG_WARNING, FN, "The server did not name the uploaded File"
    End If
    LogIt LOG_INFO, FN, _
        "TUS upload complete: " & FileName & " (" & FileSize & " bytes)"
    Set DoTusUpload = Result
    Exit Function

Fail:
    If FileOpen Then
        On Error Resume Next
        Close #hFile
        On Error GoTo 0
        FileOpen = False
    End If
    LogIt LOG_ERROR, FN, ErrorMsg
    If Result Is Nothing Then Set Result = New Dictionary
    If Result.Exists("success") Then Result("success") = False Else Result.Add "success", False
    If Result.Exists("error") Then Result("error") = ErrorMsg Else Result.Add "error", ErrorMsg
    If LastStatus <> 0 Then
        If Result.Exists("status_code") Then Result("status_code") = LastStatus _
                                        Else Result.Add "status_code", LastStatus
    End If
    Set DoTusUpload = Result
    Exit Function

ErrorHandler:
    ' Kept first: every On Error statement clears Err
    ErrorMsg = "Unhandled error " & Err.Number & ": " & Err.Description
    If FileOpen Then
        On Error Resume Next
        Close #hFile
        On Error GoTo 0
        FileOpen = False
    End If
    LogIt LOG_ERROR, FN, ErrorMsg
    If Result Is Nothing Then Set Result = New Dictionary
    If Result.Exists("success") Then Result("success") = False Else Result.Add "success", False
    If Result.Exists("error") Then Result("error") = ErrorMsg Else Result.Add "error", ErrorMsg
    Set DoTusUpload = Result
End Function

'=======================================================
' HTTP HELPERS (late-bound WinHttp)
'=======================================================

'=======================================================
' Function: TUS_CreateSession
' Purpose: POST to @tus-upload or @tus-replace
'
' Description:
'   On HTTP 201 sets UploadUrl from the Location header.
'
' Parameters:
'   SessionUrl - the @tus-upload / @tus-replace URL
'   AuthHeader - the Authorization header value
'   Metadata   - the Upload-Metadata header value
'   FileSize   - the Upload-Length, bytes
'   TimeoutMs  - per-request timeout
'   UploadUrl  - out: the session URL from Location
'   ErrorMsg   - out: the failure, when it fails
'   StatusCode - out: the HTTP status seen
'
' Returns:
'   Boolean - True on HTTP 201
'
' Usage:
'   If Not TUS_CreateSession(Url, Auth, Meta, Size, 120000, U, E, S) Then ...
'=======================================================
Private Function TUS_CreateSession( _
    ByVal SessionUrl As String, _
    ByVal AuthHeader As String, _
    ByVal Metadata As String, _
    ByVal FileSize As Long, _
    ByVal TimeoutMs As Long, _
    ByRef UploadUrl As String, _
    ByRef ErrorMsg As String, _
    ByRef StatusCode As Long _
) As Boolean

    Dim Http As Object
    On Error GoTo ErrorHandler

    Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
    Http.SetTimeouts TimeoutMs, TimeoutMs, TimeoutMs, TimeoutMs
    Http.Open "POST", SessionUrl, False
    Http.setRequestHeader "Authorization", AuthHeader
    Http.setRequestHeader "Tus-Resumable", "1.0.0"
    Http.setRequestHeader "Upload-Length", CStr(FileSize)
    Http.setRequestHeader "Upload-Metadata", Metadata
    Http.setRequestHeader "Accept", "application/json"
    Http.send   ' empty body

    StatusCode = Http.Status
    If StatusCode = 201 Then
        UploadUrl = Http.GetResponseHeader("Location")
        TUS_CreateSession = True
    Else
        ErrorMsg = "TUS create failed: HTTP " & StatusCode & " " & Http.StatusText
        TUS_CreateSession = False
    End If
    Exit Function

ErrorHandler:
    ErrorMsg = "TUS create exception " & Err.Number & ": " & Err.Description
    TUS_CreateSession = False
End Function

'=======================================================
' Function: TUS_SendChunk
' Purpose: PATCH one chunk to an upload session URL
'
' Description:
'   On HTTP 204 sets NewOffset from the Upload-Offset response header;
'   falls back to offset + bytes sent if the header is missing. The
'   PATCH that completes the upload also carries the File's URL in
'   Location (plone.restapi creates or updates the File then).
'
' Parameters:
'   UploadUrl  - the session URL
'   Offset     - where this chunk starts, bytes
'   Chunk      - the bytes to send
'   AuthHeader - the Authorization header value
'   TimeoutMs  - per-request timeout
'   NewOffset  - out: the server's offset after the PATCH
'   ItemUrl    - out: the Location header, "" when there is none
'   ErrorMsg   - out: the failure, when it fails
'   StatusCode - out: the HTTP status seen
'
' Returns:
'   Boolean - True on HTTP 204
'
' Usage:
'   If TUS_SendChunk(U, Off, Chunk, Auth, 120000, NewOff, Item, E, S) Then ...
'=======================================================
Private Function TUS_SendChunk( _
    ByVal UploadUrl As String, _
    ByVal Offset As Long, _
    ByRef Chunk() As Byte, _
    ByVal AuthHeader As String, _
    ByVal TimeoutMs As Long, _
    ByRef NewOffset As Long, _
    ByRef ItemUrl As String, _
    ByRef ErrorMsg As String, _
    ByRef StatusCode As Long _
) As Boolean

    Dim Http As Object
    Dim Hdr As String
    Dim ChunkLen As Long
    On Error GoTo ErrorHandler

    ItemUrl = vbNullString
    ChunkLen = UBound(Chunk) - LBound(Chunk) + 1

    Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
    Http.SetTimeouts TimeoutMs, TimeoutMs, TimeoutMs, TimeoutMs
    Http.Open "PATCH", UploadUrl, False
    Http.setRequestHeader "Authorization", AuthHeader
    Http.setRequestHeader "Tus-Resumable", "1.0.0"
    Http.setRequestHeader "Upload-Offset", CStr(Offset)
    Http.setRequestHeader "Content-Type", "application/offset+octet-stream"
    Http.send Chunk

    StatusCode = Http.Status
    If StatusCode = 204 Then
        Hdr = Http.GetResponseHeader("Upload-Offset")
        If Len(Hdr) > 0 Then
            NewOffset = CLng(Hdr)
        Else
            NewOffset = Offset + ChunkLen
        End If
        ' GetResponseHeader raises when the header is absent
        On Error Resume Next
        ItemUrl = Http.GetResponseHeader("Location")
        On Error GoTo ErrorHandler
        TUS_SendChunk = True
    Else
        ErrorMsg = "PATCH failed: HTTP " & StatusCode & " " & Http.StatusText
        TUS_SendChunk = False
    End If
    Exit Function

ErrorHandler:
    ErrorMsg = "PATCH exception " & Err.Number & ": " & Err.Description
    TUS_SendChunk = False
End Function

'=======================================================
' Function: TUS_GetOffset
' Purpose: HEAD the upload URL to discover the server's current offset
'
' Parameters:
'   UploadUrl  - the session URL
'   AuthHeader - the Authorization header value
'   TimeoutMs  - per-request timeout
'   Offset     - out: the server's offset
'   ErrorMsg   - out: the failure, when it fails
'
' Returns:
'   Boolean - True when the server answered with an Upload-Offset
'
' Usage:
'   If TUS_GetOffset(U, Auth, 120000, ServerOff, E) Then ...
'=======================================================
Private Function TUS_GetOffset( _
    ByVal UploadUrl As String, _
    ByVal AuthHeader As String, _
    ByVal TimeoutMs As Long, _
    ByRef Offset As Long, _
    ByRef ErrorMsg As String _
) As Boolean

    Dim Http As Object
    Dim Hdr As String
    Dim Status As Long
    On Error GoTo ErrorHandler

    Set Http = CreateObject("WinHttp.WinHttpRequest.5.1")
    Http.SetTimeouts TimeoutMs, TimeoutMs, TimeoutMs, TimeoutMs
    Http.Open "HEAD", UploadUrl, False
    Http.setRequestHeader "Authorization", AuthHeader
    Http.setRequestHeader "Tus-Resumable", "1.0.0"
    Http.send

    Status = Http.Status
    ' Accept 200 (newer) or 204 (older) per TUS spec history.
    If Status = 200 Or Status = 204 Then
        Hdr = Http.GetResponseHeader("Upload-Offset")
        If Len(Hdr) > 0 Then
            Offset = CLng(Hdr)
            TUS_GetOffset = True
        Else
            ErrorMsg = "HEAD returned no Upload-Offset header."
            TUS_GetOffset = False
        End If
    Else
        ErrorMsg = "HEAD failed: HTTP " & Status & " " & Http.StatusText
        TUS_GetOffset = False
    End If
    Exit Function

ErrorHandler:
    ErrorMsg = "HEAD exception " & Err.Number & ": " & Err.Description
    TUS_GetOffset = False
End Function

'=======================================================
' UTILITY HELPERS
'=======================================================

'=======================================================
' Function: BuildTusSessionUrl
' Purpose: Construct the session-creation URL
'
' Description:
'   For @tus-replace FolderPath is the existing file's path; for
'   @tus-upload it is the parent folder's path (empty for the site root).
'
' Parameters:
'   BaseURL    - the site URL
'   FolderPath - the file's or the parent folder's path
'   IsReplace  - True for @tus-replace
'
' Returns:
'   String - "<site>/++api++/<path>/@tus-upload" or "...@tus-replace"
'
' Usage:
'   Url = BuildTusSessionUrl("https://site/", "downloads", False)
'=======================================================
Private Function BuildTusSessionUrl( _
    ByVal BaseURL As String, _
    ByVal FolderPath As String, _
    ByVal IsReplace As Boolean _
) As String

    Dim Clean As String
    Dim Base As String
    Dim Endpoint As String

    ' Strip base URL if embedded in FolderPath
    Clean = Replace(FolderPath, BaseURL, vbNullString)
    Clean = Replace(Clean, "\", "/")

    ' Collapse runs of slashes
    Do While InStr(Clean, "//") > 0
        Clean = Replace(Clean, "//", "/")
    Loop
    ' Trim leading/trailing slashes
    Do While Left$(Clean, 1) = "/"
        Clean = Mid$(Clean, 2)
    Loop
    Do While Len(Clean) > 0 And Right$(Clean, 1) = "/"
        Clean = Left$(Clean, Len(Clean) - 1)
    Loop

    Base = BaseURL
    Do While Len(Base) > 0 And Right$(Base, 1) = "/"
        Base = Left$(Base, Len(Base) - 1)
    Loop

    If IsReplace Then
        Endpoint = "@tus-replace"
    Else
        Endpoint = "@tus-upload"
    End If

    If Len(Clean) = 0 Then
        BuildTusSessionUrl = Base & "/++api++/" & Endpoint
    Else
        BuildTusSessionUrl = Base & "/++api++/" & Clean & "/" & Endpoint
    End If
End Function

'=======================================================
' Function: TUS_GetContentType
' Purpose: Return the MIME type for a file extension
'
' Description:
'   Unknown extensions give "application/octet-stream" (Tools_Plone's
'   own list gives "*/*").
'
' Parameters:
'   FileExt - the extension, without the dot
'
' Returns:
'   String - the MIME type
'
' Usage:
'   CT = TUS_GetContentType("pdf")   ' "application/pdf"
'=======================================================
Private Function TUS_GetContentType(ByVal FileExt As String) As String
    Select Case LCase$(FileExt)
        Case "txt", "csv":  TUS_GetContentType = "text/plain"
        Case "jpeg", "jpg": TUS_GetContentType = "image/jpeg"
        Case "gif":         TUS_GetContentType = "image/gif"
        Case "ico":         TUS_GetContentType = "image/x-icon"
        Case "png":         TUS_GetContentType = "image/png"
        Case "pdf":         TUS_GetContentType = "application/pdf"
        Case "xls":         TUS_GetContentType = "application/vnd.ms-excel"
        Case "xlsx":        TUS_GetContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        Case "xlsm":        TUS_GetContentType = "application/vnd.ms-excel.sheet.macroEnabled.12"
        Case "doc":         TUS_GetContentType = "application/msword"
        Case "docx":        TUS_GetContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        Case "docm":        TUS_GetContentType = "application/vnd.ms-word.document.macroEnabled.12"
        Case "dotx":        TUS_GetContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.template"
        Case "dotm":        TUS_GetContentType = "application/vnd.ms-word.template.macroEnabled.12"
        Case "exe":         TUS_GetContentType = "application/vnd.microsoft.portable-executable"
        Case "msi":         TUS_GetContentType = "application/x-msdownload"
        Case "zip":         TUS_GetContentType = "application/zip"
        Case Else:          TUS_GetContentType = "application/octet-stream"
    End Select
End Function

'=======================================================
' Function: TUS_Base64EncodeString
' Purpose: Base64-encode a string
'
' Description:
'   Local, so the module needs no Base64Encode from elsewhere. Uses the
'   system ANSI codepage (StrConv vbFromUnicode): for pure ASCII -
'   the MIME types above and typical file names - the same bytes as
'   UTF-8, which TUS Upload-Metadata expects. Non-ASCII file names
'   would need a UTF-8 path here.
'
' Parameters:
'   Text - the string
'
' Returns:
'   String - its base64 form
'
' Usage:
'   Auth = "Basic " & TUS_Base64EncodeString(User & ":" & Pwd)
'=======================================================
Private Function TUS_Base64EncodeString(ByVal Text As String) As String
    Dim Bytes() As Byte
    Bytes = StrConv(Text, vbFromUnicode)
    TUS_Base64EncodeString = TUS_Base64EncodeBytes(Bytes)
End Function

'=======================================================
' Function: TUS_Base64EncodeBytes
' Purpose: Base64-encode a byte array through MSXML
'
' Parameters:
'   Bytes - the Bytes
'
' Returns:
'   String - their base64 form, no line breaks ("" on error)
'
' Usage:
'   S = TUS_Base64EncodeBytes(Bytes)
'=======================================================
Private Function TUS_Base64EncodeBytes(ByRef Bytes() As Byte) As String
    Dim XML As Object
    Dim Node As Object

    On Error GoTo ErrorHandler

    Set XML = CreateObject("MSXML2.DOMDocument")
    Set Node = XML.createElement("b64")
    Node.DataType = "bin.base64"
    Node.nodeTypedValue = Bytes
    TUS_Base64EncodeBytes = Replace(Replace(Node.Text, vbCrLf, vbNullString), vbLf, vbNullString)
    Exit Function

ErrorHandler:
    TUS_Base64EncodeBytes = vbNullString
End Function

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log, or to the Immediate window
'
' Description:
'   With NO_TOOLS_LOG = 1 the line goes to the Immediate window;
'   otherwise to Tools_Log's WriteLog, marked as a library source.
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR. Required.
'   ProcName - name of the calling procedure. Required.
'   Text     - the message. Required.
'
' Usage:
'   LogIt LOG_ERROR, FN, ErrorMsg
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
' END OF MODULE
'=======================================================
