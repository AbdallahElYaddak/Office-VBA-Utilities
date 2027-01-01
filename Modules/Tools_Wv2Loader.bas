Attribute VB_Name = "Tools_Wv2Loader"
Option Explicit

'=======================================================
' Module: Tools_Wv2Loader
' Library: VBA-Utilities
' Purpose: Load WebView2Loader.dll, and give each project its own WebView2 data folder
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.2
' Platforms: Windows (x64 only; Microsoft Edge WebView2 Runtime)
'
' Description:
'   Both WebView2 stacks call the Microsoft Edge WebView2 Runtime
'   through Declares naming WebView2Loader.dll without a path: the old
'   WebView2 class (Tools_WebView2_Modal, frmWeb) and the Wv2 engine
'   (Wv2Environment, Tools_Wv2Thunks). EnsureWebView2Loader loads the
'   DLL first, so those Declares resolve. It tries, in order:
'     1. already loaded in the process
'     2. the standard DLL search path
'     3. LoaderFolder\WebView2Loader.dll, when a folder is given
'     4. the newest version folder of the installed Evergreen Runtime
'        (per-machine under Program Files (x86) / Program Files, then
'        per-user under LocalAppData)
'   On 32-bit Office it returns False: both stacks are 64-bit.
'
'   Wv2DataFolder gives the running project its own folder for WebView2
'   data - %LOCALAPPDATA%\<project file name, no extension>\WebView2 -
'   so two Office files do not share an Edge profile or settings. The Wv2
'   engine keeps there its Edge profile (Profile), the tab bar's and the
'   nav bar's pages (TabBar, NavBar) and the search-engine setting.
'   SetWv2DataName gives the folder a fixed name instead of the file
'   name, so a project whose file is renamed (a new version of a
'   template) keeps its profile - and with it, the sites' sign-ins.
'
' Usage:
'   If Not EnsureWebView2Loader() Then Exit Sub        ' before any WebView2 call
'   If Not EnsureWebView2Loader("C:\MyApp") Then ...   ' a copy shipped in C:\MyApp
'   Profile = Wv2DataFolder("Profile")                 ' created if missing
'   SetWv2DataName "My App"   ' then %LOCALAPPDATA%\My App\WebView2, whatever the file name
'
' Module Variables:
'   mDataName - the folder name set by SetWv2DataName; "" = the file name
'
' Dependencies:
'   - Tools_FileFolder: GetProjectName
'   - Reference: kernel32 API (LoadLibraryW, GetModuleHandleW), x64 only
'   - Reference: Microsoft Edge WebView2 Runtime (WebView2Loader.dll)
'   - Host: Any (x64 Office)
'
' Change Log:
'   v1.2 - 27-01-01
'       * Comments only: examples and notes worded for any project.
'   v1.1 - 26-11-01
'       * New SetWv2DataName: Wv2DataFolder uses a fixed folder name
'         instead of the project's file name.
'   v1.0 - 26-10-24
'       * EnsureWebView2Loader and FindRuntimeLoader moved here from
'         Tools_WebView2_Modal 1.9, shared by the old WebView2 stack and the
'         Wv2 engine; LoaderFolder is now optional.
'       * New Wv2DataFolder: a per-project WebView2 folder under
'         %LOCALAPPDATA%.
'   Full wording and older entries: ChangeLogs/Tools_Wv2Loader.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
#End If

Private Const LOADER_DLL As String = "WebView2Loader.dll"
Private Const DATA_SUBFOLDER As String = "WebView2"
Private Const NO_PROJECT_NAME As String = "VBA-Utilities"
Private Const BAD_NAME_CHARS As String = "\/:*?""<>|"

Private mDataName As String

'=======================================================
' Function: EnsureWebView2Loader
' Purpose: Make sure WebView2Loader.dll (x64) is loaded into the process
'
' Description:
'   Tries, in order: already loaded; a bare LoadLibrary on the standard
'   search path; LoaderFolder\WebView2Loader.dll; the copy in the
'   installed Evergreen Runtime (FindRuntimeLoader). Once loaded, a
'   Declare ... Lib "WebView2Loader.dll" resolves to it.
'
' Parameters:
'   LoaderFolder - a folder that may hold a copy of WebView2Loader.dll.
'                  Optional, default "" (step 3 skipped).
'
' Returns:
'   Boolean - True when the DLL is loaded; False when it could not be
'             found, and always on 32-bit Office
'
' Usage:
'   If Not EnsureWebView2Loader() Then MsgBox "Install the WebView2 Runtime."
'=======================================================
Public Function EnsureWebView2Loader(Optional ByVal LoaderFolder As String = "") As Boolean
#If Win64 Then
    Dim p As String

    If GetModuleHandleW(StrPtr(LOADER_DLL)) <> 0 Then
        EnsureWebView2Loader = True
        Exit Function
    End If
    If LoadLibraryW(StrPtr(LOADER_DLL)) <> 0 Then
        EnsureWebView2Loader = True
        Exit Function
    End If
    If LenB(LoaderFolder) <> 0 Then
        p = LoaderFolder & "\" & LOADER_DLL
        If LenB(Dir$(p)) <> 0 Then
            If LoadLibraryW(StrPtr(p)) <> 0 Then
                EnsureWebView2Loader = True
                Exit Function
            End If
        End If
    End If
    p = FindRuntimeLoader()
    If LenB(p) <> 0 Then
        If LoadLibraryW(StrPtr(p)) <> 0 Then
            EnsureWebView2Loader = True
            Exit Function
        End If
    End If
#End If
    EnsureWebView2Loader = False
End Function

'=======================================================
' Function: FindRuntimeLoader
' Purpose: Locate WebView2Loader.dll inside the installed Evergreen Runtime
'
' Description:
'   Looks under Program Files (x86), Program Files and LocalAppData
'   (\Microsoft\EdgeWebView\Application) and prefers the newest version
'   sub-folder that contains the DLL. Version folders are compared as
'   text, as in Tools_WebView2_Modal 1.9.
'
' Returns:
'   String - full path of the DLL, or "" if none was found
'
' Usage:
'   p = FindRuntimeLoader()
'=======================================================
Private Function FindRuntimeLoader() As String
    Dim Roots(2) As String
    Dim Best As String
    Dim BestVer As String
    Dim Names As Collection
    Dim d As String
    Dim Cand As String
    Dim i As Long
    Dim j As Long

    Roots(0) = Environ$("ProgramFiles(x86)") & "\Microsoft\EdgeWebView\Application"
    Roots(1) = Environ$("ProgramFiles") & "\Microsoft\EdgeWebView\Application"
    Roots(2) = Environ$("LOCALAPPDATA") & "\Microsoft\EdgeWebView\Application"
    For i = 0 To UBound(Roots)
        Set Names = New Collection
        If LenB(Dir$(Roots(i), vbDirectory)) <> 0 Then
            d = Dir$(Roots(i) & "\*", vbDirectory)
            Do While LenB(d) <> 0
                If d <> "." And d <> ".." Then Names.Add d
                d = Dir$()
            Loop
        End If
        For j = 1 To Names.Count
            Cand = Roots(i) & "\" & Names(j) & "\" & LOADER_DLL
            If LenB(Dir$(Cand)) <> 0 Then
                If Names(j) > BestVer Then
                    BestVer = Names(j)
                    Best = Cand
                End If
            End If
        Next j
    Next i
    FindRuntimeLoader = Best
End Function

'=======================================================
' Sub: SetWv2DataName
' Purpose: Give the project's WebView2 data folder a fixed name instead of the file name
'
' Description:
'   From the next Wv2DataFolder call on, the folder is
'   %LOCALAPPDATA%\<Name>\WebView2. Lasts until it is set again or the
'   project's module state is reset; Tools_Wv2Modal.ShowWv2Browser's
'   DataName sets it on every call, so a reset cannot undo it there.
'   Folders already opened keep their place (a window open now keeps
'   its profile).
'
' Parameters:
'   Name - the folder name, one level ("My App"); "" goes back to
'          the project's file name. Required. A name with \ / : * ? " < > |
'          raises error 5.
'
' Usage:
'   SetWv2DataName "My App"
'=======================================================
Public Sub SetWv2DataName(ByVal Name As String)
    Dim i As Long

    Name = Trim$(Name)
    For i = 1 To Len(BAD_NAME_CHARS)
        If InStr(Name, Mid$(BAD_NAME_CHARS, i, 1)) > 0 Then
            Err.Raise 5, "Tools_Wv2Loader.SetWv2DataName", _
                "A WebView2 data folder name cannot contain \ / : * ? "" < > |: " & Name
        End If
    Next i
    mDataName = Name
End Sub

'=======================================================
' Function: Wv2DataFolder
' Purpose: The running project's WebView2 data folder, or a sub-folder of it, created if missing
'
' Description:
'   %LOCALAPPDATA%\<project file name without its extension>\WebView2,
'   then SubFolder below it. The project file is the one holding this
'   code (Tools_FileFolder.GetProjectName): "Letters.dotm" gives
'   %LOCALAPPDATA%\Letters\WebView2. A project with no file name uses
'   "VBA-Utilities". The name set by SetWv2DataName, if any, replaces
'   the file name. Every missing folder on the way is created.
'
' Parameters:
'   SubFolder - a folder below the data folder ("Profile", "TabBar").
'               Optional, default "" (the data folder itself).
'
' Returns:
'   String - the folder, no trailing backslash; "" when LOCALAPPDATA is
'            not set or a folder could not be created
'
' Usage:
'   ProfileFolder = Wv2DataFolder("Profile")
'=======================================================
Public Function Wv2DataFolder(Optional ByVal SubFolder As String = "") As String
    Dim Project As String
    Dim p As Long
    Dim Path As String

    If LenB(Environ$("LOCALAPPDATA")) = 0 Then Exit Function
    If LenB(mDataName) <> 0 Then
        Project = mDataName
    Else
        Project = GetProjectName()
        p = InStrRev(Project, ".")
        If p > 1 Then Project = Left$(Project, p - 1)
        If LenB(Project) = 0 Then Project = NO_PROJECT_NAME
    End If

    Path = Environ$("LOCALAPPDATA") & "\" & Project & "\" & DATA_SUBFOLDER
    If LenB(SubFolder) <> 0 Then Path = Path & "\" & SubFolder
    If Not MakeFolders(Path) Then Exit Function
    Wv2DataFolder = Path
End Function

'=======================================================
' Function: MakeFolders
' Purpose: Create a folder and every missing parent
'
' Parameters:
'   Path - the folder, no trailing backslash. Required.
'
' Returns:
'   Boolean - True when the folder exists afterwards
'
' Usage:
'   If Not MakeFolders(Path) Then Exit Function
'=======================================================
Private Function MakeFolders(ByVal Path As String) As Boolean
    Dim Parts() As String
    Dim Cur As String
    Dim i As Long

    On Error GoTo Failed
    If FolderExists(Path) Then
        MakeFolders = True
        Exit Function
    End If
    Parts = Split(Path, "\")
    Cur = Parts(0)
    For i = 1 To UBound(Parts)
        Cur = Cur & "\" & Parts(i)
        If Not FolderExists(Cur) Then MkDir Cur
    Next i
    MakeFolders = True
    Exit Function
Failed:
    MakeFolders = False
End Function

'=======================================================
' Function: FolderExists
' Purpose: Whether a folder exists, hidden and system folders included
'
' Description:
'   GetAttr, not Dir$(Path, vbDirectory): Dir$ leaves hidden folders out (AppData is
'   one), so MakeFolders took %LOCALAPPDATA%'s parents for missing and failed on MkDir
'   (measured 26-10-25); and Dir$ also answers for a file of that name.
'
' Parameters:
'   Path - the folder. Required.
'
' Returns:
'   Boolean - True when Path is an existing folder
'
' Usage:
'   If Not FolderExists(Cur) Then MkDir Cur
'=======================================================
Private Function FolderExists(ByVal Path As String) As Boolean
    On Error Resume Next
    FolderExists = (GetAttr(Path) And vbDirectory) = vbDirectory
End Function
