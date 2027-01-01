Attribute VB_Name = "Tools_Reg"
Option Explicit

'=======================================================
' Module: Tools_Reg
' Library: VBA-Utilities
' Purpose: Low-level Windows Registry API wrapper
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.6
' Platforms: Windows (advapi32.dll and shlwapi.dll registry API)
'
' Description:
'   Reads, writes and deletes registry values and keys through the
'   Windows API, for 32-bit and 64-bit Office. Values are REG_SZ strings
'   or REG_DWORD numbers. A key path may start with a root name
'   (HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE, HKEY_CLASSES_ROOT, HKEY_USERS,
'   HKEY_CURRENT_CONFIG); without one it is taken as under
'   HKEY_CURRENT_USER and a warning is logged, once per call.
'   Failures are logged and reported through the
'   return value; GetLastRegError gives the last API return code.
'
' Security Notes:
'   - All registry operations are restricted to HKEY_CURRENT_USER
'     unless explicitly specified with HKEY prefix
'   - Proper error checking on All API calls
'   - Buffer overflow protection
'   - Input validation on All public functions
'
' Usage:
'   SetReg "ServerURL", "https://example.com", "HKEY_CURRENT_USER\Software\MyApp"   ' REG_SZ
'   SetReg "Count", "5", "HKEY_CURRENT_USER\Software\MyApp", REG_DWORD   ' REG_DWORD
'   SetReg "Mode", "1", "Software\MyApp"   ' no root: HKEY_CURRENT_USER, logs a warning
'   Debug.Print GetReg("ServerURL", "HKEY_CURRENT_USER\Software\MyApp")
'   Dim SubKey As Variant
'   For Each SubKey In GetRegSubKeys("HKEY_CURRENT_USER\Software\MyApp")   ' child keys
'       Debug.Print SubKey
'   Next SubKey
'   DelKey "HKEY_CURRENT_USER\Software\MyApp", "ServerURL"   ' one value
'   DelKey "HKEY_CURRENT_USER\Software\MyApp\Temp"          ' key and subkeys
'
' Module Variables:
'   RegErrNum - return code of the last registry API call (GetLastRegError)
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Reference: none - Win32 API only (advapi32.dll, shlwapi.dll)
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
'   v2.6 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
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
'       * GetReg returns "" for a REG_SZ value of size 0 instead of
'         raising error 5.
'       * SetReg, EnsureKey, CreateNewKey: RegCreateKeyEx's disposition
'         gets its own Long (it shared RegErrNum, the return value).
'         ERROR_BADKEY (2) renamed ERROR_FILE_NOT_FOUND.
'       * Declares: DWORD parameters and LONG returns are Long, handles
'         and pointers LongPtr. #Else branch fixed so it compiles
'         (RegDeleteKeyValue Alias, String class argument, Long handles).
'         Public signatures unchanged on VBA7.
'       * GetHKey logs a warning (LOG_WARNING) for a key path with no
'         HKEY_ root; it still uses HKEY_CURRENT_USER.
'   v2.1 - 26-10-08
'       * Docs: house banner (Library, Author, Platforms, Usage, Module
'         Variables); Dependencies corrected (AB_GlobalConstants dropped).
'       * Logs through a private LogIt, so Tools_Log is optional;
'         LOG_INFO / LOG_WARNING / LOG_ERROR replace Info / Warning / Error.
'       * GetRegSubKeys: a long key name overran the name buffer; now
'         sized for 256 chars. BUF_SIZE removed.
'       * SetReg, EnsureKey, CreateNewKey open keys with KEY_READ Or
'         KEY_WRITE, not KEY_All_ACCESS; KEY_READ / KEY_WRITE added.
'   v2.0 - Nov 2025
'       * Added comprehensive error handling
'       * Added input validation
'       * Added documentation headers
'       * Improved DelKey with validation
'       * Added error logging
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_Reg.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' CONSTANTS
'=======================================================

' Longest registry key name in characters: 255 plus the terminating null
' (RegEnumKeyExW counts its buffer in WCHARs)
Private Const MAX_KEY_CHARS As Long = 256

' Module name for logging
Private Const MODULE_NAME As String = "Tools_Reg"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' TYPE DEFINITIONS
'=======================================================

' Windows FILETIME structure
Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

'=======================================================
' ENUMERATIONS
'=======================================================

' Registry root keys
Private Enum RegistryRootEnum
    HKEY_CLASSES_ROOT = &H80000000
    HKEY_CURRENT_USER = &H80000001
    HKEY_LOCAL_MACHINE = &H80000002
    HKEY_USERS = &H80000003
    HKEY_CURRENT_CONFIG = &H80000005
    rrDynData = &H80000006
End Enum

' Registry access levels
Private Enum RegKeyAccessLevel
    ' Not used: the real KEY_ALL_ACCESS is &HF003F. &H3F lacks the
    ' standard rights (READ_CONTROL and the rest), and the calls here only
    ' create keys and read or write values, so they ask for
    ' KEY_READ Or KEY_WRITE instead.
    KEY_All_ACCESS = &H3F
    KEY_READ = &H20019        ' STANDARD_RIGHTS_READ + query, enumerate, notify
    KEY_WRITE = &H20006       ' STANDARD_RIGHTS_WRITE + set value, create subkey
    KEY_WOW64_64KEY = &H100&  ' 32-bit app to access 64-bit hive
    KEY_WOW64_32KEY = &H200&  ' 64-bit app to access 32-bit hive
    KEY_QUERY_VALUE = &H1
    KEY_SET_VALUE = &H2
    KEY_ENUMERATE_SUB_KEYS = &H8
End Enum

' Registry value types (Public for external use)
Public Enum RegValueType
    REG_SZ = 1      ' String value
    REG_DWORD = 4   ' 32-bit number
End Enum

' Registry error codes
Private Enum RegistryErrorEnum
    ERROR_SUCCESS = 0
    ERROR_BADDB = 1
    ERROR_FILE_NOT_FOUND = 2
    ERROR_CANTOPEN = 3
    ERROR_CANTREAD = 4
    ERROR_CANTWRITE = 5
    ERROR_OUTOFMEMORY = 6
    ERROR_ARENA_TRASHED = 7
    ERROR_ACCESS_DENIED = 8
    ERROR_INVALID_PARAMETERS = 87
    ERROR_MORE_DATA_AVAILABLE = 234
    ERROR_NO_MORE_ITEMS = 259
End Enum

' Registry options
Private Const REG_OPTION_NON_VOLATILE As Long = 0

'=======================================================
' WINDOWS API DECLARATIONS
'=======================================================

#If VBA7 Then
' Delete a registry key value
Private Declare PtrSafe Function RegDeleteKeyValue Lib "advapi32.dll" Alias "RegDeleteKeyValueA" _
    (ByVal handle As LongPtr, ByVal pszSubKey As String, ByVal ValueName As String) As Long
        
' Delete a registry key and All subkeys
Private Declare PtrSafe Function RegDeleteKey Lib "shlwapi.dll" Alias "SHDeleteKeyA" _
    (ByVal hKey As LongPtr, ByVal pszSubKey As String) As Long

' Close a registry key handle
Private Declare PtrSafe Function RegCloseKey Lib "advapi32.dll" _
    (ByVal hKey As LongPtr) As Long

' Create a registry key
Private Declare PtrSafe Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As String, ByVal dwOptions As Long, ByVal samDesired As Long, _
    ByVal lpSecurityAttributes As LongPtr, phkResult As LongPtr, lpdwDisposition As Long) As Long

' Open a registry key
Private Declare PtrSafe Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal ulOptions As Long, _
    ByVal samDesired As Long, phkResult As LongPtr) As Long

' Query registry value (String)
Private Declare PtrSafe Function RegQueryValueExString Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As LongPtr, _
    lpType As Long, ByVal lpData As String, cbData As Long) As Long
    
' Query registry value (Long)
Private Declare PtrSafe Function RegQueryValueExLong Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As LongPtr, _
    lpType As Long, lpData As Long, cbData As Long) As Long
    
' Query registry value (NULL check)
Private Declare PtrSafe Function RegQueryValueExNULL Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As LongPtr, _
    lpType As Long, ByVal lpData As LongPtr, cbData As Long) As Long

' Set registry value (String)
Private Declare PtrSafe Function RegSetValueExString Lib "advapi32.dll" Alias "RegSetValueExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As Long, ByVal lpData As String, ByVal cbData As Long) As Long
    
' Set registry value (Long)
Private Declare PtrSafe Function RegSetValueExLong Lib "advapi32.dll" Alias "RegSetValueExA" _
    (ByVal hKey As LongPtr, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As Long, lpData As Long, ByVal cbData As Long) As Long

' Enumerate registry subkeys
Private Declare PtrSafe Function RegEnumKeyExW Lib "advapi32.dll" ( _
    ByVal hKey As LongPtr, ByVal i As Long, ByVal lpName As LongPtr, _
    ByRef lpcName As Long, ByVal lpReserved As LongPtr, ByVal lpClass As LongPtr, _
    ByVal lpcClass As LongPtr, lpfLastWrite As FILETIME) As Long
#Else
' 32-bit Office declarations
Private Declare Function RegDeleteKeyValue Lib "advapi32.dll" Alias "RegDeleteKeyValueA" _
    (ByVal handle As Long, ByVal pszSubKey As String, ByVal ValueName As String) As Long

Private Declare Function RegDeleteKey Lib "shlwapi.dll" Alias "SHDeleteKeyA" _
    (ByVal hKey As Long, ByVal pszSubKey As String) As Long

Private Declare Function RegCloseKey Lib "advapi32.dll" _
    (ByVal hKey As Long) As Long

Private Declare Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As String, ByVal dwOptions As Long, ByVal samDesired As Long, _
    ByVal lpSecurityAttributes As Long, phkResult As Long, lpdwDisposition As Long) As Long

Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal ulOptions As Long, _
    ByVal samDesired As Long, phkResult As Long) As Long

Private Declare Function RegQueryValueExString Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    lpType As Long, ByVal lpData As String, cbData As Long) As Long
    
Private Declare Function RegQueryValueExLong Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    lpType As Long, lpData As Long, cbData As Long) As Long
    
Private Declare Function RegQueryValueExNULL Lib "advapi32.dll" Alias "RegQueryValueExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    lpType As Long, ByVal lpData As Long, cbData As Long) As Long

Private Declare Function RegSetValueExString Lib "advapi32.dll" Alias "RegSetValueExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As Long, ByVal lpData As String, ByVal cbData As Long) As Long
    
Private Declare Function RegSetValueExLong Lib "advapi32.dll" Alias "RegSetValueExA" _
    (ByVal hKey As Long, ByVal lpValueName As String, ByVal lpReserved As Long, _
    ByVal lpType As Long, lpData As Long, ByVal cbData As Long) As Long

Private Declare Function RegEnumKeyExW Lib "advapi32.dll" ( _
    ByVal hKey As Long, ByVal i As Long, ByVal lpName As Long, _
    ByRef lpcName As Long, ByVal lpReserved As Long, ByVal lpClass As Long, _
    ByVal lpcClass As Long, lpfLastWrite As FILETIME) As Long
#End If

'=======================================================
' MODULE VARIABLES
'=======================================================

' Last registry error number (a LONG return code)
Private RegErrNum As Long

'=======================================================
' PUBLIC FUNCTIONS
'=======================================================

'=======================================================
' Function: SetReg
' Purpose: Set a registry value
'
' Description:
'   Creates the key if it does not exist, then writes the value. A
'   REG_DWORD value is converted with CLng. Failures are logged.
'
' Parameters:
'   VName     - value name. Required.
'   VData     - value data (String, or text CLng can convert for
'               REG_DWORD). Required.
'   KeyPath   - registry key path, with or without a HKEY_ root.
'               Required.
'   ValueType - REG_SZ or REG_DWORD. Optional, default REG_SZ.
'
' Returns: True if successful, False otherwise
'
' Usage:
'   success = SetReg("ServerURL", "https://example.com", _
'                    "HKEY_CURRENT_USER\Software\MyApp", REG_SZ)
'=======================================================
Public Function SetReg(ByVal VName As String, _
    ByVal VData As String, _
    ByVal KeyPath As String, _
    Optional ByVal ValueType As RegValueType = REG_SZ) As Boolean
    
#If VBA7 Then
    Dim hKey As LongPtr
    Dim KeyHand As LongPtr
#Else
    Dim hKey As Long
    Dim KeyHand As Long
#End If
    Dim Disposition As Long
    Dim LngData As Long
    Dim StrData As String
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Validate inputs
    If Not ValidateRegInputs(VName, KeyPath, ErrorMsg) Then
        LogIt LOG_ERROR, "SetReg", "Validation error: " & ErrorMsg
        SetReg = False
        Exit Function
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Create or open the key
    RegErrNum = RegCreateKeyEx(hKey, KeyPath, 0&, vbNullString, _
        REG_OPTION_NON_VOLATILE, KEY_READ Or KEY_WRITE, _
        0&, KeyHand, Disposition)
    
    If RegErrNum <> ERROR_SUCCESS Then
        LogIt LOG_ERROR, "SetReg", _
            "Failed to create key: " & KeyPath & " (Error: " & RegErrNum & ")"
        SetReg = False
        Exit Function
    End If
    
    ' Set the value based on type
    Select Case ValueType
        Case REG_SZ
            ' String value - ensure null termination
            If Right$(VData, 1) <> Chr$(0) Then
                StrData = VData & Chr$(0)
            Else
                StrData = VData
            End If
            RegErrNum = RegSetValueExString(KeyHand, VName, 0&, REG_SZ, _
                ByVal StrData, Len(StrData))
        
        Case REG_DWORD
            ' DWORD value
            LngData = CLng(VData)
            RegErrNum = RegSetValueExLong(KeyHand, VName, 0&, REG_DWORD, _
                LngData, 4&)
        
        Case Else
            LogIt LOG_ERROR, "SetReg", _
                "Invalid value type: " & ValueType
            RegCloseKey KeyHand
            SetReg = False
            Exit Function
    End Select
    
    ' Check if set was successful
    If RegErrNum <> ERROR_SUCCESS Then
        LogIt LOG_ERROR, "SetReg", _
            "Failed to set value: " & VName & " (Error: " & RegErrNum & ")"
        SetReg = False
    Else
        SetReg = True
    End If
    
    ' Close the key handle
    RegCloseKey KeyHand
    Exit Function
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "SetReg", ErrorMsg & " (Key: " & KeyPath & ")"
    If KeyHand <> 0 Then RegCloseKey KeyHand
    SetReg = False
End Function

'=======================================================
' Function: GetReg
' Purpose: Get a registry value
'
' Description:
'   Reads a REG_SZ value as a String and a REG_DWORD value as a Long.
'   An empty REG_SZ, with or without its terminating null, returns "".
'   A missing key or value returns an empty string without logging; a
'   value of any other type is logged as a warning.
'
' Parameters:
'   VName   - value name. Required.
'   KeyPath - registry key path, with or without a HKEY_ root. Required.
'
' Returns: Value data (String or Long), or empty string if not found
'
' Usage:
'   serverURL = GetReg("ServerURL", "HKEY_CURRENT_USER\Software\MyApp")
'=======================================================
Public Function GetReg(ByVal VName As String, _
    ByVal KeyPath As String) As Variant
    
#If VBA7 Then
    Dim hKey As LongPtr
    Dim KeyHand As LongPtr
#Else
    Dim hKey As Long
    Dim KeyHand As Long
#End If
    Dim LData As Long
    Dim RegType As Long
    Dim StrData As String
    Dim LngData As Long
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Initialize return value
    GetReg = vbNullString
    
    ' Validate inputs
    If Not ValidateRegInputs(VName, KeyPath, ErrorMsg) Then
        LogIt LOG_ERROR, "GetReg", "Validation error: " & ErrorMsg
        Exit Function
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Open the key
    RegErrNum = RegOpenKeyEx(hKey, KeyPath, 0, KEY_QUERY_VALUE, KeyHand)
    
    If RegErrNum <> ERROR_SUCCESS Then
        ' Key doesn't exist - not necessarily an error
        Exit Function
    End If
    
    ' Query value to get type and size
    RegErrNum = RegQueryValueExNULL(KeyHand, VName, 0&, RegType, 0&, LData)
    
    If RegErrNum <> ERROR_SUCCESS Then
        ' Value doesn't exist
        RegCloseKey KeyHand
        Exit Function
    End If
    
    ' Read value based on type
    Select Case RegType
        Case REG_SZ
            ' String value
            StrData = String$(CLng(LData), 0)
            RegErrNum = RegQueryValueExString(KeyHand, VName, 0&, REG_SZ, StrData, LData)
            
            If RegErrNum = ERROR_SUCCESS And LData > 0 Then
                ' Remove null terminator
                GetReg = Left$(StrData, CLng(LData) - 1)
            Else
                ' Failed, or an empty value stored with size 0 - no
                ' terminator to remove
                GetReg = vbNullString
            End If
        
        Case REG_DWORD
            ' DWORD value
            RegErrNum = RegQueryValueExLong(KeyHand, VName, 0&, REG_DWORD, LngData, LData)
            
            If RegErrNum = ERROR_SUCCESS Then
                GetReg = LngData
            Else
                GetReg = 0
            End If
        
        Case Else
            ' Unsupported type
            LogIt LOG_WARNING, "GetReg", _
                "Unsupported value type: " & RegType & " for " & VName
            GetReg = vbNullString
    End Select
    
    ' Close the key handle
    RegCloseKey KeyHand
    Exit Function
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "GetReg", ErrorMsg & " (Key: " & KeyPath & ")"
    If KeyHand <> 0 Then RegCloseKey KeyHand
    GetReg = vbNullString
End Function

'=======================================================
' Sub: DelKey
' Purpose: Delete a registry key or value
'
' Description:
'   If ValueName is provided, deletes only that value.
'   If ValueName is omitted, deletes the entire key and All subkeys.
'   A key or value that is not there is logged as a warning.
'
' Parameters:
'   KeyPath   - registry key path, with or without a HKEY_ root.
'               Required.
'   ValueName - value to delete. Optional, default vbNullString (delete
'               the whole key).
'
' Usage:
'   ' Delete entire key:
'   DelKey "HKEY_CURRENT_USER\Software\MyApp\Temp"
'
'   ' Delete specific value:
'   DelKey "HKEY_CURRENT_USER\Software\MyApp", "ServerURL"
'=======================================================
Public Sub DelKey(ByVal KeyPath As String, _
    Optional ByVal ValueName As String = vbNullString)
    
#If VBA7 Then
    Dim hKey As LongPtr
#Else
    Dim hKey As Long
#End If
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Len(Trim$(KeyPath)) = 0 Then
        LogIt LOG_ERROR, "DelKey", "Empty key Path provided"
        Exit Sub
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Delete value or key
    If Len(ValueName) > 0 Then
        ' Delete specific value
        RegErrNum = RegDeleteKeyValue(hKey, KeyPath, ValueName)
        
        If RegErrNum = ERROR_SUCCESS Then
            LogIt LOG_INFO, "DelKey", "Deleted value: " & ValueName
        ElseIf RegErrNum = ERROR_FILE_NOT_FOUND Or RegErrNum = ERROR_CANTOPEN Then
            ' Key doesn't exist - not an error
            LogIt LOG_WARNING, "DelKey", "Value not found: " & ValueName
        Else
            LogIt LOG_ERROR, "DelKey", _
                "Failed to delete value: " & ValueName & " (Error: " & RegErrNum & ")"
        End If
    Else
        ' Delete entire key and All subkeys
        RegErrNum = RegDeleteKey(hKey, KeyPath)
        
        If RegErrNum = ERROR_SUCCESS Then
            LogIt LOG_INFO, "DelKey", "Deleted key: " & KeyPath
        ElseIf RegErrNum = ERROR_FILE_NOT_FOUND Or RegErrNum = ERROR_CANTOPEN Then
            ' Key doesn't exist - not an error
            LogIt LOG_WARNING, "DelKey", "Key not found: " & KeyPath
        Else
            LogIt LOG_ERROR, "DelKey", _
                "Failed to delete key: " & KeyPath & " (Error: " & RegErrNum & ")"
        End If
    End If
    
    Exit Sub
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "DelKey", ErrorMsg & " (Key: " & KeyPath & ")"
End Sub

'=======================================================
' Function: GetRegSubKeys
' Purpose: Get list of subkeys under a registry key
'
' Description:
'   Enumerates the direct child keys with RegEnumKeyExW, so names are
'   read as Unicode. A key that cannot be opened is logged as a warning.
'
' Parameters:
'   KeyPath - registry key path, with or without a HKEY_ root. Required.
'
' Returns: Variant holding a String array (1-based) of subkey names, or
'          an empty array if none found
'
' Usage:
'   Dim subKeys As Variant
'   subKeys = GetRegSubKeys("HKEY_CURRENT_USER\Software\MyApp")
'=======================================================
Public Function GetRegSubKeys(ByVal KeyPath As String) As Variant
#If VBA7 Then
    Dim hKey As LongPtr
    Dim KeyHand As LongPtr
#Else
    Dim hKey As Long
    Dim KeyHand As Long
#End If
    Dim i As Long
    Dim KeyLength As Long
    Dim LastWriteTime As FILETIME
    Dim Keys() As String
    Dim KeyName(0 To 2 * MAX_KEY_CHARS - 1) As Byte   ' UTF-16: 2 bytes a char
    Dim KeyText As String
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Initialize empty array
    GetRegSubKeys = Array()
    
    ' Validate input
    If Len(Trim$(KeyPath)) = 0 Then
        LogIt LOG_ERROR, "GetRegSubKeys", "Empty key Path provided"
        Exit Function
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Open the key
    RegErrNum = RegOpenKeyEx(hKey, KeyPath, 0, KEY_ENUMERATE_SUB_KEYS, KeyHand)
    
    If RegErrNum <> ERROR_SUCCESS Then
        ' Key doesn't exist or can't be opened
        LogIt LOG_WARNING, "GetRegSubKeys", _
            "Cannot open key: " & KeyPath & " (Error: " & RegErrNum & ")"
        Exit Function
    End If
    
    ' Enumerate subkeys
    i = 0
    Do
        KeyLength = MAX_KEY_CHARS  ' Reset buffer size (in chars) for next call
        
        ' Get subkey information
        RegErrNum = RegEnumKeyExW(KeyHand, i, VarPtr(KeyName(0)), KeyLength, _
            0, 0, 0, LastWriteTime)
        
        If RegErrNum <> ERROR_SUCCESS Then Exit Do
        
        i = i + 1
        ReDim Preserve Keys(1 To i)
        KeyText = KeyName                 ' bytes are UTF-16: convert as-is
        Keys(i) = Left$(KeyText, KeyLength)  ' KeyLength: chars, no null
    Loop
    
    ' Close the key
    RegCloseKey KeyHand
    
    ' Clean up
    Erase KeyName
    
    ' Return array
    If i > 0 Then
        GetRegSubKeys = Keys
    End If
    
    Exit Function
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "GetRegSubKeys", ErrorMsg & " (Key: " & KeyPath & ")"
    If KeyHand <> 0 Then RegCloseKey KeyHand
    GetRegSubKeys = Array()
End Function

'=======================================================
' Function: EnsureKey
' Purpose: Create a registry key if it doesn't exist
'
' Description:
'   Creates the key, or opens it if it exists, and returns the open
'   handle. The caller is responsible for closing the handle; this
'   module's RegCloseKey is Private, so the caller needs its own.
'
' Parameters:
'   KeyPath - registry key path to create, with or without a HKEY_ root.
'             Required.
'
' Returns: Key handle, or 0 on error
'
' Usage:
'   Dim hKey As LongPtr
'   hKey = EnsureKey("HKEY_CURRENT_USER\Software\MyApp\Settings")
'=======================================================
#If VBA7 Then
Public Function EnsureKey(ByVal KeyPath As String) As LongPtr
#Else
Public Function EnsureKey(ByVal KeyPath As String) As Long
#End If
#If VBA7 Then
    Dim hKey As LongPtr
    Dim KeyHand As LongPtr
#Else
    Dim hKey As Long
    Dim KeyHand As Long
#End If
    Dim Disposition As Long
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Len(Trim$(KeyPath)) = 0 Then
        LogIt LOG_ERROR, "EnsureKey", "Empty key Path provided"
        EnsureKey = 0
        Exit Function
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Create the key
    RegErrNum = RegCreateKeyEx(hKey, KeyPath, 0&, vbNullString, _
        REG_OPTION_NON_VOLATILE, KEY_READ Or KEY_WRITE, _
        0&, KeyHand, Disposition)
    
    If RegErrNum = ERROR_SUCCESS Then
        EnsureKey = KeyHand
    Else
        LogIt LOG_ERROR, "EnsureKey", _
            "Failed to create key: " & KeyPath & " (Error: " & RegErrNum & ")"
        EnsureKey = 0
    End If
    
    Exit Function
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "EnsureKey", ErrorMsg & " (Key: " & KeyPath & ")"
    EnsureKey = 0
End Function

'=======================================================
' Sub: CreateNewKey
' Purpose: Create a new registry key
'
' Description:
'   Creates the key (opening it if it exists) and closes the handle
'   again. The result is logged.
'
' Parameters:
'   KeyPath - registry key path to create, with or without a HKEY_ root.
'             Required.
'
' Usage:
'   CreateNewKey "HKEY_CURRENT_USER\Software\MyApp\Settings"
'=======================================================
Public Sub CreateNewKey(ByVal KeyPath As String)
#If VBA7 Then
    Dim HKey_New As LongPtr
    Dim hKey As LongPtr
#Else
    Dim HKey_New As Long
    Dim hKey As Long
#End If
    Dim Disposition As Long
    Dim ErrorMsg As String
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Len(Trim$(KeyPath)) = 0 Then
        LogIt LOG_ERROR, "CreateNewKey", "Empty key Path provided"
        Exit Sub
    End If
    
    ' Get root key handle
    hKey = GetHKey(KeyPath)
    
    ' Create the key
    RegErrNum = RegCreateKeyEx(hKey, KeyPath, 0&, vbNullString, _
        REG_OPTION_NON_VOLATILE, KEY_READ Or KEY_WRITE, _
        0&, HKey_New, Disposition)
    
    If RegErrNum = ERROR_SUCCESS Then
        RegCloseKey HKey_New
        LogIt LOG_INFO, "CreateNewKey", "Created key: " & KeyPath
    Else
        LogIt LOG_ERROR, "CreateNewKey", _
            "Failed to create key: " & KeyPath & " (Error: " & RegErrNum & ")"
    End If
    
    Exit Sub
    
ErrorHandler:
    ErrorMsg = "Error " & Err.Number & ": " & Err.Description
    LogIt LOG_ERROR, "CreateNewKey", ErrorMsg & " (Key: " & KeyPath & ")"
    If HKey_New <> 0 Then RegCloseKey HKey_New
End Sub

'=======================================================
' HELPER FUNCTIONS
'=======================================================

'=======================================================
' Function: GetHKey
' Purpose: Parse registry Path and return root key handle
'
' Description:
'   Extracts the root key (HKEY_CURRENT_USER, etc.) from the
'   full Path and returns the corresponding handle. Modifies
'   KeyPath parameter to remove the root key prefix. A path with no
'   HKEY_ root is taken as under HKEY_CURRENT_USER and logs a warning
'   (LOG_WARNING, through LogIt); an unknown root does the same.
'
' Parameters:
'   KeyPath - full registry path (modified by reference). Required.
'
' Returns: Root key handle
'
' Usage:
'   Path = "HKEY_CURRENT_USER\Software\MyApp"
'   handle = GetHKey(Path)
'   ' Path is now "Software\MyApp"
'   ' handle is HKEY_CURRENT_USER
'=======================================================
#If VBA7 Then
Private Function GetHKey(ByRef KeyPath As String) As LongPtr
#Else
Private Function GetHKey(ByRef KeyPath As String) As Long
#End If
    Dim RootKey As String
    Dim BackslashPos As Long
    
    On Error Resume Next
    
    ' Default to HKEY_CURRENT_USER if no prefix, and say so
    If Left$(KeyPath, 4) <> "HKEY" Then
        GetHKey = HKEY_CURRENT_USER
        LogIt LOG_WARNING, "GetHKey", _
            "No HKEY_ root in key path """ & KeyPath & """, using HKEY_CURRENT_USER"
        Exit Function
    End If
    
    ' Extract root key name
    BackslashPos = InStr(KeyPath, "\")
    If BackslashPos = 0 Then
        ' No subkey specified
        RootKey = KeyPath
        KeyPath = vbNullString
    Else
        RootKey = Left$(KeyPath, BackslashPos - 1)
        KeyPath = Right$(KeyPath, Len(KeyPath) - BackslashPos)
    End If
    
    ' Convert root key name to handle
    Select Case RootKey
        Case "HKEY_CLASSES_ROOT"
            GetHKey = HKEY_CLASSES_ROOT
        Case "HKEY_CURRENT_USER"
            GetHKey = HKEY_CURRENT_USER
        Case "HKEY_LOCAL_MACHINE"
            GetHKey = HKEY_LOCAL_MACHINE
        Case "HKEY_USERS"
            GetHKey = HKEY_USERS
        Case "HKEY_CURRENT_CONFIG"
            GetHKey = HKEY_CURRENT_CONFIG
        Case Else
            ' Unknown root key - default to CURRENT_USER
            GetHKey = HKEY_CURRENT_USER
            LogIt LOG_WARNING, "GetHKey", _
                "Unknown root key: " & RootKey & ", using HKEY_CURRENT_USER"
    End Select
End Function

'=======================================================
' Function: ValidateRegInputs
' Purpose: Validate registry function inputs
'
' Description:
'   Rejects an empty value name, an empty key path, and a value name
'   holding "\" or "/".
'
' Parameters:
'   VName    - value name. Required.
'   KeyPath  - key path. Required.
'   ErrorMsg - receives the reason when the inputs are invalid (output).
'              Required.
'
' Returns: True if valid, False otherwise
'
' Usage:
'   If Not ValidateRegInputs(VName, KeyPath, ErrorMsg) Then Exit Function
'=======================================================
Private Function ValidateRegInputs(ByVal VName As String, _
    ByVal KeyPath As String, _
    ByRef ErrorMsg As String) As Boolean
    
    ValidateRegInputs = False
    
    ' Check value name
    If Len(Trim$(VName)) = 0 Then
        ErrorMsg = "Empty value name"
        Exit Function
    End If
    
    ' Check key Path
    If Len(Trim$(KeyPath)) = 0 Then
        ErrorMsg = "Empty key Path"
        Exit Function
    End If
    
    ' Check for invalid characters in value name
    If InStr(VName, "\") > 0 Or InStr(VName, "/") > 0 Then
        ErrorMsg = "Value name contains invalid characters"
        Exit Function
    End If
    
    ValidateRegInputs = True
End Function

'=======================================================
' Function: GetLastRegError
' Purpose: Get the last registry error number
'
' Parameters:
'   None
'
' Returns: Last registry error code
'
' Usage:
'   If Not SetReg(...) Then
'       MsgBox "Registry error: " & GetLastRegError()
'   End If
'=======================================================
#If VBA7 Then
Public Function GetLastRegError() As LongPtr
#Else
Public Function GetLastRegError() As Long
#End If
    GetLastRegError = RegErrNum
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
