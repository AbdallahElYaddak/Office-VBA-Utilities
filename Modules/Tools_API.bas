Attribute VB_Name = "Tools_API"
Option Explicit
Option Compare Text

'=======================================================
' Module: Tools_API
' Library: VBA-Utilities
' Purpose: Judge whether an API call's result is usable
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.2
' Platforms: Windows, Mac (untested)
'
' Description:
'   IsGoodResponse judges a result by its type: a String (not "Failed ..."),
'   a Collection, an allocated array, or a VBA-Web WebResponse with status
'   200, 201 or 204. Moved out of Tools_Utilities 3.6; it counts array
'   dimensions itself (ArrayDims) instead of calling Tools_Arrays.GetDims.
'
' Usage:
'   If IsGoodResponse(Resp) Then ...
'   If IsGoodResponse(Resp, EmptyIsOkay:=True) Then ...
'
' Dependencies:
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
'
' Change Log:
'   v1.2 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.1 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.0 - 26-10-21
'       * IsGoodResponse moved here from Tools_Utilities 3.6; counts array
'         dimensions with its own ArrayDims, not Tools_Arrays.GetDims
'   Full wording and older entries: ChangeLogs/Tools_API.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_API"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'=======================================================
' Function: IsGoodResponse
' Purpose: Tell whether an API call's result is usable
'
' Description:
'   Judges Resp by its type:
'     - Empty or Nothing: EmptyIsOkay
'     - String: True unless it starts "Failed " or is empty (empty is
'       good only with EmptyIsOkay)
'     - Collection: True
'     - Array: True when it holds more than one element in a dimension
'       (an unallocated array gives EmptyIsOkay). A one-element array
'       (LBound = UBound in every dimension) counts as a BAD response
'       and gives False, even with EmptyIsOkay - one element is not
'       treated as empty
'     - Any other object: treated as a WebResponse - True for status
'       200, 201 or 204
'     - Anything else (a number, Boolean, date, Null): EmptyIsOkay,
'       without an error
'   An error (for example an object without StatusCode) is logged and
'   gives EmptyIsOkay.
'
' Parameters:
'   Resp       - the result to judge. Required.
'   EmptyIsOkay - whether an empty result counts as good. Optional,
'                 default False.
'
' Returns:
'   Boolean - True when Resp is usable
'
' Usage:
'   If Not IsGoodResponse(Resp) Then Exit Sub
'   If IsGoodResponse(Items, True) Then ...      ' empty list is fine
'=======================================================
Function IsGoodResponse(Resp As Variant, Optional EmptyIsOkay As Boolean = False) As Boolean
    Const PROC_NAME As String = "IsGoodResponse"
    Dim ResponseType As String
    
    On Error GoTo ErrorHandler
    
    ResponseType = TypeName(Resp)
    
    Select Case ResponseType
        Case "Empty"
            IsGoodResponse = EmptyIsOkay
            
        Case "String"
            IsGoodResponse = Not Resp Like "Failed *" And (Len(Resp) > 0 Or EmptyIsOkay)
            
        Case "Collection"
            IsGoodResponse = True
            
        Case "Nothing"
            IsGoodResponse = EmptyIsOkay
            
        Case Else
            ' Check if it's an array
            If InStr(ResponseType, "()") > 0 Then
                Select Case ArrayDims(Resp)
                    Case 1
                        IsGoodResponse = LBound(Resp) <> UBound(Resp)
                    Case 0
                        IsGoodResponse = EmptyIsOkay
                    Case Else
                        IsGoodResponse = LBound(Resp) <> UBound(Resp) Or _
                            LBound(Resp, 2) <> UBound(Resp, 2)
                End Select
            ElseIf Not IsObject(Resp) Then
                ' A number, Boolean, date, Null or error value: not a
                ' response. Tested first, because "Is Nothing" on a
                ' non-object raises 424.
                IsGoodResponse = EmptyIsOkay
            ElseIf Resp Is Nothing Then
                IsGoodResponse = EmptyIsOkay
            Else
                ' Assume it's a WebResponse object
                Select Case Resp.StatusCode
                    Case 200, 201, 204
                        IsGoodResponse = True
                    Case Else
                        IsGoodResponse = False
                End Select
            End If
    End Select
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description & _
        " (Type: " & TypeName(Resp) & ")"
    IsGoodResponse = EmptyIsOkay
End Function

'-------------------------------------------------------
' Function: ArrayDims
' Purpose:  Number of dimensions of an array, in plain VBA
'
' Description:
'   Tries LBound on dimension 1, 2, ... until it raises; an unallocated
'   array gives 0. Replaces Tools_Arrays.GetDims here, so the module
'   needs no other module and no Windows API.
'
' Parameters:
'   Arr - Variant: the array (a non-array gives 0)
'
' Returns:
'   Long - 0 when unallocated or not an array, else the dimension count
'
' Usage:
'   Select Case ArrayDims(Resp)
'-------------------------------------------------------
Private Function ArrayDims(ByRef Arr As Variant) As Long
    Dim n As Long
    Dim Lb As Long

    If Not IsArray(Arr) Then Exit Function
    On Error GoTo Done
    Do
        Lb = LBound(Arr, n + 1)
        n = n + 1
    Loop
Done:
    ArrayDims = n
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
