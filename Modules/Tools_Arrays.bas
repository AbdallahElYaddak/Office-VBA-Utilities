Attribute VB_Name = "Tools_Arrays"
Option Explicit
Option Compare Text
Option Private Module

'=======================================================
' Module: Tools_Arrays
' Library: VBA-Utilities
' Purpose: Array manipulation and conversion utilities
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 5.2
' Platforms: Windows; Mac partly (GetDims uses the Win32 RtlMoveMemory, so
'             ArrToColl, ArrToDict, ArrToJSON, GetDimsAndBounds,
'             MatchInArray, Sort2DArray, Sort2DArrayMulti and
'             TransposeArray fail there; the rest is plain VBA, untested)
'
' Description:
'   Provides comprehensive utilities for working with arrays including:
'   - Array/Collection/Dictionary conversions
'   - Sorting (1D and 2D arrays, single and multi-column; dictionaries)
'   - Filtering and searching
'   - JSON serialization
'   - Dimension analysis using Windows API
'
'   Sorting is a stable bottom-up merge sort over an index vector (since
'   v5.2; a quicksort before). Every sort orders the index and writes the
'   result out once, so a row or value is copied a single time however
'   much it moves. Equal keys keep their original order, in 1D sorts too.
'   (The exchange sort replaced in v3.0 was not stable, so rows with equal
'   keys can come out in a different order than they did under v2.0.)
'
'   Empty and Null count as numbers worth 0 against another number, and
'   as an empty string against text, so they sort where 0 or "" would.
'   Before v5.0 both compared as text even against numbers, which put
'   them ahead of every negative value.
'
' Usage:
'   Dim sorted As Variant
'   sorted = Sort2DArray(data, 2)                      ' by column 2, ascending
'   sorted = Sort2DArrayMulti(data, Array(1, 3), , , Array(True, False))
'   sorted = Sort1DArray(names, True, True)            ' sort then de-duplicate
'   SortDictionary totals                              ' in place, by key
'
'   Dim json As String
'   json = ArrToJSON(data, "Users", True)              ' first row as headers
'
'   Dim hit As Variant
'   hit = MatchInArray("John", names)                  ' index, or Empty
'
'   Dim values As Variant
'   values = ItemsToArray(myDict)                      ' 1-based, types kept
'
' Module Variables:
'   MODULE_NAME           - module name written into every log line
'
' Dependencies:
'   - Dictionary: Dictionary (CollToDict, ArrToDict, ArrToColl)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any
'
' Public Functions:
'   - IsArrayAllocated   : Test whether a Variant holds a usable array
'   - ArrToJSON          : Convert 2D array to JSON string
'   - GetDims            : Get number of dimensions in an array
'   - GetDimsAndBounds   : Get dimensions with lower/upper bounds
'   - CollToDict         : Convert Collection to Dictionary
'   - ArrToDict          : Convert Array to Dictionary
'   - RemoveDuplicates   : Unique values of an array, as strings
'   - ArrToColl          : Convert Array to Collection
'   - Filter2DArray      : Filter rows in a 2D array by column value
'   - CollToArr          : Convert Collection to String array
'   - CollTo2DArr        : Convert Collection to 2D array
'   - ItemsToArray       : Collection or Dictionary items to a Variant array
'   - TransposeArray     : Transpose a 2D array
'   - MatchInArray       : Find value position in 1D array
'   - Sort2DArrayMulti   : Sort 2D array by multiple columns
'   - Sort2DArray        : Sort 2D array by single column
'   - Sort1DArray        : Sort 1D array
'   - SortDictionary     : Sort a Dictionary in place, by key or by item
'   - Max2DArrayValue    : Find maximum value in 2D array
'   - Min2DArrayValue    : Find minimum value in 2D array
'   - FindExtreme2DPos   : Find position of min/max in 2D array
'   - FindAll            : Row indexes of a column array whose value is in a list
'   - MaxIfArr           : Index of the max/min X among items equal to a value
'   - MaxIfsArr          : Row of the max/min X among rows matching any of several values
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
'   v5.2 - 26-11-17
'       * Every sort is a stable bottom-up merge sort (was a quicksort):
'         as fast or faster on every input timed, about 10x on sorted
'         input. Same order as before for 2D sorts and SortDictionary.
'       * Sort1DArray: values that compare equal ("Name" and "NAME", or
'         Empty and 0) keep their original order; they could come out in
'         any order before.
'   v5.1 - 26-11-17
'       * SortDictionary added: sorts a Dictionary (the class or a
'         Scripting.Dictionary) in place, by key or by item, in the
'         order of the other sorts here; ties keep their order.
'   v5.0 - 26-11-15
'       * Empty and Null are numbers worth 0 in every comparison the sorts
'         make (CompareValues, through the new ToDouble). They used to
'         compare as text, which put them ahead of every negative number.
'       * Sort1DArray with RemoveDuplicates returns an array based at the
'         input's LBound; the de-duplicated result was always 1-based.
'       * ArrToDict: the note on case says duplicates are judged by the
'         Dictionary's CompareMode, so "A" and "a" are different values.
'   v4.4 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v4.3 - 26-10-23
'       * FindAll, MaxIfArr and MaxIfsArr added, moved from Tools_Xl_Cells
'         (Pending): any bounds, Empty for no match, plain VBA (Host Any).
'   v4.2 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v4.1 - 26-10-21
'       * ToStr and CollExists (+ ObjectEquals) moved here from Tools_Utilities 3.6
'   v4.0 - 26-10-21
'       * Filter2DArray / Filter2DArr: Empty when no row matches (was the
'         whole input, transposed for DimensionToFilter = 1); header rows
'         only when only they match; no empty trailing record for 0-based
'         input.
'       * ItemsToArray added: Collection or Dictionary items to a 1-based
'         Variant array, types and objects kept. CollToArr stays the
'         String version and points to it.
'       * Docs: tied rows keep their original order, which v2.0's exchange
'         sort did not - v3.0's "same order as v2.0" was wrong.
'   v3.6 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v3.5 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   Full wording and older entries: ChangeLogs/Tools_Arrays.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Arrays"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Separator ToStr puts between items - same value as the project's
' Global_Constants.Separator
Private Const Separator As String = "|||"

'=======================================================
' Windows API Declarations for Array Dimension Detection
'=======================================================
#If VBA7 Then
Private Type Pointer
    Value As LongPtr
End Type
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" _
    (ByRef Dest As Any, ByRef Src As Any, ByVal Size As LongPtr)
#Else
Private Type Pointer
    Value As Long
End Type
Private Declare Sub RtlMoveMemory Lib "kernel32.dll" _
    (ByRef dest As Any, ByRef src As Any, ByVal Size As Long)
#End If

'=======================================================
' Type: TtagVARIANT
' Purpose: Structure for reading VARIANT internals
' Used by: GetDims function for dimension detection
'=======================================================
Private Type TtagVARIANT
    Vt As Integer       ' Variant type
    R1 As Integer       ' Reserved
    R2 As Integer       ' Reserved
    R3 As Integer       ' Reserved
    Sa As Pointer       ' SafeArray pointer
End Type

'=======================================================
' Function: IsArrayAllocated
' Purpose: Test whether a Variant holds an array with usable bounds
'
' Parameters:
'   Arr - Variant that may contain an array
'
' Returns:
'   Boolean - True when Arr is an array that has been dimensioned
'
' Usage:
'   If IsArrayAllocated(myArray) Then Debug.Print UBound(myArray)
'=======================================================
Public Function IsArrayAllocated(ByRef Arr As Variant) As Boolean
    Const PROC_NAME As String = "IsArrayAllocated"
    Dim LowerBound As Long
    Dim UpperBound As Long

    On Error GoTo ErrorHandler

    ' Check if it's an array
    If Not IsArray(Arr) Then
        IsArrayAllocated = False
        Exit Function
    End If

    ' Try to get bounds
    LowerBound = LBound(Arr, 1)
    UpperBound = UBound(Arr, 1)

    ' If we got here without error, array is allocated
    IsArrayAllocated = (LowerBound <= UpperBound)
    Exit Function

ErrorHandler:
    ' Error getting bounds means array not allocated
    IsArrayAllocated = False
End Function

'=======================================================
' JSON CONVERSION FUNCTIONS
'=======================================================

'=======================================================
' Function: ArrToJSON
' Purpose: Convert a 2D array to a JSON string
'
' Description:
'   Assembles the text with Join over per-cell and per-row string arrays.
'   Repeated concatenation reallocates and copies the whole buffer on every
'   append, which is quadratic in the length of the output.
'
' Parameters:
'   Arr         - 2D array to convert
'   TableName   - Name for the JSON object (default: "Table")
'   WithHeaders - If True, use first row values as property names
'                 (default: False)
'
' Returns:
'   String - JSON representation of the array
'            Empty string on error
'
' Notes:
'   - Multi-line cell values are converted to JSON arrays
'   - Special characters are escaped for valid JSON
'   - Header names are escaped once per call, not once per cell
'
' Usage:
'   Dim json As String
'   json = ArrToJSON(myArray, "Users", True)
'   ' Returns: "Users": [{"Name": "John", "Age": "30"}, ...]
'=======================================================
Public Function ArrToJSON(ByRef Arr As Variant, _
    Optional ByVal TableName As String = "Table", _
    Optional ByVal WithHeaders As Boolean = False) As String
    Const PROC_NAME As String = "ArrToJSON"

    Dim RowIndex As Long
    Dim ColIndex As Long
    Dim CellValue As String
    Dim StartRow As Long
    Dim LoRow As Long, HiRow As Long
    Dim LoCol As Long, HiCol As Long
    Dim Headers() As String
    Dim RowParts() As String
    Dim CellParts() As String

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        LogIt LOG_WARNING, PROC_NAME, "Input is not an array"
        ArrToJSON = ""
        Exit Function
    End If

    If GetDims(Arr) <> 2 Then
        LogIt LOG_WARNING, PROC_NAME, "Array must be 2-dimensional"
        ArrToJSON = ""
        Exit Function
    End If

    ' Bounds are read once; the originals re-read them on every cell
    LoRow = LBound(Arr, 1)
    HiRow = UBound(Arr, 1)
    LoCol = LBound(Arr, 2)
    HiCol = UBound(Arr, 2)

    StartRow = LoRow
    If WithHeaders Then StartRow = StartRow + 1

    ' Property name prefixes, built once instead of per cell
    ReDim Headers(LoCol To HiCol)
    For ColIndex = LoCol To HiCol
        If WithHeaders Then
            Headers(ColIndex) = """" & _
                EscapeJsonString(ValueToText(Arr(LoRow, ColIndex))) & """: "
        Else
            Headers(ColIndex) = """Column " & ColIndex & """: "
        End If
    Next ColIndex

    ' A headers-only array has no data rows to emit
    If StartRow > HiRow Then
        ArrToJSON = """" & EscapeJsonString(TableName) & """: []"
        Exit Function
    End If

    ReDim RowParts(StartRow To HiRow)
    ReDim CellParts(LoCol To HiCol)

    For RowIndex = StartRow To HiRow
        For ColIndex = LoCol To HiCol
            CellValue = ValueToText(Arr(RowIndex, ColIndex))

            ' Handle multi-line values as JSON arrays
            If InStr(1, CellValue, vbCr, vbBinaryCompare) > 0 Then
                CellParts(ColIndex) = Headers(ColIndex) & _
                    FormatMultiLineAsJsonArray(CellValue)
            Else
                CellParts(ColIndex) = Headers(ColIndex) & _
                    """" & EscapeJsonString(CellValue) & """"
            End If
        Next ColIndex

        RowParts(RowIndex) = "{" & Join(CellParts, ",") & "}"
    Next RowIndex

    ArrToJSON = """" & EscapeJsonString(TableName) & """: [" & _
        Join(RowParts, ",") & "]"
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    ArrToJSON = ""
End Function

'=======================================================
' Function: FormatMultiLineAsJsonArray
' Purpose: Format a multi-line string as a JSON array
'
' Parameters:
'   Value - String containing carriage returns
'
' Returns:
'   String - JSON array representation ["line1", "line2", ...]
'
' Usage:
'   cellJson = FormatMultiLineAsJsonArray(CellValue)   ' ["a","b"]
'=======================================================
Private Function FormatMultiLineAsJsonArray(ByRef Value As String) As String
    Dim Lines() As String
    Dim Parts() As String
    Dim i As Long

    Lines = Split(Value, vbCr, -1, vbBinaryCompare)
    ReDim Parts(LBound(Lines) To UBound(Lines))

    For i = LBound(Lines) To UBound(Lines)
        Parts(i) = """" & EscapeJsonString(Trim$(Lines(i))) & """"
    Next i

    FormatMultiLineAsJsonArray = "[" & Join(Parts, ",") & "]"
End Function

'=======================================================
' Function: EscapeJsonString
' Purpose: Escape special characters for valid JSON
'
' Description:
'   Replace builds a new string on every call even when it matches nothing,
'   so the common case - a value needing no escaping at all - is settled
'   first with InStr scans and the input handed straight back.
'
'   Every compare is named vbBinaryCompare rather than inheriting the
'   module's Option Compare Text. None of the characters involved has a
'   case variant, so the results are identical and the comparison is a
'   plain byte test instead of a locale-aware one.
'
' Parameters:
'   Value - String to escape
'
' Returns:
'   String - Escaped string safe for JSON
'
' Usage:
'   escaped = EscapeJsonString(ValueToText(Arr(r, c)))
'=======================================================
Private Function EscapeJsonString(ByRef Value As String) As String
    Dim NeedsEscaping As Boolean
    Dim Result As String

    If Len(Value) = 0 Then
        EscapeJsonString = Value
        Exit Function
    End If

    ' Short-circuit deliberately: VBA's And does not, and five InStr scans
    ' with no allocation still beat five Replace calls with five
    NeedsEscaping = (InStr(1, Value, "\", vbBinaryCompare) > 0)
    If Not NeedsEscaping Then NeedsEscaping = (InStr(1, Value, """", vbBinaryCompare) > 0)
    If Not NeedsEscaping Then NeedsEscaping = (InStr(1, Value, vbTab, vbBinaryCompare) > 0)
    If Not NeedsEscaping Then NeedsEscaping = (InStr(1, Value, vbLf, vbBinaryCompare) > 0)
    If Not NeedsEscaping Then NeedsEscaping = (InStr(1, Value, vbCr, vbBinaryCompare) > 0)

    If Not NeedsEscaping Then
        EscapeJsonString = Value
        Exit Function
    End If

    Result = Value
    Result = Replace(Result, "\", "\\", 1, -1, vbBinaryCompare)      ' Backslash must be first
    Result = Replace(Result, """", "\""", 1, -1, vbBinaryCompare)    ' Double quotes
    Result = Replace(Result, vbTab, "\t", 1, -1, vbBinaryCompare)    ' Tab
    Result = Replace(Result, vbLf, "\n", 1, -1, vbBinaryCompare)     ' Line feed
    Result = Replace(Result, vbCr, "", 1, -1, vbBinaryCompare)       ' Remove carriage returns

    EscapeJsonString = Result
End Function

'=======================================================
' ARRAY DIMENSION FUNCTIONS
'=======================================================

'=======================================================
' Function: GetDims
' Purpose: Get the number of dimensions in an array
'
' Parameters:
'   Arr - Variant that may contain an array
'
' Returns:
'   Integer - Number of dimensions (0 if not an array)
'
' Notes:
'   Uses Windows API for efficient dimension detection
'   without try/catch overhead
'
' Usage:
'   Dim dims As Integer
'   dims = GetDims(my2DArray)  ' Returns 2
'=======================================================
Public Function GetDims(ByRef Arr As Variant) As Integer
    Const PROC_NAME As String = "GetDims"
    Dim Va As TtagVARIANT

    On Error GoTo ErrorHandler

    ' Read the VARIANT structure
    RtlMoveMemory Va, Arr, LenB(Va)

    ' Check if it's an array (VT_ARRAY = &H2000)
    If (Va.Vt And &H2000) = 0 Then
        GetDims = 0
        Exit Function
    End If

    ' If by reference (VT_BYREF = &H4000), dereference the pointer
    If (Va.Vt And &H4000) Then
        RtlMoveMemory Va.Sa, ByVal Va.Sa.Value, LenB(Va.Sa)
    End If

    ' Read cDims from SAFEARRAY structure
    If Va.Sa.Value Then
        RtlMoveMemory GetDims, ByVal Va.Sa.Value, 2
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    GetDims = 0
End Function

'=======================================================
' Function: GetDimsAndBounds
' Purpose: Get dimensions with their lower and upper bounds
'
' Parameters:
'   Arr - Array to analyze
'
' Returns:
'   Collection - Each item is Array(LBound, UBound) for that dimension
'                Empty collection if not an array
'
' Usage:
'   Dim bounds As Collection
'   Set bounds = GetDimsAndBounds(myArray)
'   Debug.Print bounds(1)(0)  ' LBound of dimension 1
'   Debug.Print bounds(1)(1)  ' UBound of dimension 1
'=======================================================
Public Function GetDimsAndBounds(ByRef Arr As Variant) As Collection
    Const PROC_NAME As String = "GetDimsAndBounds"
    Dim Coll As Collection
    Dim i As Long
    Dim NumDims As Integer

    On Error GoTo ErrorHandler

    ' Explicit Set: As New re-tests the variable for Nothing on every use
    Set Coll = New Collection

    NumDims = GetDims(Arr)

    For i = 1 To NumDims
        Coll.Add Array(LBound(Arr, i), UBound(Arr, i))
    Next i

    Set GetDimsAndBounds = Coll
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Set GetDimsAndBounds = New Collection
End Function

'=======================================================
' CONVERSION FUNCTIONS
'=======================================================

'=======================================================
' Function: CollToDict
' Purpose: Convert a Collection to a Dictionary
'
' Description:
'   Walks the Collection with For Each. Indexed access, Coll(i), restarts
'   at the head of the linked list every time, so the original loop cost
'   O(n^2) - and fetched Coll(i) twice per item. Duplicate keys are now
'   filtered with Exists instead of by letting Add raise.
'
' Parameters:
'   Coll - Collection to convert
'   Key  - Optional key name if collection items are dictionaries
'          (default: "", meaning use the item as its own key)
'
' Returns:
'   Dictionary - Converted dictionary
'                Empty dictionary on error
'
' Notes:
'   - If Key is provided, uses item(Key) as dictionary key
'   - If Key is empty, uses item value as both key and value
'   - Duplicate keys are silently ignored
'
' Usage:
'   Dim dict As Dictionary
'   Set dict = CollToDict(myCollection, "id")
'=======================================================
Public Function CollToDict(ByVal Coll As Collection, _
    Optional ByVal Key As String = "") As Dictionary
    Const PROC_NAME As String = "CollToDict"
    Dim Dict As Dictionary
    Dim Item As Variant
    Dim ThisKey As Variant
    Dim UseNamedKey As Boolean

    On Error GoTo ErrorHandler

    Set Dict = New Dictionary

    ' Validate input
    If Coll Is Nothing Then
        Set CollToDict = Dict
        Exit Function
    End If

    UseNamedKey = (Len(Key) > 0)

    For Each Item In Coll
        ' One error trap per item, only around the key lookup, instead of
        ' Resume Next wrapped round the whole loop
        On Error Resume Next
        If UseNamedKey Then
            ThisKey = Item(Key)
        Else
            ThisKey = Item
        End If
        If Err.Number <> 0 Then
            Err.Clear
        Else
            On Error GoTo ErrorHandler
            If Not Dict.Exists(ThisKey) Then Dict.Add ThisKey, Item
        End If
        On Error GoTo ErrorHandler
    Next Item

    Set CollToDict = Dict
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Set CollToDict = New Dictionary
End Function

'=======================================================
' Function: ArrToDict
' Purpose: Convert a 1D or 2D array to a Dictionary
'
' Parameters:
'   Arr            - Array to convert (or existing Dictionary)
'   AllowRepeating - If True, adds suffix to duplicate keys
'                    (default: False, duplicates dropped)
'
' Returns:
'   Dictionary - Converted dictionary with array values
'
' Notes:
'   - If Arr is already a Dictionary, returns it unchanged
'   - Values are used as both key and value
'   - Empty strings are skipped
'   - Duplicates are judged by the Dictionary's own CompareMode, which
'     is case-sensitive by default, so "A" and "a" are two different
'     values and both are kept. ArrToColl folds them together instead;
'     the two answer different questions and each keeps its own.
'
' Usage:
'   Dim dict As Dictionary
'   Set dict = ArrToDict(Split("a,b,c", ","))
'=======================================================
Public Function ArrToDict(ByRef Arr As Variant, _
    Optional ByVal AllowRepeating As Boolean = False) As Dictionary
    Const PROC_NAME As String = "ArrToDict"
    Dim Dict As Dictionary
    Dim i As Long
    Dim j As Long
    Dim ItemValue As String
    Dim LoDim1 As Long, HiDim1 As Long
    Dim LoDim2 As Long, HiDim2 As Long

    On Error GoTo ErrorHandler

    ' If already a Dictionary, return it
    If TypeName(Arr) = "Dictionary" Then
        Set ArrToDict = Arr
        Exit Function
    End If

    Set Dict = New Dictionary

    ' Validate array
    If Not IsArray(Arr) Then
        Set ArrToDict = Dict
        Exit Function
    End If
    If Not IsArrayAllocated(Arr) Then
        Set ArrToDict = Dict
        Exit Function
    End If

    Select Case GetDims(Arr)
        Case 1
            LoDim1 = LBound(Arr, 1)
            HiDim1 = UBound(Arr, 1)
            For i = LoDim1 To HiDim1
                ItemValue = Trim$(ValueToText(Arr(i)))
                If Len(ItemValue) > 0 Then
                    If Dict.Exists(ItemValue) Then
                        If AllowRepeating Then
                            Dict.Add CStr(i) & "_" & ItemValue, ItemValue
                        End If
                    Else
                        Dict.Add ItemValue, ItemValue
                    End If
                End If
            Next i

        Case 2
            LoDim1 = LBound(Arr, 1)
            HiDim1 = UBound(Arr, 1)
            LoDim2 = LBound(Arr, 2)
            HiDim2 = UBound(Arr, 2)
            For i = LoDim1 To HiDim1
                For j = LoDim2 To HiDim2
                    ItemValue = Trim$(ValueToText(Arr(i, j)))
                    If Len(ItemValue) > 0 Then
                        If Dict.Exists(ItemValue) Then
                            If AllowRepeating Then
                                Dict.Add CStr(i) & "_" & CStr(j) & "_" & ItemValue, ItemValue
                            End If
                        Else
                            Dict.Add ItemValue, ItemValue
                        End If
                    End If
                Next j
            Next i
    End Select

    Set ArrToDict = Dict
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Set ArrToDict = New Dictionary
End Function

'=======================================================
' Function: RemoveDuplicates
' Purpose: Return the unique values of an array as a String array
'
' Parameters:
'   Arr - Array to reduce
'
' Returns:
'   String() - 1-based array of the distinct non-empty values
'
' Notes:
'   Comparison is case-insensitive, inherited from ArrToColl's use of
'   Collection keys.
'
' Usage:
'   Dim uniques() As String
'   uniques = RemoveDuplicates(Array("a", "b", "a"))
'   Debug.Print Join(uniques, ", ")   ' a, b
'=======================================================
Public Function RemoveDuplicates(ByRef Arr As Variant) As Variant
    RemoveDuplicates = CollToArr(ArrToColl(Arr, False))
End Function

'=======================================================
' Function: ArrToColl
' Purpose: Convert an array to a Collection
'
' Description:
'   Duplicates are found with a Dictionary lookup rather than by calling
'   Collection.Add and reading Err. Raising and clearing a COM error per
'   duplicate is expensive, and On Error Resume Next around the whole loop
'   hid real failures as well.
'
'   The Dictionary is set to TextCompare because Collection keys are
'   case-insensitive; that keeps the de-duplication identical to v2.0.
'
' Parameters:
'   Arr            - Array to convert
'   AllowRepeating - If True, allows duplicate values with unique keys
'                    (default: False, duplicates dropped)
'
' Returns:
'   Collection - Collection containing array values
'
' Notes:
'   - Empty strings are skipped
'   - If Arr is already a Collection, returns it unchanged
'   - Items are keyed by their value (or index_value if repeating)
'
' Usage:
'   Dim coll As Collection
'   Set coll = ArrToColl(Split("a,b,c", ","))
'=======================================================
Public Function ArrToColl(ByRef Arr As Variant, _
    Optional ByVal AllowRepeating As Boolean = False) As Collection
    Const PROC_NAME As String = "ArrToColl"
    Dim Coll As Collection
    Dim Seen As Dictionary
    Dim i As Long
    Dim j As Long
    Dim ItemValue As String
    Dim LoDim1 As Long, HiDim1 As Long
    Dim LoDim2 As Long, HiDim2 As Long

    On Error GoTo ErrorHandler

    ' If already a Collection, return it
    If TypeName(Arr) = "Collection" Then
        Set ArrToColl = Arr
        Exit Function
    End If

    ' Handle non-array input
    If Not IsArray(Arr) Then
        Set ArrToColl = New Collection
        Exit Function
    End If
    If Not IsArrayAllocated(Arr) Then
        Set ArrToColl = New Collection
        Exit Function
    End If

    Set Coll = New Collection
    Set Seen = New Dictionary
    ' Must be set before anything is added, and matches Collection keys
    Seen.CompareMode = CompareMethod.TextCompare

    Select Case GetDims(Arr)
        Case 1
            LoDim1 = LBound(Arr, 1)
            HiDim1 = UBound(Arr, 1)
            For i = LoDim1 To HiDim1
                ItemValue = Trim$(ValueToText(Arr(i)))
                If Len(ItemValue) > 0 Then
                    If Not Seen.Exists(ItemValue) Then
                        Seen.Add ItemValue, 0&
                        Coll.Add ItemValue, ItemValue
                    ElseIf AllowRepeating Then
                        Coll.Add ItemValue, CStr(i) & "_" & ItemValue
                    End If
                End If
            Next i

        Case 2
            LoDim1 = LBound(Arr, 1)
            HiDim1 = UBound(Arr, 1)
            LoDim2 = LBound(Arr, 2)
            HiDim2 = UBound(Arr, 2)
            For i = LoDim1 To HiDim1
                For j = LoDim2 To HiDim2
                    ItemValue = Trim$(ValueToText(Arr(i, j)))
                    If Len(ItemValue) > 0 Then
                        If Not Seen.Exists(ItemValue) Then
                            Seen.Add ItemValue, 0&
                            Coll.Add ItemValue, ItemValue
                        ElseIf AllowRepeating Then
                            Coll.Add ItemValue, CStr(i) & "_" & CStr(j) & "_" & ItemValue
                        End If
                    End If
                Next j
            Next i
    End Select

    Set ArrToColl = Coll
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Set ArrToColl = New Collection
End Function

'=======================================================
' Function: CollToArr
' Purpose: Convert a Collection to a String array
'
' Description:
'   For Each, not Coll.Item(i): indexed access on a Collection is O(n), so
'   the original loop was quadratic in the item count.
'
' Parameters:
'   Coll        - Collection to convert
'   ElementName - If items are dictionaries, extract this key's value
'                 (default: "", meaning use the item itself)
'
' Returns:
'   String() - Array of strings from collection
'              Single empty element on error
'
' Notes:
'   - Useful for Join() operations
'   - Returns 1-based array
'   - Every item becomes a String (CStr), and objects fail. To keep the
'     item types, objects included, use ItemsToArray.
'
' Usage:
'   Dim arr() As String
'   arr = CollToArr(myCollection)
'   Debug.Print Join(arr, ", ")
'=======================================================
Public Function CollToArr(ByVal Coll As Collection, _
    Optional ByVal ElementName As String = "") As String()
    Const PROC_NAME As String = "CollToArr"
    Dim Arr() As String
    Dim Item As Variant
    Dim i As Long

    On Error GoTo ErrorHandler

    ' Handle Nothing or empty collection
    If Coll Is Nothing Then
        ReDim Arr(0 To 0)
        Arr(0) = ""
        CollToArr = Arr
        Exit Function
    End If

    If Coll.Count = 0 Then
        ReDim Arr(0 To 0)
        Arr(0) = ""
        CollToArr = Arr
        Exit Function
    End If

    ' Convert collection to array
    ReDim Arr(1 To Coll.Count)
    i = 1

    If Len(ElementName) > 0 Then
        ' Extract named element from dictionary items
        For Each Item In Coll
            Arr(i) = CStr(Item(ElementName))
            i = i + 1
        Next Item
    Else
        ' Direct conversion
        For Each Item In Coll
            Arr(i) = CStr(Item)
            i = i + 1
        Next Item
    End If

    CollToArr = Arr
    Exit Function

ErrorHandler:
    ReDim Arr(0 To 0)
    Arr(0) = ""
    CollToArr = Arr
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
End Function

'=======================================================
' Function: CollTo2DArr
' Purpose: Convert a Collection to a 2D array (single column)
'
' Parameters:
'   Coll - Collection to convert
'
' Returns:
'   Variant - 2D array with dimensions (1 to Count, 1 to 1)
'
' Usage:
'   Dim arr As Variant
'   arr = CollTo2DArr(myCollection)
'   Debug.Print arr(1, 1)  ' First item
'=======================================================
Public Function CollTo2DArr(ByVal Coll As Object) As Variant
    Const PROC_NAME As String = "CollTo2DArr"
    Dim Arr() As Variant
    Dim Item As Variant
    Dim i As Long

    On Error GoTo ErrorHandler

    ' Handle Nothing or empty collection
    If Coll Is Nothing Then
        ReDim Arr(1 To 1, 1 To 1)
        CollTo2DArr = Arr
        Exit Function
    End If

    If Coll.Count = 0 Then
        ReDim Arr(1 To 1, 1 To 1)
        CollTo2DArr = Arr
        Exit Function
    End If

    ReDim Arr(1 To Coll.Count, 1 To 1)
    i = 1

    ' For Each rather than Coll(i), which walks the list from the head
    For Each Item In Coll
        If IsObject(Item) Then
            Set Arr(i, 1) = Item
        Else
            Arr(i, 1) = Item
        End If
        i = i + 1
    Next Item

    CollTo2DArr = Arr
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    ReDim Arr(1 To 1, 1 To 1)
    CollTo2DArr = Arr
End Function

'=======================================================
' Function: ItemsToArray
' Purpose: Copy the items of a Collection or Dictionary into a 1D array
'
' Description:
'   Unlike CollToArr, which turns every item into a String, the items keep
'   their types, and objects are copied with Set. A Dictionary gives its
'   values (through Items - For Each over a Dictionary yields its keys);
'   anything else is walked with For Each, never Coll(i), which restarts
'   at the head of a Collection on every call.
'
' Parameters:
'   Source - Collection, Dictionary, or another object with Count that
'            For Each can walk. Nothing is allowed.
'
' Returns:
'   Variant - 1-based array of the items in order. Empty or Nothing input,
'             or an error, gives Array() (LBound 0, UBound -1), so a
'             For i = LBound To UBound loop runs zero times.
'
' Usage:
'   Dim values As Variant
'   values = ItemsToArray(myCollection)
'   values = ItemsToArray(myDict)          ' the Dictionary's values
'=======================================================
Public Function ItemsToArray(ByVal Source As Object) As Variant
    Const PROC_NAME As String = "ItemsToArray"
    Dim Result() As Variant
    Dim Values As Variant
    Dim Item As Variant
    Dim i As Long
    Dim k As Long

    On Error GoTo ErrorHandler

    ItemsToArray = Array()
    If Source Is Nothing Then Exit Function
    If Source.Count = 0 Then Exit Function

    ReDim Result(1 To Source.Count)
    i = 1

    If TypeName(Source) = "Dictionary" Then
        Values = Source.Items
        For k = LBound(Values) To UBound(Values)
            If IsObject(Values(k)) Then
                Set Result(i) = Values(k)
            Else
                Result(i) = Values(k)
            End If
            i = i + 1
        Next k
    Else
        For Each Item In Source
            If IsObject(Item) Then
                Set Result(i) = Item
            Else
                Result(i) = Item
            End If
            i = i + 1
        Next Item
    End If

    ItemsToArray = Result
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    ItemsToArray = Array()
End Function

'=======================================================
' ARRAY MANIPULATION FUNCTIONS
'=======================================================

'=======================================================
' Function: TransposeArray
' Purpose: Transpose a 2D array (swap rows and columns)
'
' Parameters:
'   Arr - 2D array to transpose
'
' Returns:
'   Variant - Transposed array where rows become columns
'
' Usage:
'   Dim transposed As Variant
'   transposed = TransposeArray(original)
'   ' If original was (1 to 3, 1 to 2), transposed is (1 to 2, 1 to 3)
'=======================================================
Public Function TransposeArray(ByRef Arr As Variant) As Variant
    Const PROC_NAME As String = "TransposeArray"
    Dim NArr() As Variant
    Dim i As Long
    Dim j As Long
    Dim LoRow As Long, HiRow As Long
    Dim LoCol As Long, HiCol As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        TransposeArray = Arr
        Exit Function
    End If

    If GetDims(Arr) <> 2 Then
        LogIt LOG_WARNING, PROC_NAME, "Array must be 2-dimensional"
        TransposeArray = Arr
        Exit Function
    End If

    LoRow = LBound(Arr, 1)
    HiRow = UBound(Arr, 1)
    LoCol = LBound(Arr, 2)
    HiCol = UBound(Arr, 2)

    ReDim NArr(LoCol To HiCol, LoRow To HiRow)

    For i = LoRow To HiRow
        For j = LoCol To HiCol
            NArr(j, i) = Arr(i, j)
        Next j
    Next i

    TransposeArray = NArr
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    TransposeArray = Arr
End Function

'=======================================================
' Function: Filter2DArray
' Purpose: Filter rows in a 2D array based on column value
'
' Description:
'   The match for each row is evaluated once into a flag array; the
'   original ran the Like twice, once to count and once to copy. Patterns
'   with no wildcard characters skip Like altogether in favour of a string
'   comparison.
'
' Parameters:
'   SearchPattern     - Value or pattern to match (supports Like wildcards)
'   SourceArray       - 2D array to filter
'   ColumnIndex       - Column to search in
'   DimensionToFilter - Which dimension contains rows (1 or 2, default 2)
'   HeaderRowCount    - Number of header rows to always include
'                       (default: -1, meaning LBound of that dimension)
'
' Returns:
'   Variant - Filtered array containing only the header and matching
'             rows, starting at the source's lower bound. Empty when no
'             row at all is kept (test with IsEmpty).
'
' Notes:
'   - Matching stays case-insensitive, per the module's Option Compare Text
'   - Header rows are always included regardless of match
'
' Usage:
'   Dim filtered As Variant
'   filtered = Filter2DArray("John*", employees, 1)
'=======================================================
Public Function Filter2DArray(ByVal SearchPattern As Variant, _
    ByRef SourceArray As Variant, _
    ByVal ColumnIndex As Long, _
    Optional ByVal DimensionToFilter As Long = 2, _
    Optional ByVal HeaderRowCount As Long = -1) As Variant
    Const PROC_NAME As String = "Filter2DArray"
    Dim i As Long
    Dim j As Long
    Dim WorkArray As Variant
    Dim MatchCount As Long
    Dim OutputArray() As Variant
    Dim Matches() As Boolean
    Dim LoField As Long, HiField As Long
    Dim LoRec As Long, HiRec As Long
    Dim WriteAt As Long
    Dim Col As Long
    Dim PatternText As String
    Dim UseLike As Boolean

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(SourceArray) Then
        Filter2DArray = SourceArray
        Exit Function
    End If

    ' Set default header row count
    If HeaderRowCount = -1 Then HeaderRowCount = LBound(SourceArray, DimensionToFilter)

    ' Transpose if filtering on dimension 1
    If DimensionToFilter = 1 Then
        WorkArray = TransposeArray(SourceArray)
    Else
        WorkArray = SourceArray
    End If

    LoField = LBound(WorkArray, 1)
    HiField = UBound(WorkArray, 1)
    LoRec = LBound(WorkArray, 2)
    HiRec = UBound(WorkArray, 2)
    Col = ColumnIndex

    ' Like is only needed when the pattern actually carries wildcards
    PatternText = ValueToText(SearchPattern)
    UseLike = HasLikeWildcards(PatternText)

    ' Count matching rows, remembering each verdict so the test is not
    ' repeated on the copy pass
    ReDim Matches(LoRec To HiRec)
    MatchCount = 0
    For i = LoRec To HiRec
        If i < HeaderRowCount Then
            Matches(i) = True
        ElseIf UseLike Then
            Matches(i) = (WorkArray(Col, i) Like SearchPattern)
        Else
            Matches(i) = (StrComp(ValueToText(WorkArray(Col, i)), PatternText, vbTextCompare) = 0)
        End If
        If Matches(i) Then MatchCount = MatchCount + 1
    Next i

    ' A 2D array cannot have zero records, so nothing kept is Empty
    If MatchCount = 0 Then
        Filter2DArray = Empty
        Exit Function
    End If

    ReDim OutputArray(LoField To HiField, LoRec To LoRec + MatchCount - 1)
    WriteAt = LoRec

    For i = LoRec To HiRec
        If Matches(i) Then
            For j = LoField To HiField
                OutputArray(j, WriteAt) = WorkArray(j, i)
            Next j
            WriteAt = WriteAt + 1
        End If
    Next i

    ' Transpose back if needed
    If DimensionToFilter = 1 Then
        Filter2DArray = TransposeArray(OutputArray)
    Else
        Filter2DArray = OutputArray
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Filter2DArray = SourceArray
End Function

'=======================================================
' Function: HasLikeWildcards
' Purpose: Report whether a pattern contains any Like metacharacter
'
' Parameters:
'   Pattern - The pattern text to inspect
'
' Returns:
'   Boolean - True when Like is actually needed
'
' Usage:
'   If HasLikeWildcards(pattern) Then isMatch = (v Like pattern)
'=======================================================
Private Function HasLikeWildcards(ByRef Pattern As String) As Boolean
    If InStr(1, Pattern, "*", vbBinaryCompare) > 0 Then
        HasLikeWildcards = True
    ElseIf InStr(1, Pattern, "?", vbBinaryCompare) > 0 Then
        HasLikeWildcards = True
    ElseIf InStr(1, Pattern, "#", vbBinaryCompare) > 0 Then
        HasLikeWildcards = True
    ElseIf InStr(1, Pattern, "[", vbBinaryCompare) > 0 Then
        HasLikeWildcards = True
    Else
        HasLikeWildcards = False
    End If
End Function

'=======================================================
' SEARCH FUNCTIONS
'=======================================================

'=======================================================
' Function: MatchInArray
' Purpose: Find the position of a value in a 1D or 2D array
'
' Description:
'   Arr is ByRef through the recursion. Passing a Variant that holds an
'   array ByVal deep copies it, which this function was paying once per
'   column when searching a 2D array with no column specified.
'
' Parameters:
'   SearchValue - Value to find
'   Arr         - Array to search
'   MatchMode   - Search mode (default: 0)
'                 0  = Exact match
'                 -1 = Smallest value >= SearchValue
'                 1  = Largest value <= SearchValue
'   ColNum      - For a 2D array, the column to search. Omit to sweep
'                 every column.
'   BestValue   - Internal, carried through the recursion
'   BestIndex   - Internal, carried through the recursion
'
' Returns:
'   Variant - 1D array: index of the found element, Empty if not found
'             2D array: Array(RowIndex, ColumnIndex)
'
' Usage:
'   Dim pos As Variant
'   pos = MatchInArray("John", namesArray, 0)
'   If Not IsEmpty(pos) Then Debug.Print "Found at index: " & pos
'=======================================================
Public Function MatchInArray(ByVal SearchValue As Variant, _
    ByRef Arr As Variant, _
    Optional ByVal MatchMode As Long = 0, _
    Optional ByVal ColNum As Variant, _
    Optional ByVal BestValue As Variant, _
    Optional ByVal BestIndex As Variant) As Variant
    Const PROC_NAME As String = "MatchInArray"
    Dim i As Long
    Dim LoRow As Long, HiRow As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        MatchInArray = Empty
        Exit Function
    End If

    ' Initialize for approximate matching
    If IsMissing(BestValue) Then
        Select Case MatchMode
            Case -1: BestValue = 9999999999#  ' Looking for smallest >= SearchValue
            Case 1:  BestValue = -9999999999#  ' Looking for largest <= SearchValue
        End Select
    End If
    BestIndex = Empty

    LoRow = LBound(Arr, 1)
    HiRow = UBound(Arr, 1)

    If GetDims(Arr) > 1 Then
        Dim BestCol As Variant, FoundLoc As Variant
        FoundLoc = Array(Empty, Empty)
        If IsMissing(ColNum) Then
            For ColNum = LBound(Arr, 2) To UBound(Arr, 2)
                FoundLoc = MatchInArray(SearchValue, Arr, MatchMode, ColNum, BestValue, BestIndex)
                If Not IsEmpty(FoundLoc(0)) Then
                    If MatchMode = 0 And Arr(FoundLoc(0), FoundLoc(1)) = SearchValue Then Exit For
                End If
            Next ColNum
            MatchInArray = FoundLoc
        Else
            For i = LoRow To HiRow
                Select Case MatchMode
                    Case 0  ' Exact match
                        If SearchValue = Arr(i, ColNum) Then
                            BestIndex = i
                            BestCol = ColNum
                            Exit For
                        End If
                    Case -1  ' Smallest value >= SearchValue
                        If SearchValue <= Arr(i, ColNum) Then
                            If BestValue > Arr(i, ColNum) Then
                                BestValue = Arr(i, ColNum)
                                BestIndex = i
                                BestCol = ColNum
                            End If
                        End If
                    Case 1  ' Largest value <= SearchValue
                        If SearchValue >= Arr(i, ColNum) Then
                            If BestValue < Arr(i, ColNum) Then
                                BestValue = Arr(i, ColNum)
                                BestIndex = i
                                BestCol = ColNum
                            End If
                        End If
                End Select
            Next i
            MatchInArray = Array(BestIndex, BestCol)
        End If
    Else
        For i = LoRow To HiRow
            Select Case MatchMode
                Case 0  ' Exact match
                    If SearchValue = Arr(i) Then
                        MatchInArray = i
                        Exit Function
                    End If
                Case -1  ' Smallest value >= SearchValue
                    If SearchValue <= Arr(i) Then
                        If BestValue > Arr(i) Then
                            BestValue = Arr(i)
                            BestIndex = i
                        End If
                    End If
                Case 1  ' Largest value <= SearchValue
                    If SearchValue >= Arr(i) Then
                        If BestValue < Arr(i) Then
                            BestValue = Arr(i)
                            BestIndex = i
                        End If
                    End If
            End Select
        Next i
        MatchInArray = BestIndex
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    MatchInArray = Empty
End Function

'=======================================================
' COMPARISON HELPERS
'=======================================================

'=======================================================
' Function: IsNumericType
' Purpose: Report whether a Variant holds a numeric subtype
'
' Description:
'   Tests VarType rather than IsNumeric, so the numeric string "10" is
'   reported as text. That matters: VBA compares two strings as strings,
'   and treating "10" as a number would reorder data against v2.0.
'
'   Empty and Null are numeric here, both worth 0 through ToDouble.
'   Left out, they rendered as an empty string and sorted ahead of
'   every negative number.
'
' Parameters:
'   Value - The Variant to inspect
'
' Returns:
'   Boolean - True for a number, Boolean, Date, Empty or Null
'
' Usage:
'   If IsNumericType(Value1) And IsNumericType(Value2) Then ...
'=======================================================
Private Function IsNumericType(ByRef Value As Variant) As Boolean
    Select Case VarType(Value)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, _
             vbDecimal, vbByte, vbBoolean, vbDate, vbEmpty, vbNull, 20&
            IsNumericType = True
        Case Else
            IsNumericType = False
    End Select
End Function

'=======================================================
' Function: ValueToText
' Purpose: Render any Variant as a String without raising
'
' Description:
'   CStr throws on Null and on objects. Every caller here wants a usable
'   string rather than an error, so those cases are answered directly.
'
' Parameters:
'   Value - The Variant to render
'
' Returns:
'   String - The text form, or "" for Empty and Null
'
' Usage:
'   CellValue = ValueToText(Arr(RowIndex, ColIndex))
'=======================================================
Private Function ValueToText(ByRef Value As Variant) As String
    On Error GoTo Fallback

    Select Case VarType(Value)
        Case vbEmpty, vbNull
            ValueToText = ""
        Case vbObject, vbDataObject
            ValueToText = TypeName(Value)
        Case Else
            ValueToText = CStr(Value)
    End Select
    Exit Function

Fallback:
    ValueToText = ""
End Function

'=======================================================
' Function: ToDouble
' Purpose: Render a numeric-typed Variant as a Double without raising
'
' Description:
'   CDbl reads Empty as 0 but raises error 94, Invalid use of Null, on
'   Null (measured under the harness 26-11-15), and both are numeric to
'   IsNumericType. The two are answered here directly, so the sorts can
'   treat them as 0 and leave CDbl everything else.
'
' Parameters:
'   Value - The Variant to convert; a subtype IsNumericType accepts
'
' Returns:
'   Double - The numeric value, 0 for Empty and Null
'
' Usage:
'   D1 = ToDouble(Value1)
'=======================================================
Private Function ToDouble(ByRef Value As Variant) As Double
    Select Case VarType(Value)
        Case vbEmpty, vbNull
            ToDouble = 0
        Case Else
            ToDouble = CDbl(Value)
    End Select
End Function

'=======================================================
' Function: CompareValues
' Purpose: Three-way comparison of two Variants for sorting
'
' Description:
'   Numbers compare numerically and strings compare as text, matching the
'   module's Option Compare Text so ordering is unchanged from v2.0. A
'   number against a string compares as text instead of raising the type
'   mismatch that used to abandon the whole sort.
'
'   Empty and Null are numbers worth 0 here, so they sit with 0 among
'   numbers; against text they still render as an empty string and sort
'   first.
'
' Parameters:
'   Value1 - Left operand
'   Value2 - Right operand
'
' Returns:
'   Long - -1 when Value1 sorts first, 1 when Value2 does, 0 when equal
'
' Usage:
'   If CompareValues(a, b) > 0 Then ...        ' -1 / 0 / 1
'=======================================================
Private Function CompareValues(ByRef Value1 As Variant, ByRef Value2 As Variant) As Long
    Dim D1 As Double, D2 As Double

    If IsNumericType(Value1) And IsNumericType(Value2) Then
        D1 = ToDouble(Value1)
        D2 = ToDouble(Value2)
        If D1 < D2 Then
            CompareValues = -1
        ElseIf D1 > D2 Then
            CompareValues = 1
        Else
            CompareValues = 0
        End If
    Else
        CompareValues = StrComp(ValueToText(Value1), ValueToText(Value2), vbTextCompare)
    End If
End Function

'=======================================================
' Function: CompareRows
' Purpose: Compare two rows of a 2D array across every sort key
'
' Description:
'   Walks the key columns in priority order and returns on the first that
'   differs, inverting the result for a descending key. Rows equal on
'   every key return 0: the merge sort keeps them in their original order
'   by itself, so there is no tie-break on the row number (the quicksort
'   before v5.2 needed one).
'
' Parameters:
'   Arr      - The 2D array being sorted
'   Row1     - First row index
'   Row2     - Second row index
'   SortCols - Key columns, in priority order
'   AscFlags - Direction per key column, True for ascending
'
' Returns:
'   Long - -1 when Row1 sorts first, 1 when Row2 does, 0 when equal
'
' Usage:
'   If CompareRows(Arr, Src(j), Src(i), SortCols, AscFlags) < 0 Then ...
'=======================================================
Private Function CompareRows(ByRef Arr As Variant, _
    ByVal Row1 As Long, ByVal Row2 As Long, _
    ByRef SortCols() As Long, ByRef AscFlags() As Boolean) As Long
    Dim k As Long
    Dim c As Long
    Dim r As Long

    For k = LBound(SortCols) To UBound(SortCols)
        c = SortCols(k)
        r = CompareValues(Arr(Row1, c), Arr(Row2, c))
        If r <> 0 Then
            If Not AscFlags(k) Then r = -r
            CompareRows = r
            Exit Function
        End If
    Next k
End Function

'=======================================================
' SORTING FUNCTIONS
'=======================================================

'=======================================================
' Sub: MergeSortIndex
' Purpose: Stable bottom-up merge sort over an index vector
'
' Description:
'   Sorts Idx between First and Last so that the rows it points at are in
'   key order; the array itself is never moved. Sorted runs of 1, 2, 4, ...
'   positions are merged in pairs, from Idx into a buffer and back in
'   turn, so each pass moves every index once; only when the last pass
'   ends in the buffer is it copied home. The work is n log n whatever the
'   input, with no recursion, and two runs already in order are copied
'   without comparing further, so sorted and nearly sorted input cost far
'   less. Rows that compare equal keep their order, descending too.
'
' Parameters:
'   Idx      - Index vector to order, modified in place
'   Arr      - The 2D array supplying the keys
'   SortCols - Key columns, in priority order
'   AscFlags - Direction per key column
'   First    - First index to sort
'   Last     - Last index to sort
'
' Usage:
'   MergeSortIndex Idx, Arr, SortCols, AscFlags, StartRow, EndRow
'=======================================================
Private Sub MergeSortIndex(ByRef Idx() As Long, ByRef Arr As Variant, _
    ByRef SortCols() As Long, ByRef AscFlags() As Boolean, _
    ByVal First As Long, ByVal Last As Long)
    Dim Buffer() As Long
    Dim RunLen As Long
    Dim InBuffer As Boolean
    Dim i As Long

    If Last <= First Then Exit Sub

    ReDim Buffer(First To Last)
    RunLen = 1
    Do While RunLen <= Last - First
        If InBuffer Then
            MergePassIndex Buffer, Idx, Arr, SortCols, AscFlags, First, Last, RunLen
        Else
            MergePassIndex Idx, Buffer, Arr, SortCols, AscFlags, First, Last, RunLen
        End If
        InBuffer = Not InBuffer
        RunLen = RunLen * 2
    Loop

    If InBuffer Then
        For i = First To Last
            Idx(i) = Buffer(i)
        Next i
    End If
End Sub

'=======================================================
' Sub: MergePassIndex
' Purpose: Merge every pair of adjacent sorted runs, from Src into Dst
'
' Description:
'   On a tie the left run's row goes first, which is what keeps the sort
'   stable. A pair whose first right row does not sort ahead of the last
'   left one is already in order and is copied straight across.
'
' Parameters:
'   Src      - Index vector holding sorted runs of RunLen
'   Dst      - Receives sorted runs of 2 * RunLen
'   Arr      - The 2D array supplying the keys
'   SortCols - Key columns, in priority order
'   AscFlags - Direction per key column
'   First    - First index
'   Last     - Last index
'   RunLen   - Length of the sorted runs in Src
'
' Usage:
'   MergePassIndex Idx, Buffer, Arr, SortCols, AscFlags, First, Last, RunLen
'=======================================================
Private Sub MergePassIndex(ByRef Src() As Long, ByRef Dst() As Long, _
    ByRef Arr As Variant, ByRef SortCols() As Long, ByRef AscFlags() As Boolean, _
    ByVal First As Long, ByVal Last As Long, ByVal RunLen As Long)
    Dim Start As Long
    Dim LeftEnd As Long
    Dim RightEnd As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long

    Start = First
    Do While Start <= Last
        LeftEnd = Start + RunLen - 1
        If LeftEnd >= Last Then
            ' No right run: carry the left one over
            For k = Start To Last
                Dst(k) = Src(k)
            Next k
            Exit Do
        End If
        RightEnd = LeftEnd + RunLen
        If RightEnd > Last Then RightEnd = Last

        If CompareRows(Arr, Src(LeftEnd + 1), Src(LeftEnd), SortCols, AscFlags) >= 0 Then
            ' The two runs are already in order
            For k = Start To RightEnd
                Dst(k) = Src(k)
            Next k
        Else
            i = Start
            j = LeftEnd + 1
            k = Start
            Do While i <= LeftEnd And j <= RightEnd
                ' Strictly ahead only: a tie takes the left one
                If CompareRows(Arr, Src(j), Src(i), SortCols, AscFlags) < 0 Then
                    Dst(k) = Src(j)
                    j = j + 1
                Else
                    Dst(k) = Src(i)
                    i = i + 1
                End If
                k = k + 1
            Loop
            Do While i <= LeftEnd
                Dst(k) = Src(i)
                i = i + 1
                k = k + 1
            Loop
            Do While j <= RightEnd
                Dst(k) = Src(j)
                j = j + 1
                k = k + 1
            Loop
        End If

        Start = RightEnd + 1
    Loop
End Sub

'=======================================================
' Function: SortRowsByKeys
' Purpose: Return a copy of a 2D array with its rows in key order
'
' Description:
'   Orders an index vector, then writes each row out exactly once. The
'   exchange sort this replaces moved whole rows on every swap, testing
'   IsObject twice per column each time.
'
'   Rows outside StartRow..EndRow are copied straight through, so a
'   header row stays put.
'
' Parameters:
'   Arr      - 2D array to sort; not modified
'   SortCols - Key columns, in priority order
'   AscFlags - Direction per key column
'   StartRow - First row to include (-1 for LBound)
'   EndRow   - Last row to include (-1 for UBound)
'
' Returns:
'   Variant - A new 2D array with the same bounds as Arr
'
' Usage:
'   Sort2DArray = SortRowsByKeys(Arr, cols, flags, StartRow, EndRow)
'=======================================================
Private Function SortRowsByKeys(ByRef Arr As Variant, _
    ByRef SortCols() As Long, ByRef AscFlags() As Boolean, _
    ByVal StartRow As Long, ByVal EndRow As Long) As Variant
    Dim LoRow As Long, HiRow As Long
    Dim LoCol As Long, HiCol As Long
    Dim Idx() As Long
    Dim Result() As Variant
    Dim i As Long
    Dim c As Long
    Dim src As Long

    LoRow = LBound(Arr, 1)
    HiRow = UBound(Arr, 1)
    LoCol = LBound(Arr, 2)
    HiCol = UBound(Arr, 2)

    If StartRow = -1 Then StartRow = LoRow
    If EndRow = -1 Then EndRow = HiRow
    If StartRow < LoRow Then StartRow = LoRow
    If EndRow > HiRow Then EndRow = HiRow

    ReDim Idx(LoRow To HiRow)
    For i = LoRow To HiRow
        Idx(i) = i
    Next i

    If EndRow > StartRow Then
        MergeSortIndex Idx, Arr, SortCols, AscFlags, StartRow, EndRow
    End If

    ReDim Result(LoRow To HiRow, LoCol To HiCol)
    For i = LoRow To HiRow
        src = Idx(i)
        For c = LoCol To HiCol
            If IsObject(Arr(src, c)) Then
                Set Result(i, c) = Arr(src, c)
            Else
                Result(i, c) = Arr(src, c)
            End If
        Next c
    Next i

    SortRowsByKeys = Result
End Function

'=======================================================
' Sub: MergeSortValues
' Purpose: Stable bottom-up merge sort of an index over a 1D array
'
' Description:
'   MergeSortIndex for one dimension: orders Order so that the values it
'   points at are in order, without moving them. Values that compare
'   equal ("Name" and "NAME") keep their original order, descending too.
'
' Parameters:
'   Order     - Index vector to order, modified in place
'   Arr       - The 1D array supplying the values
'   First     - First index to sort
'   Last      - Last index to sort
'   Ascending - Sort direction
'
' Usage:
'   MergeSortValues Order, Arr, Lo, Hi, Ascending
'=======================================================
Private Sub MergeSortValues(ByRef Order() As Long, ByRef Arr As Variant, _
    ByVal First As Long, ByVal Last As Long, ByVal Ascending As Boolean)
    Dim Buffer() As Long
    Dim RunLen As Long
    Dim InBuffer As Boolean
    Dim Direction As Long
    Dim i As Long

    If Last <= First Then Exit Sub

    Direction = 1
    If Not Ascending Then Direction = -1

    ReDim Buffer(First To Last)
    RunLen = 1
    Do While RunLen <= Last - First
        If InBuffer Then
            MergePassValues Buffer, Order, Arr, Direction, First, Last, RunLen
        Else
            MergePassValues Order, Buffer, Arr, Direction, First, Last, RunLen
        End If
        InBuffer = Not InBuffer
        RunLen = RunLen * 2
    Loop

    If InBuffer Then
        For i = First To Last
            Order(i) = Buffer(i)
        Next i
    End If
End Sub

'=======================================================
' Sub: MergePassValues
' Purpose: MergePassIndex for an index over a 1D array
'
' Parameters:
'   Src       - Index vector holding sorted runs of RunLen
'   Dst       - Receives sorted runs of 2 * RunLen
'   Arr       - The 1D array supplying the values
'   Direction - 1 ascending, -1 descending
'   First     - First index
'   Last      - Last index
'   RunLen    - Length of the sorted runs in Src
'
' Usage:
'   MergePassValues Order, Buffer, Arr, Direction, First, Last, RunLen
'=======================================================
Private Sub MergePassValues(ByRef Src() As Long, ByRef Dst() As Long, _
    ByRef Arr As Variant, ByVal Direction As Long, _
    ByVal First As Long, ByVal Last As Long, ByVal RunLen As Long)
    Dim Start As Long
    Dim LeftEnd As Long
    Dim RightEnd As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long

    Start = First
    Do While Start <= Last
        LeftEnd = Start + RunLen - 1
        If LeftEnd >= Last Then
            For k = Start To Last
                Dst(k) = Src(k)
            Next k
            Exit Do
        End If
        RightEnd = LeftEnd + RunLen
        If RightEnd > Last Then RightEnd = Last

        If CompareValues(Arr(Src(LeftEnd + 1)), Arr(Src(LeftEnd))) * Direction >= 0 Then
            For k = Start To RightEnd
                Dst(k) = Src(k)
            Next k
        Else
            i = Start
            j = LeftEnd + 1
            k = Start
            Do While i <= LeftEnd And j <= RightEnd
                If CompareValues(Arr(Src(j)), Arr(Src(i))) * Direction < 0 Then
                    Dst(k) = Src(j)
                    j = j + 1
                Else
                    Dst(k) = Src(i)
                    i = i + 1
                End If
                k = k + 1
            Loop
            Do While i <= LeftEnd
                Dst(k) = Src(i)
                i = i + 1
                k = k + 1
            Loop
            Do While j <= RightEnd
                Dst(k) = Src(j)
                j = j + 1
                k = k + 1
            Loop
        End If

        Start = RightEnd + 1
    Loop
End Sub

'=======================================================
' Function: Sort1DArray
' Purpose: Sort a 1D array
'
' Description:
'   Stable merge sort on an index, then each value copied out once, so
'   the caller's array is left alone exactly as it was under the old
'   ByVal signature. Values that compare equal ("Name" and "NAME") keep
'   their original order; before v5.2 they could come out in any order.
'
'   De-duplication now sizes the result once and trims it with a single
'   ReDim Preserve, rather than reallocating and copying the whole array
'   for every unique element.
'
' Parameters:
'   Arr              - Array to sort; not modified
'   Ascending        - Sort direction (default: True)
'   RemoveDuplicates - Remove duplicate values after sorting
'                      (default: False)
'
' Returns:
'   Variant - Sorted array, based at the input's LBound. With
'             RemoveDuplicates it keeps that lower bound too; before
'             v5.0 the de-duplicated result was always 1-based.
'
' Usage:
'   Dim sorted As Variant
'   sorted = Sort1DArray(myArray, True, True)
'=======================================================
Public Function Sort1DArray(ByRef Arr As Variant, _
    Optional ByVal Ascending As Boolean = True, _
    Optional ByVal RemoveDuplicates As Boolean = False) As Variant
    Const PROC_NAME As String = "Sort1DArray"
    Dim Work() As Variant
    Dim Order() As Long
    Dim UniqueArray() As Variant
    Dim UniqueCount As Long
    Dim i As Long
    Dim Lo As Long, Hi As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        Sort1DArray = Arr
        Exit Function
    End If

    Lo = LBound(Arr, 1)
    Hi = UBound(Arr, 1)

    If Hi < Lo Then
        Sort1DArray = Arr
        Exit Function
    End If

    ReDim Order(Lo To Hi)
    For i = Lo To Hi
        Order(i) = i
    Next i

    If Hi > Lo Then MergeSortValues Order, Arr, Lo, Hi, Ascending

    ReDim Work(Lo To Hi)
    For i = Lo To Hi
        Work(i) = Arr(Order(i))
    Next i

    ' Remove duplicates if requested
    If RemoveDuplicates Then
        ReDim UniqueArray(Lo To Hi)
        UniqueCount = 1
        UniqueArray(Lo) = Work(Lo)

        For i = Lo + 1 To Hi
            If CompareValues(Work(i - 1), Work(i)) <> 0 Then
                UniqueCount = UniqueCount + 1
                UniqueArray(Lo + UniqueCount - 1) = Work(i)
            End If
        Next i

        ' One reallocation at the end, not one per unique value
        If UniqueCount < (Hi - Lo) + 1 Then
            ReDim Preserve UniqueArray(Lo To Lo + UniqueCount - 1)
        End If

        Sort1DArray = UniqueArray
    Else
        Sort1DArray = Work
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Sort1DArray = Arr
End Function

'=======================================================
' Function: Sort2DArray
' Purpose: Sort a 2D array by a single column
'
' Parameters:
'   Arr        - 2D array to sort; not modified
'   SortColumn - Column index to sort by
'   StartRow   - First row to include in sort (default: -1, LBound)
'   EndRow     - Last row to include in sort (default: -1, UBound)
'   Ascending  - Sort direction (default: True)
'
' Returns:
'   Variant - A new 2D array with the same bounds, rows reordered
'
' Usage:
'   Dim sorted As Variant
'   sorted = Sort2DArray(employees, 2, 2, -1, True)  ' Sort by column 2
'=======================================================
Public Function Sort2DArray(ByRef Arr As Variant, _
    ByVal SortColumn As Long, _
    Optional ByVal StartRow As Long = -1, _
    Optional ByVal EndRow As Long = -1, _
    Optional ByVal Ascending As Boolean = True) As Variant
    Const PROC_NAME As String = "Sort2DArray"
    Dim Cols(0 To 0) As Long
    Dim flags(0 To 0) As Boolean

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        Sort2DArray = Arr
        Exit Function
    End If

    If GetDims(Arr) <> 2 Then
        LogIt LOG_WARNING, PROC_NAME, "Array must be 2-dimensional"
        Sort2DArray = Arr
        Exit Function
    End If

    Cols(0) = SortColumn
    flags(0) = Ascending

    Sort2DArray = SortRowsByKeys(Arr, Cols, flags, StartRow, EndRow)
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Sort2DArray = Arr
End Function

'=======================================================
' Function: Sort2DArrayMulti
' Purpose: Sort a 2D array by multiple columns
'
' Description:
'   One pass against a comparator that walks every key column in priority
'   order. v2.0 sorted by the first column, then re-sorted each group of
'   equal values for each further column, copying the whole array in and
'   back out on every one of those calls.
'
' Parameters:
'   Arr              - 2D array to sort; not modified
'   SortColumns      - Array of column indices, in priority order. A bare
'                      column number is accepted too.
'   StartRow         - First row to include (default: -1, LBound)
'   EndRow           - Last row to include (default: -1, UBound)
'   AscendingFlags   - Array of Boolean flags per column. Missing or short
'                      entries default to ascending.
'   RemoveDuplicates - Drop rows repeating the first sort column's value
'                      (default: False)
'
' Returns:
'   Variant - Sorted 2D array
'
' Usage:
'   Dim sorted As Variant
'   sorted = Sort2DArrayMulti(data, Array(1, 2), , , Array(True, False))
'=======================================================
Public Function Sort2DArrayMulti(ByRef Arr As Variant, _
    ByVal SortColumns As Variant, _
    Optional ByVal StartRow As Long = -1, _
    Optional ByVal EndRow As Long = -1, _
    Optional ByVal AscendingFlags As Variant, _
    Optional ByVal RemoveDuplicates As Boolean = False) As Variant
    Const PROC_NAME As String = "Sort2DArrayMulti"
    Dim Cols() As Long
    Dim flags() As Boolean
    Dim Sorted As Variant
    Dim OutputArray() As Variant
    Dim KeyCount As Long
    Dim k As Long
    Dim ColBase As Long
    Dim FlagBase As Long
    Dim i As Long
    Dim ColIndex As Long
    Dim UniqueCount As Long
    Dim FirstKey As Long
    Dim LoRow As Long, HiRow As Long
    Dim LoCol As Long, HiCol As Long

    On Error GoTo ErrorHandler

    ' Validate input
    If Not IsArray(Arr) Then
        Sort2DArrayMulti = Arr
        Exit Function
    End If

    If GetDims(Arr) <> 2 Then
        LogIt LOG_WARNING, PROC_NAME, "Array must be 2-dimensional"
        Sort2DArrayMulti = Arr
        Exit Function
    End If

    ' Normalise the key list; a single column may be passed unwrapped
    If IsArray(SortColumns) Then
        ColBase = LBound(SortColumns)
        KeyCount = UBound(SortColumns) - ColBase + 1
    Else
        ColBase = 0
        KeyCount = 1
    End If

    If KeyCount < 1 Then
        Sort2DArrayMulti = Arr
        Exit Function
    End If

    ReDim Cols(0 To KeyCount - 1)
    ReDim flags(0 To KeyCount - 1)

    For k = 0 To KeyCount - 1
        If IsArray(SortColumns) Then
            Cols(k) = CLng(SortColumns(ColBase + k))
        Else
            Cols(k) = CLng(SortColumns)
        End If
        flags(k) = True
    Next k

    ' Direction per key, defaulting to ascending where not supplied
    If Not IsMissing(AscendingFlags) Then
        If IsArray(AscendingFlags) Then
            FlagBase = LBound(AscendingFlags)
            For k = 0 To KeyCount - 1
                If (FlagBase + k) <= UBound(AscendingFlags) Then
                    flags(k) = CBool(AscendingFlags(FlagBase + k))
                End If
            Next k
        Else
            flags(0) = CBool(AscendingFlags)
        End If
    End If

    Sorted = SortRowsByKeys(Arr, Cols, flags, StartRow, EndRow)

    ' Remove duplicates if requested
    If RemoveDuplicates Then
        LoRow = LBound(Sorted, 1)
        HiRow = UBound(Sorted, 1)
        LoCol = LBound(Sorted, 2)
        HiCol = UBound(Sorted, 2)
        FirstKey = Cols(0)

        ' Count unique rows
        UniqueCount = LoRow
        For i = LoRow + 1 To HiRow
            If Sorted(i - 1, FirstKey) <> Sorted(i, FirstKey) Then
                UniqueCount = UniqueCount + 1
            End If
        Next i

        ' Build unique array
        ReDim OutputArray(LoRow To UniqueCount, LoCol To HiCol)

        UniqueCount = LoRow
        For ColIndex = LoCol To HiCol
            OutputArray(UniqueCount, ColIndex) = Sorted(UniqueCount, ColIndex)
        Next ColIndex

        For i = LoRow + 1 To HiRow
            If Sorted(i - 1, FirstKey) <> Sorted(i, FirstKey) Then
                UniqueCount = UniqueCount + 1
                For ColIndex = LoCol To HiCol
                    OutputArray(UniqueCount, ColIndex) = Sorted(i, ColIndex)
                Next ColIndex
            End If
        Next i

        Sort2DArrayMulti = OutputArray
    Else
        Sort2DArrayMulti = Sorted
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Sort2DArrayMulti = Arr
End Function

'=======================================================
' MIN/MAX FUNCTIONS
'=======================================================

'=======================================================
' Sub: SortDictionary
' Purpose: Sort a Dictionary in place, by key or by item
'
' Description:
'   Works on the library's Dictionary class and on a Scripting.Dictionary
'   alike: the pairs are read out, ordered with the module's stable index
'   merge sort, and added back in the new order, so every reference to the
'   dictionary sees it sorted. The order is that of the other sorts here:
'   numbers numerically, text without regard to case (whatever the
'   dictionary's CompareMode), a number against text as text. Pairs that
'   compare equal keep their current order, descending too.
'
'   Object keys cannot be ordered by key, nor object or array items by
'   item: the dictionary is then left as it was and error 13 is raised.
'   Dictionary.SortByKey and SortByItem give the same order from inside
'   the class.
'
' Parameters:
'   Dict      - Dictionary to sort (Dictionary class or Scripting.Dictionary)
'   ByKey     - True orders by key, False by item (default: True)
'   Ascending - Sort direction (default: True)
'
' Usage:
'   SortDictionary Totals                  ' by key, A to Z
'   SortDictionary Totals, False, False    ' by item, largest first
'=======================================================
Public Sub SortDictionary(ByVal Dict As Object, _
    Optional ByVal ByKey As Boolean = True, _
    Optional ByVal Ascending As Boolean = True)
    Const PROC_NAME As String = "SortDictionary"
    Dim PairKeys As Variant
    Dim PairItems As Variant
    Dim Work() As Variant
    Dim Idx() As Long
    Dim Cols(0 To 0) As Long
    Dim flags(0 To 0) As Boolean
    Dim PairCount As Long
    Dim KeyLo As Long
    Dim ItemLo As Long
    Dim i As Long
    Dim Problem As String

    If Dict Is Nothing Then
        Problem = "No dictionary was passed"
    Else
        PairCount = Dict.Count
        If PairCount < 2 Then Exit Sub

        PairKeys = Dict.keys
        PairItems = Dict.Items
        KeyLo = LBound(PairKeys)
        ItemLo = LBound(PairItems)

        ' The values to order, checked before anything is moved
        ReDim Work(0 To PairCount - 1, 0 To 0)
        For i = 0 To PairCount - 1
            If ByKey Then
                If IsObject(PairKeys(KeyLo + i)) Then
                    Problem = "An object key cannot be sorted"
                    Exit For
                End If
                Work(i, 0) = PairKeys(KeyLo + i)
            Else
                If IsObject(PairItems(ItemLo + i)) Or IsArray(PairItems(ItemLo + i)) Then
                    Problem = "An object or array item cannot be sorted"
                    Exit For
                End If
                Work(i, 0) = PairItems(ItemLo + i)
            End If
        Next i
    End If

    If Len(Problem) > 0 Then
        LogIt LOG_ERROR, PROC_NAME, Problem
        Err.Raise 13, MODULE_NAME & "." & PROC_NAME, Problem
    End If

    ReDim Idx(0 To PairCount - 1)
    For i = 0 To PairCount - 1
        Idx(i) = i
    Next i

    Cols(0) = 0
    flags(0) = Ascending
    MergeSortIndex Idx, Work, Cols, flags, 0, PairCount - 1

    ' Rebuild in the sorted order; the keys were unique, so no Add can clash
    Dict.RemoveAll
    For i = 0 To PairCount - 1
        Dict.Add PairKeys(KeyLo + Idx(i)), PairItems(ItemLo + Idx(i))
    Next i
End Sub

'=======================================================
' Function: Max2DArrayValue
' Purpose: Find the maximum value in a column of a 2D array
'
' Parameters:
'   Arr         - 2D array to search
'   ColumnIndex - Column to search (default: 1)
'   StartRow    - First row to search (default: -1, LBound)
'   EndRow      - Last row to search (default: -1, UBound)
'
' Returns:
'   Double - Maximum value found
'
' Usage:
'   Dim maxVal As Double
'   maxVal = Max2DArrayValue(salesData, 3)  ' Max of column 3
'=======================================================
Public Function Max2DArrayValue(ByRef Arr As Variant, _
    Optional ByVal ColumnIndex As Long = 1, _
    Optional ByVal StartRow As Long = -1, _
    Optional ByVal EndRow As Long = -1) As Double
    Const PROC_NAME As String = "Max2DArrayValue"

    On Error GoTo ErrorHandler

    Max2DArrayValue = FindExtreme2D(Arr, ColumnIndex, 1, StartRow, EndRow, False, False)
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Max2DArrayValue = 0
End Function

'=======================================================
' Function: Min2DArrayValue
' Purpose: Find the minimum value in a column of a 2D array
'
' Parameters:
'   Arr         - 2D array to search
'   ColumnIndex - Column to search (default: 1)
'   StartRow    - First row to search (default: -1, LBound)
'   EndRow      - Last row to search (default: -1, UBound)
'
' Returns:
'   Double - Minimum value found
'
' Usage:
'   Dim minVal As Double
'   minVal = Min2DArrayValue(salesData, 3)  ' Min of column 3
'=======================================================
Public Function Min2DArrayValue(ByRef Arr As Variant, _
    Optional ByVal ColumnIndex As Long = 1, _
    Optional ByVal StartRow As Long = -1, _
    Optional ByVal EndRow As Long = -1) As Double
    Const PROC_NAME As String = "Min2DArrayValue"

    On Error GoTo ErrorHandler

    Min2DArrayValue = FindExtreme2D(Arr, ColumnIndex, 1, StartRow, EndRow, True, False)
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    Min2DArrayValue = 0
End Function

'=======================================================
' Function: FindExtreme2DPos
' Purpose: Find the row position of min or max value in a 2D array
'
' Parameters:
'   Arr         - 2D array to search
'   FindMin     - True to find minimum, False for maximum
'   ColumnIndex - Column to search (default: 1)
'   StartRow    - First row to search (default: -1, LBound)
'   EndRow      - Last row to search (default: -1, UBound)
'
' Returns:
'   Long - Row index of the extreme value, -1 on error
'
' Usage:
'   Dim maxRow As Long
'   maxRow = FindExtreme2DPos(salesData, False, 3)  ' Row with max in col 3
'=======================================================
Public Function FindExtreme2DPos(ByRef Arr As Variant, _
    ByVal FindMin As Boolean, _
    Optional ByVal ColumnIndex As Long = 1, _
    Optional ByVal StartRow As Long = -1, _
    Optional ByVal EndRow As Long = -1) As Long
    Const PROC_NAME As String = "FindExtreme2DPos"

    On Error GoTo ErrorHandler

    FindExtreme2DPos = CLng(FindExtreme2D(Arr, ColumnIndex, 1, StartRow, EndRow, FindMin, True))
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    FindExtreme2DPos = -1
End Function

'=======================================================
' Function: FindAll
' Purpose: Row indexes of a column array whose value is in a list
'
' Description:
'   Reads the first column of Arr (its lower column bound) and keeps every
'   row whose value equals one of Vals. Text compares case-sensitively,
'   as it did in Tools_Xl_Cells, despite this module's Option Compare
'   Text. Error values on either side never match.
'
' Parameters:
'   Vals - 1D array of values to look for, any bounds
'   Arr  - 2D array, e.g. one column's Range.Value
'
' Returns:
'   Variant - 1-based Long array of the matching row indexes, Empty if
'             none matched or on error
'
' Usage:
'   rows = FindAll(Array("x", "y"), ws.Range("A1:A100").Value)
'=======================================================
Public Function FindAll(ByRef Vals As Variant, ByRef Arr As Variant) As Variant
    Const PROC_NAME As String = "FindAll"
    Dim Hits() As Long
    Dim n As Long
    Dim i As Long
    Dim j As Long
    Dim c As Long

    On Error GoTo ErrorHandler

    c = LBound(Arr, 2)
    For i = LBound(Arr, 1) To UBound(Arr, 1)
        For j = LBound(Vals) To UBound(Vals)
            If SameValue(Arr(i, c), Vals(j)) Then
                n = n + 1
                ReDim Preserve Hits(1 To n)
                Hits(n) = i
                Exit For
            End If
        Next j
    Next i
    If n > 0 Then FindAll = Hits
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    FindAll = Empty
End Function

'=======================================================
' Function: MaxIfArr
' Purpose: Index of the largest (or smallest) X among items equal to a value
'
' Description:
'   1D version of MaxIfsArr for a single value. Items of ArrX that are
'   not numeric are passed over. Text compares case-sensitively.
'
' Parameters:
'   ArrFilter - 1D array compared with Value
'   Value     - Value to look for
'   ArrX      - 1D array of numbers, index-aligned to ArrFilter
'   MinMode   - Look for the smallest X instead (default False)
'
' Returns:
'   Variant - Index of the extreme X among the matches; Empty if no item
'             matched (0 is a valid index of a 0-based array)
'
' Usage:
'   i = MaxIfArr(Array("a", "b", "a"), "a", Array(5, 7, 9))   ' 2
'=======================================================
Public Function MaxIfArr(ByRef ArrFilter As Variant, ByVal Value As Variant, _
    ByRef ArrX As Variant, Optional ByVal MinMode As Boolean = False) As Variant
    Const PROC_NAME As String = "MaxIfArr"
    Dim i As Long
    Dim Best As Double
    Dim Found As Boolean

    On Error GoTo ErrorHandler

    MaxIfArr = Empty
    For i = LBound(ArrFilter) To UBound(ArrFilter)
        If SameValue(ArrFilter(i), Value) Then
            If IsNumericValue(ArrX(i)) Then
                If Not Found Then
                    Found = True: Best = CDbl(ArrX(i)): MaxIfArr = i
                ElseIf MinMode Then
                    If CDbl(ArrX(i)) < Best Then Best = CDbl(ArrX(i)): MaxIfArr = i
                Else
                    If CDbl(ArrX(i)) > Best Then Best = CDbl(ArrX(i)): MaxIfArr = i
                End If
            End If
        End If
    Next i
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    MaxIfArr = Empty
End Function

'=======================================================
' Function: MaxIfsArr
' Purpose: Row of the largest (or smallest) X among rows matching any of several values
'
' Description:
'   For each value in Vals, the rows whose first column of ArrFilter
'   equals it are compared on the first column of ArrX. The search stops
'   early once AccVal is reached. With OnceMode only the first matching
'   row per value is looked at. Plain VBA, no worksheet functions. Text
'   compares case-sensitively; non-numeric X values are passed over.
'
' Parameters:
'   ArrFilter - 2D array; its first column is matched against Vals
'   Vals      - 1D array of values to look for
'   ArrX      - 2D array of numbers, row-aligned to ArrFilter
'   AccVal    - Stop once this X is reached (default: the max of ArrX,
'               or the min with MinMode)
'   MinMode   - Look for the smallest X instead (default False)
'   OnceMode  - First matching row per value only (default False)
'
' Returns:
'   Variant - Row index of the extreme X found; Empty if no row matched
'
' Usage:
'   r = MaxIfsArr(colA, Array("x", "y"), colB)
'   r = MaxIfsArr(colA, Array("x"), colB, MinMode:=True, OnceMode:=True)
'=======================================================
Public Function MaxIfsArr(ByRef ArrFilter As Variant, ByRef Vals As Variant, _
    ByRef ArrX As Variant, Optional ByVal AccVal As Variant, _
    Optional ByVal MinMode As Boolean = False, _
    Optional ByVal OnceMode As Boolean = False) As Variant
    Const PROC_NAME As String = "MaxIfsArr"
    Dim i As Long
    Dim j As Long
    Dim CF As Long
    Dim CX As Long
    Dim Best As Double
    Dim Found As Boolean
    Dim x As Double

    On Error GoTo ErrorHandler

    MaxIfsArr = Empty
    CF = LBound(ArrFilter, 2)
    CX = LBound(ArrX, 2)
    If IsMissing(AccVal) Then
        If MinMode Then AccVal = Min2DArrayValue(ArrX, CX) Else AccVal = Max2DArrayValue(ArrX, CX)
    End If

    For j = LBound(Vals) To UBound(Vals)
        For i = LBound(ArrFilter, 1) To UBound(ArrFilter, 1)
            If SameValue(ArrFilter(i, CF), Vals(j)) Then
                If IsNumericValue(ArrX(i, CX)) Then
                    x = CDbl(ArrX(i, CX))
                    If Not Found Then
                        Found = True: Best = x: MaxIfsArr = i
                    ElseIf MinMode Then
                        If x < Best Then Best = x: MaxIfsArr = i
                    Else
                        If x > Best Then Best = x: MaxIfsArr = i
                    End If
                    If MinMode Then
                        If Best <= AccVal Then Exit Function
                    Else
                        If Best >= AccVal Then Exit Function
                    End If
                End If
                If OnceMode Then Exit For
            End If
        Next i
    Next j
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    MaxIfsArr = Empty
End Function

'=======================================================
' Function: SameValue
' Purpose: Equality test for FindAll, MaxIfArr and MaxIfsArr
'
' Description:
'   False when either side is an error value, an object or an array.
'   Two strings compare case-sensitively (binary), whatever the module's
'   Option Compare; anything else compares as VBA's = does.
'
' Parameters:
'   a - First value
'   b - Second value
'
' Returns:
'   Boolean - True when the two are equal
'
' Usage:
'   If SameValue(Arr(i, c), Vals(j)) Then ...
'=======================================================
Private Function SameValue(ByRef a As Variant, ByRef b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    If IsObject(a) Or IsObject(b) Then Exit Function
    If IsArray(a) Or IsArray(b) Then Exit Function
    If VarType(a) = vbString And VarType(b) = vbString Then
        SameValue = (StrComp(a, b, vbBinaryCompare) = 0)
    Else
        SameValue = (a = b)
    End If
End Function

'=======================================================
' Function: IsNumericValue
' Purpose: Whether an array item can be compared as a number
'
' Parameters:
'   v - Item to test
'
' Returns:
'   Boolean - True for numbers, dates and numeric text; False for errors,
'             objects, arrays, Empty and other text
'
' Usage:
'   If IsNumericValue(ArrX(i)) Then x = CDbl(ArrX(i))
'=======================================================
Private Function IsNumericValue(ByRef v As Variant) As Boolean
    If IsError(v) Or IsObject(v) Or IsArray(v) Or IsEmpty(v) Then Exit Function
    If IsDate(v) And VarType(v) = vbDate Then IsNumericValue = True: Exit Function
    IsNumericValue = IsNumeric(v)
End Function

'=======================================================
' Function: FindExtreme2D
' Purpose: Core function to find min/max value or position in 2D array
'
' Description:
'   Candidates are screened with IsNumeric instead of converting inside
'   On Error Resume Next and calling Err.Clear on every element. IsNumeric
'   accepts the same values CDbl used to - numeric strings included - so
'   the result is unchanged.
'
'   The min/max decision is hoisted out of the loop.
'
' Parameters:
'   Arr         - 2D array to search
'   ColumnIndex - Column to search
'   DimNum      - Dimension to iterate (1 or 2)
'   StartRow    - First index to search (-1 for LBound)
'   EndRow      - Last index to search (-1 for UBound)
'   FindMin     - True for minimum, False for maximum
'   ReturnPos   - True to return position, False for value
'
' Returns:
'   Double - Either the extreme value or its position
'
' Usage:
'   Max2DArrayValue = FindExtreme2D(Arr, col, 1, StartRow, EndRow, False, False)
'=======================================================
Private Function FindExtreme2D(ByRef Arr As Variant, _
    ByVal ColumnIndex As Long, _
    ByVal DimNum As Long, _
    ByVal StartRow As Long, _
    ByVal EndRow As Long, _
    ByVal FindMin As Boolean, _
    ByVal ReturnPos As Boolean) As Double
    Const PROC_NAME As String = "FindExtreme2D"
    Dim i As Long
    Dim CurrentValue As Double
    Dim ExtremeValue As Double
    Dim ExtremePos As Long
    Dim Cell As Variant

    On Error GoTo ErrorHandler

    ' Validate and set defaults
    If StartRow = -1 Then StartRow = LBound(Arr, DimNum)
    If EndRow = -1 Then EndRow = UBound(Arr, DimNum)

    ' Swap if bounds are reversed
    If EndRow < StartRow Then
        i = StartRow
        StartRow = EndRow
        EndRow = i
    End If

    ' Initialize extreme value
    If FindMin Then
        ExtremeValue = 1E+308  ' Very large number
    Else
        ExtremeValue = -1E+308 ' Very small number
    End If
    ExtremePos = StartRow

    ' Four explicit loops: the dimension and the min/max test are both
    ' settled here rather than on every element
    Select Case DimNum
        Case 1
            If FindMin Then
                For i = StartRow To EndRow
                    Cell = Arr(i, ColumnIndex)
                    If IsNumeric(Cell) Then
                        CurrentValue = CDbl(Cell)
                        If CurrentValue < ExtremeValue Then
                            ExtremeValue = CurrentValue
                            ExtremePos = i
                        End If
                    End If
                Next i
            Else
                For i = StartRow To EndRow
                    Cell = Arr(i, ColumnIndex)
                    If IsNumeric(Cell) Then
                        CurrentValue = CDbl(Cell)
                        If CurrentValue > ExtremeValue Then
                            ExtremeValue = CurrentValue
                            ExtremePos = i
                        End If
                    End If
                Next i
            End If

        Case 2
            If FindMin Then
                For i = StartRow To EndRow
                    Cell = Arr(ColumnIndex, i)
                    If IsNumeric(Cell) Then
                        CurrentValue = CDbl(Cell)
                        If CurrentValue < ExtremeValue Then
                            ExtremeValue = CurrentValue
                            ExtremePos = i
                        End If
                    End If
                Next i
            Else
                For i = StartRow To EndRow
                    Cell = Arr(ColumnIndex, i)
                    If IsNumeric(Cell) Then
                        CurrentValue = CDbl(Cell)
                        If CurrentValue > ExtremeValue Then
                            ExtremeValue = CurrentValue
                            ExtremePos = i
                        End If
                    End If
                Next i
            End If
    End Select

    If ReturnPos Then
        FindExtreme2D = CDbl(ExtremePos)
    Else
        FindExtreme2D = ExtremeValue
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    FindExtreme2D = 0
End Function

'=======================================================
' LEGACY COMPATIBILITY FUNCTIONS
'=======================================================
' These functions maintain backward compatibility with
' existing code that uses the old function names.
'=======================================================

'=======================================================
' Function: Transpose (Legacy wrapper)
' Purpose: Backward compatibility for TransposeArray
'
' Parameters:
'   Arr - 2D array to transpose
'
' Returns:
'   Variant - Transposed array
'
' Usage:
'   t = Transpose(data)                ' prefer TransposeArray
'=======================================================
Public Function Transpose(ByRef Arr As Variant) As Variant
    Transpose = TransposeArray(Arr)
End Function

'=======================================================
' Function: Match (Legacy wrapper)
' Purpose: Backward compatibility for MatchInArray
'
' Parameters:
'   What      - Value to find
'   Arr       - Array to search
'   MatchMode - Search mode (default: 0, exact)
'
' Returns:
'   Variant - Position of the match, Empty if not found
'
' Usage:
'   pos = Match("John", names)         ' prefer MatchInArray
'=======================================================
Public Function Match(ByVal What As Variant, _
    ByRef Arr As Variant, _
    Optional ByVal MatchMode As Long = 0) As Variant

    Match = MatchInArray(What, Arr, MatchMode)
End Function

'=======================================================
' Function: Filter2DArr (Legacy wrapper)
' Purpose: Backward compatibility for Filter2DArray
'
' Parameters:
'   SearchValue       - Value or pattern to match
'   Arr               - 2D array to filter
'   ColumnIndex       - Column to search in
'   DimensionToFilter - Which dimension contains rows (default: 2)
'   HeaderRowCount    - Header rows always kept (default: -1)
'
' Returns:
'   Variant - Filtered array, Empty when no row is kept
'
' Usage:
'   f = Filter2DArr("A*", data, 2)     ' prefer Filter2DArray
'=======================================================
Public Function Filter2DArr(ByVal SearchValue As Variant, _
    ByRef Arr As Variant, _
    ByVal ColumnIndex As Long, _
    Optional ByVal DimensionToFilter As Long = 2, _
    Optional ByVal HeaderRowCount As Long = -1) As Variant
    Filter2DArr = Filter2DArray(SearchValue, Arr, ColumnIndex, DimensionToFilter, HeaderRowCount)
End Function

'=======================================================
' Function: MaxIn2DArray (Legacy wrapper)
' Purpose: Backward compatibility for existing MaxIn2DArray calls
'
' Parameters:
'   Arr       - 2D array to search
'   CNum      - Column to search (default: 1)
'   DimNum    - Dimension to iterate (default: 1)
'   Min       - True for minimum (default: False)
'   LBnd      - First index, 0 meaning default (default: 0)
'   UBnd      - Last index, 0 meaning default (default: 0)
'   After     - Not supported; accepted for signature compatibility
'   ReturnPos - True to return the position (default: False)
'
' Returns:
'   Variant - The extreme value, or its position
'
' Usage:
'   top = MaxIn2DArray(data, 3)        ' prefer Max2DArrayValue
'   pos = MaxIn2DArray(data, 3, , True, , , , True)   ' position of the minimum
'=======================================================
Public Function MaxIn2DArray(ByRef Arr As Variant, _
    Optional ByVal CNum As Long = 1, _
    Optional ByVal DimNum As Long = 1, _
    Optional ByVal Min As Boolean = False, _
    Optional ByVal LBnd As Long = 0, _
    Optional ByVal UBnd As Long = 0, _
    Optional ByVal After As Variant, _
    Optional ByVal ReturnPos As Boolean = False) As Variant
    Const PROC_NAME As String = "MaxIn2DArray"
    Dim StartIdx As Long
    Dim EndIdx As Long

    On Error GoTo ErrorHandler

    ' Convert 0 defaults to -1 for new functions
    StartIdx = IIf(LBnd = 0, -1, LBnd)
    EndIdx = IIf(UBnd = 0, -1, UBnd)

    ' Note: 'After' parameter is not supported in new implementation
    ' This maintains basic compatibility but may differ for After usage

    If ReturnPos Then
        MaxIn2DArray = FindExtreme2DPos(Arr, Min, CNum, StartIdx, EndIdx)
    Else
        If Min Then
            MaxIn2DArray = Min2DArrayValue(Arr, CNum, StartIdx, EndIdx)
        Else
            MaxIn2DArray = Max2DArrayValue(Arr, CNum, StartIdx, EndIdx)
        End If
    End If

    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error: " & Err.Description
    MaxIn2DArray = 0
End Function

'=======================================================
' Function: ToStr
' Purpose: Join a collection's items into one string
'
' Description:
'   Concatenates the items with Separator ("|||") between them. Returns
'   "" for Nothing or an empty collection; an error (for example an
'   object item) is logged and also gives "".
'
' Parameters:
'   Dict - the collection to join. Required.
'
' Returns:
'   String - the joined items
'
' Usage:
'   s = ToStr(Names)        ' "Ann|||Bob|||Cy"
'=======================================================
Function ToStr(Dict As Collection) As String
    Const PROC_NAME As String = "ToStr"
    Dim i As Long
    Dim Result As String
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Dict Is Nothing Then
        ToStr = ""
        Exit Function
    End If
    
    For i = 1 To Dict.Count
        Result = Result & Dict(i) & Separator
    Next
    
    ' Remove trailing separator
    If Len(Result) > 0 Then
        Result = Left$(Result, Len(Result) - Len(Separator))
    End If
    
    ToStr = Result
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    ToStr = ""
End Function

'=======================================================
' Function: CollExists
' Purpose: Tell whether a collection holds a given value
'
' Description:
'   Compares each item with SName (case-insensitively, Option Compare
'   Text). Looks at item values, not keys. An object item is compared
'   by its default value (ObjectEquals); one with no default value, or
'   Nothing, is not a match and the search goes on. Nothing for Coll
'   gives False; an error is logged and gives False.
'
' Parameters:
'   Coll  - the collection to search. Required.
'   SName - the value to look for. Required.
'
' Returns:
'   Boolean - True when an item equals SName
'
' Usage:
'   If Not CollExists(Names, "Ann") Then Names.Add "Ann"
'=======================================================
Function CollExists(Coll As Collection, SName As String) As Boolean
    Const PROC_NAME As String = "CollExists"
    Dim i As Long
    
    On Error GoTo ErrorHandler
    
    ' Validate input
    If Coll Is Nothing Then
        CollExists = False
        Exit Function
    End If
    
    For i = 1 To Coll.Count
        If IsObject(Coll(i)) Then
            ' "=" on an object reads its default value and raises when
            ' it has none, which used to end the search
            If ObjectEquals(Coll(i), SName) Then
                CollExists = True
                Exit Function
            End If
        ElseIf Coll(i) = SName Then
            CollExists = True
            Exit Function
        End If
    Next
    
    CollExists = False
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, _
        "Error " & Err.Number & ": " & Err.Description
    CollExists = False
End Function

'=======================================================
' Function: ObjectEquals
' Purpose: Compare an object's default value with a string, without raising
'
' Description:
'   Evaluates Obj = SName, which reads the object's default member (a
'   Word Range's Text, for example), under Option Compare Text. An
'   object with no default member, or Nothing, raises there; that is
'   taken as "not equal" and nothing is logged. Used by CollExists.
'
' Parameters:
'   Obj   - the object to compare. Required.
'   SName - the value to compare it with. Required.
'
' Returns:
'   Boolean - True when the object's default value equals SName
'
' Usage:
'   If ObjectEquals(Coll(i), SName) Then ...
'=======================================================
Private Function ObjectEquals(ByVal Obj As Object, ByVal SName As String) As Boolean
    On Error GoTo NotEqual
    ObjectEquals = (Obj = SName)
    Exit Function

NotEqual:
    ObjectEquals = False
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
