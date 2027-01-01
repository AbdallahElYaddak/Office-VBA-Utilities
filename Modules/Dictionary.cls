VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Dictionary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Description = "Drop-in replacement for Scripting.Dictionary on Mac\r\n\r\nDictionary v1.4.0\r\n(c) Tim Hall - https://github.com/timhall/VBA-Dictionary\r\nAuthor: tim.hall.engr@gmail.com\r\nLicense: MIT (http://www.opensource.org/licenses/mit-license.php)\r\n"
'2025-12-03
'@IgnoreModule AnnotationInIncompatibleComponentType
Option Explicit

'=======================================================
' Module: Dictionary
' Library: VBA-Utilities
' Purpose: Drop-in replacement for Scripting.Dictionary on Mac and Windows
' Author: Tim Hall (https://github.com/VBA-tools/VBA-Dictionary), original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (http://www.opensource.org/licenses/mit-license.php)
' Version: 2.0.1
' Platforms: Windows, Mac (its own implementation on Mac, as upstream
'             VBA-Dictionary; untested here)
'
' Description:
'   Drop-in replacement for Scripting.Dictionary on Mac.
'   Provides a cross-platform Dictionary implementation that works
'   on both Windows and Mac. On Windows, it can optionally use the
'   native Scripting.Dictionary for better performance: with
'   UseScriptingDictionaryIfAvailable = True it wraps a late-bound
'   CreateObject("Scripting.Dictionary"), so no project reference is
'   needed; on Mac (or with the constant False) it stores pairs in a
'   VBA Collection plus parallel key/item arrays.
'
'   Original author: Tim Hall (tim.hall.engr@gmail.com)
'   Source: https://github.com/VBA-tools/VBA-Dictionary
'           (formerly https://github.com/timhall/VBA-Dictionary)
'
' Features:
'   - Key-value pair storage with O(1) average lookup time
'   - Support for object keys and values
'   - Case-sensitive or case-insensitive key comparison
'   - Position access to keys and items (ItemAt, KeyAt; 1-based)
'   - Sorting in place, by key or by item (SortByKey, SortByItem)
'
' Usage:
'   Dim dict As New Dictionary
'   dict.Add "key1", "value1"                           ' add a pair
'   dict("key2") = "value2"                             ' add or replace via default member
'   If dict.Exists("key1") Then Debug.Print dict("key1")
'   For i = 1 To dict.Count                             ' every pair, in order
'       Debug.Print dict.KeyAt(i), dict.ItemAt(i)
'   Next i
'   Debug.Print dict.ToString                           ' "key: value" per line
'   dict.SortByKey                                      ' in place, A to Z
'   dict.SortByItem False                               ' largest item first
'
' Module Variables:
'   UseScriptingDictionaryIfAvailable - #Const: True wraps Scripting.Dictionary on Windows
'   dict_pKeyValues   - Collection of Array(FormattedKey, OriginalKey, Value) (Mac path)
'   dict_pKeys        - Array of original keys, in insertion order (Mac path)
'   dict_pItems       - Array of values, parallel to dict_pKeys (Mac path)
'   dict_pObjectKeys  - Collection of objects used as keys (Mac path)
'   dict_pCompareMode - Current CompareMethod (Mac path)
'   dict_pDictionary  - Wrapped Scripting.Dictionary (Windows path)
'
' Dependencies:
'   - Host: Any (Mac and Windows)
'
' Third-party license (MIT):
'   Copyright (c) 2020 Tim Hall (VBA-Dictionary)
'
'   Permission is hereby granted, free of charge, to any person obtaining a copy
'   of this software and associated documentation files (the "Software"), to deal
'   in the Software without restriction, including without limitation the rights
'   to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
'   copies of the Software, and to permit persons to whom the Software is
'   furnished to do so, subject to the following conditions:
'
'   The above copyright notice and this permission notice shall be included in all
'   copies or substantial portions of the Software.
'
'   THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
'   IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
'   FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
'   AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
'   LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
'   OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
'   SOFTWARE.
'
' Change Log:
'   v2.0.1 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v2.0.0 - 26-11-17
'       * BREAKING: Item and KeyName take keys only. A key that is not
'         there gives Empty / "" - a number used to be read as a position.
'       * ItemAt and KeyAt added: the pair at a 1-based position, error 9
'         out of range. Use them to read by position.
'       * Mac path: Exists, Add, Item Let / Set, Remove and Key Let no
'         longer take a missing number as a position (Add raised 457,
'         Item Let replaced another pair).
'       * ToString lists every pair once, in order.
'   v1.5.0 - 26-11-17
'       * SortByKey and SortByItem added: sort the pairs in place,
'         numbers numerically and text without regard to case; ties
'         keep their order. Own merge sort, so still no dependencies.
'   v1.4.5 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v1.4.4 - 26-09-24
'       * Docs only: house banner and procedure blocks; Rubberduck
'         annotations, attributes and #If Mac left alone. No code changed.
'   v1.4.3 - 23-09-12
'       * Upstream VBA-Dictionary release as vendored (earlier banner noted
'         it as "with bug fixes and improvements").
'   v1.0 - Original version (Tim Hall, VBA-Dictionary)
'   Full wording and older entries: ChangeLogs/Dictionary.txt (VBA-Utilities repo)
'=======================================================

' --------------------------------------------- '
' Constants and Private Variables
' --------------------------------------------- '

#Const UseScriptingDictionaryIfAvailable = True

#If Mac Or Not UseScriptingDictionaryIfAvailable Then

' dict_KeyValue 0: FormattedKey, 1: OriginalKey, 2: Value
Private dict_pKeyValues As Collection
Private dict_pKeys() As Variant
Private dict_pItems() As Variant
Private dict_pObjectKeys As Collection
Private dict_pCompareMode As CompareMethod

#Else

Private dict_pDictionary As Object

#End If

' --------------------------------------------- '
' Types
' --------------------------------------------- '

Public Enum CompareMethod
    BinaryCompare = VBA.vbBinaryCompare
    TextCompare = VBA.vbTextCompare
    DatabaseCompare = VBA.vbDatabaseCompare
End Enum

' --------------------------------------------- '
' Properties
' --------------------------------------------- '

'=======================================================
' Property Get: CompareMode
' Purpose: Gets the comparison mode for string keys
'
' Returns:
'   CompareMethod - the current comparison mode
'
' Usage:
'   If dict.CompareMode = TextCompare Then Debug.Print "case-insensitive"
'=======================================================
Public Property Get CompareMode() As CompareMethod
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    CompareMode = dict_pCompareMode
    #Else
    CompareMode = dict_pDictionary.CompareMode
    #End If
End Property

'=======================================================
' Property Let: CompareMode
' Purpose: Sets the comparison mode for string keys
'
' Description:
'   Cannot be changed after items have been added to the dictionary
'   (raises error 5 on the Mac path).
'
' Parameters:
'   Value - The new CompareMethod. Required.
'
' Usage:
'   dict.CompareMode = TextCompare
'=======================================================
Public Property Let CompareMode(Value As CompareMethod)
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Me.Count > 0 Then
        ' Can't change CompareMode for Dictionary that contains data
        ' http://msdn.microsoft.com/en-us/library/office/gg278481(v=office.15).aspx
        Err.Raise 5, "Dictionary.CompareMode", "Invalid procedure or argument"
    End If
    
    dict_pCompareMode = Value
    #Else
    dict_pDictionary.CompareMode = Value
    #End If
End Property

'=======================================================
' Property Get: Count
' Purpose: Gets the number of items in the dictionary
'
' Returns:
'   Long - the count of key-value pairs
'
' Usage:
'   Debug.Print dict.Count
'=======================================================
Public Property Get Count() As Long
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Count = dict_pKeyValues.Count
    #Else
    Count = dict_pDictionary.Count
    #End If
End Property

'=======================================================
' Property Get: Item
' Purpose: Gets an item value by key (default member of the class)
'
' Description:
'   Keys only: a key that is not in the dictionary gives Empty, whatever
'   its type. A number is never read as a position (it was before 2.0.0);
'   read by position with ItemAt.
'
' Parameters:
'   Key - The key to look up (string, number, or object). Required.
'
' Returns:
'   Variant - the value associated with the key, or Empty if not found
'
' Usage:
'   v = dict("key1")          ' same as dict.Item("key1")
'=======================================================
'@DefaultMember
Public Property Get Item(Key As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Dim dict_KeyValue As Variant
    dict_KeyValue = dict_GetKeyValue(Key)
    
    If Not IsEmpty(dict_KeyValue) Then
        If VBA.IsObject(dict_KeyValue(2)) Then
            Set Item = dict_KeyValue(2)
        Else
            Item = dict_KeyValue(2)
        End If
    Else
        ' Not found -> Returns Empty
    End If
    #Else
    ' Exists first: Scripting.Dictionary's Item adds a key it does not have
    If Me.Exists(Key) Then
        If VBA.IsObject(dict_pDictionary.Item(Key)) Then
            Set Item = dict_pDictionary.Item(Key)
        Else
            Item = dict_pDictionary.Item(Key)
        End If
    End If
    #End If
End Property

'=======================================================
' Property Let: Item
' Purpose: Sets a (non-object) item value by key, adding the key if new
'
' Parameters:
'   Key   - The key to set. Required.
'   Value - The value to store. Required.
'
' Usage:
'   dict("key1") = "value1"
'=======================================================
Public Property Let Item(Key As Variant, Value As Variant)
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Me.Exists(Key) Then
        dict_ReplaceKeyValue dict_GetKeyValue(Key), Key, Value
    Else
        dict_AddKeyValue Key, Value
    End If
    #Else
    dict_pDictionary.Item(Key) = Value
    #End If
End Property

'=======================================================
' Property Set: Item
' Purpose: Sets an object item value by key, adding the key if new
'
' Parameters:
'   Key   - The key to set. Required.
'   Value - The object to store. Required.
'
' Usage:
'   Set dict("sheet") = ActiveSheet
'=======================================================
Public Property Set Item(Key As Variant, Value As Variant)
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Me.Exists(Key) Then
        dict_ReplaceKeyValue dict_GetKeyValue(Key), Key, Value
    Else
        dict_AddKeyValue Key, Value
    End If
    #Else
    Set dict_pDictionary.Item(Key) = Value
    #End If
End Property

'=======================================================
' Property Get: Collection
' Purpose: Gets All values as a Collection object
'
' Description:
'   On the Mac path this is the internal key-value Collection itself,
'   whose items are Array(FormattedKey, OriginalKey, Value).
'
' Returns:
'   Collection - a collection containing All values
'
' Usage:
'   For Each v In dict.Collection: Debug.Print v: Next
'=======================================================
Public Property Get Collection() As Collection
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Set Collection = dict_pKeyValues
    #Else
    Dim i As Long
    Set Collection = New Collection
    For i = 1 To dict_pDictionary.Count
        Collection.Add dict_pDictionary.Item(keys(i - 1))
    Next i
    #End If
End Property

'=======================================================
' Property Get: KeyName
' Purpose: Gets the original key of a key, as text
'
' Description:
'   Keys only: a key that is not in the dictionary gives "". A number is
'   never read as a position (it was before 2.0.0); use KeyAt for that.
'   Under TextCompare it gives the key as stored ("Name" for "NAME").
'
' Parameters:
'   Key - The key to look up. Required.
'
' Returns:
'   String - the original key as text, or empty string if not found
'
' Usage:
'   Debug.Print dict.KeyName("name")
'=======================================================
Public Property Get KeyName(Key As Variant) As String
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Dim dict_KeyValue As Variant
    dict_KeyValue = dict_GetKeyValue(Key)

    If Not IsEmpty(dict_KeyValue) Then
        KeyName = CStr(dict_KeyValue(1))
    Else
        KeyName = vbNullString
    End If
    #Else
    If Me.Exists(Key) Then
        KeyName = CStr(Key)
    Else
        KeyName = vbNullString
    End If
    #End If
End Property

'=======================================================
' Property Get: ItemAt
' Purpose: Gets the item of the pair at a 1-based position
'
' Description:
'   Positions follow the order of the pairs (insertion order, or the
'   order SortByKey / SortByItem left). Always a position, never a key:
'   read by key with Item.
'
' Parameters:
'   Index - 1-based position, 1 to Count. Required. Out of range raises
'           error 9.
'
' Returns:
'   Variant - the item at that position (an object is returned with Set)
'
' Usage:
'   For i = 1 To dict.Count: Debug.Print dict.ItemAt(i): Next
'=======================================================
Public Property Get ItemAt(ByVal Index As Long) As Variant
    If Index < 1 Or Index > Me.Count Then
        Err.Raise 9, "Dictionary.ItemAt", "Subscript out of range"
    End If
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If VBA.IsObject(dict_pItems(Index - 1)) Then
        Set ItemAt = dict_pItems(Index - 1)
    Else
        ItemAt = dict_pItems(Index - 1)
    End If
    #Else
    Dim dict_Items As Variant
    dict_Items = dict_pDictionary.Items
    If VBA.IsObject(dict_Items(Index - 1)) Then
        Set ItemAt = dict_Items(Index - 1)
    Else
        ItemAt = dict_Items(Index - 1)
    End If
    #End If
End Property

'=======================================================
' Property Get: KeyAt
' Purpose: Gets the key of the pair at a 1-based position
'
' Description:
'   The key itself, of its own type (a number stays a number, an object
'   key is returned with Set). Always a position, never a key.
'
' Parameters:
'   Index - 1-based position, 1 to Count. Required. Out of range raises
'           error 9.
'
' Returns:
'   Variant - the key at that position
'
' Usage:
'   For i = 1 To dict.Count: Debug.Print dict.KeyAt(i): Next
'=======================================================
Public Property Get KeyAt(ByVal Index As Long) As Variant
    If Index < 1 Or Index > Me.Count Then
        Err.Raise 9, "Dictionary.KeyAt", "Subscript out of range"
    End If
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If VBA.IsObject(dict_pKeys(Index - 1)) Then
        Set KeyAt = dict_pKeys(Index - 1)
    Else
        KeyAt = dict_pKeys(Index - 1)
    End If
    #Else
    Dim dict_Keys As Variant
    dict_Keys = dict_pDictionary.keys
    If VBA.IsObject(dict_Keys(Index - 1)) Then
        Set KeyAt = dict_Keys(Index - 1)
    Else
        KeyAt = dict_Keys(Index - 1)
    End If
    #End If
End Property

'=======================================================
' Property Let: Key
' Purpose: Changes an existing key to a new key value
'
' Description:
'   Does nothing if the previous key does not exist.
'
' Parameters:
'   Previous - The existing key to change. Required.
'   Updated  - The new key value. Required.
'
' Usage:
'   dict.Key("old") = "new"
'=======================================================
Public Property Let Key(Previous As Variant, Updated As Variant)
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Dim dict_KeyValue As Variant
    dict_KeyValue = dict_GetKeyValue(Previous)
    
    If Not VBA.IsEmpty(dict_KeyValue) Then
        dict_ReplaceKeyValue dict_KeyValue, Updated, dict_KeyValue(2)
    End If
    #Else
    dict_pDictionary.Key(Previous) = Updated
    #End If
End Property



' ============================================= '
' Public Methods
' ============================================= '

'=======================================================
' Sub: Add
' Purpose: Adds a new key-value pair to the dictionary
'
' Description:
'   Raises error 457 if the key already exists in the dictionary.
'
' Parameters:
'   Key  - The key for the new item. Default: auto-generated "1_", "2_", ...
'   Item - The value to associate with the key. Default: Missing.
'
' Usage:
'   dict.Add "key1", "value1"
'=======================================================
Public Sub Add(Optional Key As Variant, Optional Item As Variant)
    If IsMissing(Key) Then
        Dim i As Long
        Do: i = i + 1: Loop Until Not Me.Exists(i & "_")
        Key = i & "_"
    End If
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Not Me.Exists(Key) Then
        dict_AddKeyValue Key, Item
    Else
        ' This key is already associated with an element of this collection
        Err.Raise 457, "Dictionary.Add", "This key is already associated with an element of this collection"
    End If
    #Else
    If Not Me.Exists(Key) Then
        dict_pDictionary.Add Key, Item
    Else
        Err.Raise 457, "Dictionary.Add", "This key is already associated with an element of this collection"
    End If
    #End If
End Sub

'=======================================================
' Function: Exists
' Purpose: Checks if a key exists in the dictionary
'
' Parameters:
'   Key - The key to check for. Required.
'
' Returns:
'   Boolean - True if the key exists, False otherwise
'
' Usage:
'   If dict.Exists("key1") Then Debug.Print dict("key1")
'=======================================================
Public Function Exists(Key As Variant) As Boolean
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Exists = Not IsEmpty(dict_GetKeyValue(Key))
    #Else
    Exists = dict_pDictionary.Exists(Key)
    #End If
End Function

'=======================================================
' Function: Items
' Purpose: Gets an array of All item values in the dictionary
'
' Returns:
'   Variant - an array of values, or an empty array if the dictionary is empty
'
' Usage:
'   For Each v In dict.Items: Debug.Print v: Next
'=======================================================
Public Function Items() As Variant
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Me.Count > 0 Then
        Items = dict_pItems
    Else
        ' Split(vbnullstring) creates initialized empty array that matches Dictionary Keys and Items
        Items = VBA.Split(vbNullString)
    End If
    #Else
    Items = dict_pDictionary.Items
    #End If
End Function

'=======================================================
' Function: keys
' Purpose: Gets an array of All keys in the dictionary
'
' Returns:
'   Variant - an array of keys, or an empty array if the dictionary is empty
'
' Usage:
'   For Each k In dict.Keys: Debug.Print k, dict(k): Next
'=======================================================
Public Function keys() As Variant
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    If Me.Count > 0 Then
        keys = dict_pKeys
    Else
        ' Split(vbnullstring) creates initialized empty array that matches Dictionary Keys and Items
        keys = VBA.Split(vbNullString)
    End If
    #Else
    keys = dict_pDictionary.keys
    #End If
End Function

'=======================================================
' Sub: Remove
' Purpose: Removes an item from the dictionary by key
'
' Description:
'   Mac path raises error 32811 if the key does not exist; the Windows
'   path ignores a missing key.
'
' Parameters:
'   Key - The key of the item to remove. Required.
'
' Usage:
'   dict.Remove "key1"
'=======================================================
Public Sub Remove(Key As Variant)
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Dim dict_KeyValue As Variant
    dict_KeyValue = dict_GetKeyValue(Key)

    If Not VBA.IsEmpty(dict_KeyValue) Then
        dict_RemoveKeyValue dict_KeyValue
    Else
        ' Application-defined or object-defined error
        Err.Raise 32811, "Dictionary.Remove", "Key not found in dictionary"
    End If
    #Else
    On Error Resume Next
    dict_pDictionary.Remove Key
    On Error GoTo 0
    #End If
End Sub

'=======================================================
' Sub: RemoveAll
' Purpose: Removes All items from the dictionary
'
' Usage:
'   dict.RemoveAll
'=======================================================
Public Sub RemoveAll()
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Set dict_pKeyValues = New Collection

    Erase dict_pKeys
    Erase dict_pItems
    #Else
    dict_pDictionary.RemoveAll
    #End If
End Sub

'=======================================================
' Sub: SortByKey
' Purpose: Sorts the dictionary in place by its keys
'
' Description:
'   Numbers sort numerically and text without regard to case, whatever
'   the CompareMode; a number against text compares as text. This is the
'   order Tools_Arrays.SortDictionary gives. Keys that compare equal keep
'   their current order, descending too. Raises error 13 and leaves the
'   dictionary as it was when a key is an object.
'
' Parameters:
'   Ascending - True for A to Z / low to high. Default: True.
'
' Usage:
'   dict.SortByKey                 ' A to Z
'   dict.SortByKey False           ' Z to A
'=======================================================
Public Sub SortByKey(Optional ByVal Ascending As Boolean = True)
    dict_SortPairs True, Ascending
End Sub

'=======================================================
' Sub: SortByItem
' Purpose: Sorts the dictionary in place by its items
'
' Description:
'   Same order as SortByKey, applied to the items; each key stays with
'   its item. Items that compare equal keep their current order. Raises
'   error 13 and leaves the dictionary as it was when an item is an
'   object or an array.
'
' Parameters:
'   Ascending - True for A to Z / low to high. Default: True.
'
' Usage:
'   dict.SortByItem False          ' largest item first
'=======================================================
Public Sub SortByItem(Optional ByVal Ascending As Boolean = True)
    dict_SortPairs False, Ascending
End Sub

' ============================================= '
' Private Functions
' ============================================= '

#If Mac Or Not UseScriptingDictionaryIfAvailable Then

'=======================================================
' Function: dict_GetKeyValue
' Purpose: Retrieves the internal key-value array for a given key
'
' Description:
'   Keys only. Until 2.0.0 a numeric key that was not found was retried
'   as a 1-based position, which every keyed member inherited.
'
' Parameters:
'   dict_Key - The key to look up. Required.
'
' Returns:
'   Variant - Array(FormattedKey, OriginalKey, Value) or Empty if not found
'
' Usage:
'   dict_KeyValue = dict_GetKeyValue(Key)
'=======================================================
Private Function dict_GetKeyValue(dict_Key As Variant) As Variant
    On Error Resume Next
    dict_GetKeyValue = dict_pKeyValues(dict_GetFormattedKey(dict_Key))
    On Error GoTo 0
End Function

'=======================================================
' Sub: dict_AddKeyValue
' Purpose: Adds a new key-value pair to the internal storage
'
' Parameters:
'   dict_Key   - The key to add. Required.
'   dict_Value - The value to associate with the key. Required.
'   dict_Index - Zero-based index for insertion. Default: -1 (append to end).
'
' Usage:
'   dict_AddKeyValue Key, Value
'=======================================================
Private Sub dict_AddKeyValue(dict_Key As Variant, dict_Value As Variant, Optional dict_Index As Long = -1)
    If Me.Count = 0 Then
        ReDim dict_pKeys(0 To 0)
        ReDim dict_pItems(0 To 0)
    Else
        ReDim Preserve dict_pKeys(0 To UBound(dict_pKeys) + 1)
        ReDim Preserve dict_pItems(0 To UBound(dict_pItems) + 1)
    End If

    Dim dict_FormattedKey As String
    dict_FormattedKey = dict_GetFormattedKey(dict_Key)

    If dict_Index >= 0 And dict_Index < dict_pKeyValues.Count Then
        ' Shift keys/items after + including index into empty last slot
        Dim dict_i As Long
        For dict_i = UBound(dict_pKeys) To dict_Index + 1 Step -1
            dict_pKeys(dict_i) = dict_pKeys(dict_i - 1)
            If VBA.IsObject(dict_pItems(dict_i - 1)) Then
                Set dict_pItems(dict_i) = dict_pItems(dict_i - 1)
            Else
                dict_pItems(dict_i) = dict_pItems(dict_i - 1)
            End If
        Next dict_i

        ' Add key/item at index
        dict_pKeys(dict_Index) = dict_Key
        If VBA.IsObject(dict_Value) Then
            Set dict_pItems(dict_Index) = dict_Value
        Else
            dict_pItems(dict_Index) = dict_Value
        End If

        ' Add key-value at proper index
        dict_pKeyValues.Add Array(dict_FormattedKey, dict_Key, dict_Value), dict_FormattedKey, Before:=dict_Index + 1
    Else
        ' Add key-value as last item
        If VBA.IsObject(dict_Key) Then
            Set dict_pKeys(UBound(dict_pKeys)) = dict_Key
        Else
            dict_pKeys(UBound(dict_pKeys)) = dict_Key
        End If
        If VBA.IsObject(dict_Value) Then
            Set dict_pItems(UBound(dict_pItems)) = dict_Value
        Else
            dict_pItems(UBound(dict_pItems)) = dict_Value
        End If

        dict_pKeyValues.Add Array(dict_FormattedKey, dict_Key, dict_Value), dict_FormattedKey
    End If
End Sub

'=======================================================
' Sub: dict_ReplaceKeyValue
' Purpose: Replaces an existing key-value pair with new key and/or value
'
' Parameters:
'   dict_KeyValue - The existing key-value array to replace. Required.
'   dict_Key      - The new key. Required.
'   dict_Value    - The new value. Required.
'
' Usage:
'   dict_ReplaceKeyValue dict_GetKeyValue(Key), Key, Value
'=======================================================
Private Sub dict_ReplaceKeyValue(dict_KeyValue As Variant, dict_Key As Variant, dict_Value As Variant)
    Dim dict_Index As Long

    dict_Index = dict_GetKeyIndex(dict_KeyValue(1))

    ' Remove existing dict_Value
    dict_RemoveKeyValue dict_KeyValue, dict_Index

    ' Add new dict_Key dict_Value back
    dict_AddKeyValue dict_Key, dict_Value, dict_Index
End Sub

'=======================================================
' Sub: dict_RemoveKeyValue
' Purpose: Removes a key-value pair from internal storage
'
' Parameters:
'   dict_KeyValue - The key-value array to remove. Required.
'   dict_Index    - Pre-computed zero-based index, for performance. Default: -1 (look it up).
'
' Usage:
'   dict_RemoveKeyValue dict_KeyValue
'=======================================================
Private Sub dict_RemoveKeyValue(dict_KeyValue As Variant, Optional ByVal dict_Index As Long = -1)
    Dim dict_i As Long
    If dict_Index = -1 Then
        dict_Index = dict_GetKeyIndex(dict_KeyValue(1))
    End If

    If dict_Index >= 0 And dict_Index <= UBound(dict_pKeys) Then
        ' Shift keys/items after index down
        For dict_i = dict_Index To UBound(dict_pKeys) - 1
            dict_pKeys(dict_i) = dict_pKeys(dict_i + 1)

            If VBA.IsObject(dict_pItems(dict_i + 1)) Then
                Set dict_pItems(dict_i) = dict_pItems(dict_i + 1)
            Else
                dict_pItems(dict_i) = dict_pItems(dict_i + 1)
            End If
        Next dict_i

        ' Resize keys/items to remove empty slot
        If UBound(dict_pKeys) = 0 Then
            Erase dict_pKeys
            Erase dict_pItems
        Else
            ReDim Preserve dict_pKeys(0 To UBound(dict_pKeys) - 1)
            ReDim Preserve dict_pItems(0 To UBound(dict_pItems) - 1)
        End If
    End If

    dict_pKeyValues.Remove dict_KeyValue(0)
    dict_RemoveObjectKey dict_KeyValue(1)
End Sub

'=======================================================
' Function: dict_GetFormattedKey
' Purpose: Converts a key to its formatted string representation for internal storage
'
' Description:
'   Handles objects, booleans, strings (with case sensitivity), and numbers.
'   Under BinaryCompare a string key gets its lowercase letters appended
'   (AbC -> AbC___b_) so the case-insensitive Collection keeps them apart;
'   numbers are doubled (123 -> "123__123") to differ from strings.
'
' Parameters:
'   dict_Key - The key to format. Required.
'
' Returns:
'   String - the formatted key string
'
' Usage:
'   dict_FormattedKey = dict_GetFormattedKey(dict_Key)
'=======================================================
Private Function dict_GetFormattedKey(dict_Key As Variant) As String
    If VBA.IsObject(dict_Key) Then
        dict_GetFormattedKey = dict_GetObjectKey(dict_Key)
    ElseIf VarType(dict_Key) = VBA.vbBoolean Then
        dict_GetFormattedKey = IIf(dict_Key, "-1__-1", "0__0")
    ElseIf VarType(dict_Key) = VBA.vbString Then
        dict_GetFormattedKey = dict_Key

        If Me.CompareMode = CompareMethod.BinaryCompare Then
            ' Collection does not have method of setting key comparison
            ' So case-sensitive keys aren't supported by default
            ' -> Approach: Append lowercase characters to original key
            '    AbC -> AbC___b_, abc -> abc__abc, ABC -> ABC_____
            Dim dict_Lowercase As String
            dict_Lowercase = vbNullString

            Dim dict_i As Long
            Dim dict_Char As String
            Dim dict_Ascii As Long
            For dict_i = 1 To VBA.Len(dict_GetFormattedKey)
                dict_Char = VBA.Mid$(dict_GetFormattedKey, dict_i, 1)
                dict_Ascii = VBA.Asc(dict_Char)
                If dict_Ascii >= 97 And dict_Ascii <= 122 Then
                    dict_Lowercase = dict_Lowercase & dict_Char
                Else
                    dict_Lowercase = dict_Lowercase & "_"
                End If
            Next dict_i

            If dict_Lowercase <> vbNullString Then
                dict_GetFormattedKey = dict_GetFormattedKey & "__" & dict_Lowercase
            End If
        End If
    Else
        ' For numbers, add duplicate to distinguish from strings
        ' ->  123  -> "123__123"
        '    "123" -> "123"
        dict_GetFormattedKey = VBA.CStr(dict_Key) & "__" & CStr(dict_Key)
    End If
End Function

'=======================================================
' Function: dict_GetObjectKey
' Purpose: Gets or creates a unique identifier for an object key
'
' Parameters:
'   dict_ObjKey - The object to get/create an identifier for. Required.
'
' Returns:
'   String - the unique object identifier string ("__object__<n>")
'
' Usage:
'   dict_GetFormattedKey = dict_GetObjectKey(dict_Key)
'=======================================================
Private Function dict_GetObjectKey(dict_ObjKey As Variant) As String
    Dim dict_i As Long
    For dict_i = 1 To dict_pObjectKeys.Count
        If dict_pObjectKeys.Item(dict_i) Is dict_ObjKey Then
            dict_GetObjectKey = "__object__" & dict_i
            Exit Function
        End If
    Next dict_i

    dict_pObjectKeys.Add dict_ObjKey
    dict_GetObjectKey = "__object__" & dict_pObjectKeys.Count
End Function

'=======================================================
' Sub: dict_RemoveObjectKey
' Purpose: Removes an object key from the object keys collection
'
' Parameters:
'   dict_ObjKey - The object key to remove (ignored if not an object). Required.
'
' Usage:
'   dict_RemoveObjectKey dict_KeyValue(1)
'=======================================================
Private Sub dict_RemoveObjectKey(dict_ObjKey As Variant)
    If Not VBA.IsObject(dict_ObjKey) Then Exit Sub
    
    Dim dict_i As Long
    For dict_i = 1 To dict_pObjectKeys.Count
        If dict_pObjectKeys.Item(dict_i) Is dict_ObjKey Then
            dict_pObjectKeys.Remove dict_i
            Exit Sub
        End If
    Next dict_i
End Sub

'=======================================================
' Function: dict_GetKeyIndex
' Purpose: Finds the index of a key in the keys array
'
' Parameters:
'   dict_Key - The key to find. Required.
'
' Returns:
'   Long - the zero-based index of the key, or -1 if not found
'
' Usage:
'   dict_Index = dict_GetKeyIndex(dict_KeyValue(1))
'=======================================================
Private Function dict_GetKeyIndex(dict_Key As Variant) As Long
    Dim dict_i As Long
    
    dict_GetKeyIndex = -1
    
    On Error Resume Next
    For dict_i = 0 To UBound(dict_pKeys)
        If VBA.IsObject(dict_pKeys(dict_i)) And VBA.IsObject(dict_Key) Then
            If dict_pKeys(dict_i) Is dict_Key Then
                dict_GetKeyIndex = dict_i
                Exit For
            End If
        ElseIf VBA.IsObject(dict_pKeys(dict_i)) Or VBA.IsObject(dict_Key) Then
            ' Both need to be objects to check equality, skip
        ElseIf dict_pKeys(dict_i) = dict_Key Then
            dict_GetKeyIndex = dict_i
            Exit For
        End If
    Next dict_i
    On Error GoTo 0
End Function
#End If

' --------------------------------------------- '
' Sorting (both paths)
' --------------------------------------------- '

'=======================================================
' Sub: dict_SortPairs
' Purpose: Reorders the pairs by key or by item (SortByKey, SortByItem)
'
' Description:
'   Reads the keys and items out, orders an index vector with
'   dict_MergeSortIndex, then empties the dictionary and adds the pairs
'   back in that order. What cannot be ordered is refused before
'   anything is moved.
'
' Parameters:
'   dict_ByKey     - True orders by key, False by item. Required.
'   dict_Ascending - Sort direction. Required.
'
' Usage:
'   dict_SortPairs True, Ascending
'=======================================================
Private Sub dict_SortPairs(ByVal dict_ByKey As Boolean, ByVal dict_Ascending As Boolean)
    Dim dict_Count As Long
    Dim dict_Keys As Variant
    Dim dict_Items As Variant
    Dim dict_Idx() As Long
    Dim dict_i As Long

    dict_Count = Me.Count
    If dict_Count < 2 Then Exit Sub

    ' Both arrays are 0-based on either path
    dict_Keys = Me.keys
    dict_Items = Me.Items

    For dict_i = 0 To dict_Count - 1
        If dict_ByKey Then
            If VBA.IsObject(dict_Keys(dict_i)) Then
                Err.Raise 13, "Dictionary.SortByKey", "An object key cannot be sorted"
            End If
        Else
            If VBA.IsObject(dict_Items(dict_i)) Or VBA.IsArray(dict_Items(dict_i)) Then
                Err.Raise 13, "Dictionary.SortByItem", "An object or array item cannot be sorted"
            End If
        End If
    Next dict_i

    ReDim dict_Idx(0 To dict_Count - 1)
    For dict_i = 0 To dict_Count - 1
        dict_Idx(dict_i) = dict_i
    Next dict_i

    If dict_ByKey Then
        dict_MergeSortIndex dict_Idx, dict_Keys, dict_Ascending
    Else
        dict_MergeSortIndex dict_Idx, dict_Items, dict_Ascending
    End If

    ' Rebuild in the sorted order; the keys were unique, so no Add can clash
    Me.RemoveAll
    For dict_i = 0 To dict_Count - 1
        #If Mac Or Not UseScriptingDictionaryIfAvailable Then
        dict_AddKeyValue dict_Keys(dict_Idx(dict_i)), dict_Items(dict_Idx(dict_i))
        #Else
        dict_pDictionary.Add dict_Keys(dict_Idx(dict_i)), dict_Items(dict_Idx(dict_i))
        #End If
    Next dict_i
End Sub

'=======================================================
' Sub: dict_MergeSortIndex
' Purpose: Bottom-up merge sort over an index vector
'
' Description:
'   Orders dict_Idx so that the values it points at are in order; the
'   values themselves never move. Sorted runs of 1, 2, 4, ... positions
'   are merged in pairs until one run covers everything, so the work is
'   n log n whatever the input, with no recursion. On a tie the merge
'   takes from the left run, which keeps equal values in their original
'   order (a stable sort), descending too. Two runs already in order are
'   copied without comparing further.
'
' Parameters:
'   dict_Idx       - Index vector to order, modified in place. Required.
'   dict_Values    - 1D array supplying the values to compare. Required.
'   dict_Ascending - Sort direction. Required.
'
' Usage:
'   dict_MergeSortIndex dict_Idx, dict_Keys, True
'=======================================================
Private Sub dict_MergeSortIndex(ByRef dict_Idx() As Long, ByRef dict_Values As Variant, _
    ByVal dict_Ascending As Boolean)
    Dim dict_Buffer() As Long
    Dim dict_Lo As Long
    Dim dict_Hi As Long
    Dim dict_Run As Long            ' current run length
    Dim dict_Start As Long          ' first position of the left run
    Dim dict_LeftEnd As Long        ' last position of the left run
    Dim dict_RightEnd As Long       ' last position of the right run
    Dim dict_i As Long              ' next position to take from the left run
    Dim dict_j As Long              ' next position to take from the right run
    Dim dict_k As Long              ' next position to fill
    Dim dict_Direction As Long

    dict_Lo = LBound(dict_Idx)
    dict_Hi = UBound(dict_Idx)
    If dict_Hi <= dict_Lo Then Exit Sub

    dict_Direction = 1
    If Not dict_Ascending Then dict_Direction = -1

    ReDim dict_Buffer(dict_Lo To dict_Hi)
    dict_Run = 1

    Do While dict_Run <= dict_Hi - dict_Lo
        dict_Start = dict_Lo

        Do While dict_Start <= dict_Hi
            dict_LeftEnd = dict_Start + dict_Run - 1
            If dict_LeftEnd > dict_Hi Then dict_LeftEnd = dict_Hi
            dict_RightEnd = dict_LeftEnd + dict_Run
            If dict_RightEnd > dict_Hi Then dict_RightEnd = dict_Hi

            dict_i = dict_Start
            dict_j = dict_LeftEnd + 1

            If dict_j > dict_RightEnd Then
                ' No right run: nothing to merge
                dict_j = dict_RightEnd + 1
            ElseIf dict_CompareValues(dict_Values(dict_Idx(dict_j)), _
                dict_Values(dict_Idx(dict_LeftEnd))) * dict_Direction >= 0 Then
                ' The two runs are already in order
                dict_i = dict_RightEnd + 1
                dict_j = dict_RightEnd + 1
                For dict_k = dict_Start To dict_RightEnd
                    dict_Buffer(dict_k) = dict_Idx(dict_k)
                Next dict_k
            End If

            If dict_i <= dict_LeftEnd Then
                For dict_k = dict_Start To dict_RightEnd
                    If dict_i > dict_LeftEnd Then
                        dict_Buffer(dict_k) = dict_Idx(dict_j)
                        dict_j = dict_j + 1
                    ElseIf dict_j > dict_RightEnd Then
                        dict_Buffer(dict_k) = dict_Idx(dict_i)
                        dict_i = dict_i + 1
                    ElseIf dict_CompareValues(dict_Values(dict_Idx(dict_j)), _
                        dict_Values(dict_Idx(dict_i))) * dict_Direction < 0 Then
                        ' Strictly ahead only: a tie takes the left one
                        dict_Buffer(dict_k) = dict_Idx(dict_j)
                        dict_j = dict_j + 1
                    Else
                        dict_Buffer(dict_k) = dict_Idx(dict_i)
                        dict_i = dict_i + 1
                    End If
                Next dict_k
            End If

            dict_Start = dict_RightEnd + 1
        Loop

        For dict_k = dict_Lo To dict_Hi
            dict_Idx(dict_k) = dict_Buffer(dict_k)
        Next dict_k

        dict_Run = dict_Run * 2
    Loop
End Sub

'=======================================================
' Function: dict_CompareValues
' Purpose: Three-way comparison of two values for sorting
'
' Description:
'   The rule of Tools_Arrays' sorts, kept here so the class needs no
'   other module: two numbers (Boolean, Date, Empty and Null count as
'   numbers, the last two worth 0) compare numerically; anything else
'   compares as text without regard to case, with Empty and Null as "".
'
' Parameters:
'   dict_Value1 - Left operand. Required.
'   dict_Value2 - Right operand. Required.
'
' Returns:
'   Long - -1 when dict_Value1 sorts first, 1 when dict_Value2 does, 0 when equal
'
' Usage:
'   If dict_CompareValues(a, b) < 0 Then ...
'=======================================================
Private Function dict_CompareValues(ByRef dict_Value1 As Variant, ByRef dict_Value2 As Variant) As Long
    Dim dict_Number1 As Double
    Dim dict_Number2 As Double

    If dict_IsNumericType(dict_Value1) And dict_IsNumericType(dict_Value2) Then
        dict_Number1 = dict_ToDouble(dict_Value1)
        dict_Number2 = dict_ToDouble(dict_Value2)
        If dict_Number1 < dict_Number2 Then
            dict_CompareValues = -1
        ElseIf dict_Number1 > dict_Number2 Then
            dict_CompareValues = 1
        Else
            dict_CompareValues = 0
        End If
    Else
        dict_CompareValues = VBA.StrComp(dict_ValueToText(dict_Value1), _
            dict_ValueToText(dict_Value2), VBA.vbTextCompare)
    End If
End Function

'=======================================================
' Function: dict_IsNumericType
' Purpose: Tests whether a value's subtype compares as a number
'
' Description:
'   By subtype, never by content: the string "10" is text. 20 is
'   LongLong, which has no constant in 32-bit VBA.
'
' Parameters:
'   dict_Value - The value to test. Required.
'
' Returns:
'   Boolean - True for a number, Boolean, Date, Empty or Null
'
' Usage:
'   If dict_IsNumericType(dict_Value1) Then ...
'=======================================================
Private Function dict_IsNumericType(ByRef dict_Value As Variant) As Boolean
    Select Case VBA.VarType(dict_Value)
        Case VBA.vbInteger, VBA.vbLong, VBA.vbSingle, VBA.vbDouble, VBA.vbCurrency, _
             VBA.vbDecimal, VBA.vbByte, VBA.vbBoolean, VBA.vbDate, VBA.vbEmpty, VBA.vbNull, 20&
            dict_IsNumericType = True
        Case Else
            dict_IsNumericType = False
    End Select
End Function

'=======================================================
' Function: dict_ToDouble
' Purpose: Renders a numeric-typed value as a Double without raising
'
' Description:
'   CDbl raises error 94 on Null, so Empty and Null are answered as 0
'   directly.
'
' Parameters:
'   dict_Value - A value dict_IsNumericType accepts. Required.
'
' Returns:
'   Double - the numeric value, 0 for Empty and Null
'
' Usage:
'   dict_Number1 = dict_ToDouble(dict_Value1)
'=======================================================
Private Function dict_ToDouble(ByRef dict_Value As Variant) As Double
    Select Case VBA.VarType(dict_Value)
        Case VBA.vbEmpty, VBA.vbNull
            dict_ToDouble = 0
        Case Else
            dict_ToDouble = VBA.CDbl(dict_Value)
    End Select
End Function

'=======================================================
' Function: dict_ValueToText
' Purpose: Renders a value as a String without raising
'
' Parameters:
'   dict_Value - The value to render. Required.
'
' Returns:
'   String - the text form; "" for Empty, Null and anything CStr rejects
'
' Usage:
'   dict_Text = dict_ValueToText(dict_Value)
'=======================================================
Private Function dict_ValueToText(ByRef dict_Value As Variant) As String
    On Error GoTo dict_Fallback

    Select Case VBA.VarType(dict_Value)
        Case VBA.vbEmpty, VBA.vbNull
            dict_ValueToText = vbNullString
        Case Else
            dict_ValueToText = VBA.CStr(dict_Value)
    End Select
    Exit Function

dict_Fallback:
    dict_ValueToText = vbNullString
End Function

' ============================================= '
' Class Events
' ============================================= '

'=======================================================
' Sub: Class_Initialize
' Purpose: Initializes the dictionary when the class is instantiated
'
' Description:
'   Creates the internal Collections (Mac path) or the wrapped
'   Scripting.Dictionary (Windows path).
'
' Usage:
'   Set dict = New Dictionary      ' runs automatically
'=======================================================
Private Sub Class_Initialize()
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Set dict_pKeyValues = New Collection
    
    Erase dict_pKeys
    Erase dict_pItems
    Set dict_pObjectKeys = New Collection
    #Else
    Set dict_pDictionary = CreateObject("Scripting.Dictionary")
    #End If
End Sub

'=======================================================
' Sub: Class_Terminate
' Purpose: Cleans up resources when the class is destroyed
'
' Usage:
'   Set dict = Nothing             ' runs automatically
'=======================================================
Private Sub Class_Terminate()
    #If Mac Or Not UseScriptingDictionaryIfAvailable Then
    Set dict_pKeyValues = Nothing
    Set dict_pObjectKeys = Nothing
    #Else
    Set dict_pDictionary = Nothing
    #End If
End Sub
'=======================================================
' Function: ToString
' Purpose: Returns the dictionary as text, one "key: value" line per pair
'
' Description:
'   One line per pair, in order. String values are shown as-is; any
'   other type shows its TypeName in parentheses, as does an object key.
'   Lines are separated by Chr(10).
'
' Returns:
'   String - the formatted listing (empty string for an empty dictionary)
'
' Usage:
'   Debug.Print dict.ToString
'=======================================================
Public Function ToString() As String
    Dim i As Long
    Dim s As String
    Dim TName As String
    Dim KeyText As String

    For i = 1 To Count
        If VBA.IsObject(KeyAt(i)) Then
            KeyText = "(" & TypeName(KeyAt(i)) & ")"
        Else
            KeyText = CStr(KeyAt(i))
        End If
        TName = TypeName(ItemAt(i))
        If i > 1 Then s = s & Chr(10)
        If TName = "String" Then
            s = s & KeyText & ": " & ItemAt(i)
        Else
            s = s & KeyText & ": (" & TName & ")"
        End If
    Next
    ToString = s
End Function
