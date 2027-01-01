Attribute VB_Name = "Tools_Xl_Sheets"
'Adds a sheet with a given name with an option to delete the old one or add a number to the new one
'V15 @ 23-06-07
Option Compare Text
Option Explicit

'=======================================================
' Module: Tools_Xl_Sheets
' Library: VBA-Utilities
' Purpose: Add or replace a worksheet by name, and find sheets by name or pattern
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.2
' Platforms: Windows, Mac (untested; on Mac CleanSheetName uses a plain
'            character replace instead of VBScript.RegExp; on Windows,
'            once Windows drops VBScript, only Microsoft 365 2508 or
'            later, whose VBA has its own RegExp, keeps it working)
'
' Description:
'   RenewSheet adds a worksheet (blank, or a copy of a template sheet)
'   under a given name. When a sheet of that name exists it is deleted
'   and the new one takes its place (DeleteMode), or the new one is
'   named "Name (2)", "Name (3)"... It can place the sheet before or
'   after another, delete every other worksheet, and activate it.
'   GetSheetNumber gives a sheet's position; GetSheetNamedLike finds
'   the first worksheet whose name matches a Like pattern.
'   All three work on ActiveWorkbook when no workbook is passed.
'   The module is Option Compare Text (name tests ignore case).
'   RenewSheet logs an error through LogIt (Tools_Log) and returns
'   Nothing.
'   The comment above the Option lines ("V15 @ 23-06-07") is the
'   module's earlier, internal version mark.
'
' Usage:
'   Set ws = RenewSheet("Report")                       ' replace Report
'   Set ws = RenewSheet("Report", DeleteMode:=False)    ' "Report (2)"
'   Set ws = RenewSheet("Data", After:="Report", ActivateToo:=True)
'   Set ws = RenewSheet("Inv 42", UsingTemplate:=wsTemplate)
'   If ws Is Nothing Then Exit Sub                      ' failed, logged
'   n = GetSheetNumber(ws, ThisWorkbook)
'   Set ws = GetSheetNamedLike("Report*", ThisWorkbook)
'
' Module Variables:
'   ShNames - the sheet names of the workbook being worked on, as last
'             loaded by LoadNames
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Excel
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
'   v2.2 - 26-11-23
'       * Platforms: CleanSheetName's RegExp on Windows needs VBScript, or
'         Microsoft 365 2508+ (VBA's own RegExp). No code change.
'   v2.1 - 26-11-17
'       * RenewSheet no longer deletes the template when UsingTemplate is
'         itself the sheet named ShName (DeleteMode): the template is
'         kept, the copy is named "Name (2)" and a warning is logged.
'       * A copy of a template that needs a number starts at "Name (2)"
'         (it was "Name (3)": Excel's own name for the copy counted as
'         taken).
'   v2.0 - 26-11-17
'       * RenewSheet works on ActiveWorkbook when Wb is left out (was
'         ThisWorkbook), like GetSheetNumber and GetSheetNamedLike.
'       * RenewSheet logs an error (LogIt, Tools_Log), restores
'         DisplayAlerts, removes the half-made sheet and returns Nothing;
'         a failed rename no longer passes unnoticed.
'       * RenewSheet keeps a name such as "Data (5)" when it is free (it
'         was renumbered to "Data (2)").
'       * RenewSheet on a workbook that is not the active one puts the
'         active workbook back unless ActivateToo (adding the sheet made
'         Wb the active workbook).
'       * GetSheetNamedLike skips chart sheets (it raised error 13).
'       * Option Private Module removed: the procedures can be called
'         from other projects.
'       * CleanSheetName's unused Suffix parameter and RenewSheet's
'         unused NSh removed; SheetLocation returns 0 for a missing name.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was SheetsModule); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_Xl_Sheets.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_Xl_Sheets"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

Private ShNames() As String
'-------------------------------------------------------
' Sub: LoadNames
' Purpose: Load the workbook's sheet names into ShNames
'
' Parameters:
'   Wb - the workbook. Required.
'
' Usage:
'   LoadNames Wb
'-------------------------------------------------------
Private Sub LoadNames(Wb As Workbook)
    Dim i As Long
    i = Wb.Sheets.Count
    ReDim ShNames(1 To i)
    For i = 1 To i
        ShNames(i) = Wb.Sheets(i).Name
    Next
End Sub
'-------------------------------------------------------
' Function: SheetLocation
' Purpose: Position of a name in ShNames (case-insensitive)
'
' Parameters:
'   ShName - the sheet name. Required.
'
' Returns:
'   Long - the 1-based position, 0 when the name is not there
'
' Usage:
'   If SheetLocation("Data") > 0 Then ...
'-------------------------------------------------------
Private Function SheetLocation(ByVal ShName As String) As Long
    Dim i As Long
    For i = LBound(ShNames) To UBound(ShNames)
        If ShNames(i) = ShName Then SheetLocation = i: Exit Function
    Next
End Function
'-------------------------------------------------------
' Function: GetAValidShName
' Purpose: A sheet name not yet used in ShNames, numbering it when needed
'
' Description:
'   Returns ShName as passed when no sheet has it ("" counts as
'   "Sheet(1)"). Otherwise strips a trailing "(n)" to get the base name
'   and returns the first free "Base (n)" from n = 2, the base cut so
'   the whole fits 31 characters. OwnName, the name the sheet being
'   named has now, counts as free: a copy Excel named "Report (2)"
'   keeps that name instead of becoming "Report (3)".
'
' Parameters:
'   ShName  - the wanted name. Required.
'   OwnName - the present name of the sheet being named. Default "".
'
' Returns:
'   String - a name no other sheet in ShNames has
'
' Usage:
'   ws.Name = GetAValidShName("Report")   ' "Report (2)" if Report exists
'-------------------------------------------------------
Private Function GetAValidShName(ByVal ShName As String, Optional ByVal OwnName As String) As String
    Dim n As Long
    Dim p As Long
    Dim Tail As String
    Dim Candidate As String

    If Len(ShName) = 0 Then ShName = "Sheet(1)"
    If SheetLocation(ShName) = 0 Then
        GetAValidShName = ShName
        Exit Function
    End If

    ' The name is taken: drop any trailing "(digits)" to get the base
    Do
        If Right$(ShName, 1) <> ")" Then Exit Do
        p = InStrRev(ShName, "(")
        If p = 0 Then Exit Do
        Tail = Mid$(ShName, p + 1, Len(ShName) - p - 1)
        If Len(Tail) = 0 Or Tail Like "*[!0-9]*" Then Exit Do
        ShName = Trim$(Left$(ShName, p - 1))
    Loop
    If Len(ShName) = 0 Then ShName = "Sheet"

    n = 2
    Do
        Tail = " (" & n & ")"
        Candidate = Left$(ShName, 31 - Len(Tail)) & Tail
        n = n + 1
        If Len(OwnName) > 0 And Candidate = OwnName Then Exit Do
    Loop Until SheetLocation(Candidate) = 0
    GetAValidShName = Candidate
End Function
'-------------------------------------------------------
' Function: RenewSheet
' Purpose: Add a worksheet under a name, replacing or numbering around an existing one
'
' Description:
'   Adds a blank worksheet, or a copy of UsingTemplate (a hidden or
'   very hidden template is shown for the copy and hidden again), and
'   names it ShName after removing : \ / ? * [ ] and line breaks and
'   cutting it to 31 characters. Placement: after After, else before
'   Before, else where the old sheet of that name was, else at the end.
'   When a sheet already has the name, DeleteMode deletes it (alerts
'   off) and the new sheet takes the name; without DeleteMode the new
'   sheet is named "Name (2)", "Name (3)"... A name that itself ends in
'   "(n)" is kept when it is free. When the sheet that has the name is
'   UsingTemplate itself, DeleteMode does not delete it: the copy is
'   numbered and a warning is logged. DeleteAll deletes every worksheet
'   except the last one (the new sheet, added at the end).
'   The sheet that was active is made the workbook's active sheet again
'   unless ActivateToo or DeleteAll. Adding a sheet makes Wb the active
'   workbook: the workbook that was active is activated again, unless
'   ActivateToo, which leaves Wb in front with the new sheet active.
'   When any of that cannot be done a warning is logged and the new
'   sheet is still returned.
'   On an error the new sheet is deleted again, the template's
'   visibility, the active workbook and DisplayAlerts are restored, the
'   error is logged and Nothing is returned. A sheet DeleteMode or
'   DeleteAll had already deleted stays deleted.
'
' Parameters:
'   ShName        - the name for the new sheet. Required.
'   Wb            - the workbook. Default ActiveWorkbook.
'   After         - place after this sheet: a Worksheet, a sheet name or
'                   a sheet index (clamped to the sheet count). Default
'                   none.
'   Before        - place before this sheet, same forms; used only when
'                   After is not given. Default none.
'   DeleteMode    - True deletes a sheet that already has ShName.
'                   Default True.
'   DeleteAll     - True deletes every other worksheet. Default False.
'   ActivateToo   - True activates the new sheet and leaves its workbook
'                   the active one. Default False.
'   UsingTemplate - a worksheet to copy instead of adding a blank one.
'                   Default Nothing.
'
' Returns:
'   Worksheet - the new sheet, or Nothing on error
'
' Usage:
'   Set ws = RenewSheet("Report")
'   Set ws = RenewSheet("Report", Wb, After:=1, DeleteMode:=False)
'-------------------------------------------------------
Function RenewSheet( _
    ByVal ShName As String, _
    Optional Wb As Workbook, _
    Optional After As Variant, _
    Optional Before As Variant, _
    Optional DeleteMode As Boolean = True, _
    Optional DeleteAll As Boolean = False, _
    Optional ActivateToo As Boolean = False, _
    Optional UsingTemplate As Worksheet) As Worksheet
    Const PROC_NAME As String = "RenewSheet"

    Dim ShNo As Long
    Dim n As Long
    Dim VHiddenMode As Long
    Dim ShN As Long

    Dim App As Application
    Dim ActWb As Workbook
    Dim ActSh As String
    Dim ActSh2 As String
    Dim OldAlerts As Boolean
    Dim TemplateShown As Boolean
    Dim TemplateHasName As Boolean
    Dim NewName As String
    Dim ErrText As String

    Dim AfterStr As String
    Dim BeforeStr As String

    On Error GoTo Failed
    If Wb Is Nothing Then Set Wb = ActiveWorkbook
    Set App = Wb.Application
    Set ActWb = App.ActiveWorkbook
    OldAlerts = App.DisplayAlerts
    If DeleteMode Or DeleteAll Then App.DisplayAlerts = False
    ActSh = Wb.ActiveSheet.Name
    LoadNames Wb

    If IsMissing(After) Then
        AfterStr = vbNullString
    Else
        Select Case TypeName(After)
            Case "Worksheet": AfterStr = After.Name
            Case "String": AfterStr = After
            Case "Integer", "Long"
                If After > Wb.Sheets.Count Then After = Wb.Sheets.Count
                If After < 1 Then After = 1
                AfterStr = Wb.Sheets(After).Name
        End Select
    End If
    If IsMissing(Before) Then
        BeforeStr = vbNullString
    Else
        Select Case TypeName(Before)
            Case "Worksheet": BeforeStr = Before.Name
            Case "String": BeforeStr = Before
            Case "Integer", "Long"
                If Before > Wb.Sheets.Count Then Before = Wb.Sheets.Count
                If Before < 1 Then Before = 1
                BeforeStr = Wb.Sheets(Before).Name
        End Select
    End If

    ShName = CleanSheetName(ShName)
    ShNo = SheetLocation(ShName)
    With Wb
        If UsingTemplate Is Nothing Then
            Set RenewSheet = .Sheets.Add(After:=.Sheets(.Sheets.Count))
        Else

            VHiddenMode = UsingTemplate.Visible '= xlSheetVeryHidden
            If VHiddenMode <> -1 Then
                ActSh2 = UsingTemplate.Parent.ActiveSheet.Name
                UsingTemplate.Visible = xlSheetVisible
                TemplateShown = True
            End If
            UsingTemplate.Copy After:=.Sheets(.Sheets.Count)
            UsingTemplate.Visible = VHiddenMode
            TemplateShown = False
            For n = 1 To .Sheets.Count
                If .Sheets(n).Visible = xlSheetVisible Then Set RenewSheet = .Sheets(n)
            Next
        End If
        If DeleteAll Then
            For n = 1 To Wb.Worksheets.Count - 1
                Wb.Worksheets(1).Delete
            Next
        End If
        LoadNames Wb
        If Len(AfterStr) Then
            ShN = SheetLocation(AfterStr)
            If ShN <> 0 Then RenewSheet.Move After:=.Sheets(ShN)
        ElseIf Len(BeforeStr) Then
            ShN = SheetLocation(BeforeStr)
            If ShN = 0 Then ShN = 1
            RenewSheet.Move Before:=.Sheets(ShN)
        ElseIf ShNo > 0 And Not DeleteAll Then
            RenewSheet.Move Before:=.Sheets(ShNo)
        End If
        LoadNames Wb
        If RenewSheet.Name <> ShName Then
            If DeleteMode Then
                If SheetLocation(ShName) > 0 Then
                    ' The sheet that has the name may be the template itself
                    TemplateHasName = False
                    If Not UsingTemplate Is Nothing Then
                        If UsingTemplate.Name = ShName Then TemplateHasName = (UsingTemplate.Parent.Name = .Name)
                    End If
                    If TemplateHasName Then
                        LogIt LOG_WARNING, PROC_NAME, "'" & ShName & "' is the template itself: it is kept and the copy is numbered"
                    Else
                        .Sheets(ShName).Delete
                        LoadNames Wb
                    End If
                End If
            End If
            NewName = GetAValidShName(ShName, RenewSheet.Name)
            If RenewSheet.Name <> NewName Then RenewSheet.Name = NewName
        End If
        RenewSheet.Visible = xlSheetVisible
        LoadNames Wb

        ' The sheet is made. What follows only puts the active sheet and
        ' workbook back, so a failure there is a warning and the sheet is kept.
        On Error GoTo ActivateFailed
        If ActivateToo Then
            RenewSheet.Activate
        ElseIf Not DeleteAll Then
            .Sheets(ActSh).Activate
        End If
        If Len(ActSh2) Then
            UsingTemplate.Parent.Activate
            UsingTemplate.Parent.Sheets(ActSh2).Activate
        End If
        ' Adding the sheet (or showing the template) changed the active workbook
        If ActivateToo Then
            If Not App.ActiveWorkbook Is Wb Then .Activate
        ElseIf Not ActWb Is Nothing Then
            If Not App.ActiveWorkbook Is ActWb Then ActWb.Activate
        End If
    End With
    App.DisplayAlerts = OldAlerts
    Exit Function

ActivateFailed:
    LogIt LOG_WARNING, PROC_NAME, "The sheet was added, but the active sheet or workbook could not be set: " & Err.Description
    Resume Next

Failed:
    ErrText = Err.Number & " " & Err.Description
    If TemplateShown Then UndoFailedRenew App, OldAlerts, RenewSheet, ActWb, UsingTemplate, VHiddenMode _
    Else UndoFailedRenew App, OldAlerts, RenewSheet, ActWb, Nothing, 0
    Set RenewSheet = Nothing
    LogIt LOG_ERROR, PROC_NAME, ErrText
End Function
'-------------------------------------------------------
' Sub: UndoFailedRenew
' Purpose: Clean up after RenewSheet failed
'
' Description:
'   Hides the template again, deletes the half-made sheet (alerts off),
'   activates the workbook that was active and restores DisplayAlerts.
'   Each step is tried on its own; a step that fails is skipped.
'
' Parameters:
'   App          - the workbook's Excel, Nothing when the failure came
'                  before it was known (nothing is done then). Required.
'   OldAlerts    - DisplayAlerts as it was on entry. Required.
'   NewSheet     - the sheet RenewSheet had added, or Nothing. Required.
'   ActWb        - the workbook that was active on entry, or Nothing.
'                  Required.
'   Template     - the template to hide again, or Nothing. Required.
'   TemplateMode - the template's Visible value on entry. Required.
'
' Usage:
'   UndoFailedRenew App, OldAlerts, RenewSheet, ActWb, Nothing, 0
'-------------------------------------------------------
Private Sub UndoFailedRenew(ByVal App As Application, ByVal OldAlerts As Boolean, _
    ByVal NewSheet As Worksheet, ByVal ActWb As Workbook, _
    ByVal Template As Worksheet, ByVal TemplateMode As Long)
    If App Is Nothing Then Exit Sub
    On Error Resume Next
    If Not Template Is Nothing Then Template.Visible = TemplateMode
    If Not NewSheet Is Nothing Then
        App.DisplayAlerts = False
        NewSheet.Delete
    End If
    If Not ActWb Is Nothing Then
        If Not App.ActiveWorkbook Is ActWb Then ActWb.Activate
    End If
    App.DisplayAlerts = OldAlerts
End Sub
'-------------------------------------------------------
' Function: CleanSheetName
' Purpose: Remove the characters a sheet name may not hold and cut it to 31
'
' Description:
'   Removes : ? / \ [ ] * and CR / LF - with VBScript.RegExp on
'   Windows, with MACReplace on Mac.
'
' Parameters:
'   ShName - the wanted sheet name. Required.
'
' Returns:
'   String - the name without those characters, at most 31 characters
'
' Usage:
'   CleanSheetName("Q1: Sales/Costs")   ' "Q1 SalesCosts"
'-------------------------------------------------------
Private Function CleanSheetName(ShName As String) As String
    #If Mac Then
    CleanSheetName = MACReplace("[:" & Chr(13) & Chr(10) & "?/\\\[\]*]", ShName, vbNullString)
    #Else
    CleanSheetName = RegExReplace("[:" & Chr$(13) & Chr$(10) & "?/\\\[\]*]", ShName, vbNullString)
    #End If
    If Len(CleanSheetName) > 31 Then CleanSheetName = Left$(CleanSheetName, 31)
End Function
'-------------------------------------------------------
' Function: MACReplace
' Purpose: Mac stand-in for RegExReplace: remove every character of a pattern string
'
' Description:
'   Treats SearchPattern as a plain list of characters (the regex
'   brackets and backslashes in it are removed too) and replaces each
'   one in TextToSearch with ReplacePattern.
'
' Parameters:
'   SearchPattern  - the characters to replace. Required.
'   TextToSearch   - the text. Required.
'   ReplacePattern - what each character becomes. Required.
'
' Returns:
'   String - the text with those characters replaced
'
' Usage:
'   MACReplace(":?", "a:b?c", "")   ' "abc"
'-------------------------------------------------------
'@EntryPoint
Private Function MACReplace( _
    SearchPattern As String, _
    TextToSearch As String, _
    ReplacePattern As String) As String
    MACReplace = TextToSearch
    Dim i As Long
    For i = 1 To Len(SearchPattern)
        MACReplace = Replace(MACReplace, Mid$(SearchPattern, i, 1), ReplacePattern)
    Next
End Function
'-------------------------------------------------------
' Function: RegExReplace
' Purpose: Regular-expression replace through VBScript.RegExp (Windows)
'
' Parameters:
'   SearchPattern  - the regular expression. Required.
'   TextToSearch   - the text. Required.
'   ReplacePattern - the replacement ($1 etc. allowed). Required.
'   GlobalReplace  - replace every match. Default True.
'   IgnoreCase     - case-insensitive match. Default False.
'   MultiLine      - ^ and $ match at line breaks. Default False.
'
' Returns:
'   String - the text after replacement
'
' Usage:
'   RegExReplace("[0-9]", "a1b2", "")   ' "ab"
'-------------------------------------------------------
Private Function RegExReplace( _
    SearchPattern As String, _
    TextToSearch As String, _
    ReplacePattern As String, _
    Optional GlobalReplace As Boolean = True, _
    Optional IgnoreCase As Boolean = False, _
    Optional MultiLine As Boolean = False) As String
    With CreateObject("VBScript.regexp")
        .MultiLine = MultiLine
        .Global = GlobalReplace
        .IgnoreCase = IgnoreCase
        .Pattern = SearchPattern
        RegExReplace = .Replace(TextToSearch, ReplacePattern)
    End With
End Function
'-------------------------------------------------------
' Function: GetSheetNumber
' Purpose: Position of a sheet in a workbook's Sheets collection
'
' Description:
'   Compares by name only (case-insensitive), so a sheet of another
'   workbook with the same name is found too.
'
' Parameters:
'   Sh - the sheet. Required.
'   Wb - the workbook searched. Default ActiveWorkbook.
'
' Returns:
'   Long - the 1-based position, 0 when no sheet has that name
'
' Usage:
'   n = GetSheetNumber(ws, ThisWorkbook)
'-------------------------------------------------------
'@EntryPoint
Function GetSheetNumber(Sh As Worksheet, Optional Wb As Workbook) As Long
    If Wb Is Nothing Then Set Wb = ActiveWorkbook
    Dim i As Long
    For i = 1 To Wb.Sheets.Count
        If Wb.Sheets(i).Name = Sh.Name Then GetSheetNumber = i: Exit Function
    Next
End Function
'-------------------------------------------------------
' Function: GetSheetNamedLike
' Purpose: First worksheet whose name matches a Like pattern
'
' Description:
'   Loops through Wb.Worksheets in sheet order, so chart sheets are
'   skipped; matching ignores case (Option Compare Text).
'
' Parameters:
'   s  - the Like pattern, e.g. "Report*". Required.
'   Wb - the workbook searched. Default ActiveWorkbook.
'
' Returns:
'   Worksheet - the first match, or Nothing
'
' Usage:
'   Set ws = GetSheetNamedLike("Report*", ThisWorkbook)
'-------------------------------------------------------
'@EntryPoint
Function GetSheetNamedLike(s As String, Optional Wb As Workbook) As Worksheet
    If Wb Is Nothing Then Set Wb = ActiveWorkbook
    For Each GetSheetNamedLike In Wb.Worksheets
        If GetSheetNamedLike.Name Like s Then Exit Function
    Next
    Set GetSheetNamedLike = Nothing
End Function
'-------------------------------------------------------
' Sub: LogIt
' Purpose:  Routes this module's log lines to Tools_Log
'
' Parameters:
'   Level    - LOG_WARNING or LOG_ERROR
'   ProcName - Procedure the line is about
'   Text     - Message
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, Err.Description
'-------------------------------------------------------
Private Sub LogIt(ByVal Level As Long, ByVal ProcName As String, ByVal Text As String)
#If NO_TOOLS_LOG Then
    ' The project has no Tools_Log: it defines NO_TOOLS_LOG = 1 (Tools >
    ' <project> Properties > Conditional Compilation Arguments) - see
    ' "Conditional compilation" in the banner.
    Dim LevelName As String

    If Level = LOG_WARNING Then LevelName = "WARNING" Else LevelName = "ERROR"
    Debug.Print Format$(Now, "dd-mm-yyyy hh:nn:ss") & " " & LevelName & " " & _
        MODULE_NAME & "." & ProcName & ": " & Text
#Else
    WriteLog Level, MODULE_NAME, ProcName, Text, SourceIsLibrary:=True
#End If
End Sub
