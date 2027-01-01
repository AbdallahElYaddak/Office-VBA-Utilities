Attribute VB_Name = "Tools_FileOpen"
Option Explicit

'=======================================================
' Module: Tools_FileOpen
' Library: VBA-Utilities
' Purpose: Open workbooks, CSV files and documents, asking for the file when it is missing
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.0
' Platforms: Windows; Mac (untested; Opener hands files that are not
'             workbooks to their default program on Windows only)
'
' Description:
'   Opener opens a file by its extension: .csv through CSVOpener,
'   .xls / .xls? with Workbooks.Open, anything else in its default
'   program (Tools_GoToLink's GoToLocation). CSVOpener imports a CSV
'   into a new workbook through a QueryTable, detecting a comma or
'   semicolon separator from the first line and reading every column
'   as text unless Formats says otherwise - so leading zeros and codes
'   survive. OpenAndAsk and WdOpenAndAsk open a workbook or a Word
'   document and, when the path fails, show a file picker titled
'   "Browse to this file: <name>". AskForAFile lets the user pick a
'   file and opens it with Opener.
'
'   Any host: the workbook procedures take an Excel Application (App).
'   Left out, they use the host when it is Excel; from any other host
'   they start a hidden Excel, which the caller closes when done
'   (Wb.Application.Quit after closing the workbook). When a procedure
'   started Excel and opened nothing, it quits that Excel itself.
'
' Usage:
'   Set Wb = Opener("D:\Data\export.csv")            ' CSV -> new workbook
'   Set Wb = CSVOpener(sPath, ";")                   ' fixed separator
'   Set Wb = CSVOpener(sPath, CodePage:=1252)        ' an ANSI file
'   Set Wb = OpenAndAsk("D:\Data\Budget.xlsx")       ' picker if missing
'   Set Wb = AskForAFile("Pick the export", , ExcelAndCSVFiles)
'   Set Doc = WdOpenAndAsk("D:\Docs\Letter.docx", ViewMode:=True)
'
' Dependencies:
'   - Tools_FileFolder: FileType (enum), GetFile, GetFileName, CloseIfOpen
'   - Tools_FileSystem: FileExists
'   - Tools_GoToLink: GoToLocation (Opener, Windows only)
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Indirectly: Tools_Arrays (through Tools_FileFolder)
'   - Indirectly: Dictionary (through Tools_Arrays)
'   - Host: Any (Excel is started when the host is not Excel)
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
'   v2.0 - 26-11-13
'       * Host: Any. The workbook procedures return Object and take App As
'         Object; without App they use the host's Excel or start one.
'       * Opener: a .csv opened with error 13 every time (App reached
'         CSVOpener's Formats); fixed. Extensions match in any case;
'         other files open through Tools_GoToLink's GoToLocation.
'       * CSVOpener reads UTF-8 by default (was code page 1252); new
'         Optional CodePage. Same separator detection on Mac; Formats may
'         name a column past the first line's; errors are logged and
'         return Nothing.
'       * The "Browse to this file" picker uses Tools_FileFolder's GetFile,
'         starts in the file's folder and accepts the same name with any
'         extension, so WdOpenAndAsk can re-pick a Word document.
'       * WdOpenAndAsk uses the host's Word when WD is left out.
'       * Removed: GetFolder (use Tools_FileFolder.SelectFolder), OpenFile
'         (use Tools_GoToLink.GoToLocation), MACAliasToPath and
'         MACPathToAlias (Private in Tools_FileFolder 4.0), the unused
'         module variables and the commented-out code.
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was OpenerModule); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_FileOpen.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_FileOpen"

' Log levels, numbered as Tools_Log's LogLevel enum
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Excel constants by value - the host may not be Excel
Private Const XL_INSERT_DELETE_CELLS As Long = 1     'xlInsertDeleteCells
Private Const XL_DELIMITED As Long = 1               'xlDelimited
Private Const XL_TEXT_QUALIFIER_DQUOTE As Long = 1   'xlTextQualifierDoubleQuote
Private Const XL_TEXT_FORMAT As Long = 2             'xlTextFormat

' Word error: the file could not be found
Private Const WD_ERR_FILE_NOT_FOUND As Long = 5174

' CSVOpener reads at most this many bytes to find the first line
Private Const FIRST_LINE_MAX As Long = 65536

' Path separator - Application.PathSeparator is not in every host
#If Mac Then
Private Const PTH_SEP As String = "/"
#Else
Private Const PTH_SEP As String = "\"
#End If

'-------------------------------------------------------
' Function: Opener
' Purpose: Open a file by its extension
'
' Description:
'   *.csv goes to CSVOpener (new workbook, every column as text);
'   *.xls and *.xls? open with Workbooks.Open; anything else opens in
'   its default program through Tools_GoToLink's GoToLocation (Windows;
'   on Mac it is logged and not opened) and returns Nothing. Extensions
'   match in any case.
'
' Parameters:
'   FName - Full path of the file; required
'   App   - Excel Application to open it in; default the host's Excel,
'           or a new hidden one (see the banner)
'
' Returns:
'   Object (Workbook) - The opened workbook; Nothing for other file
'                       types or on failure (logged)
'
' Usage:
'   Set Wb = Opener("D:\Data\export.csv")
'-------------------------------------------------------
Function Opener(ByVal FName As String, Optional ByVal App As Object) As Object
    Const PROC_NAME As String = "Opener"
    Dim Ext As String
    Dim Xl As Object
    Dim Started As Boolean

    On Error GoTo ErrorHandler

    Ext = LCase$(Mid$(FName, InStrRev(FName, ".") + 1))
    If InStrRev(FName, ".") = 0 Then Ext = vbNullString
    If Ext = "csv" Then
        Set Opener = CSVOpener(FName, App:=App)
    ElseIf Ext = "xls" Or Ext Like "xls?" Then
        Set Xl = ExcelApp(App, Started)
        Set Opener = Xl.Workbooks.Open(FName)
    Else
        #If Mac Then
        LogIt LOG_WARNING, PROC_NAME, "Not a workbook; not opened on Mac: " & FName
        #Else
        GoToLocation FName
        #End If
    End If
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & " (" & FName & ")"
    Set Opener = Nothing
    If Started Then QuitQuietly Xl
End Function

'-------------------------------------------------------
' Function: CSVOpener
' Purpose: Import a CSV file into a new workbook through a QueryTable
'
' Description:
'   Reads the first line: with Separator "AUTO" it picks "," or ";" -
'   whichever splits the line into more fields - and counts the
'   columns. Every column is imported as text (xlTextFormat) unless
'   Formats sets another xlColumnDataType for it. The QueryTable is
'   deleted after the refresh, leaving plain values.
'
' Parameters:
'   FName     - Full path of the CSV file; required
'   Separator - "AUTO" (default) detects "," or ";"; or the delimiter
'               itself: any of "," ";" " " and Tab (Chr(9)), several
'               allowed in one string
'   Formats   - Optional 2-D array, one row per column to override:
'               first column = 1-based column number, second =
'               xlColumnDataType (1 general, 2 text, 9 skip, ...);
'               default every column text
'   App       - Excel Application to create the workbook in; default
'               the host's Excel, or a new hidden one (see the banner)
'   CodePage  - Code page of the file; default 65001 (UTF-8). 1252
'               reads an ANSI (Western) file
'
' Returns:
'   Object (Workbook) - The new workbook holding the data; Nothing when
'                       the file cannot be read or imported (logged)
'
' Usage:
'   Set Wb = CSVOpener("D:\Data\export.csv")
'   Dim f(1 To 1, 1 To 2): f(1, 1) = 3: f(1, 2) = 1   ' column 3 general
'   Set Wb = CSVOpener(sPath, ",", f)
'-------------------------------------------------------
Function CSVOpener(ByVal FName As String, _
        Optional ByVal Separator As String = "AUTO", _
        Optional ByVal Formats As Variant, _
        Optional ByVal App As Object, _
        Optional ByVal CodePage As Long = 65001) As Object
    Const PROC_NAME As String = "CSVOpener"
    Dim FirstLine As String
    Dim ColCount As Long
    Dim ColFormats() As Long
    Dim c As Long
    Dim Col As Long
    Dim Base2 As Long
    Dim Xl As Object
    Dim Started As Boolean
    Dim Wb As Object

    On Error GoTo ErrorHandler

    If Not ReadFirstLine(FName, FirstLine) Then
        LogIt LOG_WARNING, PROC_NAME, "Cannot read " & FName
        Exit Function
    End If

    If UCase$(Separator) = "AUTO" Then
        Separator = ","
        If UBound(Split(FirstLine, ";")) > UBound(Split(FirstLine, ",")) Then Separator = ";"
    End If
    ColCount = FieldCount(FirstLine, Separator)
    ReDim ColFormats(0 To ColCount - 1)
    For c = 0 To ColCount - 1
        ColFormats(c) = XL_TEXT_FORMAT
    Next c

    If Not IsMissing(Formats) Then
        If Not IsArray(Formats) Then
            LogIt LOG_ERROR, PROC_NAME, "Formats is not an array"
            Exit Function
        End If
        Base2 = LBound(Formats, 2)
        For c = LBound(Formats, 1) To UBound(Formats, 1)
            Col = CLng(Formats(c, Base2))
            If Col < 1 Then
                LogIt LOG_ERROR, PROC_NAME, "Formats names column " & Col
                Exit Function
            End If
            If Col > ColCount Then
                ReDim Preserve ColFormats(0 To Col - 1)
                Do While ColCount < Col - 1
                    ColFormats(ColCount) = XL_TEXT_FORMAT
                    ColCount = ColCount + 1
                Loop
                ColCount = Col
            End If
            ColFormats(Col - 1) = CLng(Formats(c, Base2 + 1))
        Next c
    End If

    Set Xl = ExcelApp(App, Started)
    Set Wb = Xl.Workbooks.Add
    With Wb.Worksheets(1).QueryTables.Add(Connection:="TEXT;" & FName, _
            Destination:=Wb.Worksheets(1).Cells(1, 1))
        .Name = "Temp"
        .FieldNames = True
        .RowNumbers = False
        .RefreshOnFileOpen = False
        .RefreshStyle = XL_INSERT_DELETE_CELLS
        .SavePassword = False
        .SaveData = True
        .AdjustColumnWidth = True
        .TextFilePromptOnRefresh = False
        .TextFilePlatform = CodePage
        .FillAdjacentFormulas = False
        .TextFileStartRow = 1
        .TextFileParseType = XL_DELIMITED
        .TextFileTextQualifier = XL_TEXT_QUALIFIER_DQUOTE
        .TextFileConsecutiveDelimiter = False
        .TextFileTabDelimiter = InStr(Separator, vbTab) > 0
        .TextFileSemicolonDelimiter = InStr(Separator, ";") > 0
        .TextFileCommaDelimiter = InStr(Separator, ",") > 0
        .TextFileSpaceDelimiter = InStr(Separator, " ") > 0
        .PreserveFormatting = True
        .RefreshPeriod = 0
        .TextFileColumnDataTypes = ColFormats
        .TextFileTrailingMinusNumbers = True
        .Refresh BackgroundQuery:=False
        .Delete
    End With
    Set CSVOpener = Wb
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & " (" & FName & ")"
    Set CSVOpener = Nothing
    CloseQuietly Wb
    If Started Then QuitQuietly Xl
End Function

'-------------------------------------------------------
' Function: AskForAFile
' Purpose: Let the user pick a file and open it with Opener
'
' Parameters:
'   FTitle - Title of the file picker; required
'   App    - Excel Application to open it in; default the host's Excel,
'            or a new hidden one (see the banner)
'   FType  - FileType flags for the picker filters; default ExcelFiles
'
' Returns:
'   Object (Workbook) - The opened workbook; Nothing when cancelled or
'                       not a workbook / CSV
'
' Usage:
'   Set Wb = AskForAFile("Pick last month's export", , ExcelAndCSVFiles)
'-------------------------------------------------------
Function AskForAFile(ByVal FTitle As String, _
        Optional ByVal App As Object, _
        Optional ByVal FType As FileType = ExcelFiles) As Object
    Dim Picked As Object

    Set Picked = GetFile(Title:=FTitle, FileType:=FType)
    If Picked Is Nothing Then Exit Function
    If Picked.Count = 0 Then Exit Function
    Set AskForAFile = Opener(CStr(Picked(1)), App)
End Function

'-------------------------------------------------------
' Function: OpenAndAsk
' Purpose: Open a workbook; when the path fails, ask the user to find it
'
' Description:
'   Calls Tools_FileFolder's CloseIfOpen first (it logs when the file is
'   in use), then Workbooks.Open. On error 1004 it shows the "Browse to
'   this file: <name>" picker and opens the file picked there. With
'   ForceBrowser it goes straight to the picker. Other errors are
'   logged and return Nothing.
'
' Parameters:
'   FName        - Full path of the workbook; required
'   ForceBrowser - True always asks; default False
'   App          - Excel Application to open it in; default the host's
'                  Excel, or a new hidden one (see the banner)
'
' Returns:
'   Object (Workbook) - The opened workbook; Nothing when the user
'                       cancels or the open fails
'
' Usage:
'   Set Wb = OpenAndAsk(ThisWorkbook.Path & "\Rates.xlsx")
'-------------------------------------------------------
Function OpenAndAsk(ByVal FName As String, _
        Optional ByVal ForceBrowser As Boolean = False, _
        Optional ByVal App As Object) As Object
    Const PROC_NAME As String = "OpenAndAsk"
    Dim Xl As Object
    Dim Started As Boolean
    Dim Picked As String
    Dim ErrNo As Long
    Dim ErrText As String

    On Error GoTo ErrorHandler

    Set Xl = ExcelApp(App, Started)
    If Not ForceBrowser Then
        CloseIfOpen FName
        On Error Resume Next
        Set OpenAndAsk = Xl.Workbooks.Open(FName)
        ErrNo = Err.Number
        ErrText = Err.Description
        On Error GoTo ErrorHandler
        If ErrNo = 0 Then Exit Function
        If ErrNo <> 1004 Then
            LogIt LOG_ERROR, PROC_NAME, "Error " & ErrNo & ": " & ErrText & " (" & FName & ")"
            If Started Then QuitQuietly Xl
            Exit Function
        End If
    End If

    Picked = Browser(FName, ExcelAndCSVFiles)
    If Len(Picked) > 0 Then Set OpenAndAsk = Xl.Workbooks.Open(Picked)
    If OpenAndAsk Is Nothing And Started Then QuitQuietly Xl
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & " (" & FName & ")"
    Set OpenAndAsk = Nothing
    If Started Then QuitQuietly Xl
End Function

'-------------------------------------------------------
' Function: WdOpenAndAsk
' Purpose: Open a Word document; when the path fails, ask the user to find it
'
' Description:
'   With ViewMode it starts a new visible Word (handed back in WD) and
'   quits it again if nothing opened. Otherwise it opens the document
'   in WD, or in the host when WD is left out and the host is Word. On
'   error 5174 (file not found) it shows the "Browse to this file:
'   <name>" picker and opens the document picked there. Other errors
'   are logged and return Nothing.
'
' Parameters:
'   FName    - Full path of the document; required
'   WD       - Word.Application to open it in; default the host when it
'              is Word. With ViewMode, set to the new Word
'   PthUpd   - Not used; kept so positional calls keep working
'   ViewMode - True opens it in a new visible Word; default False
'
' Returns:
'   Object (Document) - The opened document; Nothing on failure
'
' Usage:
'   Set Doc = WdOpenAndAsk("D:\Docs\Letter.docx", ViewMode:=True)
'   Set Doc = WdOpenAndAsk(sPath, WordApp)
'-------------------------------------------------------
Function WdOpenAndAsk(ByVal FName As String, _
        Optional WD As Object, _
        Optional ByVal PthUpd As Integer, _
        Optional ByVal ViewMode As Boolean) As Object
    Const PROC_NAME As String = "WdOpenAndAsk"
    Dim Started As Boolean
    Dim Picked As String
    Dim ErrNo As Long
    Dim ErrText As String

    On Error GoTo ErrorHandler

    If ViewMode Then
        Set WD = CreateObject("Word.Application")
        WD.Visible = True
        Started = True
    ElseIf WD Is Nothing Then
        If Application.Name = "Microsoft Word" Then Set WD = Application
    End If
    If WD Is Nothing Then
        LogIt LOG_ERROR, PROC_NAME, "No Word to open " & FName & " in: pass WD or ViewMode:=True"
        Exit Function
    End If

    CloseIfOpen FName
    On Error Resume Next
    Set WdOpenAndAsk = WD.Documents.Open(FileName:=FName, AddToRecentFiles:=False)
    ErrNo = Err.Number
    ErrText = Err.Description
    On Error GoTo ErrorHandler
    If ErrNo = WD_ERR_FILE_NOT_FOUND Then
        Picked = Browser(FName, WordFiles)
        If Len(Picked) > 0 Then Set WdOpenAndAsk = WD.Documents.Open(FileName:=Picked)
    ElseIf ErrNo <> 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Error " & ErrNo & ": " & ErrText & " (" & FName & ")"
    End If
    If WdOpenAndAsk Is Nothing And Started Then QuitQuietly WD
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & " (" & FName & ")"
    Set WdOpenAndAsk = Nothing
    If Started Then QuitQuietly WD
End Function

'-------------------------------------------------------
' Function: Browser
' Purpose: File picker asking for a named file
'
' Description:
'   Title "Browse to this file: <name without extension>", starting in
'   the file's own folder. Accepts the pick when its name without
'   extension is the same (any case, any extension: Budget.xls for
'   Budget.xlsx); anything else is logged and returns "".
'
' Parameters:
'   FName - The path or name that failed; required
'   FType - FileType flags for the picker filters; required
'
' Returns:
'   String - Full path picked; "" when cancelled or another name
'
' Usage:
'   s = Browser(FName, ExcelAndCSVFiles): If Len(s) = 0 Then Exit Function
'-------------------------------------------------------
Private Function Browser(ByVal FName As String, ByVal FType As FileType) As String
    Const PROC_NAME As String = "Browser"
    Dim BaseName As String
    Dim Folder As String
    Dim Ext As String
    Dim Picked As Object
    Dim PickedPath As String

    BaseName = GetFileName(FName, False, , Ext, Folder)
    If Len(Folder) > 0 Then Folder = Folder & PTH_SEP
    Set Picked = GetFile(Title:="Browse to this file: " & BaseName, _
        InitialFileName:=Folder, FileType:=FType)
    If Picked Is Nothing Then Exit Function
    If Picked.Count = 0 Then Exit Function
    PickedPath = CStr(Picked(1))
    If StrComp(GetFileName(PickedPath, False), BaseName, vbTextCompare) = 0 Then
        Browser = PickedPath
    Else
        LogIt LOG_WARNING, PROC_NAME, "Picked " & PickedPath & ", not " & BaseName & ".*"
    End If
End Function

'-------------------------------------------------------
' Function: ExcelApp
' Purpose: The Excel Application to work in
'
' Parameters:
'   App     - Excel Application given by the caller, or Nothing; required
'   Started - Out: True when this call started a new Excel
'
' Returns:
'   Object - App; else the host when it is Excel; else a new hidden Excel
'
' Usage:
'   Set Xl = ExcelApp(App, Started)
'-------------------------------------------------------
Private Function ExcelApp(ByVal App As Object, ByRef Started As Boolean) As Object
    Started = False
    If Not App Is Nothing Then
        Set ExcelApp = App
    ElseIf Application.Name = "Microsoft Excel" Then
        Set ExcelApp = Application
    Else
        Set ExcelApp = CreateObject("Excel.Application")
        Started = True
        LogIt LOG_INFO, "ExcelApp", "Started a hidden Excel; the caller closes it"
    End If
End Function

'-------------------------------------------------------
' Function: ReadFirstLine
' Purpose: The first line of a text file (up to FIRST_LINE_MAX bytes)
'
' Description:
'   Ends at the first CR or LF, so CRLF, LF and CR files all work.
'
' Parameters:
'   FName     - Full path of the file; required
'   FirstLine - Out: the first line, without its line break
'
' Returns:
'   Boolean - True when the file exists and was read
'
' Usage:
'   If Not ReadFirstLine(FName, s) Then Exit Function
'-------------------------------------------------------
Private Function ReadFirstLine(ByVal FName As String, ByRef FirstLine As String) As Boolean
    Dim FNo As Integer
    Dim Size As Long
    Dim Cut As Long
    Dim CutCr As Long

    FirstLine = vbNullString
    If Not FileExists(FName) Then Exit Function
    On Error GoTo Failed
    FNo = FreeFile
    Open FName For Binary Access Read As #FNo
    Size = LOF(FNo)
    If Size > FIRST_LINE_MAX Then Size = FIRST_LINE_MAX
    FirstLine = Space$(Size)
    If Size > 0 Then Get #FNo, , FirstLine
    Close #FNo
    FNo = 0
    Cut = InStr(FirstLine, vbLf)
    CutCr = InStr(FirstLine, vbCr)
    If CutCr > 0 And (Cut = 0 Or CutCr < Cut) Then Cut = CutCr
    If Cut > 0 Then FirstLine = Left$(FirstLine, Cut - 1)
    ReadFirstLine = True
    Exit Function

Failed:
    If FNo <> 0 Then Close #FNo
    FirstLine = vbNullString
End Function

'-------------------------------------------------------
' Function: FieldCount
' Purpose: The number of fields in a line split on any separator character
'
' Parameters:
'   Line       - The line; required
'   Separators - One or more separator characters; required
'
' Returns:
'   Long - At least 1
'
' Usage:
'   n = FieldCount("a;b;c", ";")    ' 3
'-------------------------------------------------------
Private Function FieldCount(ByVal Line As String, ByVal Separators As String) As Long
    Dim i As Long

    For i = 1 To Len(Separators)
        Line = Replace(Line, Mid$(Separators, i, 1), Chr$(1))
    Next i
    FieldCount = UBound(Split(Line, Chr$(1))) + 1
    If FieldCount < 1 Then FieldCount = 1
End Function

'-------------------------------------------------------
' Sub: CloseQuietly
' Purpose: Close a workbook without saving, ignoring errors
'
' Parameters:
'   Wb - The workbook, or Nothing; required
'
' Usage:
'   CloseQuietly Wb
'-------------------------------------------------------
Private Sub CloseQuietly(ByVal Wb As Object)
    If Wb Is Nothing Then Exit Sub
    On Error Resume Next
    Wb.Close False
    On Error GoTo 0
End Sub

'-------------------------------------------------------
' Sub: QuitQuietly
' Purpose: Quit an Office application this module started, ignoring errors
'
' Parameters:
'   App - The Excel or Word Application, or Nothing; required
'
' Usage:
'   If Started Then QuitQuietly Xl
'-------------------------------------------------------
Private Sub QuitQuietly(ByVal App As Object)
    If App Is Nothing Then Exit Sub
    On Error Resume Next
    App.DisplayAlerts = False
    App.Quit
    On Error GoTo 0
End Sub

'-------------------------------------------------------
' Sub: LogIt
' Purpose: Log one entry through Tools_Log, or the Immediate window
'
' Description:
'   Calls Tools_Log's WriteLog directly; a project without Tools_Log
'   defines NO_TOOLS_LOG = 1 (see Conditional compilation in the
'   banner) and the entries go to the Immediate window. Entries are
'   marked as a library's (SourceIsLibrary:=True).
'
' Parameters:
'   Level    - LOG_INFO, LOG_WARNING or LOG_ERROR; required
'   ProcName - Name of the calling procedure; required
'   Text     - The message; required
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
'-------------------------------------------------------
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
