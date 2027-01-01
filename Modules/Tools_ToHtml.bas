Attribute VB_Name = "Tools_ToHtml"
Option Explicit

'=======================================================
' Module: Tools_ToHtml
' Library: VBA-Utilities
' Purpose: An Excel range, a Word range or a Word document as an HTML string
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.2
' Platforms: Windows (Scripting.FileSystemObject, ADODB.Stream; paths
'             built with "\")
'
' Description:
'   RangetoHTML turns what it is given into HTML, for a mail body
'   (Tools_OutlookMail) or anything else that takes HTML:
'     - an Excel Range: copied into a new workbook and published with
'       PublishObjects;
'     - a Word Range or Document: its styles and formatted text copied
'       into a new, hidden document saved as filtered HTML, or as a full
'       Web Page with FullHtml (no clipboard).
'   Everything is late-bound, so the module compiles in any host, and an
'   Access or PowerPoint project can convert an Excel range or a Word
'   document it holds over COM. The caller's workbook or document is
'   never changed or closed. The file is written in the module's temp
'   folder (%TEMP%\Tools_ToHtml, or SetTempFolder), as UTF-8, and read
'   back. With ImagesToo, pictures and charts come along: the file and
'   its image folder stay until KillTemps, and the HTML links to them by
'   full path, so Tools_OutlookMail's EmbedImages can carry them in a
'   mail. Without it, pictures are dropped and the files deleted at once.
'
' Usage:
'   sHtml = RangetoHTML(Sheet1.Range("A1:D20"))              ' Excel
'   sHtml = RangetoHTML(ActiveDocument)                      ' Word, whole
'   sHtml = RangetoHTML(ActiveDocument.Sections(2).Range, True)
'   sHtml = RangetoHTML(Doc, ImagesToo:=True, FullHtml:=True)
'   ok = SendEmailOutlook("a@x.com", eBody:=sHtml, HTMLmode:=True, EmbedImages:=True)
'   KillTemps                                  ' after the mails are sent
'   SetTempFolder "D:\Work\HtmlTemp"           ' optional, before RangetoHTML
'
' Module Variables:
'   Temps       - Private Collection of the .htm files kept (ImagesToo);
'                 read and emptied by KillTemps
'   mTempFolder - Private; the folder set by SetTempFolder, "" for the
'                 default
'   mFileCount  - Private; counter that makes file names unique within a
'                 second
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Host: Any (Excel, Word, Access, PowerPoint; converts Excel and Word
'     objects)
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
'   v1.2 - 27-01-01
'       * Excel: the copy is made by new code, written from Microsoft's
'         documentation; the HTML is the same. With ImagesToo, pictures
'         come along also when Excel's "Cut, copy, and sort inserted
'         objects with their parent cells" is off.
'   v1.1 - 26-11-22
'       * Word: no extra empty paragraph at the end of the HTML (the copy
'         brought the source's last paragraph mark beside its own).
'   v1.0 - 26-11-22
'       * New module: RangetoHTML, KillTemps and SetTempFolder from
'         Tools_Xl_OutlookMail 2.0, late-bound; RangetoHTML also takes a
'         Word Range or Document (new FullHtml option), replacing
'         Tools_Wd_Utilities' GetAsHTML and Pending's Tools_Wd_DocToHtml.
'       * Word: the copy takes the source's style definitions, so a changed
'         built-in style (Normal, headings) looks as in the source.
'       * Files written as UTF-8; the image folder found under any name
'         (Office names it in its own language).
'   Full wording and older entries: ChangeLogs/Tools_ToHtml.txt (VBA-Utilities repo)
'=======================================================

Private Const MODULE_NAME As String = "Tools_ToHtml"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log can be
' left out (NO_TOOLS_LOG), so its enum names cannot be used here
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' Office constants, as numbers: the module is late-bound in every host
Private Const ENCODING_UTF8 As Long = 65001          'msoEncodingUTF8
Private Const XL_ONE_SHEET_BOOK As Long = -4167      'xlWBATWorksheet
Private Const XL_PASTE_VALUES As Long = -4163        'xlPasteValues
Private Const XL_PASTE_FORMATS As Long = -4122       'xlPasteFormats
Private Const XL_SOURCE_RANGE As Long = 4            'xlSourceRange
Private Const XL_HTML_STATIC As Long = 0             'xlHtmlStatic
Private Const WD_FORMAT_HTML As Long = 8             'wdFormatHTML
Private Const WD_FORMAT_FILTERED_HTML As Long = 10   'wdFormatFilteredHTML
Private Const WD_PRINT_VIEW As Long = 3              'wdPrintView
Private Const WD_DO_NOT_SAVE As Long = 0             'wdDoNotSaveChanges
Private Const WD_STYLE_TYPE_PARAGRAPH As Long = 1    'wdStyleTypeParagraph
Private Const WD_STYLE_TYPE_CHARACTER As Long = 2    'wdStyleTypeCharacter

Private Temps As Collection
Private mTempFolder As String
Private mFileCount As Long
'-------------------------------------------------------
' Function: RangetoHTML
' Purpose: Return an Excel range, a Word range or a Word document as HTML
'
' Description:
'   Excel Range: copies it into a new workbook (column widths, values
'   and formats - or everything, pictures and charts included, with
'   ImagesToo), publishes the copy with PublishObjects and closes the
'   workbook. Uses the clipboard.
'   Word Range or Document (a Document means its main text, without
'   headers and footers): copies the source's style definitions and its
'   formatted text into a new hidden document (no clipboard), drops its
'   pictures unless ImagesToo, saves it as filtered
'   HTML (or a full Web Page with FullHtml) and closes it.
'   Then reads the file back. With ImagesToo the file and its image
'   folder stay for KillTemps and the image links are rewritten to full
'   paths; without it both are deleted.
'
' Parameters:
'   Rng       - The Excel Range, Word Range or Word Document; required
'   ImagesToo - True keeps pictures and charts (the files stay in the
'               temp folder until KillTemps); default False
'   FullHtml  - Word only: True saves a full Web Page (wdFormatHTML, with
'               Word's own markup and styles), False filtered HTML;
'               default False. Ignored for an Excel range.
'
' Returns:
'   String - The HTML; "" on failure (logged)
'
' Usage:
'   .HTMLBody = RangetoHTML(Sheet1.Range("A1:F30"))
'   sHtml = RangetoHTML(ActiveDocument, ImagesToo:=True)
'-------------------------------------------------------
'@EntryPoint
Function RangetoHTML(ByVal Rng As Object, Optional ByVal ImagesToo As Boolean = False, _
    Optional ByVal FullHtml As Boolean = False) As String
    Const PROC_NAME As String = "RangetoHTML"
    Dim Kind As String
    Dim Folder As String
    Dim BaseName As String
    Dim TempFile As String
    Dim ImgFolder As String
    Dim Html As String

    On Error GoTo Fail
    Kind = KindOf(Rng)
    If Len(Kind) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "Not an Excel range, a Word range or a Word document"
        Exit Function
    End If

    Folder = TempFolder()
    mFileCount = mFileCount + 1
    BaseName = "R2H_" & Format$(Now, "yymmdd_hhnnss") & "_" & mFileCount
    TempFile = Folder & "\" & BaseName & ".htm"

    If Kind = "Excel" Then
        ExcelToFile Rng, ImagesToo, TempFile
    Else
        WordToFile Rng, ImagesToo, FullHtml, TempFile
    End If

    Html = ReadUtf8(TempFile)
    ImgFolder = ImageFolderOf(TempFile)
    If ImagesToo Then
        If Len(ImgFolder) Then
            Html = Replace(Html, Mid$(ImgFolder, Len(Folder) + 2) & "/", ImgFolder & "\", , , vbTextCompare)
        End If
        If Temps Is Nothing Then Set Temps = New Collection
        Temps.Add TempFile
    Else
        DeleteTemp TempFile
    End If
    RangetoHTML = LeftAligned(Html)
    Exit Function
Fail:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Len(TempFile) Then DeleteTemp TempFile
    RangetoHTML = ""
End Function
'-------------------------------------------------------
' Sub: KillTemps
' Purpose: Delete the files RangetoHTML kept (ImagesToo) and their image folders
'
' Description:
'   Deletes each kept .htm file and its image folder, skips any already
'   gone, and empties the list. Call it once the mails that use them
'   have been sent (a displayed mail still needs them until sent, unless
'   they were embedded).
'
' Usage:
'   KillTemps   ' after the mails using ImagesToo have been sent
'-------------------------------------------------------
'@EntryPoint
Sub KillTemps()
    Dim Item As Variant

    If Temps Is Nothing Then Exit Sub
    For Each Item In Temps
        DeleteTemp CStr(Item)
    Next
    Set Temps = Nothing
End Sub
'-------------------------------------------------------
' Sub: SetTempFolder
' Purpose: Choose the folder RangetoHTML writes its files to
'
' Parameters:
'   Folder - Full path of the folder (created when missing); "" goes
'            back to the default, %TEMP%\Tools_ToHtml
'
' Usage:
'   SetTempFolder ThisWorkbook.Path & "\HtmlTemp"
'-------------------------------------------------------
'@EntryPoint
Sub SetTempFolder(ByVal Folder As String)
    Do While Right$(Folder, 1) = "\"
        Folder = Left$(Folder, Len(Folder) - 1)
    Loop
    mTempFolder = Folder
End Sub
'-------------------------------------------------------
' Function: KindOf
' Purpose: What RangetoHTML was given
'
' Parameters:
'   Rng - The object to look at
'
' Returns:
'   String - "Excel" for an Excel Range, "Word" for a Word Range or
'            Document, "" for anything else (Nothing included)
'
' Usage:
'   If KindOf(Rng) = "Word" Then
'-------------------------------------------------------
Private Function KindOf(ByVal Rng As Object) As String
    Dim AppName As String

    If Rng Is Nothing Then Exit Function
    On Error Resume Next
    AppName = Rng.Application.Name
    On Error GoTo 0
    Select Case TypeName(Rng)
        Case "Range"
            If InStr(1, AppName, "Excel", vbTextCompare) Then
                KindOf = "Excel"
            ElseIf InStr(1, AppName, "Word", vbTextCompare) Then
                KindOf = "Word"
            End If
        Case "Document"
            If InStr(1, AppName, "Word", vbTextCompare) Then KindOf = "Word"
    End Select
End Function
'-------------------------------------------------------
' Sub: ExcelToFile
' Purpose: Publish a copy of an Excel range to an HTML file
'
' Description:
'   Builds the copy in a new one-sheet workbook: each column gets its
'   source's width, then the cells come as values and formats, or, with
'   ImagesToo, through Range.Copy's Destination, which brings pictures
'   and charts while Application.CopyObjectsWithCells is on. The copied
'   area is published as static HTML in UTF-8. Excel's settings are put
'   back and the workbook closed on every exit; an error is raised again
'   to the caller.
'
' Parameters:
'   Rng       - The Excel Range
'   ImagesToo - True brings the range's pictures and charts
'   TempFile  - Full path of the .htm file to write
'
' Usage:
'   ExcelToFile Rng, False, TempFile
'-------------------------------------------------------
Private Sub ExcelToFile(ByVal Rng As Object, ByVal ImagesToo As Boolean, ByVal TempFile As String)
    Dim App As Object
    Dim Book As Object
    Dim Area As Object
    Dim i As Long
    Dim OldUpdating As Boolean
    Dim OldObjects As Boolean
    Dim ErrNum As Long
    Dim ErrDesc As String

    Set App = Rng.Application
    OldUpdating = App.ScreenUpdating
    OldObjects = App.CopyObjectsWithCells
    On Error GoTo Fail
    App.ScreenUpdating = False
    App.CopyObjectsWithCells = True

    Set Book = App.Workbooks.Add(XL_ONE_SHEET_BOOK)
    Set Area = Book.Worksheets(1).Range("A1").Resize(Rng.Rows.Count, Rng.Columns.Count)
    ' Widths first, so that pictures land on the same cells
    For i = 1 To Rng.Columns.Count
        Area.Columns(i).ColumnWidth = Rng.Columns(i).ColumnWidth
    Next
    If ImagesToo Then
        Rng.Copy Destination:=Area.Cells(1, 1)
    Else
        ' Values before formats: they can't be pasted over merged cells
        Rng.Copy
        Area.Cells(1, 1).PasteSpecial Paste:=XL_PASTE_VALUES
        Area.Cells(1, 1).PasteSpecial Paste:=XL_PASTE_FORMATS
    End If
    ' Nothing stays marked as copied while Excel publishes
    App.CutCopyMode = False

    Book.WebOptions.Encoding = ENCODING_UTF8
    Book.PublishObjects.Add(SourceType:=XL_SOURCE_RANGE, FileName:=TempFile, _
        Sheet:=Area.Worksheet.Name, Source:=Area.Address, HtmlType:=XL_HTML_STATIC).Publish Create:=True
    CloseExcelCopy App, Book, OldUpdating, OldObjects
    Exit Sub
Fail:
    ErrNum = Err.Number
    ErrDesc = Err.Description
    CloseExcelCopy App, Book, OldUpdating, OldObjects
    On Error GoTo 0
    Err.Raise ErrNum, MODULE_NAME & ".ExcelToFile", ErrDesc
End Sub
'-------------------------------------------------------
' Sub: CloseExcelCopy
' Purpose: Close ExcelToFile's workbook without saving and put Excel's settings back, errors ignored
'
' Parameters:
'   App         - The Excel Application
'   Book        - The workbook; Nothing when it was not made
'   OldUpdating - ScreenUpdating to put back
'   OldObjects  - CopyObjectsWithCells to put back
'
' Usage:
'   CloseExcelCopy App, Book, OldUpdating, OldObjects
'-------------------------------------------------------
Private Sub CloseExcelCopy(ByVal App As Object, ByVal Book As Object, _
    ByVal OldUpdating As Boolean, ByVal OldObjects As Boolean)
    On Error Resume Next
    App.CutCopyMode = False
    If Not Book Is Nothing Then Book.Close SaveChanges:=False
    App.CopyObjectsWithCells = OldObjects
    App.ScreenUpdating = OldUpdating
    On Error GoTo 0
End Sub
'-------------------------------------------------------
' Function: LeftAligned
' Purpose: Published Excel HTML with its table at the left instead of centred
'
' Description:
'   Excel puts a published range in a centred div, which it marks with
'   an x:publishsource attribute. Only that tag's align is changed.
'
' Parameters:
'   Html - The HTML; text without such a tag comes back unchanged
'
' Returns:
'   String - The HTML
'
' Usage:
'   Html = LeftAligned(Html)
'-------------------------------------------------------
Private Function LeftAligned(ByVal Html As String) As String
    Dim Mark As Long
    Dim TagStart As Long

    LeftAligned = Html
    Mark = InStr(1, Html, "x:publishsource=", vbTextCompare)
    If Mark = 0 Then Exit Function
    TagStart = InStrRev(Html, "<", Mark)
    If TagStart = 0 Then Exit Function
    LeftAligned = Left$(Html, TagStart - 1) & _
        Replace(Mid$(Html, TagStart, Mark - TagStart), "align=center", "align=left", , , vbTextCompare) & _
        Mid$(Html, Mark)
End Function
'-------------------------------------------------------
' Sub: WordToFile
' Purpose: Save a copy of a Word range or document as an HTML file
'
' Description:
'   Copies the source document's style definitions (CopyStyles), then
'   the formatted text of Rng (a Document's main text), into a new
'   hidden document, drops the extra empty paragraph that copy leaves at
'   the end, deletes its pictures and shapes unless ImagesToo,
'   and saves it as UTF-8 filtered HTML or, with FullHtml, a full Web
'   Page. The copy's window is put back in Print Layout before it
'   closes: saving as HTML leaves it in Web Layout, and Word opens the
'   next new document in the view of the last window closed (measured
'   26-10-22). The copy is closed on every exit; an error is raised
'   again to the caller. The caller's document is not touched.
'
' Parameters:
'   Rng       - The Word Range or Document
'   ImagesToo - True keeps pictures and shapes
'   FullHtml  - True saves wdFormatHTML, False wdFormatFilteredHTML
'   TempFile  - Full path of the .htm file to write
'
' Usage:
'   WordToFile Doc, True, False, TempFile
'-------------------------------------------------------
Private Sub WordToFile(ByVal Rng As Object, ByVal ImagesToo As Boolean, ByVal FullHtml As Boolean, _
    ByVal TempFile As String)
    Dim Src As Object
    Dim TempDoc As Object
    Dim i As Long
    Dim Fmt As Long
    Dim ErrNum As Long
    Dim ErrDesc As String

    On Error GoTo Fail
    If TypeName(Rng) = "Document" Then Set Src = Rng.Content Else Set Src = Rng
    Set TempDoc = Rng.Application.Documents.Add(Visible:=False)
    CopyStyles Src.Document, TempDoc
    TempDoc.Content.FormattedText = Src.FormattedText
    ' The copy brings the source's last paragraph mark and the new document
    ' keeps its own: one empty paragraph too many. Deleting that paragraph's
    ' range keeps the last real paragraph's style (measured 26-11-22)
    If Right$(Src.Text, 1) = vbCr And TempDoc.Paragraphs.Count > 1 Then
        If TempDoc.Paragraphs.Last.Range.Text = vbCr Then TempDoc.Paragraphs.Last.Range.Delete
    End If
    If Not ImagesToo Then
        For i = TempDoc.InlineShapes.Count To 1 Step -1
            TempDoc.InlineShapes.Item(i).Delete
        Next
        For i = TempDoc.Shapes.Count To 1 Step -1
            TempDoc.Shapes.Item(i).Delete
        Next
    End If
    If FullHtml Then Fmt = WD_FORMAT_HTML Else Fmt = WD_FORMAT_FILTERED_HTML
    TempDoc.WebOptions.Encoding = ENCODING_UTF8
    TempDoc.SaveAs2 FileName:=TempFile, FileFormat:=Fmt, AddToRecentFiles:=False
    CloseWordCopy TempDoc
    Exit Sub
Fail:
    ErrNum = Err.Number
    ErrDesc = Err.Description
    CloseWordCopy TempDoc
    On Error GoTo 0
    Err.Raise ErrNum, MODULE_NAME & ".WordToFile", ErrDesc
End Sub
'-------------------------------------------------------
' Sub: CopyStyles
' Purpose: Give a new document the source document's paragraph and character styles
'
' Description:
'   FormattedText into a new document keeps custom styles and direct
'   formatting, but a built-in style the source changed (Normal at 20 pt,
'   Heading 1 in another font) takes the new document's definition.
'   This copies, for every paragraph and character style the source has
'   in use, its Font and (paragraph styles) its ParagraphFormat into the
'   new document, adding the styles it lacks. Not copied: style borders,
'   shading, list and table styles. A style that cannot be copied is
'   skipped (logged as a warning). Measured 26-11-22 under the Word
'   harness: about 0.5 s on a small document and on one of 1,060
'   paragraphs alike; the clipboard is not used.
'
' Parameters:
'   SrcDoc  - The source Document
'   TempDoc - The new Document
'
' Usage:
'   CopyStyles Src.Document, TempDoc
'-------------------------------------------------------
Private Sub CopyStyles(ByVal SrcDoc As Object, ByVal TempDoc As Object)
    Const PROC_NAME As String = "CopyStyles"
    Dim St As Object
    Dim Ts As Object
    Dim Skipped As Long

    For Each St In SrcDoc.Styles
        If St.InUse Then
            If St.Type = WD_STYLE_TYPE_PARAGRAPH Or St.Type = WD_STYLE_TYPE_CHARACTER Then
                On Error Resume Next
                Set Ts = Nothing
                Set Ts = TempDoc.Styles.Item(St.NameLocal)
                If Ts Is Nothing Then Set Ts = TempDoc.Styles.Add(St.NameLocal, St.Type)
                Ts.Font = St.Font
                If St.Type = WD_STYLE_TYPE_PARAGRAPH Then Ts.ParagraphFormat = St.ParagraphFormat
                If Err.Number <> 0 Then Skipped = Skipped + 1
                On Error GoTo 0
            End If
        End If
    Next
    If Skipped > 0 Then LogIt LOG_WARNING, PROC_NAME, Skipped & " style(s) could not be copied; the HTML may differ from the source there"
End Sub
'-------------------------------------------------------
' Sub: CloseWordCopy
' Purpose: Close WordToFile's hidden copy without saving, errors ignored
'
' Parameters:
'   TempDoc - The copy; Nothing does nothing
'
' Usage:
'   CloseWordCopy TempDoc
'-------------------------------------------------------
Private Sub CloseWordCopy(ByVal TempDoc As Object)
    If TempDoc Is Nothing Then Exit Sub
    On Error Resume Next
    TempDoc.Windows.Item(1).View.Type = WD_PRINT_VIEW
    TempDoc.Close WD_DO_NOT_SAVE
    On Error GoTo 0
End Sub
'-------------------------------------------------------
' Function: ReadUtf8
' Purpose: Read a UTF-8 text file
'
' Parameters:
'   FilePath - Full path of the file
'
' Returns:
'   String - The file's text
'
' Usage:
'   Html = ReadUtf8(TempFile)
'-------------------------------------------------------
Private Function ReadUtf8(ByVal FilePath As String) As String
    Dim Stream As Object

    Set Stream = CreateObject("ADODB.Stream")
    With Stream
        .Type = 2           'adTypeText
        .Charset = "utf-8"
        .Open
        .LoadFromFile FilePath
        ReadUtf8 = .ReadText
        .Close
    End With
End Function
'-------------------------------------------------------
' Function: ImageFolderOf
' Purpose: The image folder Excel or Word wrote beside an HTML file
'
' Description:
'   Office names it "<name>_files" in its own language ("_files",
'   "-Dateien", ...), so this looks for a folder beside the file whose
'   name starts with "<name>" followed by "_" or "-".
'
' Parameters:
'   HtmFile - Full path of the .htm file
'
' Returns:
'   String - Full path of the folder, "" when there is none
'
' Usage:
'   ImgFolder = ImageFolderOf(TempFile)
'-------------------------------------------------------
Private Function ImageFolderOf(ByVal HtmFile As String) As String
    Dim FSO As Object
    Dim Sub1 As Object
    Dim BaseName As String
    Dim Parent As String

    Set FSO = CreateObject("Scripting.FileSystemObject")
    Parent = FSO.GetParentFolderName(HtmFile)
    BaseName = FSO.GetBaseName(HtmFile)
    If Not FSO.FolderExists(Parent) Then Exit Function
    For Each Sub1 In FSO.GetFolder(Parent).SubFolders
        If StrComp(Left$(Sub1.Name, Len(BaseName)), BaseName, vbTextCompare) = 0 Then
            Select Case Mid$(Sub1.Name, Len(BaseName) + 1, 1)
                Case "_", "-"
                    ImageFolderOf = Sub1.Path
                    Exit Function
            End Select
        End If
    Next
End Function
'-------------------------------------------------------
' Sub: DeleteTemp
' Purpose: Delete an HTML file and its image folder, errors ignored
'
' Parameters:
'   HtmFile - Full path of the .htm file
'
' Usage:
'   DeleteTemp TempFile
'-------------------------------------------------------
Private Sub DeleteTemp(ByVal HtmFile As String)
    Const PROC_NAME As String = "DeleteTemp"
    Dim FSO As Object
    Dim ImgFolder As String

    On Error Resume Next
    Set FSO = CreateObject("Scripting.FileSystemObject")
    ImgFolder = ImageFolderOf(HtmFile)
    If FSO.FileExists(HtmFile) Then FSO.DeleteFile HtmFile, True
    If Len(ImgFolder) Then FSO.DeleteFolder ImgFolder, True
    If Err.Number <> 0 Then
        LogIt LOG_WARNING, PROC_NAME, "Could not delete " & HtmFile & " or its images: " & Err.Description
    End If
    On Error GoTo 0
End Sub
'-------------------------------------------------------
' Function: TempFolder
' Purpose: The folder RangetoHTML writes to, created when missing
'
' Returns:
'   String - mTempFolder, or %TEMP%\Tools_ToHtml; no trailing "\"
'
' Usage:
'   TempFile = TempFolder() & "\" & BaseName & ".htm"
'-------------------------------------------------------
Private Function TempFolder() As String
    Dim FSO As Object
    Dim Folder As String

    Folder = mTempFolder
    If Len(Folder) = 0 Then Folder = Environ$("TEMP") & "\" & MODULE_NAME
    Set FSO = CreateObject("Scripting.FileSystemObject")
    If Not FSO.FolderExists(Folder) Then FSO.CreateFolder Folder
    TempFolder = Folder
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
