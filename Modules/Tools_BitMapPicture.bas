Attribute VB_Name = "Tools_BitMapPicture"
Option Explicit

'=======================================================
' Module: Tools_BitMapPicture
' Library: VBA-Utilities
' Purpose: Make solid-colour bitmaps and colour MultiPage page backgrounds
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.7
' Platforms: Windows (gdi32, user32 and kernel32 Declares; 32- and 64-bit
'            Office)
'
' Description:
'   Builds an in-memory 32-bit DIB (Device Independent Bitmap) with
'   Windows GDI, fills it with one colour, writes it to a temporary BMP
'   file and loads that file as a picture:
'     - Generate1ColorBMP returns a solid-colour IPicture of a given size
'     - SetPageBackColor gives a MultiPage page a background colour,
'       through a stretched bitmap the size of the page
'   GDI handles and the temporary file are released on every path.
'   GetUniqueTempFilePath and DeleteTempFile are Public so other modules
'   make and remove temporary files the same way (Tools_GDIPlus uses
'   DeleteTempFile); DeleteTempFile only deletes files under %TEMP%, and
'   nothing at all when TEMP is not set or the path holds a wildcard.
'   SetPageBackColor sizes its bitmap at the DPI of the monitor the
'   form is on when the project has Tools_MonitorInfo (GetWindowDpi,
'   reached through Application.Run), else at the system DPI.
'
' Usage:
'   Set Image1.Picture = Generate1ColorBMP(vbBlue, 100, 100)
'   SetPageBackColor MultiPage1.Pages(0), RGB(200, 220, 255)
'   sPath = GetUniqueTempFilePath("bmp")  ' %TEMP%\VBU_BMP_<stamp>_<nnnn>.bmp
'   DeleteTempFile sPath                 ' deletes only under %TEMP%
'
' Dependencies:
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
'   - Optional: Tools_MonitorInfo (GetWindowDpi, per-monitor DPI; without it the system DPI)
'   - Reference: Microsoft Forms 2.0 Object Library (MSForms.Page and
'     fmPictureSizeModeStretch in SetPageBackColor)
'   - Reference: OLE Automation (IPicture, LoadPicture; in every VBA
'     project by default)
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
'   v2.7 - 27-01-01
'       * Generate1ColorBMP returns stdole.IPicture, by its full name: in
'         Excel a plain IPicture is Excel's own hidden interface.
'       * Temporary files are named VBU_BMP_... (was a project's prefix).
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
'       * PointsToPixels notes that GetWindowDpi, called by name, may come
'         from another loaded add-in's copy (same code).
'   v2.2 - 26-10-10
'       * DeleteTempFile refuses (warning, no delete) when TEMP is empty
'         (it matched every path); the file's folder must be %TEMP% or
'         below, compared as full long paths (new private
'         NormaliseFolderPath; GetFullPathNameW / GetLongPathNameW
'         Declares). An error in the guard skips the deletion.
'       * GetUniqueTempFilePath no longer falls back to CurDir: with TEMP
'         empty it logs an error and returns ""; Generate1ColorBMP and
'         SetPageBackColor then stop. Error handler adds Extension's dot.
'       * Removed unused BKM_TRANSPARENT, BMP_SIGNATURE, BITMAPFILEHEADER.
'       * DeleteTempFile refuses any path with a wildcard (* or ?).
'       * PointsToPixels takes an optional window handle and uses that
'         monitor's DPI via Tools_MonitorInfo's GetWindowDpi (new
'         Optional dependency); system DPI otherwise. SetPageBackColor
'         passes its form's window (new private PageWindowHandle,
'         new private FindWindow Declare).
'       * PageWindowHandle finds the window by a one-off caption, so two
'         forms with the same title cannot be confused.
'   v2.1 - 26-10-08
'       * House documentation: Library, Platforms, Dependencies, Usage;
'         banner below Option Explicit; "Thread-safe" note dropped.
'       * Tools_Log optional: WriteLog goes through a private LogIt, with
'         LOG_INFO / LOG_WARNING / LOG_ERROR replacing LogLevel names.
'       * SaveMemoryBitmap is now Private.
'       * SetPageBackColor sizes the bitmap in pixels, not points (new
'         private PointsToPixels; GetDC / GetDeviceCaps / ReleaseDC).
'       * Compiles before VBA7 (handle types under #If VBA7).
'       * RECT: comment that its member names must not be renamed.
'   v2.0 - Nov 2025
'       * Fixed critical GDI resource leak (brush handle not deleted)
'       * Removed 84 lines of commented-out dead code
'       * Added comprehensive error handling to All procedures
'       * Added proper module and procedure documentation
'       * Replaced magic numbers with named constants
'       * Implemented unique temp file naming to prevent collisions
'       * Removed unused constants (LOGPIXELSX, LOGPIXELSY, POINTSPERINCH)
'       * Added explicit ByVal/ByRef to All parameters
'       * Split MakeMemoryBitmap into smaller single-purpose functions
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/Tools_BitMapPicture.txt (VBA-Utilities repo)
'=======================================================

'===============================================================================
' PRIVATE TYPE DEFINITIONS
'===============================================================================

'-------------------------------------------------------------------------------
' Type: RECT
' Purpose: Defines a rectangle by its corner coordinates
' Used by: SetRect API, FillRect API
' Note: the member names mirror the Windows SDK struct RECT and must not be
'       renamed. Left and Right are VBA reserved words: never reuse them as
'       the name of a variable, parameter, procedure or anything else.
'-------------------------------------------------------------------------------
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

'-------------------------------------------------------------------------------
' Type: LOGBRUSH
' Purpose: Defines the style, color, and pattern of a logical brush
' Used by: CreateBrushIndirect API
'-------------------------------------------------------------------------------
Private Type LOGBRUSH
    lbStyle As Long
    lbColor As Long
#If VBA7 Then
    lbHatch As LongPtr
#Else
    lbHatch As Long
#End If
End Type

'-------------------------------------------------------------------------------
' Type: BITMAPINFOHEADER
' Purpose: Contains information about the dimensions and color format of a DIB
' Size: 40 bytes
' Used by: BITMAPINFO_NoColors structure
'-------------------------------------------------------------------------------
Private Type BITMAPINFOHEADER
    biSize As Long              ' Size of this structure (40 bytes)
    biWidth As Long             ' Width in pixels
    biHeight As Long            ' Height in pixels (positive = bottom-up)
    biPlanes As Integer         ' Number of color planes (must be 1)
    biBitCount As Integer       ' Bits per pixel (1, 4, 8, 16, 24, or 32)
    biCompression As Long       ' Compression type (BI_RGB = uncompressed)
    biSizeImage As Long         ' Size of image data in bytes
    biXPelsPerMeter As Long     ' Horizontal resolution (pixels per meter)
    biYPelsPerMeter As Long     ' Vertical resolution (pixels per meter)
    biRUsed As Long             ' Number of colors used
    biRImportant As Long        ' Number of important colors
End Type

'-------------------------------------------------------------------------------
' Type: BITMAPINFO_NoColors
' Purpose: BITMAPINFO structure for bitmaps with no color palette (24/32-bit)
' Used by: CreateDIBSection API, GetDIBits API
'-------------------------------------------------------------------------------
Private Type BITMAPINFO_NoColors
    bmiHeader As BITMAPINFOHEADER
End Type

'-------------------------------------------------------------------------------
' Type: MemoryBitmap
' Purpose: Encapsulates All resources for an in-memory bitmap
' Used by: All bitmap manipulation procedures in this module
'-------------------------------------------------------------------------------
Private Type MemoryBitmap
#If VBA7 Then
    hdc As LongPtr              ' Handle to memory device context
    Hbm As LongPtr              ' Handle to the DIB bitmap
    OldhDC As LongPtr           ' Original DC object (for cleanup)
#Else
    hdc As Long                 ' Handle to memory device context
    Hbm As Long                 ' Handle to the DIB bitmap
    OldhDC As Long              ' Original DC object (for cleanup)
#End If
    Wid As Long                ' Bitmap width in pixels
    Hgt As Long                 ' Bitmap height in pixels
    Bitmap_info As BITMAPINFO_NoColors  ' Bitmap format information
End Type

'===============================================================================
' WINDOWS API DECLARATIONS
'===============================================================================

' The Declares switch on VBA7 And Win64 (the Types on VBA7): 32-bit VBA7 accepts a Declare without PtrSafe, so it takes the Long branch below.
#If VBA7 And Win64 Then
' 64-bit Office declarations
Private Declare PtrSafe Function CreateCompatibleDC Lib "gdi32" _
    (ByVal hdc As LongPtr) As LongPtr
    
Private Declare PtrSafe Function CreateDIBSection Lib "gdi32" _
    (ByVal hdc As LongPtr, _
    ByRef pBitmapInfo As BITMAPINFO_NoColors, _
    ByVal un As Long, _
    ByVal lplpVoid As LongPtr, _
    ByVal handle As LongPtr, _
    ByVal dw As Long) As LongPtr
    
Private Declare PtrSafe Function SelectObject Lib "gdi32" _
    (ByVal hdc As LongPtr, _
    ByVal hObject As LongPtr) As LongPtr
    
Private Declare PtrSafe Function CreateBrushIndirect Lib "gdi32" _
    (ByRef lpLogBrush As LOGBRUSH) As LongPtr
    
Private Declare PtrSafe Function SetRect Lib "user32" _
    (ByRef lpRect As RECT, _
    ByVal X1 As Long, _
    ByVal Y1 As Long, _
    ByVal X2 As Long, _
    ByVal Y2 As Long) As Long
    
Private Declare PtrSafe Function SetBkMode Lib "gdi32" _
    (ByVal hdc As LongPtr, _
    ByVal nBkMode As Long) As Long
    
Private Declare PtrSafe Function FillRect Lib "user32" _
    (ByVal hdc As LongPtr, _
    ByRef lpRect As RECT, _
    ByVal hBrush As LongPtr) As Long
    
Private Declare PtrSafe Function GetDIBits Lib "gdi32" _
    (ByVal aHDC As LongPtr, _
    ByVal hBitmap As LongPtr, _
    ByVal nStartScan As Long, _
    ByVal nNumScans As Long, _
    ByRef lpBits As Any, _
    ByRef lpBI As BITMAPINFO_NoColors, _
    ByVal wUsage As Long) As Long
    
Private Declare PtrSafe Function DeleteObject Lib "gdi32" _
    (ByVal hObject As LongPtr) As Long
    
Private Declare PtrSafe Function DeleteDC Lib "gdi32" _
    (ByVal hdc As LongPtr) As Long

' Screen DPI for PointsToPixels
Private Declare PtrSafe Function GetDC Lib "user32" _
    (ByVal hwnd As LongPtr) As LongPtr

Private Declare PtrSafe Function ReleaseDC Lib "user32" _
    (ByVal hwnd As LongPtr, _
    ByVal hdc As LongPtr) As Long

Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" _
    (ByVal hdc As LongPtr, _
    ByVal nIndex As Long) As Long

' Full, long-name paths for DeleteTempFile's %TEMP% check
Private Declare PtrSafe Function GetFullPathNameW Lib "kernel32" _
    (ByVal lpFileName As LongPtr, _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As LongPtr, _
    ByVal lpFilePart As LongPtr) As Long

Private Declare PtrSafe Function GetLongPathNameW Lib "kernel32" _
    (ByVal lpszShortPath As LongPtr, _
    ByVal lpszLongPath As LongPtr, _
    ByVal cchBuffer As Long) As Long

' The window of a UserForm, by class and a one-off caption; PageWindowHandle
Private Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" _
    (ByVal lpClassName As String, _
    ByVal lpWindowName As String) As LongPtr

#Else
' 32-bit Office declarations
Private Declare Function CreateCompatibleDC Lib "gdi32" _
    (ByVal hdc As Long) As Long
    
Private Declare Function CreateDIBSection Lib "gdi32" _
    (ByVal hdc As Long, _
    ByRef pBitmapInfo As BITMAPINFO_NoColors, _
    ByVal un As Long, _
    ByVal lplpVoid As Long, _
    ByVal handle As Long, _
    ByVal dw As Long) As Long
    
Private Declare Function SelectObject Lib "gdi32" _
    (ByVal hdc As Long, _
    ByVal hObject As Long) As Long
    
Private Declare Function CreateBrushIndirect Lib "gdi32" _
    (ByRef lpLogBrush As LOGBRUSH) As Long
    
Private Declare Function SetRect Lib "user32" _
    (ByRef lpRect As RECT, _
    ByVal X1 As Long, _
    ByVal Y1 As Long, _
    ByVal X2 As Long, _
    ByVal Y2 As Long) As Long
    
Private Declare Function SetBkMode Lib "gdi32" _
    (ByVal hdc As Long, _
    ByVal nBkMode As Long) As Long
    
Private Declare Function FillRect Lib "user32" _
    (ByVal hdc As Long, _
    ByRef lpRect As RECT, _
    ByVal hBrush As Long) As Long
    
Private Declare Function GetDIBits Lib "gdi32" _
    (ByVal aHDC As Long, _
    ByVal hBitmap As Long, _
    ByVal nStartScan As Long, _
    ByVal nNumScans As Long, _
    ByRef lpBits As Any, _
    ByRef lpBI As BITMAPINFO_NoColors, _
    ByVal wUsage As Long) As Long
    
Private Declare Function DeleteObject Lib "gdi32" _
    (ByVal hObject As Long) As Long
    
Private Declare Function DeleteDC Lib "gdi32" _
    (ByVal hdc As Long) As Long

' Screen DPI for PointsToPixels
Private Declare Function GetDC Lib "user32" _
    (ByVal hwnd As Long) As Long

Private Declare Function ReleaseDC Lib "user32" _
    (ByVal hwnd As Long, _
    ByVal hdc As Long) As Long

Private Declare Function GetDeviceCaps Lib "gdi32" _
    (ByVal hdc As Long, _
    ByVal nIndex As Long) As Long

' Full, long-name paths for DeleteTempFile's %TEMP% check
Private Declare Function GetFullPathNameW Lib "kernel32" _
    (ByVal lpFileName As Long, _
    ByVal nBufferLength As Long, _
    ByVal lpBuffer As Long, _
    ByVal lpFilePart As Long) As Long

Private Declare Function GetLongPathNameW Lib "kernel32" _
    (ByVal lpszShortPath As Long, _
    ByVal lpszLongPath As Long, _
    ByVal cchBuffer As Long) As Long

' The window of a UserForm, by class and a one-off caption; PageWindowHandle
Private Declare Function FindWindow Lib "user32" Alias "FindWindowA" _
    (ByVal lpClassName As String, _
    ByVal lpWindowName As String) As Long
#End If

'===============================================================================
' PRIVATE CONSTANTS
'===============================================================================

' DIB color table interpretation
Private Const DIB_RGB_COLORS As Long = 0        ' Color table contains RGB values

' Bitmap compression types
Private Const BI_RGB As Long = 0                ' Uncompressed RGB format

' Background mode constants for SetBkMode
Private Const BKM_OPAQUE As Long = 2            ' Opaque background

' Bitmap format constants
Private Const BITS_PER_PIXEL As Long = 32       ' 32-bit color depth (ARGB)
Private Const BITMAP_PLANES As Long = 1         ' Single color plane

' Bit alignment constants for scanline calculation
Private Const SCANLINE_ALIGNMENT As Long = 32   ' Scanlines aligned to 32-bit boundary
Private Const ALIGNMENT_MASK As Long = 31       ' Mask for alignment calculation

' Points to pixels (PointsToPixels)
Private Const LOGPIXELSX As Long = 88           ' GetDeviceCaps: horizontal DPI
Private Const LOGPIXELSY As Long = 90           ' GetDeviceCaps: vertical DPI
Private Const POINTS_PER_INCH As Long = 72
Private Const DEFAULT_DPI As Long = 96          ' Used when the screen DPI cannot be read

' Window class of a UserForm (Office 2000 and later); PageWindowHandle
Private Const USERFORM_WINDOW_CLASS As String = "ThunderDFrame"
' How many Parent steps PageWindowHandle climbs looking for the form
Private Const MAX_PARENT_STEPS As Long = 20

' Path buffer, in characters, for GetFullPathNameW / GetLongPathNameW
Private Const PATH_BUFFER_CHARS As Long = 32768

' Temp file prefix for unique naming
Private Const TEMP_FILE_PREFIX As String = "VBU_BMP_"

' Module name for error logging
Private Const MODULE_NAME As String = "Tools_BitMapPicture"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

'===============================================================================
' PUBLIC PROCEDURES
'===============================================================================

'=======================================================
' Function: Generate1ColorBMP
' Purpose: Make a solid-colour bitmap and return it as an IPicture
'
' Description:
'   Builds a 32-bit memory bitmap, fills it with Color, saves it to a
'   temporary BMP file, loads that with LoadPicture and deletes the file
'   and the GDI resources. A width or height of 0 or less becomes 50.
'   Returns Nothing when TEMP is not set (GetUniqueTempFilePath logs it).
'
' Parameters:
'   Color  - fill colour as a VBA colour (BGR: vbRed, RGB(255, 0, 0)).
'            Required.
'   Width  - bitmap width in pixels. Optional, default 50.
'   Height - bitmap height in pixels. Optional, default 50.
'
' Returns:
'   IPicture - the solid-colour picture, or Nothing on failure
'
' Usage:
'   Set Image1.Picture = Generate1ColorBMP(vbBlue, 100, 100)
'=======================================================
Public Function Generate1ColorBMP(ByVal Color As Long, _
    Optional ByVal Width As Single = 50, _
    Optional ByVal Height As Single = 50) As stdole.IPicture
    
    Dim SBMPFile As String
    Dim Memory_bitmap As MemoryBitmap
    Dim BitmapCreated As Boolean
    
    On Error GoTo ErrorHandler
    
    ' Validate parameters
    If Width <= 0 Then Width = 50
    If Height <= 0 Then Height = 50
    
    ' Generate unique temp file name to prevent collisions
    SBMPFile = GetUniqueTempFilePath("bmp")
    If Len(SBMPFile) = 0 Then Exit Function     ' no TEMP; logged there
    
    ' Create the memory bitmap
    Memory_bitmap = MakeMemoryBitmap(Width, Height)
    BitmapCreated = (Memory_bitmap.hdc <> 0)
    
    If Not BitmapCreated Then
        LogIt LOG_ERROR, "Generate1ColorBMP", "Failed to create memory bitmap."
        Exit Function
    End If
    
    ' Draw the solid color on the bitmap
    DrawOnMemoryBitmap Memory_bitmap, Color
    
    ' Save the bitmap to a temporary file
    SaveMemoryBitmap Memory_bitmap, SBMPFile
    
    ' Load the bitmap as an IPicture
    Set Generate1ColorBMP = LoadPicture(SBMPFile)
    
CleanUp:
    ' Delete the memory bitmap and release GDI resources
    If BitmapCreated Then
        DeleteMemoryBitmap Memory_bitmap
    End If
    
    ' Delete the temporary BMP file
    DeleteTempFile SBMPFile
    
    Exit Function
    
ErrorHandler:
    LogIt LOG_ERROR, "Generate1ColorBMP", Err.Number & ": " & Err.Description
    Resume CleanUp
End Function

'=======================================================
' Sub: SetPageBackColor
' Purpose: Give a MultiPage page a background colour
'
' Description:
'   Builds a solid-colour bitmap the size of the page's inside area -
'   InsideWidth / InsideHeight are points, converted to pixels by
'   PointsToPixels at the DPI of the monitor the page's form is on
'   (PageWindowHandle finds the form's window; with Tools_MonitorInfo
'   in the project, else the system DPI) - saves it to a temporary BMP file,
'   loads it as the page's Picture and sets PictureSizeMode to
'   fmPictureSizeModeStretch. The file and GDI resources are released
'   afterwards. A missing page, an empty inside area or an unset TEMP
'   is logged and the page is left as it was.
'
' Parameters:
'   Page  - the MultiPage page to colour. Required.
'   Color - background colour as a VBA colour (BGR: vbRed,
'           RGB(255, 0, 0)). Required.
'
' Usage:
'   SetPageBackColor MultiPage1.Pages(0), RGB(200, 220, 255)
'=======================================================
Public Sub SetPageBackColor(ByRef Page As MSForms.Page, ByVal Color As Long)
    
    Dim SBMPFile As String
    Dim Memory_bitmap As MemoryBitmap
    Dim BitmapCreated As Boolean
    Dim ParentWidth As Single
    Dim ParentHeight As Single
    #If VBA7 Then
    Dim FormHwnd As LongPtr
    #Else
    Dim FormHwnd As Long
    #End If

    On Error GoTo ErrorHandler
    
    ' Validate Page parameter
    If Page Is Nothing Then
        LogIt LOG_ERROR, "SetPageBackColor", "Page parameter is Nothing."
        Exit Sub
    End If
    
    ' Get parent form dimensions
    ParentWidth = Page.InsideWidth '.Parent.Parent.Width
    ParentHeight = Page.InsideHeight '.Parent.Parent.Height
    
    ' Validate dimensions
    If ParentWidth <= 0 Or ParentHeight <= 0 Then
        LogIt LOG_ERROR, "SetPageBackColor", "Invalid parent dimensions."
        Exit Sub
    End If
    
    ' Generate unique temp file name
    SBMPFile = GetUniqueTempFilePath("bmp")
    If Len(SBMPFile) = 0 Then Exit Sub          ' no TEMP; logged there
    
    ' Create the memory bitmap, sized at the DPI of the form's monitor
    FormHwnd = PageWindowHandle(Page)            ' 0: the active window
    Memory_bitmap = MakeMemoryBitmap(PointsToPixels(ParentWidth, True, FormHwnd), _
        PointsToPixels(ParentHeight, False, FormHwnd))
    BitmapCreated = (Memory_bitmap.hdc <> 0)
    
    If Not BitmapCreated Then
        LogIt LOG_ERROR, "SetPageBackColor", "Failed to create memory bitmap."
        Exit Sub
    End If
    
    ' Draw the solid color on the bitmap
    DrawOnMemoryBitmap Memory_bitmap, Color
    
    ' Save the bitmap to a temporary file
    SaveMemoryBitmap Memory_bitmap, SBMPFile
    
    ' Load the bitmap onto the page
    Set Page.Picture = LoadPicture(SBMPFile)
    Page.PictureSizeMode = fmPictureSizeModeStretch
    
CleanUp:
    ' Delete the memory bitmap and release GDI resources
    If BitmapCreated Then
        DeleteMemoryBitmap Memory_bitmap
    End If
    
    ' Delete the temporary BMP file
    DeleteTempFile SBMPFile
    
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "SetPageBackColor", Err.Number & ": " & Err.Description
    Resume CleanUp
End Sub

'===============================================================================
' PRIVATE PROCEDURES
'===============================================================================

'=======================================================
' Function: MakeMemoryBitmap
' Purpose: Create an in-memory 32-bit DIB of the given size
'
' Description:
'   Creates a memory device context, a 32-bit uncompressed DIB section
'   and selects the bitmap into the DC. On failure everything created
'   so far is released and the result has hdc = 0. The caller releases
'   a good result with DeleteMemoryBitmap.
'
' Parameters:
'   Width  - bitmap width in pixels (rounded to a Long). Required.
'   Height - bitmap height in pixels (rounded to a Long). Required.
'
' Returns:
'   MemoryBitmap - the handles and format, or hdc = 0 on failure
'
' Usage:
'   Memory_bitmap = MakeMemoryBitmap(Width, Height)
'   If Memory_bitmap.hdc = 0 Then Exit Function
'=======================================================
Private Function MakeMemoryBitmap(ByVal Width As Single, _
    ByVal Height As Single) As MemoryBitmap
    
    Dim Result As MemoryBitmap
    
    On Error GoTo ErrorHandler
    
    ' Create the device context
    Result.hdc = CreateCompatibleDC(0)
    
    If Result.hdc = 0 Then
        LogIt LOG_ERROR, "MakeMemoryBitmap", "CreateCompatibleDC failed."
        Exit Function
    End If
    
    ' Initialize the bitmap header
    InitializeBitmapHeader Result.Bitmap_info, CLng(Width), CLng(Height)
    
    ' Create the DIB section
    Result.Hbm = CreateDIBSection( _
        Result.hdc, _
        Result.Bitmap_info, _
        DIB_RGB_COLORS, _
        ByVal 0&, _
        ByVal 0&, _
        ByVal 0&)
    
    If Result.Hbm = 0 Then
        ' Clean up the DC since bitmap creation failed
        DeleteDC Result.hdc
        Result.hdc = 0
        LogIt LOG_ERROR, "MakeMemoryBitmap", "CreateDIBSection failed."
        Exit Function
    End If
    
    ' Select the bitmap into the device context
    Result.OldhDC = SelectObject(Result.hdc, Result.Hbm)
    
    ' Store dimensions
    Result.Wid = CLng(Width)
    Result.Hgt = CLng(Height)
    
    MakeMemoryBitmap = Result
    Exit Function
    
ErrorHandler:
    ' Clean up any resources that were created
    If Result.Hbm <> 0 Then DeleteObject Result.Hbm
    If Result.hdc <> 0 Then DeleteDC Result.hdc
    Result.hdc = 0
    Result.Hbm = 0
    LogIt LOG_ERROR, "MakeMemoryBitmap", Err.Number & ": " & Err.Description
End Function

'=======================================================
' Sub: InitializeBitmapHeader
' Purpose: Fill a bitmap info header for a 32-bit uncompressed DIB
'
' Description:
'   Sets size, dimensions, one plane, 32 bits per pixel and BI_RGB, and
'   computes the image size from scanlines aligned to 32 bits.
'
' Parameters:
'   Bitmap_info - the BITMAPINFO_NoColors structure to fill. Required.
'   Width       - bitmap width in pixels. Required.
'   Height      - bitmap height in pixels (positive = bottom-up).
'                 Required.
'
' Usage:
'   InitializeBitmapHeader result.Bitmap_info, CLng(Width), CLng(Height)
'=======================================================
Private Sub InitializeBitmapHeader(ByRef Bitmap_info As BITMAPINFO_NoColors, _
    ByVal Width As Long, _
    ByVal Height As Long)
    
    Dim BytesPerScanLine As Long
    
    With Bitmap_info.bmiHeader
        .biSize = Len(Bitmap_info.bmiHeader)
        .biWidth = Width
        .biHeight = Height
        .biPlanes = BITMAP_PLANES
        .biBitCount = BITS_PER_PIXEL
        .biCompression = BI_RGB
        
        ' Calculate bytes per scanline (aligned to 32-bit boundary)
        ' Formula: ((width * bitsPerPixel + 31) / 32) * 4
        BytesPerScanLine = (((.biWidth * .biBitCount) + ALIGNMENT_MASK) \ SCANLINE_ALIGNMENT) * 4
        
        ' Calculate total image size
        .biSizeImage = BytesPerScanLine * Abs(.biHeight)
        
        ' Set resolution to 0 (device default)
        .biXPelsPerMeter = 0
        .biYPelsPerMeter = 0
        
        ' Use All colors
        .biRUsed = 0
        .biRImportant = 0
    End With
End Sub

'=======================================================
' Sub: DrawOnMemoryBitmap
' Purpose: Fill a memory bitmap with one colour
'
' Description:
'   Creates a solid GDI brush, fills the whole bitmap with it in opaque
'   background mode and deletes the brush again on every path. An
'   invalid bitmap (hdc = 0) is logged and ignored.
'
' Parameters:
'   Memory_bitmap - the bitmap to fill. Required.
'   Color         - fill colour as a VBA colour (BGR). Required.
'
' Usage:
'   DrawOnMemoryBitmap Memory_bitmap, Color
'=======================================================
Private Sub DrawOnMemoryBitmap(ByRef Memory_bitmap As MemoryBitmap, _
    ByVal Color As Long)
    
    Dim Lb As LOGBRUSH
    Dim TRect As RECT
    #If VBA7 Then
    Dim hBrush As LongPtr
    #Else
    Dim hBrush As Long
    #End If
    
    On Error GoTo ErrorHandler
    
    ' Validate memory bitmap
    If Memory_bitmap.hdc = 0 Then
        LogIt LOG_ERROR, "DrawOnMemoryBitmap", "Invalid memory bitmap handle."
        Exit Sub
    End If
    
    ' Set up the logical brush with the specified color
    Lb.lbStyle = 0  ' BS_SOLID
    Lb.lbColor = Color
    Lb.lbHatch = 0
    
    ' Create the brush
    hBrush = CreateBrushIndirect(Lb)
    
    If hBrush = 0 Then
        LogIt LOG_ERROR, "DrawOnMemoryBitmap", "CreateBrushIndirect failed."
        Exit Sub
    End If
    
    ' Define the rectangle to fill (entire bitmap)
    SetRect TRect, 0, 0, Memory_bitmap.Wid, Memory_bitmap.Hgt
    
    ' Set opaque background mode
    SetBkMode Memory_bitmap.hdc, BKM_OPAQUE
    
    ' Fill the rectangle with the brush color
    FillRect Memory_bitmap.hdc, TRect, hBrush
    
CleanUp:
    ' CRITICAL: Delete the brush to prevent GDI resource leak
    If hBrush <> 0 Then
        DeleteObject hBrush
    End If
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "DrawOnMemoryBitmap", Err.Number & ": " & Err.Description
    Resume CleanUp
End Sub

'=======================================================
' Sub: SaveMemoryBitmap
' Purpose: Save a memory bitmap as a 32-bit uncompressed BMP file
'
' Description:
'   Writes a 14-byte file header built byte by byte (a VBA Type would be
'   padded), the 40-byte info header and the pixels read with GetDIBits.
'   An invalid bitmap or an empty file name is logged and ignored.
'
' Parameters:
'   Memory_bitmap - the bitmap to save. Required.
'   File_name     - full path of the BMP file to write. Required.
'
' Usage:
'   SaveMemoryBitmap Memory_bitmap, SBMPFile
'=======================================================
Private Sub SaveMemoryBitmap(ByRef Memory_bitmap As MemoryBitmap, _
    ByVal File_name As String)
    
    Dim FNum As Integer
    Dim Pixels() As Byte
    Dim FileHeader(0 To 13) As Byte  ' Exactly 14 bytes
    Dim PixelDataOffset As Long
    Dim FileSize As Long
    
    On Error GoTo ErrorHandler
    
    ' Validate memory bitmap
    If Memory_bitmap.hdc = 0 Then
        LogIt LOG_ERROR, "SaveMemoryBitmap", "Invalid memory bitmap handle."
        Exit Sub
    End If
    
    ' Validate file name
    If Len(Trim$(File_name)) = 0 Then
        LogIt LOG_ERROR, "SaveMemoryBitmap", "File name cannot be empty."
        Exit Sub
    End If
    
    ' Calculate offsets (use hardcoded sizes to avoid VBA padding issues)
    PixelDataOffset = 14 + 40  ' BITMAPFILEHEADER (14) + BITMAPINFOHEADER (40)
    FileSize = PixelDataOffset + Memory_bitmap.Bitmap_info.bmiHeader.biSizeImage
    
    ' Build BITMAPFILEHEADER manually (14 bytes, no padding)
    ' bfType = "BM" (0x4D42)
    FileHeader(0) = &H42: FileHeader(1) = &H4D
    ' bfSize (4 bytes, little-endian)
    FileHeader(2) = FileSize And &HFF
    FileHeader(3) = (FileSize \ &H100) And &HFF
    FileHeader(4) = (FileSize \ &H10000) And &HFF
    FileHeader(5) = (FileSize \ &H1000000) And &HFF
    ' bfReserved1, bfReserved2 (4 bytes, All zero)
    FileHeader(6) = 0: FileHeader(7) = 0: FileHeader(8) = 0: FileHeader(9) = 0
    ' bfOffBits (4 bytes, little-endian)
    FileHeader(10) = PixelDataOffset And &HFF
    FileHeader(11) = (PixelDataOffset \ &H100) And &HFF
    FileHeader(12) = (PixelDataOffset \ &H10000) And &HFF
    FileHeader(13) = (PixelDataOffset \ &H1000000) And &HFF
    
    ' Allocate pixel array
    ReDim Pixels(1 To 4, 1 To Memory_bitmap.Wid, 1 To Memory_bitmap.Hgt)
    
    ' Get the DIB bits from the bitmap
    GetDIBits Memory_bitmap.hdc, _
        Memory_bitmap.Hbm, _
        0, _
        Memory_bitmap.Hgt, _
        Pixels(1, 1, 1), _
        Memory_bitmap.Bitmap_info, _
        DIB_RGB_COLORS
    
    ' Open the output file
    FNum = FreeFile
    Open File_name For Binary Access Write Lock Write As FNum
    
    ' Write the file header (exactly 14 bytes)
    Put #FNum, , FileHeader
    
    ' Write the bitmap info header (40 bytes - this structure has no padding issues)
    Put #FNum, , Memory_bitmap.Bitmap_info.bmiHeader
    
    ' Write the pixel data
    Put #FNum, , Pixels
    
CleanUp:
    If FNum > 0 Then Close FNum
    Exit Sub
    
ErrorHandler:
    LogIt LOG_ERROR, "SaveMemoryBitmap", Err.Number & ": " & Err.Description
    Resume CleanUp
End Sub

'=======================================================
' Sub: DeleteMemoryBitmap
' Purpose: Release the GDI resources of a memory bitmap
'
' Description:
'   Selects the DC's original object back, deletes the bitmap and the
'   DC, and zeroes their handles. Every bitmap MakeMemoryBitmap returns
'   must come through here, or GDI handles leak.
'
' Parameters:
'   Memory_bitmap - the bitmap to release. Required.
'
' Usage:
'   DeleteMemoryBitmap Memory_bitmap
'=======================================================
Private Sub DeleteMemoryBitmap(ByRef Memory_bitmap As MemoryBitmap)
    
    On Error GoTo ErrorHandler
    
    ' Restore the original DC object
    If Memory_bitmap.hdc <> 0 And Memory_bitmap.OldhDC <> 0 Then
        SelectObject Memory_bitmap.hdc, Memory_bitmap.OldhDC
    End If
    
    ' Delete the bitmap object
    If Memory_bitmap.Hbm <> 0 Then
        DeleteObject Memory_bitmap.Hbm
        Memory_bitmap.Hbm = 0
    End If
    
    ' Delete the device context
    If Memory_bitmap.hdc <> 0 Then
        DeleteDC Memory_bitmap.hdc
        Memory_bitmap.hdc = 0
    End If
    
    Exit Sub
    
ErrorHandler:
    ' Log but continue - we want to clean up as much as possible
    LogIt LOG_ERROR, "DeleteMemoryBitmap", Err.Number & ": " & Err.Description
End Sub

'=======================================================
' Function: GetUniqueTempFilePath
' Purpose: Build a temporary file path that is unlikely to be in use
'
' Description:
'   Returns %TEMP%\VBU_BMP_<yyyymmddhhnnss>_<4 random digits><ext>.
'   No file is created. When TEMP is not set it logs an error and
'   returns "" (there is no fallback folder). On an error it logs it
'   and returns %TEMP%\VBU_Temp<ext>, or "" without TEMP.
'
' Parameters:
'   Extension - file extension, with or without the dot ("bmp").
'               Required; "" for none.
'
' Returns:
'   String - the full path, or "" when TEMP is not set
'
' Usage:
'   SBMPFile = GetUniqueTempFilePath("bmp")
'   If Len(SBMPFile) = 0 Then Exit Function
'=======================================================
Public Function GetUniqueTempFilePath(ByVal Extension As String) As String
    Const PROC_NAME As String = "GetUniqueTempFilePath"

    Dim TempFolder As String
    Dim UniqueName As String

    On Error GoTo ErrorHandler

    ' Get the system temp folder - no fallback: without TEMP there is no
    ' folder DeleteTempFile would later agree to delete from
    TempFolder = Environ$("Temp")
    If Len(TempFolder) = 0 Then
        LogIt LOG_ERROR, PROC_NAME, "TEMP is not set - no temporary file path."
        Exit Function
    End If

    ' Ensure trailing backslash
    If Right$(TempFolder, 1) <> "\" Then
        TempFolder = TempFolder & "\"
    End If
    
    ' Create unique name using timestamp and random number
    Randomize Timer
    UniqueName = TEMP_FILE_PREFIX & _
        Format$(Now, "yyyymmddhhnnss") & "_" & _
        Format$(Int(Rnd * 10000), "0000")
    
    ' Ensure extension has a dot
    If Len(Extension) > 0 Then
        If Left$(Extension, 1) <> "." Then
            Extension = "." & Extension
        End If
    End If
    
    GetUniqueTempFilePath = TempFolder & UniqueName & Extension
    Exit Function
    
ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " - using a fixed file name"
    ' Return a simple fallback Path, its extension with a dot
    If Len(Extension) > 0 Then
        If Left$(Extension, 1) <> "." Then Extension = "." & Extension
    End If
    TempFolder = Environ$("Temp")
    If Len(TempFolder) = 0 Then Exit Function
    If Right$(TempFolder, 1) <> "\" Then TempFolder = TempFolder & "\"
    GetUniqueTempFilePath = TempFolder & "VBU_Temp" & Extension
End Function

'=======================================================
' Sub: DeleteTempFile
' Purpose: Delete a temporary file if it exists
'
' Description:
'   Deletes the file only when its folder is the %TEMP% folder or one
'   below it, so a file elsewhere is never deleted. Both folders are
'   resolved by NormaliseFolderPath to their full, long-name form (so
'   "..", relative parts and 8.3 short names cannot slip past the check)
'   and compared case-insensitively. When TEMP is not set, or cannot be
'   resolved, nothing is deleted and a warning is logged. A path holding
'   a wildcard (* or ?) is refused the same way - Kill would take it as
'   a pattern and could delete several files (this also refuses "\\?\"
'   long-path prefixes). Errors (file missing or in use) are ignored.
'   Also used by Tools_GDIPlus.
'
' Parameters:
'   FilePath - full path of the file. Required; "" does nothing.
'
' Usage:
'   DeleteTempFile SBMPFile
'=======================================================
 Sub DeleteTempFile(ByVal FilePath As String)
    Const PROC_NAME As String = "DeleteTempFile"

    Dim TempFolder As String
    Dim FileFolder As String
    Dim SlashPos As Long

    ' Any error - in the check or in Kill - ends here without deleting
    On Error GoTo SkipDelete

    ' Validate file Path
    If Len(Trim$(FilePath)) = 0 Then Exit Sub

    ' Safety check: one file only - Kill and Dir$ treat * and ? as patterns
    If InStr(1, FilePath, "*") > 0 Or InStr(1, FilePath, "?") > 0 Then
        LogIt LOG_WARNING, PROC_NAME, _
            "The path holds a wildcard (* or ?) - not deleting " & FilePath
        Exit Sub
    End If

    ' Safety check: only delete files in or below the temp folder
    TempFolder = NormaliseFolderPath(Environ$("Temp"))
    If Len(TempFolder) = 0 Then
        LogIt LOG_WARNING, PROC_NAME, _
            "TEMP is not set or cannot be resolved - not deleting " & FilePath
        Exit Sub
    End If

    SlashPos = InStrRev(Replace$(FilePath, "/", "\"), "\")
    If SlashPos > 0 Then
        FileFolder = NormaliseFolderPath(Left$(FilePath, SlashPos))
    Else
        FileFolder = NormaliseFolderPath(".")   ' bare name: current folder
    End If
    If Len(FileFolder) < Len(TempFolder) Then Exit Sub
    If StrComp(Left$(FileFolder, Len(TempFolder)), TempFolder, vbTextCompare) <> 0 Then
        Exit Sub
    End If

    ' Check if file exists before deleting
    If Len(Dir$(FilePath)) > 0 Then
        Kill FilePath
    End If

SkipDelete:
End Sub

'=======================================================
' Function: NormaliseFolderPath
' Purpose: Resolve a folder path to its full, long-name form
'
' Description:
'   GetFullPathNameW makes the path absolute and resolves "." and "..";
'   GetLongPathNameW then expands 8.3 short names. If the folder does
'   not exist GetLongPathNameW fails and the full path is kept as it is.
'   The result always ends in a backslash, so a prefix comparison
'   cannot match "C:\Temp2\" against "C:\Temp\". Used by
'   DeleteTempFile.
'
' Parameters:
'   FolderPath - the folder path, absolute or relative. Required.
'
' Returns:
'   String - the resolved folder path ending in "\", or "" when the
'            path is empty or cannot be resolved (logged on an error)
'
' Usage:
'   TempFolder = NormaliseFolderPath(Environ$("Temp"))
'   If Len(TempFolder) = 0 Then Exit Sub
'=======================================================
Private Function NormaliseFolderPath(ByVal FolderPath As String) As String
    Const PROC_NAME As String = "NormaliseFolderPath"

    Dim PathBuffer As String
    Dim CharCount As Long

    On Error GoTo ErrorHandler

    If Len(Trim$(FolderPath)) = 0 Then Exit Function

    ' Full path: absolute, with "." and ".." resolved
    PathBuffer = String$(PATH_BUFFER_CHARS, vbNullChar)
    CharCount = GetFullPathNameW(StrPtr(FolderPath), PATH_BUFFER_CHARS, StrPtr(PathBuffer), 0)
    If CharCount = 0 Or CharCount >= PATH_BUFFER_CHARS Then Exit Function
    FolderPath = Left$(PathBuffer, CharCount)

    ' Long form: 8.3 short names expanded (fails if the folder is missing)
    PathBuffer = String$(PATH_BUFFER_CHARS, vbNullChar)
    CharCount = GetLongPathNameW(StrPtr(FolderPath), StrPtr(PathBuffer), PATH_BUFFER_CHARS)
    If CharCount > 0 And CharCount < PATH_BUFFER_CHARS Then
        FolderPath = Left$(PathBuffer, CharCount)
    End If

    If Right$(FolderPath, 1) <> "\" Then FolderPath = FolderPath & "\"
    NormaliseFolderPath = FolderPath
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    NormaliseFolderPath = ""
End Function

'=======================================================
' Function: PointsToPixels
' Purpose: Convert a length in points to screen pixels
'
' Description:
'   First asks Tools_MonitorInfo's GetWindowDpi, by name through
'   Application.Run inside an error trap, for the DPI of the monitor the
'   window hwnd is on (0 = the active window). Called by name, it may come
'   from another loaded add-in when this project lacks Tools_MonitorInfo:
'   the same library code, doing the same job. That module is optional:
'   when the project lacks it, or the call fails or answers 0, the
'   screen (system) DPI is read as before, with GetDC(0) and
'   GetDeviceCaps (LOGPIXELSX for a horizontal length, LOGPIXELSY for a
'   vertical one), and the DC released again. GetWindowDpi has one value
'   for both directions. When no DPI can be read it uses 96, and on an
'   error it logs a warning and does the same. Pixels = Points * DPI /
'   72, rounded, and never less than 1.
'
' Parameters:
'   Points     - the length in points. Required.
'   Horizontal - True for a width (horizontal DPI), False for a height
'                (vertical DPI). Required.
'   hwnd       - the window whose monitor's DPI to use. Optional,
'                default 0: the active window.
'
' Returns:
'   Long - the length in pixels, at least 1
'
' Usage:
'   Memory_bitmap = MakeMemoryBitmap(PointsToPixels(Page.InsideWidth, True, FormHwnd), _
'       PointsToPixels(Page.InsideHeight, False, FormHwnd))
'=======================================================
#If VBA7 Then
Private Function PointsToPixels(ByVal Points As Single, ByVal Horizontal As Boolean, _
    Optional ByVal hwnd As LongPtr = 0) As Long
#Else
Private Function PointsToPixels(ByVal Points As Single, ByVal Horizontal As Boolean, _
    Optional ByVal hwnd As Long = 0) As Long
#End If
    Const PROC_NAME As String = "PointsToPixels"

    #If VBA7 Then
    Dim HScreenDC As LongPtr
    #Else
    Dim HScreenDC As Long
    #End If
    Dim DotsPerInch As Long
    Dim PixelCount As Long

    ' Per-monitor DPI from Tools_MonitorInfo, when the project has it.
    ' Late-bound so this module compiles and runs without it.
    On Error Resume Next
    DotsPerInch = CLng(Application.Run("GetWindowDpi", hwnd))
    If Err.Number <> 0 Then DotsPerInch = 0     ' no Tools_MonitorInfo, or it failed
    On Error GoTo ErrorHandler

    If DotsPerInch <= 0 Then
        ' System DPI, as before Tools_MonitorInfo was consulted
        DotsPerInch = DEFAULT_DPI
        HScreenDC = GetDC(0)
    End If
    If HScreenDC <> 0 Then
        If Horizontal Then
            DotsPerInch = GetDeviceCaps(HScreenDC, LOGPIXELSX)
        Else
            DotsPerInch = GetDeviceCaps(HScreenDC, LOGPIXELSY)
        End If
        ReleaseDC 0, HScreenDC
        HScreenDC = 0
        If DotsPerInch <= 0 Then DotsPerInch = DEFAULT_DPI
    End If

    PixelCount = CLng(Points * DotsPerInch / POINTS_PER_INCH)
    If PixelCount < 1 Then PixelCount = 1
    PointsToPixels = PixelCount
    Exit Function

ErrorHandler:
    LogIt LOG_WARNING, PROC_NAME, "Error " & Err.Number & ": " & Err.Description & _
        " - using " & DEFAULT_DPI & " DPI"
    On Error Resume Next
    If HScreenDC <> 0 Then ReleaseDC 0, HScreenDC
    PointsToPixels = 1
    PixelCount = CLng(Points * DEFAULT_DPI / POINTS_PER_INCH)
    If PixelCount > 1 Then PointsToPixels = PixelCount
End Function

'=======================================================
' Function: PageWindowHandle
' Purpose: The window handle of the UserForm a MultiPage page is on
'
' Description:
'   Climbs the page's Parent chain (page, MultiPage, any Frames) to the
'   UserForm, at most MAX_PARENT_STEPS steps, and finds the form's
'   window with FindWindow by its class (ThunderDFrame) and a caption no
'   other window has: the form's caption is swapped for a one-off text,
'   looked up, and put back at once (after an error too), so two open
'   forms with the same caption cannot be confused. Any failure - no
'   form above the page, no such
'   window - gives 0, which PointsToPixels reads as the active window.
'   Never raises and logs nothing (0 is a normal answer).
'
' Parameters:
'   Page - the MultiPage page. Required.
'
' Returns:
'   LongPtr (Long before VBA7) - the form's window handle, or 0
'
' Usage:
'   FormHwnd = PageWindowHandle(Page)
'=======================================================
#If VBA7 Then
Private Function PageWindowHandle(ByVal Page As MSForms.Page) As LongPtr
#Else
Private Function PageWindowHandle(ByVal Page As MSForms.Page) As Long
#End If
    Dim Container As Object
    Dim StepCount As Long
    Dim OldCaption As String
    Dim Swapped As Boolean

    On Error GoTo NoForm

    Set Container = Page
    For StepCount = 1 To MAX_PARENT_STEPS
        Set Container = Container.Parent
        If Container Is Nothing Then Exit Function
        If TypeOf Container Is MSForms.UserForm Then
            ' A caption no other window has, so FindWindow cannot pick
            ' another form that shares this one's title
            OldCaption = Container.Caption
            Container.Caption = "VBU_" & Format$(Now, "hhnnss") & "_" & _
                CStr(CLng(Timer * 1000)) & "_" & CStr(Int(Rnd * 1000000))
            Swapped = True
            PageWindowHandle = FindWindow(USERFORM_WINDOW_CLASS, Container.Caption)
            Container.Caption = OldCaption
            Exit Function
        End If
    Next StepCount

NoForm:
    PageWindowHandle = 0
    If Swapped Then
        On Error Resume Next
        Container.Caption = OldCaption           ' never leave the one-off caption
    End If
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

'===============================================================================
' END OF MODULE
'===============================================================================
