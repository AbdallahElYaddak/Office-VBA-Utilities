Attribute VB_Name = "Tools_GDIPlus"
Option Explicit

'=======================================================
' Module: Tools_GDIPlus
' Library: VBA-Utilities
' Purpose: Load image files through GDI+ and draw rounded colour bitmaps
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.6
' Platforms: Windows (GDIPlus, gdi32, kernel32, ole32 and oleaut32
'            Declares; 32- and 64-bit Office, 64-bit tested)
'
' Description:
'   LoadPictureGDI replaces VBA's LoadPicture: it loads an image file
'   through GDI+ and returns it as an IPicture, so it also reads formats
'   LoadPicture cannot - PNG (with alpha transparency), JPEG, BMP, GIF,
'   TIFF, ICO, WMF and EMF. It returns Nothing on any failure and logs
'   the reason.
'   GetRoundedBitmap draws a rectangle with rounded corners filled with
'   one ARGB colour and returns it as a picture: straight from memory,
'   or, given a SavePath, saved there as a BMP and loaded back with
'   LoadPicture.
'
'   Written from Microsoft's documentation of the GDI+ flat API
'   (learn.microsoft.com/windows/win32/gdiplus/-gdiplus-flatapi-flat)
'   and of OleCreatePictureIndirect.
'
' Usage:
'   Dim pic As stdole.IPicture
'   Set pic = LoadPictureGDI("C:\Images\logo.png")   ' Nothing on failure
'   Set Image1.Picture = GetRoundedBitmap(&HFF0000FF, 120, 40, 8)
'                                       ' opaque blue (ARGB &HAARRGGBB)
'
' Dependencies:
'   - Tools_BitMapPicture: DeleteTempFile
'   - Tools_Log: WriteLog, version 2.14 or later (LogIt; not with
'     NO_TOOLS_LOG = 1, see Conditional compilation)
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
'   v1.6 - 27-01-01
'       * LoadPictureGDI and the code under it rewritten from Microsoft's
'         documentation; the code it came from is no longer in the module.
'         Same parameter and result.
'       * It shares CreatePicture with GetRoundedBitmap, logs one INFO line
'         for a loaded image (was two), and no longer resets a Dir loop its
'         caller is in.
'       * Pictures are declared As stdole.IPicture. In Excel a plain
'         IPicture is Excel's own hidden interface, and a picture passed on
'         As Object crashed Excel.
'   v1.5 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v1.4 - 26-10-23
'       * LogIt passes SourceIsLibrary:=True to WriteLog, so Tools_Log's
'         source filter can leave out this module's INFO entries. Needs
'         Tools_Log 2.14 or later.
'   v1.3 - 26-10-20
'       * LogIt: #If NO_TOOLS_LOG Then Debug.Print #Else WriteLog, with no
'         On Error fallback (WriteLog handles its own errors).
'   v1.2 - 26-10-13
'       * LogIt calls Tools_Log's WriteLog directly, not through
'         Application.Run - which can reach another loaded add-in's WriteLog
'         (Word templates, Excel .xlam). Without Tools_Log, set
'         NO_TOOLS_LOG = 1 (Conditional compilation).
'   v1.1 - 26-10-10
'       * GetRoundedBitmap checks every GDI+ call, logs the first failure
'         and returns Nothing; GDI+ objects and GdiplusShutdown released
'         on every exit (they leaked on errors). Radius over half the
'         Width or Height is clamped with a warning. DeleteAfterLoad
'         also applies when loading fails.
'       * CreatePicture and LoadPictureGDI check their calls, log
'         failures and delete an unowned HBITMAP. New gdi32 DeleteObject
'         Declare.
'       * CYCLOPROPYL_BITMAP renamed PICTYPE_BITMAP (Private); unused
'         GdipClosePathFigure Declares and commented-out code removed.
'   v1.0 - 26-10-08
'       * First library version, with house banner and procedure blocks.
'       * Logs through a private LogIt (Tools_Log optional); LOG_INFO /
'         LOG_WARNING / LOG_ERROR replace the LogLevel enum names.
'       * GetRoundedBitmap: new last parameter DeleteAfterLoad (default
'         True); the SavePath file was always deleted before.
'       * Pre-VBA7 branch: missing Declares added, so the module compiles
'         before VBA7.
'       * CreatePicture returns the picture through an IPicture variable.
'       * PICTDESC: comment that its member names mirror the Windows SDK.
'   Full wording and older entries: ChangeLogs/Tools_GDIPlus.txt (VBA-Utilities repo)
'=======================================================

'-------------------------------------------------------------------------------
' Constants
'-------------------------------------------------------------------------------
Private Const MODULE_NAME As String = "Tools_GDIPlus"

' Log levels, numbered as Tools_Log's LogLevel enum - Tools_Log is
' optional, so its enum names cannot be used here
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' GDI+ (gdiplusenums.h, gdipluspixelformats.h)
Private Const GDIPLUS_OK As Long = 0                     'Status.Ok
Private Const SmoothingModeAntiAlias As Long = 4
Private Const PixelFormat32bppARGB As Long = &H26200A
Private Const CombineModeReplace As Long = 0

' The Status enumeration's names in order, 0 to 21 (gdiplustypes.h)
Private Const STATUS_NAMES As String = "Ok,GenericError,InvalidParameter,OutOfMemory," & _
    "ObjectBusy,InsufficientBuffer,NotImplemented,Win32Error,WrongState,Aborted," & _
    "FileNotFound,ValueOverflow,AccessDenied,UnknownImageFormat,FontFamilyNotFound," & _
    "FontStyleNotFound,NotTrueTypeFont,UnsupportedGdiplusVersion,GdiplusNotInitialized," & _
    "PropertyNotFound,PropertyNotSupported,ProfileNotFound"

' PICTDESC.picType (olectl.h) and IPicture's interface ID
Private Const PICTYPE_BITMAP As Long = 1
Private Const IID_IPICTURE As String = "{7BF80980-BF32-101A-8BBB-00AA00300CAB}"

' GetFileAttributesW (fileapi.h)
Private Const INVALID_FILE_ATTRIBUTES As Long = -1
Private Const FILE_ATTRIBUTE_DIRECTORY As Long = &H10

'-------------------------------------------------------------------------------
' Types and Declares. Member names are the Windows SDK's.
'-------------------------------------------------------------------------------
Private Type guid
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If VBA7 Then
' GdiplusStartup's settings (gdiplusinit.h)
Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

' The picture OleCreatePictureIndirect is asked to make, bitmap form (olectl.h)
Private Type PICTDESC
    cbSizeofstruct As Long
    picType As Long
    hbitmap As LongPtr
    hpal As LongPtr
End Type

' GDI+: session
Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (Token As LongPtr, StartupInput As GdiplusStartupInput, ByVal StartupOutput As LongPtr) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As LongPtr)

' GDI+: bitmaps
Private Declare PtrSafe Function GdipCreateBitmapFromFile Lib "gdiplus" (ByVal FileName As LongPtr, bitmap As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal Width As Long, ByVal Height As Long, ByVal stride As Long, ByVal PixelFormat As Long, ByVal scan0 As LongPtr, bitmap As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As LongPtr, hbmReturn As LongPtr, ByVal background As Long) As Long
Private Declare PtrSafe Function GdipSaveImageToFile Lib "gdiplus" (ByVal Image As LongPtr, ByVal FileName As LongPtr, clsidEncoder As guid, encoderParams As Any) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal Image As LongPtr) As Long

' GDI+: drawing
Private Declare PtrSafe Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal Image As LongPtr, graphics As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteGraphics Lib "gdiplus" (ByVal graphics As LongPtr) As Long
Private Declare PtrSafe Function GdipSetSmoothingMode Lib "gdiplus" (ByVal graphics As LongPtr, ByVal smoothingMode As Long) As Long
Private Declare PtrSafe Function GdipSetClipPath Lib "gdiplus" (ByVal graphics As LongPtr, ByVal Path As LongPtr, ByVal combineMode As Long) As Long
Private Declare PtrSafe Function GdipCreatePath Lib "gdiplus" (ByVal fillMode As Long, Path As LongPtr) As Long
Private Declare PtrSafe Function GdipDeletePath Lib "gdiplus" (ByVal Path As LongPtr) As Long
Private Declare PtrSafe Function GdipAddPathArc Lib "gdiplus" (ByVal Path As LongPtr, ByVal x As Single, ByVal y As Single, ByVal Width As Single, ByVal Height As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long
Private Declare PtrSafe Function GdipCreateSolidFill Lib "gdiplus" (ByVal ARGB As Long, brush As LongPtr) As Long
Private Declare PtrSafe Function GdipDeleteBrush Lib "gdiplus" (ByVal brush As LongPtr) As Long
Private Declare PtrSafe Function GdipFillPath Lib "gdiplus" (ByVal graphics As LongPtr, ByVal brush As LongPtr, ByVal Path As LongPtr) As Long

' OLE, GDI and file system
Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" (lpPictDesc As PICTDESC, riid As guid, ByVal fOwn As Long, lplpvObj As stdole.IPicture) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, pclsid As guid) As Long
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal ho As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
#Else
' GdiplusStartup's settings (gdiplusinit.h)
Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

' The picture OleCreatePictureIndirect is asked to make, bitmap form (olectl.h)
Private Type PICTDESC
    cbSizeofstruct As Long
    picType As Long
    hbitmap As Long
    hpal As Long
End Type

' GDI+: session
Private Declare Function GdiplusStartup Lib "gdiplus" (Token As Long, StartupInput As GdiplusStartupInput, ByVal StartupOutput As Long) As Long
Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)

' GDI+: bitmaps
Private Declare Function GdipCreateBitmapFromFile Lib "gdiplus" (ByVal FileName As Long, bitmap As Long) As Long
Private Declare Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal Width As Long, ByVal Height As Long, ByVal stride As Long, ByVal PixelFormat As Long, ByVal scan0 As Long, bitmap As Long) As Long
Private Declare Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As Long, hbmReturn As Long, ByVal background As Long) As Long
Private Declare Function GdipSaveImageToFile Lib "gdiplus" (ByVal Image As Long, ByVal FileName As Long, clsidEncoder As guid, encoderParams As Any) As Long
Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal Image As Long) As Long

' GDI+: drawing
Private Declare Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal Image As Long, graphics As Long) As Long
Private Declare Function GdipDeleteGraphics Lib "gdiplus" (ByVal graphics As Long) As Long
Private Declare Function GdipSetSmoothingMode Lib "gdiplus" (ByVal graphics As Long, ByVal smoothingMode As Long) As Long
Private Declare Function GdipSetClipPath Lib "gdiplus" (ByVal graphics As Long, ByVal Path As Long, ByVal combineMode As Long) As Long
Private Declare Function GdipCreatePath Lib "gdiplus" (ByVal fillMode As Long, Path As Long) As Long
Private Declare Function GdipDeletePath Lib "gdiplus" (ByVal Path As Long) As Long
Private Declare Function GdipAddPathArc Lib "gdiplus" (ByVal Path As Long, ByVal x As Single, ByVal y As Single, ByVal Width As Single, ByVal Height As Single, ByVal startAngle As Single, ByVal sweepAngle As Single) As Long
Private Declare Function GdipCreateSolidFill Lib "gdiplus" (ByVal ARGB As Long, brush As Long) As Long
Private Declare Function GdipDeleteBrush Lib "gdiplus" (ByVal brush As Long) As Long
Private Declare Function GdipFillPath Lib "gdiplus" (ByVal graphics As Long, ByVal brush As Long, ByVal Path As Long) As Long

' OLE, GDI and file system
Private Declare Function OleCreatePictureIndirect Lib "oleaut32" (lpPictDesc As PICTDESC, riid As guid, ByVal fOwn As Long, lplpvObj As stdole.IPicture) As Long
Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpsz As Long, pclsid As guid) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal ho As Long) As Long
Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
#End If

'=======================================================
' Function: GetRoundedBitmap
' Purpose: Draw a rounded rectangle in one colour and return it as a picture
'
' Description:
'   Starts GDI+, makes a Width x Height 32-bit ARGB bitmap, clips it to
'   a path of four corner arcs of the given radius and fills that path
'   with FillColor; pixels outside the corners stay transparent.
'   A Radius above half the Width or Height is clamped to that, with a
'   warning in the log.
'   With a SavePath the bitmap is saved there as a BMP and loaded back
'   with LoadPicture, and the file is then deleted when DeleteAfterLoad
'   is True (DeleteTempFile only deletes files under %TEMP%). Without
'   one the picture is made from memory through CreatePicture.
'   Every GDI+ call is checked: the first failure, or a run-time error,
'   is logged and the function returns Nothing. Whatever was created -
'   brush, path, graphics, bitmap, the GDI+ session - is released on
'   every exit path.
'
' Parameters:
'   FillColor       - fill colour as ARGB (&HAARRGGBB; &HFF... is
'                     opaque). Required.
'   Width           - bitmap width in pixels. Optional, default 64.
'   Height          - bitmap height in pixels. Optional, default 64.
'   Radius          - corner radius in pixels; at most half of Width and
'                     of Height (clamped). Optional, default 10.
'   SavePath        - BMP file to save the bitmap to and load it from.
'                     Optional, default "" (build it in memory).
'   DeleteAfterLoad - delete the file at SavePath once it is loaded.
'                     Optional, default True.
'
' Returns:
'   Object - the picture (StdPicture), or Nothing on failure (logged)
'
' Usage:
'   Set Image1.Picture = GetRoundedBitmap(&HFF0000FF, 120, 40, 8)
'   Set pic = GetRoundedBitmap(&HFF00FF00, 64, 64, 10, sPath, False)
'=======================================================
Public Function GetRoundedBitmap(ByVal FillColor As Long, _
                Optional ByVal Width As Long = 64, _
                Optional ByVal Height As Long = 64, _
                Optional ByVal Radius As Single = 10, _
                Optional ByVal SavePath As String = "", _
                Optional ByVal DeleteAfterLoad As Boolean = True) As Object
    Const PROC_NAME As String = "GetRoundedBitmap"

    #If VBA7 Then
    Dim Token As LongPtr
    Dim hBitmap As LongPtr, HGraphics As LongPtr, HPath As LongPtr
    Dim hBrush As LongPtr
    #Else
    Dim Token As Long
    Dim hBitmap As Long, HGraphics As Long, HPath As Long
    Dim hBrush As Long
    #End If
    Dim GpInput As GdiplusStartupInput
    Dim TClsid As guid
    Dim LResult As Long
    Dim CallName As String      ' the API call being made, for the log
    Dim MaxRadius As Single
    Dim FileSaved As Boolean
    Dim d As Single

    On Error GoTo ErrorHandler

    ' 0. A corner radius above half the width or height would overlap
    '    the arcs: clamp it
    MaxRadius = Width / 2
    If Height / 2 < MaxRadius Then MaxRadius = Height / 2
    If Radius > MaxRadius Then
        LogIt LOG_WARNING, PROC_NAME, "Radius " & Radius & " is more than half of " & _
            Width & " x " & Height & " - using " & MaxRadius
        Radius = MaxRadius
    End If
    d = Radius * 2

    ' 1. Start GDI+
    GpInput.GdiplusVersion = 1
    CallName = "GdiplusStartup"
    LResult = GdiplusStartup(Token, GpInput, 0)
    If LResult <> GDIPLUS_OK Then
        Token = 0
        GoTo GdiFailed
    End If

    ' 2. Create blank 32-bit ARGB bitmap in memory
    CallName = "GdipCreateBitmapFromScan0"
    LResult = GdipCreateBitmapFromScan0(Width, Height, 0, PixelFormat32bppARGB, 0, hBitmap)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    CallName = "GdipGetImageGraphicsContext"
    LResult = GdipGetImageGraphicsContext(hBitmap, HGraphics)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    CallName = "GdipSetSmoothingMode"
    LResult = GdipSetSmoothingMode(HGraphics, SmoothingModeAntiAlias)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed

    ' 3. Define Rounded Path
    CallName = "GdipCreatePath"
    LResult = GdipCreatePath(0, HPath)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    CallName = "GdipAddPathArc"
    LResult = GdipAddPathArc(HPath, 0, 0, d, d, 180, 90)                ' Top-Left
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    LResult = GdipAddPathArc(HPath, Width - d, 0, d, d, 270, 90)        ' Top-Right
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    LResult = GdipAddPathArc(HPath, Width - d, Height - d, d, d, 0, 90) ' Bottom-Right
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    LResult = GdipAddPathArc(HPath, 0, Height - d, d, d, 90, 90)        ' Bottom-Left
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed

    ' 4. Set Clipping (This "rounds" anything drawn hereafter)
    CallName = "GdipSetClipPath"
    LResult = GdipSetClipPath(HGraphics, HPath, CombineModeReplace)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed

    ' 5. Fill the rounded path with a solid brush. GDI+ colours are ARGB
    '    (&HAARRGGBB): &HFFFF0000 is opaque red.
    CallName = "GdipCreateSolidFill"
    LResult = GdipCreateSolidFill(FillColor, hBrush)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed
    CallName = "GdipFillPath"
    LResult = GdipFillPath(HGraphics, hBrush, HPath)
    If LResult <> GDIPLUS_OK Then GoTo GdiFailed

    If SavePath <> "" Then
        ' 6. Option A: Save to File
        CallName = "CLSIDFromString"
        LResult = CLSIDFromString(StrPtr("{557CF400-1A04-11D3-9A73-0000F81EF32E}"), TClsid) ' BMP Encoder
        If LResult <> 0 Then
            LogIt LOG_ERROR, PROC_NAME, "CLSIDFromString failed. HRESULT: " & Hex$(LResult)
            GoTo CleanUp
        End If
        CallName = "GdipSaveImageToFile"
        LResult = GdipSaveImageToFile(hBitmap, StrPtr(SavePath), TClsid, ByVal 0&)
        If LResult <> GDIPLUS_OK Then GoTo GdiFailed
        FileSaved = True
        CallName = "LoadPicture"
        Set GetRoundedBitmap = LoadPicture(SavePath)
    Else
        ' 6. Option B: Convert to VBA Picture (for UserForm)
        CallName = "CreatePicture"
        Set GetRoundedBitmap = CreatePicture(hBitmap)     ' logs its own failure
    End If

CleanUp:
    ' 7. Cleanup - every exit comes through here
    On Error Resume Next
    If FileSaved And DeleteAfterLoad Then DeleteTempFile SavePath
    If hBrush <> 0 Then GdipDeleteBrush hBrush
    If HPath <> 0 Then GdipDeletePath HPath
    If HGraphics <> 0 Then GdipDeleteGraphics HGraphics
    If hBitmap <> 0 Then GdipDisposeImage hBitmap
    If Token <> 0 Then GdiplusShutdown Token
    Exit Function

GdiFailed:
    LogIt LOG_ERROR, PROC_NAME, CallName & " failed. Status: " & GdiStatusText(LResult)
    Set GetRoundedBitmap = Nothing
    GoTo CleanUp

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & " in " & CallName & ": " & Err.Description
    Set GetRoundedBitmap = Nothing
    Resume CleanUp
End Function

'=======================================================
' Function: LoadPictureGDI
' Purpose: Load an image file through GDI+ and return it as an IPicture
'
' Description:
'   Reads the formats GDI+ decodes: BMP, GIF, JPEG, PNG (its alpha
'   channel is kept in the bitmap), TIFF, ICO, WMF and EMF. One GDI+
'   session is opened for the call; the image and the session are
'   released on every exit path. The file is not locked afterwards.
'   Returns Nothing on any failure; the reason is logged.
'
' Parameters:
'   SFilename - full path of the image file. Required.
'
' Returns:
'   IPicture - the loaded image, or Nothing on failure
'
' Usage:
'   Set pic = LoadPictureGDI("C:\Images\logo.png")
'   If Not pic Is Nothing Then Set Image1.Picture = pic
'=======================================================
Public Function LoadPictureGDI(ByVal SFilename As String) As stdole.IPicture
    Const PROC_NAME As String = "LoadPictureGDI"

    #If VBA7 Then
    Dim Token As LongPtr, HImage As LongPtr
    #Else
    Dim Token As Long, HImage As Long
    #End If
    Dim GpInput As GdiplusStartupInput
    Dim Status As Long
    Dim CallName As String      ' the API call being made, for the log

    On Error GoTo ErrorHandler

    If Not IsExistingFile(SFilename) Then
        LogIt LOG_ERROR, PROC_NAME, "No such file: """ & SFilename & """"
        Exit Function
    End If

    GpInput.GdiplusVersion = 1
    CallName = "GdiplusStartup"
    Status = GdiplusStartup(Token, GpInput, 0)
    If Status = GDIPLUS_OK Then
        CallName = "GdipCreateBitmapFromFile"
        Status = GdipCreateBitmapFromFile(StrPtr(SFilename), HImage)
    Else
        Token = 0
    End If

    If Status = GDIPLUS_OK Then
        CallName = "CreatePicture"
        Set LoadPictureGDI = CreatePicture(HImage)      ' logs its own failure
        If Not LoadPictureGDI Is Nothing Then LogIt LOG_INFO, PROC_NAME, "Loaded " & SFilename
    Else
        LogIt LOG_ERROR, PROC_NAME, CallName & " failed (" & GdiStatusText(Status) & "): " & SFilename
    End If

CleanUp:
    On Error Resume Next
    If HImage <> 0 Then GdipDisposeImage HImage
    If Token <> 0 Then GdiplusShutdown Token
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & " in " & CallName & ": " & Err.Description
    Set LoadPictureGDI = Nothing
    Resume CleanUp
End Function

'=======================================================
' Function: IsExistingFile
' Purpose: Tell whether a path names a file that exists
'
' Description:
'   Asks Windows for the path's attributes, so names VBA's Dir cannot
'   spell in the ANSI code page are found too, and a Dir loop the caller
'   is running is left alone.
'
' Parameters:
'   FilePath - the path to look at. Required.
'
' Returns:
'   Boolean - True for a file; False for a folder, "" or nothing there
'
' Usage:
'   If Not IsExistingFile(SFilename) Then Exit Function
'=======================================================
Private Function IsExistingFile(ByVal FilePath As String) As Boolean
    Dim Attributes As Long

    If LenB(FilePath) = 0 Then Exit Function
    Attributes = GetFileAttributesW(StrPtr(FilePath))
    If Attributes = INVALID_FILE_ATTRIBUTES Then Exit Function
    IsExistingFile = ((Attributes And FILE_ATTRIBUTE_DIRECTORY) = 0)
End Function

'=======================================================
' Function: CreatePicture
' Purpose: Turn a GDI+ bitmap into a VBA picture
'
' Description:
'   Copies the GDI+ bitmap to a GDI HBITMAP and has
'   OleCreatePictureIndirect wrap that in an IPicture, which owns the
'   HBITMAP and frees it when released. The GDI+ bitmap stays the
'   caller's to dispose of. Used by LoadPictureGDI and GetRoundedBitmap.
'   A failure is logged and returns Nothing, and an HBITMAP that no
'   picture took over is deleted.
'
' Parameters:
'   HImage - handle of the GDI+ bitmap. Required.
'
' Returns:
'   IPicture - the picture, or Nothing on failure
'
' Usage:
'   Set GetRoundedBitmap = CreatePicture(hBitmap)
'=======================================================
#If VBA7 Then
Private Function CreatePicture(ByVal HImage As LongPtr) As stdole.IPicture
    Dim hbmReturn As LongPtr
#Else
Private Function CreatePicture(ByVal HImage As Long) As stdole.IPicture
    Dim hbmReturn As Long
#End If
    Const PROC_NAME As String = "CreatePicture"
    Dim Desc As PICTDESC
    Dim InterfaceId As guid
    Dim Pic As stdole.IPicture
    Dim Result As Long

    On Error GoTo ErrorHandler

    Result = GdipCreateHBITMAPFromBitmap(HImage, hbmReturn, 0)
    If Result <> GDIPLUS_OK Then
        LogIt LOG_ERROR, PROC_NAME, "GdipCreateHBITMAPFromBitmap failed: " & GdiStatusText(Result)
        hbmReturn = 0
        Exit Function
    End If

    Desc.cbSizeofstruct = LenB(Desc)
    Desc.picType = PICTYPE_BITMAP
    Desc.hbitmap = hbmReturn
    Result = CLSIDFromString(StrPtr(IID_IPICTURE), InterfaceId)
    If Result = 0 Then Result = OleCreatePictureIndirect(Desc, InterfaceId, 1, Pic)
    If Result = 0 Then
        hbmReturn = 0           ' the picture owns the HBITMAP now
        Set CreatePicture = Pic
    Else
        LogIt LOG_ERROR, PROC_NAME, "No picture made from the bitmap, HRESULT &H" & Hex$(Result)
    End If

CleanUp:
    On Error Resume Next
    If hbmReturn <> 0 Then DeleteObject hbmReturn
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    Set CreatePicture = Nothing
    Resume CleanUp
End Function

'=======================================================
' Function: GdiStatusText
' Purpose: Name a GDI+ status code for the log
'
' Parameters:
'   Status - the value a GDI+ call returned. Required.
'
' Returns:
'   String - the code and its name in the Status enumeration, such as
'            "2 InvalidParameter"; the code alone when it has none
'
' Usage:
'   LogIt LOG_ERROR, PROC_NAME, "Status: " & GdiStatusText(LResult)
'=======================================================
Private Function GdiStatusText(ByVal Status As Long) As String
    Dim Names() As String

    Names = Split(STATUS_NAMES, ",")
    GdiStatusText = CStr(Status)
    If Status >= 0 And Status <= UBound(Names) Then GdiStatusText = Status & " " & Names(Status)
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
