Attribute VB_Name = "Tools_ColorPicker"
Option Explicit

'=======================================================
' Module: Tools_ColorPicker
' Library: VBA-Utilities
' Purpose: Show the Windows color dialog and return the chosen color
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.1
' Platforms: Windows (ChooseColorW from comdlg32.dll; 32- and 64-bit Office,
'            64-bit tested)
'
' Description:
'   PickColor opens the standard Windows "Color" dialog over the active
'   Office window, with its custom colors panel open and a given color
'   selected, and returns the color the user settles on, or Empty. The
'   16 custom colors start white and are remembered from one call to the
'   next, until the project is reset or closed.
'
'   Written from Microsoft's documentation of the function and its
'   structure (learn.microsoft.com/windows/win32/api/commdlg/
'   ns-commdlg-choosecolorw-r1).
'
' Usage:
'   Dim c As Variant
'   c = PickColor(Range("A1").Interior.Color)
'   If Not IsEmpty(c) Then Range("A1").Interior.Color = c
'
' Module Variables:
'   mPalette      - the dialog's 16 custom colors, kept between calls
'   mPaletteReady - True once mPalette has been filled with white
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
' Change Log:
'   v2.1 - 27-01-01
'       * Rewritten from Microsoft's documentation of ChooseColorW; no code
'         from the earlier versions' sources is left. PickColor's
'         parameter, results and dialog are unchanged.
'   v2.0 - 26-11-23
'       * Promoted from Pending. PickColor returns a Long (was a LongLong in
'         64-bit Office); OriginalColor is ByVal As Long (was a Variant).
'       * CHOOSECOLOR declared with its real field types and sized with
'         LenB; the 32-bit branch declares the name it calls (was unused).
'       * The dialog is owned by the active Office window (was no owner).
'       * Custom colors are kept between calls (were reset to black).
'       * A dialog that fails to open is logged (LogIt, Tools_Log).
'   v1.1 - 26-10-21
'       * Author line: Adam Bukovinszki and Dietrich Baumgarten (Stack Overflow, CC BY-SA 4.0)
'   v1.0 - 26-10-20
'       * Original version, from Modules.xlsb (was modColorSelector); house documentation added
'   Full wording and older entries: ChangeLogs/Tools_ColorPicker.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' DECLARES
'=======================================================
#If VBA7 Then
' CHOOSECOLORW (commdlg.h); member names are the Windows SDK's. Its size
' is LenB: 72 in 64-bit Office, where VBA pads it as Windows does, and 36
' in 32-bit Office.
Private Type CHOOSECOLORW_T
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    rgbResult As Long
    lpCustColors As LongPtr
    Flags As Long
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
End Type
Private Declare PtrSafe Function ChooseColorW Lib "comdlg32" (lpcc As CHOOSECOLORW_T) As Long
Private Declare PtrSafe Function CommDlgExtendedError Lib "comdlg32" () As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
#Else
' CHOOSECOLORW (commdlg.h); member names are the Windows SDK's. Its size
' is LenB: 72 in 64-bit Office, where VBA pads it as Windows does, and 36
' in 32-bit Office.
Private Type CHOOSECOLORW_T
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As Long
    Flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
End Type
Private Declare Function ChooseColorW Lib "comdlg32" (lpcc As CHOOSECOLORW_T) As Long
Private Declare Function CommDlgExtendedError Lib "comdlg32" () As Long
Private Declare Function GetActiveWindow Lib "user32" () As Long
#End If

'=======================================================
' CONSTANTS
'=======================================================
Private Const MODULE_NAME As String = "Tools_ColorPicker"

' Tools_Log levels (LogLevel), as Longs so the module compiles without Tools_Log
Private Const LOG_INFO As Long = 1       'LogLevel.llInfo
Private Const LOG_WARNING As Long = 2    'LogLevel.llWarning
Private Const LOG_ERROR As Long = 3      'LogLevel.llError

' CHOOSECOLORW.Flags
Private Const CC_RGBINIT As Long = &H1      ' select rgbResult when it opens
Private Const CC_FULLOPEN As Long = &H2     ' with the custom colors panel
Private Const CC_ANYCOLOR As Long = &H100   ' all available basic colors

Private Const PALETTE_SIZE As Long = 16     ' fixed by the API

'=======================================================
' MODULE VARIABLES
'=======================================================
Private mPalette(1 To PALETTE_SIZE) As Long
Private mPaletteReady As Boolean

'=======================================================
' Function: PickColor
' Purpose: Let the user choose a color in the Windows color dialog
'
' Description:
'   The dialog is modal to the window the macro runs from, so this is
'   not for unattended runs. Cancel is a normal answer and is not
'   logged. A dialog Windows could not open is logged as an error.
'
' Parameters:
'   OriginalColor - the color selected when the dialog opens, an RGB
'                   Long (&H00BBGGRR). Default vbBlue.
'
' Returns:
'   Variant - the chosen color as a Long, or Empty when cancelled or
'             when the dialog could not open
'
' Usage:
'   c = PickColor(vbRed)
'   If Not IsEmpty(c) Then Shape.Fill.ForeColor.RGB = c
'=======================================================
'@EntryPoint
Public Function PickColor(Optional ByVal OriginalColor As Long = vbBlue) As Variant
    Const PROC_NAME As String = "PickColor"
    Dim Request As CHOOSECOLORW_T
    Dim Reason As Long

    On Error GoTo ErrorHandler

    PreparePalette
    Request.lStructSize = LenB(Request)
    Request.hwndOwner = GetActiveWindow()
    Request.lpCustColors = VarPtr(mPalette(1))
    Request.rgbResult = OriginalColor
    Request.Flags = CC_RGBINIT + CC_FULLOPEN + CC_ANYCOLOR

    If ChooseColorW(Request) = 0 Then
        ' 0 is Cancel as well as failure; only a failure leaves a code
        Reason = CommDlgExtendedError()
        If Reason <> 0 Then LogIt LOG_ERROR, PROC_NAME, "The color dialog did not open, code &H" & Hex$(Reason)
        Exit Function
    End If
    PickColor = Request.rgbResult
    Exit Function

ErrorHandler:
    LogIt LOG_ERROR, PROC_NAME, "Error " & Err.Number & ": " & Err.Description
    PickColor = Empty
End Function

'=======================================================
' Sub: PreparePalette
' Purpose: Fill the custom colors with white, the first time only
'
' Usage:
'   PreparePalette      ' before mPalette is handed to the dialog
'=======================================================
Private Sub PreparePalette()
    Dim i As Long

    If mPaletteReady Then Exit Sub
    For i = LBound(mPalette) To UBound(mPalette)
        mPalette(i) = vbWhite
    Next i
    mPaletteReady = True
End Sub

'=======================================================
' Sub: LogIt
' Purpose: Log through Tools_Log's WriteLog when the project has it
'
' Description:
'   Calls Tools_Log's WriteLog directly - a call the compiler binds in
'   this project, so a WriteLog in another loaded add-in (a Word template
'   in STARTUP, an Excel .xlam) can never answer it, as one reached
'   through Application.Run could. A project without Tools_Log defines
'   NO_TOOLS_LOG = 1 (see Conditional compilation in the banner) and the
'   entries go to the Immediate window (Debug.Print). There is no error
'   trap: WriteLog handles its own errors.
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
