Attribute VB_Name = "UserForm_MsgBox"
Option Explicit

'=======================================================
' Module: UserForm_MsgBox
' Library: VBA-Utilities
' Purpose: Custom message box style definitions (NewMsgBoxStyle enum)
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 2.4
' Platforms: Windows, Mac (an enum only; frmMsgBox itself is Windows)
'
' Description:
'   Defines the NewMsgBoxStyle enum: the icon styles a custom message
'   box can ask for. frmMsgBox.Display takes one as its MsgType
'   argument; this module holds the type only and has no procedures.
'
'   The styles use bit flag values to allow for potential
'   future combinations of multiple styles.
'
' Usage:
'   frmMsgBox.Display "Operation completed", , SuccessIcon, "Success"
'   frmMsgBox.Display "Warning message", , ExclamationIcon, "Warning"
'   frmMsgBox.Display "Critical error", , CriticalIcon, "Error"
'
' Dependencies:
'   - Host: Any
'   (Uses no other component. Used by frmMsgBox, whose Display takes a
'   NewMsgBoxStyle; ship the two together with ButtonsEvents.)
'
' Change Log:
'   v2.4 - 26-10-24
'       * Declared names in ProperCase, one-letter names in lower case (house
'         rule); letter case only, no code change.
'   v2.3 - 26-09-27
'       * Every member takes an Icon suffix (Document -> DocumentIcon,
'         None -> NoIcon; ZoomIcon unchanged). Callers must change
'         (frmMsgBox 2.4 does).
'   v2.2 - 26-09-27
'       * Platforms line added to the banner. No code changed.
'   v2.1 - 26-09-24
'       * Docs only: house banner; the enum block lists every member. No
'         code changed.
'   v2.0 - Nov 2025
'       * Added comprehensive module documentation
'       * Added detailed enum documentation
'       * Clarified bit flag usage
'   v1.0 - Original version
'   Full wording and older entries: ChangeLogs/UserForm_MsgBox.txt (VBA-Utilities repo)
'=======================================================

'=======================================================
' Enum: NewMsgBoxStyle
' Purpose: Define visual styles for custom message boxes
'
' Description:
'   Enumeration of icon styles available for custom
'   message boxes. Each value represents a different
'   visual indicator to communicate message type to users.
'
' Values:
'   NoIcon          - Default style with no special icon
'   SuccessIcon     - Green checkmark icon indicating successful operation
'   ExclamationIcon - Yellow warning triangle for attention-needed messages
'   CriticalIcon    - Red X icon for critical errors or failures
'   InformationIcon - Blue information icon for general notifications
'   QuestionIcon    - Question mark icon for user decision prompts
'   ZoomIcon        - Zoom meeting icon for Zoom-related operations
'   CheckedIcon     - Checked (tick) icon
'   DocumentIcon    - Document icon
'   PeopleIcon      - People (group) icon
'   PersonIcon      - Single person icon
'   UpFailIcon      - Upload failed icon
'   UpSuccessIcon   - Upload succeeded icon
'   SaveIcon        - Save icon
'
' Implementation Note:
'   Values use powers of 2 (bit flags) to enable future
'   functionality for combining multiple styles if needed.
'   Current implementation uses single values only.
'
' Examples:
'   ' Success message
'   frmMsgBox.Display "Document saved successfully", , SuccessIcon, "Save Complete"
'
'   ' Warning message
'   frmMsgBox.Display "Some changes may be lost", , ExclamationIcon, "Warning"
'
'   ' Error message
'   frmMsgBox.Display "Failed to connect to server", , CriticalIcon, "Connection Error"
'
'   ' Information message
'   frmMsgBox.Display "Process will take a few minutes", , InformationIcon, "Please Wait"
'=======================================================
Public Enum NewMsgBoxStyle
    NoIcon = 0          ' Default - no special icon displayed
    SuccessIcon = 1     ' 2^0 - Green checkmark for success
    ExclamationIcon = 2 ' 2^1 - Yellow warning triangle
    CriticalIcon = 4    ' 2^2 - Red X for critical errors
    InformationIcon = 8 ' 2^3 - Blue info icon
    QuestionIcon = 16   ' 2^4 - Question mark for prompts
    ZoomIcon = 32       ' 2^5 - Zoom integration icon
    CheckedIcon = 64    ' 2^6 - Checked icon
    DocumentIcon = 128  ' 2^7 - Document icon
    PeopleIcon = 256    ' 2^8 - People icon
    PersonIcon = 512    ' 2^9 - Person icon
    UpFailIcon = 1024   ' 2^10 - Upload Failed icon
    UpSuccessIcon = 2048 ' 2^11 - Upload succeeded icon
    SaveIcon = 4096     ' 2^12 - Save icon
End Enum

'=======================================================
' END OF MODULE
'=======================================================
