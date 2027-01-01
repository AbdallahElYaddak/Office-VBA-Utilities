Attribute VB_Name = "Tools_MoveCursor"
Option Explicit

'=======================================================
' Module: Tools_MoveCursor
' Library: VBA-Utilities
' Purpose: Move the mouse pointer to a screen position
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.1
' Platforms: Windows (user32 SetCursorPos; the scaling factor comes from
'            Tools_MonitorInfo, Windows only)
'
' Description:
'   MoveCursor multiplies the coordinates by the display scaling factor
'   of the active window's monitor (Tools_MonitorInfo.GetScalingFactor,
'   1 at 96 DPI / 100 %) and passes them to SetCursorPos, so a position
'   worked out in 96-DPI pixels lands in the same place on a scaled
'   display. Callers typically convert a UserForm's points to such
'   pixels by dividing by 0.75.
'
' Usage:
'   MoveCursor 400, 300                      ' 96-DPI pixels
'   ok = MoveCursor((Me.Left + btn.Left) / 0.75, (Me.Top + btn.Top) / 0.75)
'
' Dependencies:
'   - Tools_MonitorInfo: GetScalingFactor
'   - Host: Any
'
' Change Log:
'   v1.1 - 26-10-10
'       * V1: the PtrSafe SetCursorPos Declare returns Long (the API's
'         BOOL), not LongPtr. MoveCursor takes x and y ByVal. The
'         rounding of the scaled coordinates is unchanged.
'       * MoveCursor's block: with no window GetScalingFactor now returns
'         1 (no scaling), not 0 - the pointer no longer jumps to 0,0.
'   v1.0 - 26-10-08
'       * Original version, documented: house banner and procedure
'         block. No code changed.
'   Full wording and older entries: ChangeLogs/Tools_MoveCursor.txt (VBA-Utilities repo)
'=======================================================

#If Win64 Then
    Private Declare PtrSafe Function SetCursorPos Lib "user32.dll" (ByVal x As Long, ByVal y As Long) As Long
#Else
    Private Declare Function SetCursorPos Lib "user32.dll" (ByVal x As Long, ByVal y As Long) As Long
#End If

'=======================================================
' Function: MoveCursor
' Purpose: Move the mouse pointer to a position given in 96-DPI pixels
'
' Description:
'   Scales x and y by GetScalingFactor and calls SetCursorPos. When
'   GetScalingFactor finds no window it returns 1 (Tools_MonitorInfo
'   1.1), so the coordinates are used unscaled.
'
' Parameters:
'   x - horizontal position in 96-DPI pixels from the left of the primary
'       screen. Required.
'   y - vertical position in 96-DPI pixels from the top of the primary
'       screen. Required.
'
' Returns:
'   Boolean - True when SetCursorPos succeeded
'
' Usage:
'   MoveCursor 400, 300
'   If Not MoveCursor(x, y) Then Debug.Print "pointer not moved"
'=======================================================
Public Function MoveCursor(ByVal x As Long, ByVal y As Long) As Boolean
    Dim ScaleFactor As Double
    ScaleFactor = GetScalingFactor
    MoveCursor = CBool(SetCursorPos(x * ScaleFactor, y * ScaleFactor))
End Function
