VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Rect"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: Rect
' Library: VBA-Utilities
' Purpose: A rectangle: edges, size and centre, as Single properties
' Author: Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078)
'         Latest version: https://github.com/AbdallahElYaddak/Office-VBA-Utilities
' Version: 1.0
' Platforms: Windows, Mac (untested)
'
' Description:
'   A plain value holder: Top, Left, Right, Bottom, Height, Width, HCenter
'   and VCenter, each a read/write Single. Nothing is derived - the caller
'   sets Height, Width and the centres itself (Tools_RibbonLocate does).
'   Left, Right and Width are VBA reserved words (the Left and Right
'   functions, the Width statement). They are the class's established
'   public interface and must not be renamed; never reuse them as a new
'   identifier.
'
' Usage:
'   Dim R As New Rect
'   R.Left = 10: R.Right = 110: R.Top = 20: R.Bottom = 70
'   R.Width = R.Right - R.Left: R.Height = R.Bottom - R.Top
'   R.HCenter = R.Left + R.Width / 2: R.VCenter = R.Top + R.Height / 2
'
' Module Variables:
'   mTop, mLeft, mRight, mBottom - the edges
'   mHeight, mWidth              - the size
'   mHCenter, mVCenter           - the centre
'
' Dependencies:
'   None
'   - Host: Any
'
' Change Log:
'   v1.0 - 26-10-08
'       * Original code, now documented
'       * Comment that Left, Right and Width are VBA reserved words kept
'         as the established public interface - not to be renamed, not to
'         be reused. No code changed.
'   Full wording and older entries: ChangeLogs/Rect.txt (VBA-Utilities repo)
'=======================================================

Private mTop As Single
Private mLeft As Single
Private mRight As Single
Private mBottom As Single
Private mHeight As Single
Private mHCenter As Single
Private mVCenter As Single
Private mWidth As Single


'=======================================================
' Property Get: Top
' Purpose: Read the top edge
'
' Returns:
'   Single - the top edge
'
' Usage:
'   x = R.Top
'=======================================================
Public Property Get Top() As Single
    Top = mTop
End Property

'=======================================================
' Property Get: Left
' Purpose: Read the left edge
'
' Note: Left is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Returns:
'   Single - the left edge
'
' Usage:
'   x = R.Left
'=======================================================
Public Property Get Left() As Single
    Left = mLeft
End Property

'=======================================================
' Property Get: Right
' Purpose: Read the right edge
'
' Note: Right is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Returns:
'   Single - the right edge
'
' Usage:
'   x = R.Right
'=======================================================
Public Property Get Right() As Single
    Right = mRight
End Property

'=======================================================
' Property Get: Bottom
' Purpose: Read the bottom edge
'
' Returns:
'   Single - the bottom edge
'
' Usage:
'   x = R.Bottom
'=======================================================
Public Property Get Bottom() As Single
    Bottom = mBottom
End Property

'=======================================================
' Property Get: Height
' Purpose: Read the height
'
' Returns:
'   Single - the height
'
' Usage:
'   x = R.Height
'=======================================================
Public Property Get Height() As Single
    Height = mHeight
End Property

'=======================================================
' Property Get: HCenter
' Purpose: Read the horizontal centre
'
' Returns:
'   Single - the horizontal centre
'
' Usage:
'   x = R.HCenter
'=======================================================
Public Property Get HCenter() As Single
    HCenter = mHCenter
End Property

'=======================================================
' Property Get: VCenter
' Purpose: Read the vertical centre
'
' Returns:
'   Single - the vertical centre
'
' Usage:
'   x = R.VCenter
'=======================================================
Public Property Get VCenter() As Single
    VCenter = mVCenter
End Property

'=======================================================
' Property Get: Width
' Purpose: Read the width
'
' Note: Width is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Returns:
'   Single - the width
'
' Usage:
'   x = R.Width
'=======================================================
Public Property Get Width() As Single
    Width = mWidth
End Property

'=======================================================
' Property Let: Width
' Purpose: Set the width
'
' Note: Width is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Parameters:
'   NewValue - the width. Required.
'
' Usage:
'   R.Width = 10
'=======================================================
Public Property Let Width(ByVal NewValue As Single)
    mWidth = NewValue
End Property

'=======================================================
' Property Let: VCenter
' Purpose: Set the vertical centre
'
' Parameters:
'   NewValue - the vertical centre. Required.
'
' Usage:
'   R.VCenter = 10
'=======================================================
Public Property Let VCenter(ByVal NewValue As Single)
    mVCenter = NewValue
End Property

'=======================================================
' Property Let: HCenter
' Purpose: Set the horizontal centre
'
' Parameters:
'   NewValue - the horizontal centre. Required.
'
' Usage:
'   R.HCenter = 10
'=======================================================
Public Property Let HCenter(ByVal NewValue As Single)
    mHCenter = NewValue
End Property

'=======================================================
' Property Let: Height
' Purpose: Set the height
'
' Parameters:
'   NewValue - the height. Required.
'
' Usage:
'   R.Height = 10
'=======================================================
Public Property Let Height(ByVal NewValue As Single)
    mHeight = NewValue
End Property

'=======================================================
' Property Let: Bottom
' Purpose: Set the bottom edge
'
' Parameters:
'   NewValue - the bottom edge. Required.
'
' Usage:
'   R.Bottom = 10
'=======================================================
Public Property Let Bottom(ByVal NewValue As Single)
    mBottom = NewValue
End Property

'=======================================================
' Property Let: Right
' Purpose: Set the right edge
'
' Note: Right is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Parameters:
'   NewValue - the right edge. Required.
'
' Usage:
'   R.Right = 10
'=======================================================
Public Property Let Right(ByVal NewValue As Single)
    mRight = NewValue
End Property

'=======================================================
' Property Let: Left
' Purpose: Set the left edge
'
' Note: Left is a VBA reserved word, kept as the public interface;
'   do not rename it or reuse it (see the banner).
'
' Parameters:
'   NewValue - the left edge. Required.
'
' Usage:
'   R.Left = 10
'=======================================================
Public Property Let Left(ByVal NewValue As Single)
    mLeft = NewValue
End Property

'=======================================================
' Property Let: Top
' Purpose: Set the top edge
'
' Parameters:
'   NewValue - the top edge. Required.
'
' Usage:
'   R.Top = 10
'=======================================================
Public Property Let Top(ByVal NewValue As Single)
    mTop = NewValue
End Property
