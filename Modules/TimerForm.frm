VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} TimerForm
   Caption         =   "TimerForm"
   ClientHeight    =   930
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   1800
   OleObjectBlob   =   "TimerForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "TimerForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'=======================================================
' Module: TimerForm
' Library: VBA-Utilities
' Purpose: Hidden form whose Frame window owns a SafeTimer's timer
' Author: Cristian Buse, VBA-SafeTimer (https://github.com/cristianbuse/VBA-SafeTimer),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/cristianbuse/VBA-SafeTimer)
' Version: 1.2
' Platforms: Windows, Mac (untested; on a Mac SafeTimer never starts a timer)
'
' Description:
'   Never shown. Each SafeTimer holds one instance (As New) and adds a
'   Frame to it; the Frame's window handle owns the Windows timer, so
'   releasing the form destroys the window and Windows kills the timer.
'   No code of its own.
'
' Dependencies:
'   - Reference: Microsoft Forms 2.0 Object Library (the form itself)
'   - Host: Any
'
' Third-party license (MIT):
'   Copyright (c) 2025 Cristian Buse (VBA-SafeTimer)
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
'   v1.2 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.1 - 26-10-24
'       * Option Explicit. House documentation: banner.
'   v1.0 - 25-09-24
'       * Original form (Cristian Buse, VBA-SafeTimer).
'   Full wording and older entries: ChangeLogs/TimerForm.txt (VBA-Utilities repo)
'=======================================================
