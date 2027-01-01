Attribute VB_Name = "Tools_SafeTimerProc"
Option Explicit

'=======================================================
' Module: Tools_SafeTimerProc
' Library: VBA-Utilities
' Purpose: Build the machine-code entry point that sends Windows timer ticks to SafeTimer
' Author: Cristian Buse, VBA-SafeTimer (https://github.com/cristianbuse/VBA-SafeTimer),
'         original code
'         Abdallah Ali (https://www.upwork.com/freelancers/~01634a33519e319078),
'         documentation and edits
' License: MIT (https://github.com/cristianbuse/VBA-SafeTimer)
' Version: 1.3
' Platforms: Windows (x86 and x64; on a Mac it compiles and SafeTimer never
'            calls it)
'
' Description:
'   GetTimerProc returns the address SafeTimer hands to SetTimer. It is
'   the address of the empty Sub EntryPoint: VBA's own entry stub for a
'   procedure, which skips the call while the project is in break mode
'   (EBMode = 2). The stub's jump target (EntryPoint+55 on x64,
'   EntryPoint+22 on x86) is rewritten to the body of the empty Sub
'   DummyASM, which is overwritten once with a few bytes of machine code:
'   they take the timer id Windows passes back (ObjPtr of the SafeTimer)
'   as the object and call its method-table slot 8, SafeTimer.TimerProc.
'   Memory is read and written through a fake SAFEARRAY (PointerAccessor,
'   MemLongPtr), with no CopyMemory and no VirtualAlloc: VBA owns that
'   memory and has made it executable.
'
'   Slot 8 is SafeTimer.TimerProc only while SafeTimer keeps its shape:
'   see WARNING in SafeTimer's banner.
'
' Usage:
'   ' Called by SafeTimer.StartTimer only:
'   SetTimer hWnd, ObjPtr(Me), uElapse, GetTimerProc(Me)
'
' Dependencies:
'   - SafeTimer: the class type GetTimerProc takes, and its method-table
'     slot 8 (TimerProc)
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
'   v1.3 - 27-01-01
'       * The MIT notice of the third-party code is in the header. No code
'         changed.
'   v1.2 - 26-11-10
'       * Renamed from LibTimers (house prefix Tools_). No code change.
'       * Files holding LibTimers take this module in its place on update
'         (manifest alias).
'   v1.1 - 26-10-24
'       * PtrSize constants declared As Long. No behaviour change.
'       * House documentation: banner, procedure blocks.
'   v1.0 - 25-09-24
'       * Original code (Cristian Buse, VBA-SafeTimer).
'   Full wording and older entries: ChangeLogs/Tools_SafeTimerProc.txt (VBA-Utilities repo)
'=======================================================

#Const Windows = (Mac = 0)
#Const x64 = Win64
#Const x32 = (x64 = 0)

#If VBA7 = 0 Then
    Public Enum LongPtr: [_]: End Enum
    Private Enum LONG_PTR: [_]: End Enum
#End If

#If x64 Then
    Private Const NullPtr As LongLong = 0^
    Private Const PtrSize As Long = 8
#Else
    Private Const NullPtr As Long = 0&
    Private Const PtrSize As Long = 4
#End If

Private Enum SAFEARRAY_FEATURES
    FADF_AUTO = &H1
    FADF_FIXEDSIZE = &H10
End Enum
Private Type SAFEARRAYBOUND
    cElements As Long
    lLbound As Long
End Type
Private Type SAFEARRAY_1D
    cDims As Integer
    fFeatures As Integer
    cbElements As Long
    cLocks As Long
    pvData As LongPtr
    rgsabound0 As SAFEARRAYBOUND
End Type

Private Type PointerAccessor
    arr() As LongPtr
    sa As SAFEARRAY_1D
End Type

'=======================================================
' Sub: EntryPoint
' Purpose: Empty Sub whose VBA entry stub is the address handed to SetTimer
'
' Description:
'   Never called directly. Its stub checks for break mode, then jumps
'   to the target GetTimerProc writes into it (DummyASM's code).
'
' Usage:
'   GetTimerProc = VBA.Int(AddressOf EntryPoint)   ' its address only
'=======================================================
Private Sub EntryPoint(): End Sub

'=======================================================
' Sub: DummyASM
' Purpose: Empty Sub whose body GetTimerProc overwrites with machine code
'
' Description:
'   Never called from VBA. Holds the bytes that move the timer id into
'   the object argument and call SafeTimer.TimerProc.
'
' Usage:
'   aPtr = VBA.Int(AddressOf DummyASM)   ' its address only
'=======================================================
Private Sub DummyASM(): End Sub 'Custom assembly bytes

'=======================================================
' Function: GetTimerProc
' Purpose: Return the timer callback address for a SafeTimer
'
' Description:
'   Writes DummyASM's machine code the first time (and whenever it is
'   found missing), points EntryPoint's jump at it, and returns
'   EntryPoint's address. The same address serves every SafeTimer: the
'   instance travels as the timer id.
'
' Parameters:
'   st - the SafeTimer the timer belongs to. Required.
'
' Returns:
'   LongPtr - the address to pass to SetTimer; 0 when st is Nothing
'
' Usage:
'   SetTimer hWnd, ObjPtr(Me), uElapse, GetTimerProc(Me)
'=======================================================
Public Function GetTimerProc(ByVal st As SafeTimer) As LongPtr
    If st Is Nothing Then Exit Function
    Static pa As PointerAccessor
    Dim aPtr As LongPtr
    '
    If pa.sa.cDims = 0 Then
        pa.sa.cDims = 1
        pa.sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        pa.sa.cbElements = PtrSize
        pa.sa.cLocks = 1
        MemLongPtr(VarPtr(pa)) = VarPtr(pa.sa)
    End If
    '
    pa.sa.pvData = ObjPtr(st)
    pa.sa.rgsabound0.cElements = 1
    '
#If x32 Then
    pa.sa.pvData = pa.arr(0) + PtrSize * 8
    Dim tProcPtr As Long: tProcPtr = pa.arr(0) 'SafeTimer.TimerProc
#End If
    '
    'Note that VBA does the work for us:
    ' - memory is allocated and managed by VBA
    ' - Break mode is handled by VBA. 'EBMode' is found at:
    '   * EntryPoint+37 (x64)
    '   * EntryPoint+10 (x32)
    '   i.e. in Break mode (EBMode = 2), TimerProc call is skipped
    'We simply swap the nIDEvent argument from the 3rd to the 1st position
    ' so that the correct class instance is called
    GetTimerProc = VBA.Int(AddressOf EntryPoint)
    aPtr = VBA.Int(AddressOf DummyASM)
    pa.sa.pvData = aPtr
#If x64 Then
    If (pa.arr(0) And &HFFFFFF) <> &HC1894C Then
                                  pa.arr(0) = &HC1894C   '4C89C1   MOV RCX,R8              ;nIDEvent (instance)
        pa.sa.pvData = aPtr + 3:  pa.arr(0) = &H18B48    '488B01   MOV RAX,QWORD PTR [RCX] ;vtbl
        pa.sa.pvData = aPtr + 6:  pa.arr(0) = &H55&      '55       PUSH RBP
        pa.sa.pvData = aPtr + 7:  pa.arr(0) = &HEC8B48   '488BEC   MOV RBP,RSP
        pa.sa.pvData = aPtr + 10: pa.arr(0) = &H20EC8348 '4883EC20 SUB RSP,0x20
        pa.sa.pvData = aPtr + 14: pa.arr(0) = &H4050FF   'FF5040   CALL QWORD PTR [RAX+40] ;SafeTimer.TimerProc
        pa.sa.pvData = aPtr + 17: pa.arr(0) = &H20C48348 '4883C420 ADD RSP,0x20
        pa.sa.pvData = aPtr + 21: pa.arr(0) = &H5D&      '5D       POP RBP
        pa.sa.pvData = aPtr + 22: pa.arr(0) = &HC3&      'C3       RET
    End If
    pa.sa.pvData = GetTimerProc + 55
#Else
    If pa.arr(0) <> &HC24448B Then
                                  pa.arr(0) = &HC24448B  '8B44240C MOV EAX,DWORD PTR [ESP+0C] ;nIDEvent (instance)
        pa.sa.pvData = aPtr + 4:  pa.arr(0) = &H4244489  '89442404 MOV DWORD PTR [ESP+04],EAX ;replace hWnd
        pa.sa.pvData = aPtr + 8:  pa.arr(0) = &HB8&      'B8       MOV EAX,...
        pa.sa.pvData = aPtr + 9:  pa.arr(0) = tProcPtr   '                                    ;SafeTimer.TimerProc
        pa.sa.pvData = aPtr + 13: pa.arr(0) = &HE0FF&    'FFE0     JMP EAX
        pa.sa.pvData = aPtr + 15: pa.arr(0) = &HE0FF&    '33C0     XOR EAX,EAX                ;Not needed / never reached
        pa.sa.pvData = aPtr + 17: pa.arr(0) = &H10C2&    'C21000   RET 0010                   ;Not needed / never reached
    End If
    pa.sa.pvData = GetTimerProc + 22
#End If
    pa.arr(0) = aPtr
    pa.sa.rgsabound0.cElements = 0
    pa.sa.pvData = NullPtr
End Function

'=======================================================
' Property: MemLongPtr (Let)
' Purpose: Write one pointer-sized value at any address
'
' Parameters:
'   addr     - the address to write to. Required.
'   newValue - the value. Required.
'
' Usage:
'   MemLongPtr(VarPtr(pa)) = VarPtr(pa.sa)
'=======================================================
Private Property Let MemLongPtr(ByVal addr As LongPtr, ByVal newValue As LongPtr)
    Dim pa(0 To 0) As PointerAccessor
    With pa(0)
        .sa.cDims = 1
        .sa.cLocks = 1
        .sa.fFeatures = FADF_AUTO Or FADF_FIXEDSIZE
        .sa.pvData = addr
        .sa.rgsabound0.cElements = 1
        WritePtrNatively pa, VarPtr(.sa)
        .arr(0) = newValue
        .sa.rgsabound0.cElements = 0
        .sa.pvData = NullPtr
    End With
End Property

'=======================================================
' Sub: WritePtrNatively
' Purpose: Point a PointerAccessor array at a SAFEARRAY descriptor
'
' Description:
'   Called with a one-element PointerAccessor array: the assignment
'   writes ptr into its first pointer-sized slot, which is arr()'s
'   descriptor pointer, so arr() then reads and writes through sa.
'   Native VBA, no API. Technique from
'   https://github.com/WNKLER/RefTypes/discussions/3#discussion-8595790
'
' Parameters:
'   ptrs - the PointerAccessor array, passed as LONG_PTR(). Required.
'   ptr  - the descriptor address to write (VarPtr of its sa). Required.
'
' Usage:
'   WritePtrNatively pa, VarPtr(pa(0).sa)   ' from MemLongPtr
'=======================================================
'https://github.com/WNKLER/RefTypes/discussions/3#discussion-8595790
Private Sub WritePtrNatively(ByRef ptrs() As LONG_PTR, ByVal ptr As LongPtr)
    ptrs(0) = ptr
End Sub
