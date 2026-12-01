Attribute VB_Name = "modBitOps"
Option Explicit

Public Pow2(0 To 31) As Long
Private Const OFFSET_32 As Currency = 4294967296@

Public Const SHIFT_LSL As Long = 0
Public Const SHIFT_LSR As Long = 1
Public Const SHIFT_ASR As Long = 2
Public Const SHIFT_ROR As Long = 3

Public Sub InitBitOps()
    Dim i As Long
    Pow2(0) = 1
    For i = 1 To 30
        Pow2(i) = Pow2(i - 1) * 2
    Next i
    Pow2(31) = &H80000000
End Sub

Public Function LSL32(ByVal Value As Long, ByVal Shift As Long) As Long
    If Shift <= 0 Then LSL32 = Value: Exit Function
    If Shift >= 32 Then LSL32 = 0: Exit Function
    If Shift = 31 Then
        If (Value And 1&) <> 0 Then LSL32 = &H80000000 Else LSL32 = 0&
        Exit Function
    End If
    Dim Mask As Long
    Mask = Pow2(31 - Shift) - 1&
    LSL32 = (Value And Mask) * Pow2(Shift)
    If (Value And Pow2(31 - Shift)) <> 0 Then LSL32 = LSL32 Or &H80000000
End Function

Public Function LSR32(ByVal Value As Long, ByVal Shift As Long) As Long
    If Shift <= 0 Then LSR32 = Value: Exit Function
    If Shift >= 32 Then LSR32 = 0: Exit Function
    Dim Temp As Long
    Temp = (Value And &H7FFFFFFF) \ Pow2(Shift)
    If Value < 0 Then Temp = Temp Or Pow2(31 - Shift)
    LSR32 = Temp
End Function

Public Function ToU32(ByVal Val As Long) As Currency
    If Val < 0 Then
        ToU32 = CCur(Val) + OFFSET_32
    Else
        ToU32 = CCur(Val)
    End If
End Function

Public Function FromU32(ByVal Val As Currency) As Long
    Dim Masked As Currency
    Masked = Val - Int(Val / OFFSET_32) * OFFSET_32
    If Masked >= 2147483648@ Then
        FromU32 = CLng(Masked - OFFSET_32)
    Else
        FromU32 = CLng(Masked)
    End If
End Function

' 순수 32비트 Long 16비트 분할 덧셈 (Currency 런타임 헬퍼 제거)
Public Function ALU_Add32(ByVal A As Long, ByVal B As Long, ByVal CarryIn As Long, ByVal SetFlags As Boolean) As Long
    Dim lo As Long, hi As Long, aHi As Long, bHi As Long, Res As Long
    
    lo = (A And &HFFFF&) + (B And &HFFFF&) + CarryIn
    aHi = (A And &H7FFF0000) \ &H10000
    If A < 0 Then aHi = aHi Or &H8000&
    bHi = (B And &H7FFF0000) \ &H10000
    If B < 0 Then bHi = bHi Or &H8000&
    
    hi = aHi + bHi + (lo \ &H10000)
    Res = (lo And &HFFFF&) Or ((hi And &H7FFF&) * &H10000)
    If (hi And &H8000&) <> 0 Then Res = Res Or &H80000000
    
    If SetFlags Then
        If Res < 0 Then CPSR = CPSR Or FLAG_N Else CPSR = CPSR And (Not FLAG_N)
        If Res = 0 Then CPSR = CPSR Or FLAG_Z Else CPSR = CPSR And (Not FLAG_Z)
        If hi >= &H10000 Then CPSR = CPSR Or FLAG_C Else CPSR = CPSR And (Not FLAG_C)
        If ((A Xor Res) And (B Xor Res)) < 0 Then CPSR = CPSR Or FLAG_V Else CPSR = CPSR And (Not FLAG_V)
    End If
    ALU_Add32 = Res
End Function

Public Function ALU_Sub32(ByVal A As Long, ByVal B As Long, ByVal CarryIn As Long, ByVal SetFlags As Boolean) As Long
    Dim nb As Long, lo As Long, hi As Long, aHi As Long, bHi As Long, Res As Long
    nb = Not B
    
    lo = (A And &HFFFF&) + (nb And &HFFFF&) + CarryIn
    aHi = (A And &H7FFF0000) \ &H10000
    If A < 0 Then aHi = aHi Or &H8000&
    bHi = (nb And &H7FFF0000) \ &H10000
    If nb < 0 Then bHi = bHi Or &H8000&
    
    hi = aHi + bHi + (lo \ &H10000)
    Res = (lo And &HFFFF&) Or ((hi And &H7FFF&) * &H10000)
    If (hi And &H8000&) <> 0 Then Res = Res Or &H80000000
    
    If SetFlags Then
        If Res < 0 Then CPSR = CPSR Or FLAG_N Else CPSR = CPSR And (Not FLAG_N)
        If Res = 0 Then CPSR = CPSR Or FLAG_Z Else CPSR = CPSR And (Not FLAG_Z)
        If hi >= &H10000 Then CPSR = CPSR Or FLAG_C Else CPSR = CPSR And (Not FLAG_C)
        If ((A Xor Res) And (nb Xor Res)) < 0 Then CPSR = CPSR Or FLAG_V Else CPSR = CPSR And (Not FLAG_V)
    End If
    ALU_Sub32 = Res
End Function

Public Function ALU_Mul32(ByVal A As Long, ByVal B As Long) As Long
    Dim aLo As Currency, aHi As Currency
    Dim bLo As Currency, bHi As Currency
    Dim pLo As Currency, pMid As Currency
    
    aLo = CCur(A And &HFFFF&)
    aHi = CCur(LSR32(A, 16) And &HFFFF&)
    bLo = CCur(B And &HFFFF&)
    bHi = CCur(LSR32(B, 16) And &HFFFF&)
    
    pLo = aLo * bLo
    pMid = aLo * bHi + aHi * bLo
    pMid = pMid - Int(pMid / 65536@) * 65536@
    
    ALU_Mul32 = FromU32(pLo + pMid * 65536@)
End Function

Public Function BarrelShift(ByVal Val As Long, ByVal ShiftType As Long, ByVal Amount As Long, _
                            ByVal RegShift As Boolean, ByRef CarryOut As Long) As Long
    Dim OrigAmt As Long
    OrigAmt = Amount
    If (CPSR And FLAG_C) <> 0 Then CarryOut = 1 Else CarryOut = 0
    
    Select Case ShiftType
        Case SHIFT_LSL
            If Amount = 0 Then
                BarrelShift = Val
            ElseIf Amount < 32 Then
                If (Val And Pow2(32 - Amount)) <> 0 Then CarryOut = 1 Else CarryOut = 0
                BarrelShift = LSL32(Val, Amount)
            ElseIf Amount = 32 Then
                CarryOut = Val And 1&: BarrelShift = 0
            Else
                CarryOut = 0: BarrelShift = 0
            End If
            
        Case SHIFT_LSR
            If (Not RegShift) And Amount = 0 Then Amount = 32
            If Amount = 0 Then
                BarrelShift = Val
            ElseIf Amount < 32 Then
                If (Val And Pow2(Amount - 1)) <> 0 Then CarryOut = 1 Else CarryOut = 0
                BarrelShift = LSR32(Val, Amount)
            ElseIf Amount = 32 Then
                If Val < 0 Then CarryOut = 1 Else CarryOut = 0
                BarrelShift = 0
            Else
                CarryOut = 0: BarrelShift = 0
            End If
            
        Case SHIFT_ASR
            If (Not RegShift) And Amount = 0 Then Amount = 32
            If Amount = 0 Then
                BarrelShift = Val
            ElseIf Amount < 32 Then
                If (Val And Pow2(Amount - 1)) <> 0 Then CarryOut = 1 Else CarryOut = 0
                BarrelShift = LSR32(Val, Amount)
                If Val < 0 Then
                    If Amount = 1 Then
                        BarrelShift = BarrelShift Or &H80000000
                    Else
                        BarrelShift = BarrelShift Or (Not (Pow2(32 - Amount) - 1&))
                    End If
                End If
            Else
                If Val < 0 Then CarryOut = 1: BarrelShift = &HFFFFFFFF Else CarryOut = 0: BarrelShift = 0
            End If
            
        Case SHIFT_ROR
            If (Not RegShift) And Amount = 0 Then
                Dim OldC As Long
                If (CPSR And FLAG_C) <> 0 Then OldC = &H80000000 Else OldC = 0&
                CarryOut = Val And 1&
                BarrelShift = LSR32(Val, 1) Or OldC
            Else
                Amount = Amount And 31&
                If Amount = 0 Then
                    BarrelShift = Val
                    If OrigAmt > 0 Then
                        If Val < 0 Then CarryOut = 1 Else CarryOut = 0
                    End If
                Else
                    BarrelShift = LSR32(Val, Amount) Or LSL32(Val, 32 - Amount)
                    If BarrelShift < 0 Then CarryOut = 1 Else CarryOut = 0
                End If
            End If
    End Select
End Function

