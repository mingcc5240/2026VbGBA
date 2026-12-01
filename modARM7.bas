Attribute VB_Name = "modARM7"
Option Explicit

Public Const MODE_USR As Long = &H10
Public Const MODE_FIQ As Long = &H11
Public Const MODE_IRQ As Long = &H12
Public Const MODE_SVC As Long = &H13
Public Const MODE_ABT As Long = &H17
Public Const MODE_UND As Long = &H1B
Public Const MODE_SYS As Long = &H1F

Public Const FLAG_N As Long = &H80000000
Public Const FLAG_Z As Long = &H40000000
Public Const FLAG_C As Long = &H20000000
Public Const FLAG_V As Long = &H10000000
Public Const FLAG_I As Long = &H80&
Public Const FLAG_F As Long = &H40&
Public Const FLAG_T As Long = &H20&

Public r(0 To 15) As Long
Public CPSR As Long
Public SPSR As Long

Private R13_Bank(0 To 5) As Long
Private R14_Bank(0 To 5) As Long
Private SPSR_Bank(0 To 5) As Long

Public Sub ResetCPU()
    Dim i As Long
    For i = 0 To 15: r(i) = 0: Next i
    For i = 0 To 5: R13_Bank(i) = 0: R14_Bank(i) = 0: SPSR_Bank(i) = 0: Next i
    CPSR = MODE_SVC Or FLAG_I Or FLAG_F
    r(15) = &H0&
    CPU_Halted = False
    ' KEYINPUT (0x04000130): 모든 버튼 미입력 상태(Active-Low = 0x03FF)
    IORAM(&H130) = &HFF
    IORAM(&H131) = &H3
End Sub

Public Function CheckCondition(ByVal Cond As Long) As Boolean
    Dim N As Boolean, Z As Boolean, c As Boolean, V As Boolean
    N = (CPSR And FLAG_N) <> 0: Z = (CPSR And FLAG_Z) <> 0
    c = (CPSR And FLAG_C) <> 0: V = (CPSR And FLAG_V) <> 0
    Select Case Cond
        Case &H0: CheckCondition = Z
        Case &H1: CheckCondition = Not Z
        Case &H2: CheckCondition = c
        Case &H3: CheckCondition = Not c
        Case &H4: CheckCondition = N
        Case &H5: CheckCondition = Not N
        Case &H6: CheckCondition = V
        Case &H7: CheckCondition = Not V
        Case &H8: CheckCondition = c And (Not Z)
        Case &H9: CheckCondition = (Not c) Or Z
        Case &HA: CheckCondition = (N = V)
        Case &HB: CheckCondition = (N <> V)
        Case &HC: CheckCondition = (Not Z) And (N = V)
        Case &HD: CheckCondition = Z Or (N <> V)
        Case &HE: CheckCondition = True
        Case &HF: CheckCondition = False
    End Select
End Function

Public Sub SwitchMode(ByVal NewMode As Long)
    Dim OldIdx As Long, NewIdx As Long
    OldIdx = GetBankIndex(CPSR And &H1F&)
    NewIdx = GetBankIndex(NewMode And &H1F&)
    If OldIdx <> NewIdx Then
        R13_Bank(OldIdx) = r(13): R14_Bank(OldIdx) = r(14): SPSR_Bank(OldIdx) = SPSR
        r(13) = R13_Bank(NewIdx): r(14) = R14_Bank(NewIdx): SPSR = SPSR_Bank(NewIdx)
    End If
    CPSR = (CPSR And &HFFFFFFE0) Or (NewMode And &H1F&)
End Sub

Private Function GetBankIndex(ByVal ModeBits As Long) As Long
    Select Case ModeBits
        Case MODE_USR, MODE_SYS: GetBankIndex = 0
        Case MODE_FIQ: GetBankIndex = 1
        Case MODE_IRQ: GetBankIndex = 2
        Case MODE_SVC: GetBankIndex = 3
        Case MODE_ABT: GetBankIndex = 4
        Case MODE_UND: GetBankIndex = 5
    End Select
End Function

Private Function Read32Rotated(ByVal Addr As Long) As Long
    Dim Val32 As Long, Rot As Long
    Val32 = Read32(Addr And &HFFFFFFFC)
    Rot = (Addr And 3&) * 8
    If Rot > 0 Then Val32 = LSR32(Val32, Rot) Or LSL32(Val32, 32 - Rot)
    Read32Rotated = Val32
End Function

Public Function StepCPU() As Long
    Dim OpCode As Long, PC As Long, Off As Long
    PC = r(15)
    If (CPSR And FLAG_T) <> 0 Then
        If (PC And &HFE000000) = &H8000000 Then
            Off = PC And &H1FFFFFE
            OpCode = CLng(GameROM(Off)) Or (CLng(GameROM(Off + 1)) * 256&)
        Else
            OpCode = Read16(PC) And &HFFFF&
        End If
        r(15) = PC + 2
        StepCPU = ExecuteThumb(OpCode)
    Else
        OpCode = Read32(PC)
        r(15) = PC + 4
        If CheckCondition(LSR32(OpCode, 28) And &HF&) Then
            StepCPU = ExecuteARM(OpCode)
        Else
            StepCPU = 1
        End If
    End If
End Function

' --- [ARM 명령어 실행기] ---
Private Function ExecuteARM(ByVal Op As Long) As Long
    ' BX Rn
    If (Op And &HFFFFFF0) = &H12FFF10 Then
        Dim Target As Long: Target = r(Op And &HF&)
        If (Target And 1&) <> 0 Then
            CPSR = CPSR Or FLAG_T: r(15) = Target And &HFFFFFFFE
        Else
            CPSR = CPSR And (Not FLAG_T): r(15) = Target And &HFFFFFFFC
        End If
        ExecuteARM = 3: Exit Function
    End If
    
    ' MRS / MSR (PSR 전송)
    If (Op And &HFBF0FFF) = &H10F0000 Then
        Dim Rd As Long: Rd = LSR32(Op, 12) And &HF&
        If (Op And &H400000) <> 0 Then r(Rd) = SPSR Else r(Rd) = CPSR
        ExecuteARM = 1: Exit Function
    End If
    If (Op And &HFB0FFF0) = &H120F000 Or (Op And &HFB0F000) = &H320F000 Then
        ExecuteARM = ARM_MSR(Op): Exit Function
    End If
    
    ' Single Data Swap (SWP / SWPB)
    If (Op And &HFB00FF0) = &H1000090 Then
        ExecuteARM = ARM_Swap(Op): Exit Function
    End If
    
    ' Long Multiply (UMULL / UMLAL / SMULL / SMLAL)
    If (Op And &HF8000F0) = &H800090 Then
        ExecuteARM = ARM_LongMultiply(Op): Exit Function
    End If
    
    ' Halfword Data Transfer (LDRH / STRH / LDRSB / LDRSH)
    If ((Op And &HE000090) = &H90&) And ((Op And &H60&) <> 0) Then
        ExecuteARM = ARM_HalfwordTransfer(Op): Exit Function
    End If
    
    ' Multiply (MUL / MLA)
    If (Op And &HFC000F0) = &H90& Then
        ExecuteARM = ARM_Multiply(Op): Exit Function
    End If
    
    Select Case (LSR32(Op, 25) And &H7&)
        Case 0, 1: ExecuteARM = ARM_DataProcessing(Op)
        Case 2, 3: ExecuteARM = ARM_SingleDataTransfer(Op)
        Case 4:    ExecuteARM = ARM_BlockDataTransfer(Op)
        Case 5:    ExecuteARM = ARM_Branch(Op)
        Case 7
            If (Op And &HF000000) = &HF000000 Then
                HandleSWI LSR32(Op, 16) And &HFF&
                ExecuteARM = 3
            Else
                ExecuteARM = 1
            End If
        Case Else
            ExecuteARM = 1
    End Select
End Function

Private Function ARM_MSR(ByVal Op As Long) As Long
    Dim Val As Long, Mask As Long, FieldMask As Long
    FieldMask = LSR32(Op, 16) And &HF&
    If (FieldMask And 1&) <> 0 Then Mask = Mask Or &HFF&
    If (FieldMask And 2&) <> 0 Then Mask = Mask Or &HFF00&
    If (FieldMask And 4&) <> 0 Then Mask = Mask Or &HFF0000
    If (FieldMask And 8&) <> 0 Then Mask = Mask Or &HFF000000
    
    If (Op And &H2000000) <> 0 Then
        Dim Dummy As Long
        Val = BarrelShift(Op And &HFF&, SHIFT_ROR, (LSR32(Op, 8) And &HF&) * 2, True, Dummy)
    Else
        Val = r(Op And &HF&)
    End If
    
    If (Op And &H400000) <> 0 Then
        SPSR = (SPSR And (Not Mask)) Or (Val And Mask)
    Else
        If (Mask And &HFF&) <> 0 Then SwitchMode (Val And &H1F&)
        CPSR = (CPSR And (Not Mask)) Or (Val And Mask)
    End If
    ARM_MSR = 1
End Function

Private Function ARM_Swap(ByVal Op As Long) As Long
    Dim IsByte As Boolean, Rn As Long, Rd As Long, Rm As Long, Addr As Long
    IsByte = (Op And &H400000) <> 0
    Rn = LSR32(Op, 16) And &HF&
    Rd = LSR32(Op, 12) And &HF&
    Rm = Op And &HF&
    Addr = r(Rn)
    
    If IsByte Then
        Dim OldByte As Byte: OldByte = Read8(Addr)
        Write8 Addr, r(Rm) And &HFF&
        r(Rd) = OldByte And &HFF&
    Else
        Dim OldWord As Long
        OldWord = Read32Rotated(Addr)
        Write32 Addr And &HFFFFFFFC, r(Rm)
        r(Rd) = OldWord
    End If
    ARM_Swap = 4
End Function

Private Function ARM_LongMultiply(ByVal Op As Long) As Long
    Dim IsSigned As Boolean, IsAccum As Boolean, S_Bit As Boolean
    Dim RdHi As Long, RdLo As Long, Rs As Long, Rm As Long
    
    IsSigned = (Op And &H400000) <> 0
    IsAccum = (Op And &H200000) <> 0
    S_Bit = (Op And &H100000) <> 0
    
    RdHi = LSR32(Op, 16) And &HF&
    RdLo = LSR32(Op, 12) And &HF&
    Rs = LSR32(Op, 8) And &HF&
    Rm = Op And &HF&
    
    Dim aLo As Currency, aHi As Currency, bLo As Currency, bHi As Currency
    Dim NegA As Boolean, NegB As Boolean, ValA As Long, ValB As Long
    
    ValA = r(Rm): ValB = r(Rs)
    If IsSigned Then
        If ValA < 0 Then NegA = True: ValA = ALU_Sub32(0, ValA, 1, False)
        If ValB < 0 Then NegB = True: ValB = ALU_Sub32(0, ValB, 1, False)
    End If
    
    aLo = CCur(ValA And &HFFFF&): aHi = ToU32(LSR32(ValA, 16))
    bLo = CCur(ValB And &HFFFF&): bHi = ToU32(LSR32(ValB, 16))
    
    Dim p0 As Currency, p1 As Currency, p2 As Currency, p3 As Currency
    Dim Low32 As Currency, High32 As Currency, MidSum As Currency
    
    p0 = aLo * bLo
    p1 = aLo * bHi
    p2 = aHi * bLo
    p3 = aHi * bHi
    
    MidSum = Int(p0 / 65536@) + (p1 - Int(p1 / 65536@) * 65536@) + (p2 - Int(p2 / 65536@) * 65536@)
    Low32 = (p0 - Int(p0 / 65536@) * 65536@) + (MidSum - Int(MidSum / 65536@) * 65536@) * 65536@
    High32 = p3 + Int(p1 / 65536@) + Int(p2 / 65536@) + Int(MidSum / 65536@)
    
    Dim ResLo As Long, ResHi As Long
    ResLo = FromU32(Low32)
    ResHi = FromU32(High32)
    
    If IsSigned And (NegA Xor NegB) Then
        ResLo = Not ResLo
        ResHi = Not ResHi
        Dim uAdd As Currency: uAdd = ToU32(ResLo) + 1@
        ResLo = FromU32(uAdd)
        If uAdd >= 4294967296@ Then ResHi = ALU_Add32(ResHi, 1, 0, False)
    End If
    
    If IsAccum Then
        Dim uLo As Currency: uLo = ToU32(ResLo) + ToU32(r(RdLo))
        ResLo = FromU32(uLo)
        If uLo >= 4294967296@ Then
            ResHi = ALU_Add32(ResHi, r(RdHi), 1, False)
        Else
            ResHi = ALU_Add32(ResHi, r(RdHi), 0, False)
        End If
    End If
    
    r(RdLo) = ResLo
    r(RdHi) = ResHi
    
    If S_Bit Then
        If (ResHi And &H80000000) <> 0 Then CPSR = CPSR Or FLAG_N Else CPSR = CPSR And (Not FLAG_N)
        If (ResHi = 0 And ResLo = 0) Then CPSR = CPSR Or FLAG_Z Else CPSR = CPSR And (Not FLAG_Z)
    End If
    
    ARM_LongMultiply = 4
End Function

Private Function ARM_Multiply(ByVal Op As Long) As Long
    Dim Rd As Long, Rn As Long, Rs As Long, Rm As Long, Res As Long
    Rd = LSR32(Op, 16) And &HF&: Rn = LSR32(Op, 12) And &HF&
    Rs = LSR32(Op, 8) And &HF&: Rm = Op And &HF&
    Res = ALU_Mul32(r(Rm), r(Rs))
    If (Op And &H200000) <> 0 Then Res = ALU_Add32(Res, r(Rn), 0, False)
    r(Rd) = Res
    If (Op And &H100000) <> 0 Then
        If (Res And &H80000000) <> 0 Then CPSR = CPSR Or FLAG_N Else CPSR = CPSR And (Not FLAG_N)
        If Res = 0 Then CPSR = CPSR Or FLAG_Z Else CPSR = CPSR And (Not FLAG_Z)
    End If
    ARM_Multiply = 2
End Function

Private Function ARM_HalfwordTransfer(ByVal Op As Long) As Long
    Dim P_Bit As Boolean, U_Bit As Boolean, I_Bit As Boolean, W_Bit As Boolean, L_Bit As Boolean
    Dim Rn As Long, Rd As Long, Offset As Long, Addr As Long, EffAddr As Long, SH As Long
    
    P_Bit = (Op And &H1000000) <> 0: U_Bit = (Op And &H800000) <> 0
    I_Bit = (Op And &H400000) <> 0: W_Bit = (Op And &H200000) <> 0
    L_Bit = (Op And &H100000) <> 0: SH = LSR32(Op, 5) And &H3&
    Rn = LSR32(Op, 16) And &HF&: Rd = LSR32(Op, 12) And &HF&
    
    If I_Bit Then
        Offset = LSR32(Op And &HF00&, 4) Or (Op And &HF&)
    Else
        Offset = r(Op And &HF&)
    End If
    
    Addr = r(Rn): If Rn = 15 Then Addr = Addr + 4
    If U_Bit Then
        EffAddr = ALU_Add32(Addr, Offset, 0, False)
    Else
        EffAddr = ALU_Sub32(Addr, Offset, 1, False)
    End If
    If P_Bit Then Addr = EffAddr
    
    If L_Bit Then
        Select Case SH
            Case 1: r(Rd) = Read16(Addr) And &HFFFF&
            Case 2: r(Rd) = SignExtend8(Read8(Addr))
            Case 3: r(Rd) = SignExtend16(Read16(Addr))
        End Select
    Else
        Write16 Addr, r(Rd) And &HFFFF&
    End If
    
    If ((Not P_Bit) Or W_Bit) And (Rn <> 15) Then
        If Not (L_Bit And Rn = Rd) Then r(Rn) = EffAddr
    End If
    ARM_HalfwordTransfer = 3
End Function

Public Function ARM_DataProcessing(ByVal Op As Long) As Long
    Dim I_Bit As Boolean, S_Bit As Boolean, OpCode As Long, Rn As Long, Rd As Long
    Dim Op1 As Long, Op2 As Long, Res As Long, ShifterCarry As Long, CarryIn As Long
    
    I_Bit = (Op And &H2000000) <> 0: OpCode = LSR32(Op, 21) And &HF&
    S_Bit = (Op And &H100000) <> 0: Rn = LSR32(Op, 16) And &HF&: Rd = LSR32(Op, 12) And &HF&
    Op1 = r(Rn): If Rn = 15 Then Op1 = Op1 + 4
    
    If I_Bit Then
        Op2 = BarrelShift(Op And &HFF&, SHIFT_ROR, (LSR32(Op, 8) And &HF&) * 2, True, ShifterCarry)
    Else
        Dim Rm As Long, ShiftType As Long, ShiftAmt As Long, RegShift As Boolean
        Rm = Op And &HF&: Op2 = r(Rm): ShiftType = LSR32(Op, 5) And &H3&: RegShift = (Op And &H10&) <> 0
        If RegShift Then
            ShiftAmt = r(LSR32(Op, 8) And &HF&) And &HFF&
            If Rm = 15 Then Op2 = Op2 + 8
        Else
            ShiftAmt = LSR32(Op, 7) And &H1F&
            If Rm = 15 Then Op2 = Op2 + 4
        End If
        Op2 = BarrelShift(Op2, ShiftType, ShiftAmt, RegShift, ShifterCarry)
    End If
    
    If (CPSR And FLAG_C) <> 0 Then CarryIn = 1 Else CarryIn = 0
    
    Select Case OpCode
        Case &H0: Res = Op1 And Op2: SetLogicalFlags Res, ShifterCarry, S_Bit
        Case &H1: Res = Op1 Xor Op2: SetLogicalFlags Res, ShifterCarry, S_Bit
        Case &H2: Res = ALU_Sub32(Op1, Op2, 1, S_Bit)
        Case &H3: Res = ALU_Sub32(Op2, Op1, 1, S_Bit)
        Case &H4: Res = ALU_Add32(Op1, Op2, 0, S_Bit)
        Case &H5: Res = ALU_Add32(Op1, Op2, CarryIn, S_Bit)
        Case &H6: Res = ALU_Sub32(Op1, Op2, CarryIn, S_Bit)
        Case &H7: Res = ALU_Sub32(Op2, Op1, CarryIn, S_Bit)
        Case &H8: Res = Op1 And Op2: SetLogicalFlags Res, ShifterCarry, True: ARM_DataProcessing = 1: Exit Function
        Case &H9: Res = Op1 Xor Op2: SetLogicalFlags Res, ShifterCarry, True: ARM_DataProcessing = 1: Exit Function
        Case &HA: ALU_Sub32 Op1, Op2, 1, True: ARM_DataProcessing = 1: Exit Function
        Case &HB: ALU_Add32 Op1, Op2, 0, True: ARM_DataProcessing = 1: Exit Function
        Case &HC: Res = Op1 Or Op2: SetLogicalFlags Res, ShifterCarry, S_Bit
        Case &HD: Res = Op2: SetLogicalFlags Res, ShifterCarry, S_Bit
        Case &HE: Res = Op1 And (Not Op2): SetLogicalFlags Res, ShifterCarry, S_Bit
        Case &HF: Res = Not Op2: SetLogicalFlags Res, ShifterCarry, S_Bit
    End Select
    
    r(Rd) = Res
    If Rd = 15 And S_Bit Then
        Dim OldSPSR As Long: OldSPSR = SPSR
        SwitchMode (OldSPSR And &H1F&): CPSR = OldSPSR
    End If
    ARM_DataProcessing = 1
End Function

Public Function ARM_SingleDataTransfer(ByVal Op As Long) As Long
    Dim I_Bit As Boolean, P_Bit As Boolean, U_Bit As Boolean, B_Bit As Boolean, W_Bit As Boolean, L_Bit As Boolean
    Dim Rn As Long, Rd As Long, Offset As Long, Addr As Long, EffectiveAddr As Long, Dummy As Long
    
    I_Bit = (Op And &H2000000) <> 0: P_Bit = (Op And &H1000000) <> 0: U_Bit = (Op And &H800000) <> 0
    B_Bit = (Op And &H400000) <> 0: W_Bit = (Op And &H200000) <> 0: L_Bit = (Op And &H100000) <> 0
    Rn = LSR32(Op, 16) And &HF&: Rd = LSR32(Op, 12) And &HF&
    
    If Not I_Bit Then
        Offset = Op And &HFFF&
    Else
        Offset = BarrelShift(r(Op And &HF&), LSR32(Op, 5) And &H3&, LSR32(Op, 7) And &H1F&, False, Dummy)
    End If
    
    Addr = r(Rn): If Rn = 15 Then Addr = Addr + 4
    If U_Bit Then
        EffectiveAddr = ALU_Add32(Addr, Offset, 0, False)
    Else
        EffectiveAddr = ALU_Sub32(Addr, Offset, 1, False)
    End If
    If P_Bit Then Addr = EffectiveAddr
    
    If L_Bit Then
        If B_Bit Then
            r(Rd) = Read8(Addr) And &HFF&
        Else
            r(Rd) = Read32Rotated(Addr)
            If Rd = 15 Then r(15) = r(15) And &HFFFFFFFC
        End If
        ARM_SingleDataTransfer = 3
    Else
        Dim StoreVal As Long: StoreVal = r(Rd): If Rd = 15 Then StoreVal = StoreVal + 8
        If B_Bit Then Write8 Addr, StoreVal And &HFF& Else Write32 Addr And &HFFFFFFFC, StoreVal
        ARM_SingleDataTransfer = 2
    End If
    
    If ((Not P_Bit) Or W_Bit) And (Rn <> 15) Then
        If Not (L_Bit And Rn = Rd) Then r(Rn) = EffectiveAddr
    End If
End Function

Public Function ARM_BlockDataTransfer(ByVal Op As Long) As Long
    Dim P_Bit As Boolean, U_Bit As Boolean, S_Bit As Boolean, W_Bit As Boolean, L_Bit As Boolean
    Dim Rn As Long, RegList As Long, Addr As Long, i As Long, Count As Long
    
    P_Bit = (Op And &H1000000) <> 0: U_Bit = (Op And &H800000) <> 0: S_Bit = (Op And &H400000) <> 0
    W_Bit = (Op And &H200000) <> 0: L_Bit = (Op And &H100000) <> 0
    Rn = LSR32(Op, 16) And &HF&: RegList = Op And &HFFFF&: Addr = r(Rn)
    
    For i = 0 To 15
        If (RegList And Pow2(i)) <> 0 Then Count = Count + 1
    Next i
    
    Dim StartAddr As Long, FinalAddr As Long
    If U_Bit Then
        FinalAddr = ALU_Add32(Addr, Count * 4, 0, False)
        If P_Bit Then StartAddr = ALU_Add32(Addr, 4, 0, False) Else StartAddr = Addr
    Else
        FinalAddr = ALU_Sub32(Addr, Count * 4, 1, False)
        If P_Bit Then StartAddr = FinalAddr Else StartAddr = ALU_Add32(FinalAddr, 4, 0, False)
    End If
    
    Dim CurAddr As Long: CurAddr = StartAddr And &HFFFFFFFC
    For i = 0 To 15
        If (RegList And Pow2(i)) <> 0 Then
            If L_Bit Then
                r(i) = Read32(CurAddr)
                If i = 15 Then
                    r(15) = r(15) And &HFFFFFFFC
                    If S_Bit Then
                        Dim OldSPSR As Long: OldSPSR = SPSR
                        SwitchMode (OldSPSR And &H1F&): CPSR = OldSPSR
                    End If
                End If
            Else
                Dim ValToStore As Long: ValToStore = r(i): If i = 15 Then ValToStore = ValToStore + 8
                Write32 CurAddr, ValToStore
            End If
            CurAddr = ALU_Add32(CurAddr, 4, 0, False)
        End If
    Next i
    
    If W_Bit Then
        If Not (L_Bit And ((RegList And Pow2(Rn)) <> 0)) Then r(Rn) = FinalAddr
    End If
    ARM_BlockDataTransfer = Count + 2
End Function

Public Function ARM_Branch(ByVal Op As Long) As Long
    Dim Offset As Long: Offset = Op And &HFFFFFF
    If (Offset And &H800000) <> 0 Then Offset = Offset Or &HFF000000
    If (Op And &H1000000) <> 0 Then r(14) = r(15)
    r(15) = ALU_Add32(r(15) + 4, LSL32(Offset, 2), 0, False) And &HFFFFFFFC
    ARM_Branch = 3
End Function

' --- [Thumb 명령어 실행기] ---
' ExecuteThumb 내 LSR32(Op, 8) -> Op \ 256& 로 교체
Private Function ExecuteThumb(ByVal Op As Long) As Long
    Select Case (Op \ 256&)
        Case &H0 To &H17:  ExecuteThumb = Thumb_Shift(Op)
        Case &H18 To &H1F: ExecuteThumb = Thumb_AddSub(Op)
        Case &H20 To &H3F: ExecuteThumb = Thumb_ImmOps(Op)
        Case &H40 To &H43: ExecuteThumb = Thumb_ALU(Op)
        Case &H44 To &H47: ExecuteThumb = Thumb_HiReg_BX(Op)
        Case &H48 To &H4F: ExecuteThumb = Thumb_LoadPCRel(Op)
        Case &H50 To &H9F: ExecuteThumb = Thumb_LoadStore(Op)
        Case &HA0 To &HAF: ExecuteThumb = Thumb_LoadAddress(Op)
        Case &HB0 To &HBF: ExecuteThumb = Thumb_StackOps(Op)
        Case &HC0 To &HCF: ExecuteThumb = Thumb_MultipleLoadStore(Op)
        Case &HD0 To &HDE: ExecuteThumb = Thumb_CondBranch(Op)
        Case &HDF:         HandleSWI (Op And &HFF&): ExecuteThumb = 3
        Case &HE0 To &HE7: ExecuteThumb = Thumb_UncondBranch(Op)
        Case &HF0 To &HFF: ExecuteThumb = Thumb_LongBranchLink(Op)
        Case Else:         ExecuteThumb = 1
    End Select
End Function

Public Function Thumb_Shift(ByVal Op As Long) As Long
    Dim CarryOut As Long, Res As Long
    Res = BarrelShift(r(LSR32(Op, 3) And &H7&), LSR32(Op, 11) And &H3&, LSR32(Op, 6) And &H1F&, False, CarryOut)
    r(Op And &H7&) = Res: SetLogicalFlags Res, CarryOut, True
    Thumb_Shift = 1
End Function

Public Function Thumb_AddSub(ByVal Op As Long) As Long
    Dim RnOrImm As Long, Rs As Long, Rd As Long, Op2 As Long
    RnOrImm = LSR32(Op, 6) And &H7&
    Rs = LSR32(Op, 3) And &H7&
    Rd = Op And &H7&
    
    If (Op And &H400&) <> 0 Then Op2 = RnOrImm Else Op2 = r(RnOrImm)
    
    If (Op And &H200&) <> 0 Then
        r(Rd) = ALU_Sub32(r(Rs), Op2, 1, True)
    Else
        r(Rd) = ALU_Add32(r(Rs), Op2, 0, True)
    End If
    Thumb_AddSub = 1
End Function

Public Function Thumb_ImmOps(ByVal Op As Long) As Long
    Dim Rd As Long, Imm8 As Long, CarryIn As Long
    Rd = LSR32(Op, 8) And &H7&: Imm8 = Op And &HFF&
    If (CPSR And FLAG_C) <> 0 Then CarryIn = 1 Else CarryIn = 0
    Select Case (LSR32(Op, 11) And &H3&)
        Case 0: r(Rd) = Imm8: SetLogicalFlags Imm8, CarryIn, True
        Case 1: ALU_Sub32 r(Rd), Imm8, 1, True
        Case 2: r(Rd) = ALU_Add32(r(Rd), Imm8, 0, True)
        Case 3: r(Rd) = ALU_Sub32(r(Rd), Imm8, 1, True)
    End Select
    Thumb_ImmOps = 1
End Function

Public Function Thumb_ALU(ByVal Op As Long) As Long
    Dim Rs As Long, Rd As Long, CarryOut As Long, Res As Long
    Rs = LSR32(Op, 3) And &H7&: Rd = Op And &H7&
    If (CPSR And FLAG_C) <> 0 Then CarryOut = 1 Else CarryOut = 0
    Select Case (LSR32(Op, 6) And &HF&)
        Case &H0: Res = r(Rd) And r(Rs): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H1: Res = r(Rd) Xor r(Rs): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H2: Res = BarrelShift(r(Rd), SHIFT_LSL, r(Rs) And &HFF&, True, CarryOut): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H3: Res = BarrelShift(r(Rd), SHIFT_LSR, r(Rs) And &HFF&, True, CarryOut): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H4: Res = BarrelShift(r(Rd), SHIFT_ASR, r(Rs) And &HFF&, True, CarryOut): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H5: r(Rd) = ALU_Add32(r(Rd), r(Rs), CarryOut, True)
        Case &H6: r(Rd) = ALU_Sub32(r(Rd), r(Rs), CarryOut, True)
        Case &H7: Res = BarrelShift(r(Rd), SHIFT_ROR, r(Rs) And &HFF&, True, CarryOut): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &H8: Res = r(Rd) And r(Rs): SetLogicalFlags Res, CarryOut, True
        Case &H9: r(Rd) = ALU_Sub32(0, r(Rs), 1, True)
        Case &HA: ALU_Sub32 r(Rd), r(Rs), 1, True
        Case &HB: ALU_Add32 r(Rd), r(Rs), 0, True
        Case &HC: Res = r(Rd) Or r(Rs): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &HD: Res = ALU_Mul32(r(Rd), r(Rs)): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &HE: Res = r(Rd) And (Not r(Rs)): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
        Case &HF: Res = Not r(Rs): SetLogicalFlags Res, CarryOut, True: r(Rd) = Res
    End Select
    Thumb_ALU = 1
End Function

Public Function Thumb_HiReg_BX(ByVal Op As Long) As Long
    Dim Rs As Long, Rd As Long, ValRs As Long, ValRd As Long
    Rs = (LSR32(Op, 3) And &H7&) Or IIf((Op And &H40&) <> 0, 8, 0)
    Rd = (Op And &H7&) Or IIf((Op And &H80&) <> 0, 8, 0)
    ValRs = r(Rs): If Rs = 15 Then ValRs = ValRs + 2
    ValRd = r(Rd): If Rd = 15 Then ValRd = ValRd + 2
    Select Case (LSR32(Op, 8) And &H3&)
        Case 0: r(Rd) = ALU_Add32(ValRd, ValRs, 0, False): If Rd = 15 Then r(15) = r(15) And &HFFFFFFFE
        Case 1: ALU_Sub32 ValRd, ValRs, 1, True
        Case 2: r(Rd) = ValRs: If Rd = 15 Then r(15) = r(15) And &HFFFFFFFE
        Case 3
            If (ValRs And 1&) <> 0 Then
                CPSR = CPSR Or FLAG_T: r(15) = ValRs And &HFFFFFFFE
            Else
                CPSR = CPSR And (Not FLAG_T): r(15) = ValRs And &HFFFFFFFC
            End If
            Thumb_HiReg_BX = 3: Exit Function
    End Select
    Thumb_HiReg_BX = 1
End Function

Public Function Thumb_LoadPCRel(ByVal Op As Long) As Long
    r(LSR32(Op, 8) And &H7&) = Read32(((r(15) + 2) And &HFFFFFFFC) + (Op And &HFF&) * 4)
    Thumb_LoadPCRel = 3
End Function

Public Function Thumb_LoadStore(ByVal Op As Long) As Long
    Dim Rb As Long, Rd As Long, Addr As Long, L_Bit As Boolean, Off5 As Long
    Select Case (LSR32(Op, 12) And &HF&)
        Case 5
            Rb = LSR32(Op, 3) And &H7&: Rd = Op And &H7&
            Addr = ALU_Add32(r(Rb), r(LSR32(Op, 6) And &H7&), 0, False)
            If (Op And &H200&) = 0 Then
                L_Bit = (Op And &H800&) <> 0
                If L_Bit Then
                    If (Op And &H400&) <> 0 Then
                        r(Rd) = Read8(Addr) And &HFF&
                    Else
                        r(Rd) = Read32Rotated(Addr)
                    End If
                Else
                    If (Op And &H400&) <> 0 Then
                        Write8 Addr, r(Rd) And &HFF&
                    Else
                        Write32 Addr And &HFFFFFFFC, r(Rd)
                    End If
                End If
            Else
                Select Case (LSR32(Op, 10) And &H3&)
                    Case 0: Write16 Addr And &HFFFFFFFE, r(Rd) And &HFFFF&
                    Case 1: r(Rd) = SignExtend8(Read8(Addr))
                    Case 2: r(Rd) = Read16(Addr And &HFFFFFFFE) And &HFFFF&
                    Case 3: r(Rd) = SignExtend16(Read16(Addr And &HFFFFFFFE))
                End Select
            End If
        Case 6, 7
            L_Bit = (Op And &H800&) <> 0: Off5 = LSR32(Op, 6) And &H1F&
            Rb = LSR32(Op, 3) And &H7&: Rd = Op And &H7&
            If (Op And &H1000&) <> 0 Then
                Addr = ALU_Add32(r(Rb), Off5, 0, False)
                If L_Bit Then r(Rd) = Read8(Addr) And &HFF& Else Write8 Addr, r(Rd) And &HFF&
            Else
                Addr = ALU_Add32(r(Rb), Off5 * 4, 0, False)
                If L_Bit Then r(Rd) = Read32Rotated(Addr) Else Write32 Addr And &HFFFFFFFC, r(Rd)
            End If
        Case 8
            L_Bit = (Op And &H800&) <> 0: Off5 = (LSR32(Op, 6) And &H1F&) * 2
            Rb = LSR32(Op, 3) And &H7&: Rd = Op And &H7&
            Addr = ALU_Add32(r(Rb), Off5, 0, False)
            If L_Bit Then r(Rd) = Read16(Addr And &HFFFFFFFE) And &HFFFF& Else Write16 Addr And &HFFFFFFFE, r(Rd) And &HFFFF&
        Case 9
            L_Bit = (Op And &H800&) <> 0: Rd = LSR32(Op, 8) And &H7&
            Addr = ALU_Add32(r(13), (Op And &HFF&) * 4, 0, False)
            If L_Bit Then r(Rd) = Read32Rotated(Addr) Else Write32 Addr And &HFFFFFFFC, r(Rd)
    End Select
    Thumb_LoadStore = 2
End Function

Public Function Thumb_LoadAddress(ByVal Op As Long) As Long
    Dim Base As Long
    If (Op And &H800&) <> 0 Then Base = r(13) Else Base = (r(15) + 2) And &HFFFFFFFC
    r(LSR32(Op, 8) And &H7&) = ALU_Add32(Base, (Op And &HFF&) * 4, 0, False)
    Thumb_LoadAddress = 1
End Function

Public Function Thumb_StackOps(ByVal Op As Long) As Long
    If (LSR32(Op, 8) And &HFF&) = &HB0 Then
        Dim Off7 As Long: Off7 = (Op And &H7F&) * 4
        If (Op And &H80&) <> 0 Then
            r(13) = ALU_Sub32(r(13), Off7, 1, False)
        Else
            r(13) = ALU_Add32(r(13), Off7, 0, False)
        End If
        Thumb_StackOps = 1: Exit Function
    End If
    
    Dim IsPop As Boolean, R_Bit As Boolean, RegList As Long, i As Long
    IsPop = (Op And &H800&) <> 0: R_Bit = (Op And &H100&) <> 0: RegList = Op And &HFF&
    If IsPop Then
        For i = 0 To 7
            If (RegList And Pow2(i)) <> 0 Then
                r(i) = Read32(r(13) And &HFFFFFFFC)
                r(13) = ALU_Add32(r(13), 4, 0, False)
            End If
        Next i
        If R_Bit Then
            Dim RetAddr As Long: RetAddr = Read32(r(13) And &HFFFFFFFC)
            r(13) = ALU_Add32(r(13), 4, 0, False)
            ' ARMv4T: POP {PC}는 Thumb 모드를 유지
            r(15) = RetAddr And &HFFFFFFFE
        End If
    Else
        If R_Bit Then
            r(13) = ALU_Sub32(r(13), 4, 1, False)
            Write32 r(13) And &HFFFFFFFC, r(14)
        End If
        For i = 7 To 0 Step -1
            If (RegList And Pow2(i)) <> 0 Then
                r(13) = ALU_Sub32(r(13), 4, 1, False)
                Write32 r(13) And &HFFFFFFFC, r(i)
            End If
        Next i
    End If
    Thumb_StackOps = 3
End Function

Public Function Thumb_MultipleLoadStore(ByVal Op As Long) As Long
    Dim IsLoad As Boolean, Rb As Long, RegList As Long, Addr As Long, i As Long
    IsLoad = (Op And &H800&) <> 0: Rb = LSR32(Op, 8) And &H7&: RegList = Op And &HFF&
    Addr = r(Rb) And &HFFFFFFFC
    For i = 0 To 7
        If (RegList And Pow2(i)) <> 0 Then
            If IsLoad Then r(i) = Read32(Addr) Else Write32 Addr, r(i)
            Addr = ALU_Add32(Addr, 4, 0, False)
        End If
    Next i
    If Not (IsLoad And ((RegList And Pow2(Rb)) <> 0)) Then r(Rb) = Addr
    Thumb_MultipleLoadStore = 3
End Function

Public Function Thumb_CondBranch(ByVal Op As Long) As Long
    If CheckCondition(LSR32(Op, 8) And &HF&) Then
        r(15) = ALU_Add32(r(15) + 2, SignExtend8(Op And &HFF&) * 2, 0, False) And &HFFFFFFFE
        Thumb_CondBranch = 3
    Else
        Thumb_CondBranch = 1
    End If
End Function

Public Function Thumb_UncondBranch(ByVal Op As Long) As Long
    Dim Off11 As Long: Off11 = Op And &H7FF&
    If (Off11 And &H400&) <> 0 Then Off11 = Off11 Or &HFFFFF800
    r(15) = ALU_Add32(r(15) + 2, Off11 * 2, 0, False) And &HFFFFFFFE
    Thumb_UncondBranch = 3
End Function

Public Function Thumb_LongBranchLink(ByVal Op As Long) As Long
    Dim Off11 As Long: Off11 = Op And &H7FF&
    If (Op And &H800&) = 0 Then
        If (Off11 And &H400&) <> 0 Then Off11 = Off11 Or &HFFFFF800
        r(14) = ALU_Add32(r(15) + 2, LSL32(Off11, 12), 0, False)
        Thumb_LongBranchLink = 1
    Else
        Dim NextPC As Long: NextPC = r(15)
        r(15) = ALU_Add32(r(14), Off11 * 2, 0, False) And &HFFFFFFFE
        r(14) = NextPC Or 1&
        Thumb_LongBranchLink = 3
    End If
End Function

' --- [공통 예외(SWI/IRQ) 및 플래그 헬퍼] ---
Public Sub HandleSWI(ByVal CommentNum As Long)
    Dim OldCPSR As Long: OldCPSR = CPSR
    SwitchMode MODE_SVC: SPSR = OldCPSR
    r(14) = r(15)
    CPSR = (CPSR And (Not FLAG_T)) Or FLAG_I
    r(15) = &H8&
End Sub

Public Sub CheckHardwareIRQ()
    If (CPSR And FLAG_I) <> 0 Then Exit Sub
    Dim IME As Long, IE As Long, IF_Reg As Long
    IME = IORAM(&H208) And 1&
    IE = IORAM(&H200) Or LSL32(IORAM(&H201), 8)
    IF_Reg = IORAM(&H202) Or LSL32(IORAM(&H203), 8)
    If IME = 1 And ((IE And IF_Reg) <> 0) Then
        Dim OldCPSR As Long: OldCPSR = CPSR
        SwitchMode MODE_IRQ: SPSR = OldCPSR
        r(14) = r(15) + 4
        CPSR = (CPSR And (Not FLAG_T)) Or FLAG_I
        r(15) = &H18&
    End If
End Sub

Private Sub SetLogicalFlags(ByVal Res As Long, ByVal ShifterCarry As Long, ByVal S_Bit As Boolean)
    If Not S_Bit Then Exit Sub
    If (Res And &H80000000) <> 0 Then CPSR = CPSR Or FLAG_N Else CPSR = CPSR And (Not FLAG_N)
    If Res = 0 Then CPSR = CPSR Or FLAG_Z Else CPSR = CPSR And (Not FLAG_Z)
    If ShifterCarry <> 0 Then CPSR = CPSR Or FLAG_C Else CPSR = CPSR And (Not FLAG_C)
End Sub

Public Function SignExtend8(ByVal Val8 As Long) As Long
    If (Val8 And &H80&) <> 0 Then SignExtend8 = Val8 Or &HFFFFFF00 Else SignExtend8 = Val8 And &HFF&
End Function

Public Function SignExtend16(ByVal Val16 As Long) As Long
    If (Val16 And &H8000&) <> 0 Then SignExtend16 = Val16 Or &HFFFF0000 Else SignExtend16 = Val16 And &HFFFF&
End Function

Public Sub InitARM7()
    Dim i As Long
    For i = 0 To 15
        r(i) = 0
    Next i
    CPSR = &H1F&          ' System 모드 (또는 &HD3& Supervisor 모드)
    
    'BiosReadLocked = False
End Sub
