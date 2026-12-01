Attribute VB_Name = "modMain"
Option Explicit

Public Declare Function QueryPerformanceCounter Lib "kernel32" (lpPerformanceCount As Currency) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32" (lpFrequency As Currency) As Long
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Const CYCLES_HDRAW As Long = 960
Public Const CYCLES_SCANLINE As Long = 1232
Public Const TOTAL_SCANLINES As Long = 228

Public Const DISPSTAT_VBLANK As Long = &H1&
Public Const DISPSTAT_HBLANK As Long = &H2&
Public Const DISPSTAT_VCOUNT As Long = &H4&
Public Const DISPSTAT_VBLANK_IRQ As Long = &H8&
Public Const DISPSTAT_HBLANK_IRQ As Long = &H10&
Public Const DISPSTAT_VCOUNT_IRQ As Long = &H20&

Public Const IRQ_VBLANK As Long = &H1&
Public Const IRQ_HBLANK As Long = &H2&
Public Const IRQ_VCOUNT As Long = &H4&
Public Const IRQ_KEYPAD As Long = &H1000&

Public IsRunning As Boolean
Public CPU_Halted As Boolean
' === modMain.bas 상단 선언부에 추가 ===
Public IsPaused As Boolean
Public BreakpointEnabled As Boolean
Public BreakpointAddr As Long

Public Sub ResetEmulatorState()
    InitMemory
    If Not IsROMLoaded Then
        InitNintendoLogoHeader
    End If
    InitPPU
    ReloadAffineReferencePoints
    InitAPU
    ResetCPU
    InitInput
End Sub

Public Sub InitNintendoLogoHeader()
    Dim LogoHex As Variant, i As Long
    
    If GameROMSize < 256 Then
        GameROMSize = 256
        ReDim GameROM(0 To 255) As Byte
    End If
    
    LogoHex = Array( _
        &H24, &HFF, &HAE, &H51, &H69, &H9A, &HA2, &H21, &H3D, &H84, &H82, &HA, &H84, &HE4, &H9, &HAD, _
        &H11, &H24, &H8B, &H98, &HC0, &H81, &H7F, &H21, &HA3, &H52, &HBE, &H19, &H93, &H9, &HCE, &H20, _
        &H10, &H46, &H4A, &H4A, &HF8, &H27, &H31, &HEC, &H58, &HC7, &HE8, &H33, &H82, &HE3, &HCE, &HBF, _
        &H85, &HF4, &HDF, &H94, &HCE, &H4B, &H9, &HC1, &H94, &H56, &H8A, &HC0, &H13, &H72, &HA7, &HFC, _
        &H9F, &H84, &H4D, &H73, &HA3, &HCA, &H9A, &H61, &H58, &H97, &HA3, &H27, &HFC, &H3, &H98, &H76, _
        &H23, &H1D, &HC7, &H61, &H3, &H4, &HAE, &H56, &HBF, &H38, &H84, &H0, &H40, &HA7, &HE, &HFD, _
        &HFF, &H52, &HFE, &H3, &H6F, &H95, &H30, &HF1, &H97, &HFB, &HC0, &H85, &H60, &HD6, &H80, &H25, _
        &HA9, &H63, &HBE, &H3, &H1, &H4E, &H38, &HE2, &HF9, &HA2, &H34, &HFF, &HBB, &H3E, &H3, &H44, _
        &H78, &H0, &H90, &HCB, &H88, &H11, &H3A, &H94, &H65, &HC0, &H7C, &H63, &H87, &HF0, &H3C, &HAF, _
        &HD6, &H25, &HE4, &H8B, &H38, &HA, &HAC, &H72, &H21, &HD4, &HF8, &H7)
    
    For i = 0 To UBound(LogoHex)
        GameROM(&H4 + i) = CByte(LogoHex(i))
    Next i
    
    ' GBA 카트리지 헤더 고정 바이트 (0xB2 = 0x96)
    GameROM(&HB2) = &H96
    
    ' 0xA0 ~ 0xBC 헤더 체크섬 계산 (0xBD)
    Dim Chk As Long
    For i = &HA0 To &HBC
        Chk = Chk - GameROM(i)
    Next i
    GameROM(&HBD) = CByte((Chk - &H19) And &HFF&)
    
    ' 0x08000000 카트리지 엔트리 포인트에 무한 대기 루프(B .) 배치
    GameROM(0) = &HFE: GameROM(1) = &HFF: GameROM(2) = &HFF: GameROM(3) = &HEA
End Sub
'''
Public Sub RunFrame()
    Dim Scanline As Long, Cycles As Long, DispStat As Long, VCountTarget As Long
    For Scanline = 0 To TOTAL_SCANLINES - 1
        IORAM(&H6) = Scanline And &HFF&: IORAM(&H7) = 0
        DispStat = CLng(IORAM(&H4)) Or (CLng(IORAM(&H5)) * 256&)
        DispStat = DispStat And (Not DISPSTAT_HBLANK)
        VCountTarget = IORAM(&H5)
        
        If Scanline = VCountTarget Then
            DispStat = DispStat Or DISPSTAT_VCOUNT
            If (DispStat And DISPSTAT_VCOUNT_IRQ) <> 0 Then RequestIRQ IRQ_VCOUNT
        Else
            DispStat = DispStat And (Not DISPSTAT_VCOUNT)
        End If
        
        If Scanline = 160 Then
            DispStat = DispStat Or DISPSTAT_VBLANK
            If (DispStat And DISPSTAT_VBLANK_IRQ) <> 0 Then RequestIRQ IRQ_VBLANK
            TriggerDMAByTiming 1 ' VBlank DMA
        ElseIf Scanline = 227 Then
            DispStat = DispStat And (Not DISPSTAT_VBLANK)
            ReloadAffineReferencePoints
        End If
        
        WriteDispStat DispStat
        Cycles = ExecuteCycles(CYCLES_HDRAW)
        
        ' RunFrame 내부 두 번의 ExecuteCycles 호출 직후에 각각 1줄 추가:
        If IsPaused Then Exit Sub
        
        If Scanline < 160 Then RenderScanline Scanline
        
        DispStat = CLng(IORAM(&H4)) Or (CLng(IORAM(&H5)) * 256&)
        DispStat = DispStat Or DISPSTAT_HBLANK
        WriteDispStat DispStat
        If (DispStat And DISPSTAT_HBLANK_IRQ) <> 0 Then RequestIRQ IRQ_HBLANK
        If Scanline < 160 Then TriggerDMAByTiming 2 ' HBlank DMA
        
        ExecuteCycles (CYCLES_SCANLINE - Cycles)
        ' RunFrame 내부 두 번의 ExecuteCycles 호출 직후에 각각 1줄 추가:
        If IsPaused Then Exit Sub
    Next Scanline
End Sub

Private Function ExecuteCycles(ByVal TargetCycles As Long) As Long
    Dim Elapsed As Long, StepCyc As Long
    While Elapsed < TargetCycles
        If (CPSR And FLAG_I) = 0 Then
            If (IORAM(&H208) And 1) <> 0 Then
                If ((IORAM(&H200) And IORAM(&H202)) Or (IORAM(&H201) And IORAM(&H203))) <> 0 Then
                    CheckHardwareIRQ
                End If
            End If
        End If
        
        If CPU_Halted Then
            Elapsed = TargetCycles
        Else
            StepCyc = StepCPU()
            Elapsed = Elapsed + StepCyc
            If BreakpointEnabled Then
                If r(15) = BreakpointAddr Then
                    IsPaused = True
                    Exit Function
                End If
            End If
        End If
    Wend
    
    ' 명령어마다가 아닌 스캔라인 블록 단위로 1회 일괄 갱신 (속도 대폭 향상)
    StepAPU Elapsed
    ExecuteCycles = Elapsed
End Function
'''


Public Sub RequestIRQ(ByVal IrqBit As Long)
    Dim CurrentIF As Long, CurrentIE As Long
    CurrentIF = (IORAM(&H202) Or LSL32(IORAM(&H203), 8)) Or IrqBit
    IORAM(&H202) = CurrentIF And &HFF&: IORAM(&H203) = LSR32(CurrentIF, 8) And &HFF&
    CurrentIE = IORAM(&H200) Or LSL32(IORAM(&H201), 8)
    If (CurrentIE And CurrentIF) <> 0 Then CPU_Halted = False
End Sub

Private Sub WriteDispStat(ByVal Val16 As Long)
    IORAM(&H4) = Val16 And &HFF&: IORAM(&H5) = LSR32(Val16, 8) And &HFF&
End Sub

' === modMain.bas 하단에 추가 (1명령어 스텝 실행) ===
Public Sub StepSingleInstruction()
    Dim StepCyc As Long
    If (CPSR And FLAG_I) = 0 Then
        If (IORAM(&H208) And 1) <> 0 Then
            If ((IORAM(&H200) And IORAM(&H202)) Or (IORAM(&H201) And IORAM(&H203))) <> 0 Then
                CheckHardwareIRQ
            End If
        End If
    End If
    
    If CPU_Halted Then
        StepCyc = 4
    Else
        StepCyc = StepCPU()
    End If
    StepAPU StepCyc
End Sub
