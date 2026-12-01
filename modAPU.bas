Attribute VB_Name = "modAPU"
Option Explicit

Private Type PSGChannel
    Enabled As Boolean
    DacEnabled As Boolean
    FreqReg As Long
    Timer As Double
    Duty As Long
    DutyStep As Long
    Volume As Long
    InitVolume As Long
    EnvDir As Long
    EnvPeriod As Long
    EnvTimer As Long
    LengthCounter As Long
    LengthEnable As Boolean
    SweepPeriod As Long
    SweepShift As Long
    SweepNegate As Boolean
    SweepTimer As Long
End Type

Private Ch1 As PSGChannel
Private Ch2 As PSGChannel
Private DutyTable(0 To 3, 0 To 7) As Long

' PSG 채널 3 (Wave RAM 2뱅크 x 16바이트 = 64 x 4비트 샘플)
Private Ch3Enabled As Boolean
Private Ch3DacEnable As Boolean
Private Ch3Dim64 As Boolean
Private Ch3BankSelect As Long
Private Ch3CurBank As Long
Private Ch3Pos As Long
Private Ch3FreqReg As Long
Private Ch3Timer As Double
Private Ch3VolCode As Long
Private Ch3Force75 As Boolean
Private Ch3Length As Long
Private Ch3LengthEnable As Boolean
Private WaveRAM(0 To 1, 0 To 15) As Byte

' PSG 채널 4 (LFSR 노이즈)
Private Ch4Enabled As Boolean
Private Ch4DacEnable As Boolean
Private Ch4Volume As Long
Private Ch4InitVol As Long
Private Ch4EnvDir As Long
Private Ch4EnvPeriod As Long
Private Ch4EnvTimer As Long
Private Ch4Length As Long
Private Ch4LengthEnable As Boolean
Private Ch4DivRatio As Long
Private Ch4ShiftClock As Long
Private Ch4Width7 As Boolean
Private Ch4LFSR As Long
Private Ch4Timer As Double

Private FrameSeqCycles As Long
Private FrameSeqStep As Long

' Direct Sound FIFO A / B (각 32바이트 링 버퍼)
Private FifoA(0 To 31) As Byte
Private FifoARead As Long
Private FifoAWrite As Long
Private FifoACount As Long
Private FifoALatch As Long

Private FifoB(0 To 31) As Byte
Private FifoBRead As Long
Private FifoBWrite As Long
Private FifoBCount As Long
Private FifoBLatch As Long

' 하드웨어 타이머 TM0 ~ TM3
Private TimerReload(0 To 3) As Long
Private TimerCounter(0 To 3) As Long
Private TimerCtrl(0 To 3) As Long
Private TimerSubCyc(0 To 3) As Long
Private TimerPrescale(0 To 3) As Long

' 동적 레이트 제어(DRC) 및 리샘플링 상수
Private Const BASE_CYCLES_PER_SAMPLE As Double = 16777216# / 44100#
Private Const TARGET_QUEUE_BYTES As Long = 10240 ' 약 58ms (지연 최소화 + 끊김 방지)
Private CurCyclesPerSample As Double
Private SampleCycles As Double

' 출력 필터 상태 (1차 LPF + DC 블로커)
' ※ LPF_ALPHA: 0.50(부드러움) ~ 0.75(선명함), 기본 0.62 (약 6.8kHz 컷오프)
Private Const LPF_ALPHA As Single = 0.62!
Private Const DC_COEFF As Single = 0.996!
Private LpfStateL As Single
Private LpfStateR As Single
Private DcPrevInL As Single
Private DcPrevOutL As Single
Private DcPrevInR As Single
Private DcPrevOutR As Single

Private AudioBuffer(0 To 4095) As Integer
Private BufferIdx As Long

Public Sub InitAPU()
    Dim i As Long, b As Long
    
    DutyTable(0, 7) = 1
    DutyTable(1, 0) = 1: DutyTable(1, 7) = 1
    DutyTable(2, 0) = 1: DutyTable(2, 5) = 1: DutyTable(2, 6) = 1: DutyTable(2, 7) = 1
    DutyTable(3, 1) = 1: DutyTable(3, 2) = 1: DutyTable(3, 3) = 1
    DutyTable(3, 4) = 1: DutyTable(3, 5) = 1: DutyTable(3, 6) = 1
    
    ResetPSGChannels
    
    For b = 0 To 1
        For i = 0 To 15
            WaveRAM(b, i) = 0
        Next i
    Next b
    
    ResetFifoA
    ResetFifoB
    
    For i = 0 To 3
        TimerReload(i) = 0: TimerCounter(i) = 0: TimerCtrl(i) = 0
        TimerSubCyc(i) = 0: TimerPrescale(i) = 1
    Next i
    
    ' GBA SOUNDBIAS 기본값 (0x0200)
    IORAM(&H88) = &H0
    IORAM(&H89) = &H2
    
    CurCyclesPerSample = BASE_CYCLES_PER_SAMPLE
    SampleCycles = 0#
    BufferIdx = 0
    
    LpfStateL = 0!: LpfStateR = 0!
    DcPrevInL = 0!: DcPrevOutL = 0!
    DcPrevInR = 0!: DcPrevOutR = 0!
    
    ClearAudioQueue
End Sub

Private Sub ResetPSGChannels()
    Ch1.Enabled = False: Ch1.DacEnabled = False: Ch1.Volume = 0: Ch1.FreqReg = 0
    Ch2.Enabled = False: Ch2.DacEnabled = False: Ch2.Volume = 0: Ch2.FreqReg = 0
    
    Ch3Enabled = False: Ch3DacEnable = False: Ch3Dim64 = False
    Ch3BankSelect = 0: Ch3CurBank = 0: Ch3Pos = 0: Ch3FreqReg = 0
    Ch3VolCode = 0: Ch3Force75 = False: Ch3Length = 0: Ch3LengthEnable = False
    
    Ch4Enabled = False: Ch4DacEnable = False: Ch4Volume = 0: Ch4LFSR = &H7FFF&
    Ch4Length = 0: Ch4LengthEnable = False: Ch4DivRatio = 0: Ch4ShiftClock = 0
    
    FrameSeqCycles = 0: FrameSeqStep = 0
End Sub

Private Sub ResetFifoA()
    FifoARead = 0: FifoAWrite = 0: FifoACount = 0: FifoALatch = 0
End Sub

Private Sub ResetFifoB()
    FifoBRead = 0: FifoBWrite = 0: FifoBCount = 0: FifoBLatch = 0
End Sub

Public Sub PushFifoAByte(ByVal Value As Byte)
    If FifoACount < 32 Then
        FifoA(FifoAWrite) = Value
        FifoAWrite = (FifoAWrite + 1) And 31&
        FifoACount = FifoACount + 1
    End If
End Sub

Public Sub PushFifoBByte(ByVal Value As Byte)
    If FifoBCount < 32 Then
        FifoB(FifoBWrite) = Value
        FifoBWrite = (FifoBWrite + 1) And 31&
        FifoBCount = FifoBCount + 1
    End If
End Sub

Public Function ReadAPUByte(ByVal Offset As Long) As Byte
    If Offset = &H84& Then
        Dim st As Long
        If Ch1.Enabled Then st = st Or &H1&
        If Ch2.Enabled Then st = st Or &H2&
        If Ch3Enabled Then st = st Or &H4&
        If Ch4Enabled Then st = st Or &H8&
        ReadAPUByte = CByte((IORAM(&H84) And &H80) Or st)
    ElseIf Offset >= &H90& And Offset <= &H9F& Then
        ' CPU는 현재 재생 중인 뱅크의 반대편 Wave RAM에 접근
        ReadAPUByte = WaveRAM(1 - Ch3BankSelect, Offset - &H90&)
    Else
        ReadAPUByte = IORAM(Offset)
    End If
End Function

Public Sub WriteAPURegister(ByVal Offset As Long, ByVal Value As Byte)
    ' Wave RAM 쓰기는 마스터 사운드 꺼짐 상태에서도 허용
    If Offset >= &H90& And Offset <= &H9F& Then
        WaveRAM(1 - Ch3BankSelect, Offset - &H90&) = Value
        IORAM(Offset) = Value
        Exit Sub
    End If
    
    IORAM(Offset) = Value
    
    ' SOUNDCNT_X(0x84)가 비활성일 때는 PSG 레지스터 쓰기 무시
    If Offset <= &H81& And ((IORAM(&H84) And &H80) = 0) Then Exit Sub
    
    Select Case Offset
        ' --- PSG Ch1 ---
        Case &H60
            Ch1.SweepPeriod = (Value \ 16&) And &H7&
            Ch1.SweepNegate = (Value And &H8&) <> 0
            Ch1.SweepShift = Value And &H7&
        Case &H62
            Ch1.Duty = (Value \ 64&) And &H3&
            Ch1.LengthCounter = 64 - (Value And &H3F&)
        Case &H63
            Ch1.InitVolume = (Value \ 16&) And &HF&
            If (Value And &H8&) <> 0 Then Ch1.EnvDir = 1 Else Ch1.EnvDir = 0
            Ch1.EnvPeriod = Value And &H7&
            Ch1.DacEnabled = ((Value And &HF8&) <> 0)
            If Not Ch1.DacEnabled Then Ch1.Enabled = False
        Case &H64
            Ch1.FreqReg = (Ch1.FreqReg And &H700&) Or Value
        Case &H65
            Ch1.FreqReg = (Ch1.FreqReg And &HFF&) Or ((Value And &H7&) * 256&)
            Ch1.LengthEnable = (Value And &H40&) <> 0
            If (Value And &H80&) <> 0 Then TriggerSquare Ch1, True
            
        ' --- PSG Ch2 ---
        Case &H68
            Ch2.Duty = (Value \ 64&) And &H3&
            Ch2.LengthCounter = 64 - (Value And &H3F&)
        Case &H69
            Ch2.InitVolume = (Value \ 16&) And &HF&
            If (Value And &H8&) <> 0 Then Ch2.EnvDir = 1 Else Ch2.EnvDir = 0
            Ch2.EnvPeriod = Value And &H7&
            Ch2.DacEnabled = ((Value And &HF8&) <> 0)
            If Not Ch2.DacEnabled Then Ch2.Enabled = False
        Case &H6C
            Ch2.FreqReg = (Ch2.FreqReg And &H700&) Or Value
        Case &H6D
            Ch2.FreqReg = (Ch2.FreqReg And &HFF&) Or ((Value And &H7&) * 256&)
            Ch2.LengthEnable = (Value And &H40&) <> 0
            If (Value And &H80&) <> 0 Then TriggerSquare Ch2, False
            
        ' --- PSG Ch3 (Wave) ---
        Case &H70
            Ch3Dim64 = ((Value And &H20&) <> 0)
            Ch3BankSelect = (Value \ 64&) And 1&
            Ch3DacEnable = ((Value And &H80&) <> 0)
            If Not Ch3DacEnable Then Ch3Enabled = False
        Case &H72
            Ch3Length = 256 - CLng(Value)
        Case &H73
            Ch3VolCode = (Value \ 32&) And 3&
            Ch3Force75 = ((Value And &H80&) <> 0)
        Case &H74
            Ch3FreqReg = (Ch3FreqReg And &H700&) Or Value
        Case &H75
            Ch3FreqReg = (Ch3FreqReg And &HFF&) Or ((Value And &H7&) * 256&)
            Ch3LengthEnable = ((Value And &H40&) <> 0)
            If (Value And &H80&) <> 0 Then
                If Ch3DacEnable Then
                    Ch3Enabled = True
                    If Ch3Length = 0 Then Ch3Length = 256
                    Ch3Pos = 0
                    Ch3CurBank = Ch3BankSelect
                    Ch3Timer = (2048 - Ch3FreqReg) * 8#
                End If
            End If
            
        ' --- PSG Ch4 (Noise) ---
        Case &H78
            Ch4Length = 64 - (Value And &H3F&)
        Case &H79
            Ch4InitVol = (Value \ 16&) And &HF&
            If (Value And &H8&) <> 0 Then Ch4EnvDir = 1 Else Ch4EnvDir = 0
            Ch4EnvPeriod = Value And &H7&
            Ch4DacEnable = ((Value And &HF8&) <> 0)
            If Not Ch4DacEnable Then Ch4Enabled = False
        Case &H7C
            Ch4DivRatio = Value And 7&
            Ch4Width7 = ((Value And &H8&) <> 0)
            Ch4ShiftClock = (Value \ 16&) And &HF&
        Case &H7D
            Ch4LengthEnable = ((Value And &H40&) <> 0)
            If (Value And &H80&) <> 0 Then
                If Ch4DacEnable Then
                    Ch4Enabled = True
                    If Ch4Length = 0 Then Ch4Length = 64
                    Ch4Volume = Ch4InitVol
                    Ch4EnvTimer = Ch4EnvPeriod
                    Ch4LFSR = &H7FFF&
                    Ch4Timer = GetCh4Period()
                End If
            End If
            
        ' --- 사운드 마스터 / FIFO 제어 ---
        Case &H83 ' SOUNDCNT_H 상위 바이트
            If (Value And &H8&) <> 0 Then ResetFifoA
            If (Value And &H80&) <> 0 Then ResetFifoB
        Case &H84 ' SOUNDCNT_X
            If (Value And &H80&) = 0 Then ResetPSGChannels
    End Select
End Sub

Public Sub WriteTimerReg(ByVal Offset As Long, ByVal Value As Byte)
    Dim Ch As Long, subOff As Long, oldCtrl As Long
    Ch = (Offset - &H100&) \ 4&
    subOff = Offset And 3&
    
    Select Case subOff
        Case 0
            TimerReload(Ch) = (TimerReload(Ch) And &HFF00&) Or CLng(Value)
        Case 1
            TimerReload(Ch) = (TimerReload(Ch) And &HFF&) Or (CLng(Value) * 256&)
        Case 2
            oldCtrl = TimerCtrl(Ch)
            TimerCtrl(Ch) = Value
            IORAM(Offset) = Value
            
            Select Case (Value And 3&)
                Case 0: TimerPrescale(Ch) = 1
                Case 1: TimerPrescale(Ch) = 64
                Case 2: TimerPrescale(Ch) = 256
                Case 3: TimerPrescale(Ch) = 1024
            End Select
            
            If ((oldCtrl And &H80&) = 0) And ((Value And &H80&) <> 0) Then
                TimerCounter(Ch) = TimerReload(Ch)
                TimerSubCyc(Ch) = 0
            End If
        Case 3
            IORAM(Offset) = Value
    End Select
End Sub

Public Function ReadTimerByte(ByVal Offset As Long) As Byte
    Dim Ch As Long, subOff As Long
    Ch = (Offset - &H100&) \ 4&
    subOff = Offset And 3&
    Select Case subOff
        Case 0: ReadTimerByte = TimerCounter(Ch) And &HFF&
        Case 1: ReadTimerByte = (TimerCounter(Ch) \ 256&) And &HFF&
        Case Else: ReadTimerByte = IORAM(Offset)
    End Select
End Function

Private Sub TriggerSquare(ByRef Ch As PSGChannel, ByVal HasSweep As Boolean)
    If Not Ch.DacEnabled Then Ch.Enabled = False: Exit Sub
    Ch.Enabled = True
    If Ch.LengthCounter = 0 Then Ch.LengthCounter = 64
    Ch.Volume = Ch.InitVolume
    Ch.EnvTimer = Ch.EnvPeriod
    Ch.Timer = (2048 - Ch.FreqReg) * 16#
    If HasSweep Then
        If Ch.SweepPeriod > 0 Then Ch.SweepTimer = Ch.SweepPeriod Else Ch.SweepTimer = 8
    End If
End Sub

Private Function GetCh4Period() As Double
    Dim shiftPow As Long
    If Ch4ShiftClock >= 14 Then
        GetCh4Period = 1048576#
        Exit Function
    End If
    shiftPow = Pow2(Ch4ShiftClock)
    If Ch4DivRatio = 0 Then
        GetCh4Period = 32# * shiftPow
    Else
        GetCh4Period = 64# * Ch4DivRatio * shiftPow
    End If
End Function

' 정밀 사이클 분배 루프: 타이머는 100% 원클럭 유지, 오디오 리샘플링만 DRC로 미세 동기화
Public Sub StepAPU(ByVal Cycles As Long)
    If Cycles <= 0 Then Exit Sub
    
    Dim RemCycles As Long, Need As Long
    Dim MasterOn As Boolean
    MasterOn = ((IORAM(&H84) And &H80&) <> 0)
    RemCycles = Cycles
    
    While RemCycles > 0
        Need = CLng(Int(CurCyclesPerSample - SampleCycles)) + 1
        If Need < 1 Then Need = 1
        
        If Need > RemCycles Then
            StepTimers RemCycles
            If MasterOn Then
                FrameSeqCycles = FrameSeqCycles + RemCycles
                If FrameSeqCycles >= 32768 Then
                    FrameSeqCycles = FrameSeqCycles - 32768
                    StepFrameSequencer
                End If
            End If
            SampleCycles = SampleCycles + RemCycles
            RemCycles = 0
        Else
            StepTimers Need
            If MasterOn Then
                FrameSeqCycles = FrameSeqCycles + Need
                If FrameSeqCycles >= 32768 Then
                    FrameSeqCycles = FrameSeqCycles - 32768
                    StepFrameSequencer
                End If
            End If
            SampleCycles = SampleCycles + Need
            RemCycles = RemCycles - Need
            
            While SampleCycles >= CurCyclesPerSample
                SampleCycles = SampleCycles - CurCyclesPerSample
                GenerateSample MasterOn
            Wend
        End If
    Wend
End Sub

Private Sub StepTimers(ByVal Cycles As Long)
    Dim Ch As Long, ctrl As Long, ticks As Long, newVal As Long
    Dim prevOverflow As Long
    
    prevOverflow = 0
    For Ch = 0 To 3
        ctrl = TimerCtrl(Ch)
        If (ctrl And &H80&) <> 0 Then
            If (Ch > 0) And ((ctrl And &H4&) <> 0) Then
                ticks = prevOverflow
            Else
                TimerSubCyc(Ch) = TimerSubCyc(Ch) + Cycles
                If TimerPrescale(Ch) = 1 Then
                    ticks = TimerSubCyc(Ch)
                    TimerSubCyc(Ch) = 0
                Else
                    ticks = TimerSubCyc(Ch) \ TimerPrescale(Ch)
                    TimerSubCyc(Ch) = TimerSubCyc(Ch) - (ticks * TimerPrescale(Ch))
                End If
            End If
            
            prevOverflow = 0
            If ticks > 0 Then
                newVal = TimerCounter(Ch) + ticks
                If newVal >= 65536 Then
                    Do While newVal >= 65536
                        newVal = newVal - 65536 + TimerReload(Ch)
                        prevOverflow = prevOverflow + 1
                    Loop
                    TimerCounter(Ch) = newVal
                    
                    If (ctrl And &H40&) <> 0 Then RequestIRQ Pow2(3 + Ch)
                    If Ch <= 1 Then OnSoundTimerOverflow Ch
                Else
                    TimerCounter(Ch) = newVal
                End If
            End If
        Else
            prevOverflow = 0
        End If
    Next Ch
End Sub

Private Sub OnSoundTimerOverflow(ByVal TimerIdx As Long)
    Dim SndHHi As Byte, b As Byte
    SndHHi = IORAM(&H83)
    
    ' Direct Sound A (Bit 2: 0=TM0, 1=TM1)
    If (((SndHHi \ 4&) And 1&) = TimerIdx) Then
        If FifoACount > 0 Then
            b = FifoA(FifoARead)
            FifoARead = (FifoARead + 1) And 31&
            FifoACount = FifoACount - 1
            If b >= 128 Then FifoALatch = CLng(b) - 256& Else FifoALatch = CLng(b)
        End If
        If FifoACount <= 16 Then RequestSoundFifoDMA &H40000A0
    End If
    
    ' Direct Sound B (Bit 6: 0=TM0, 1=TM1)
    If (((SndHHi \ 64&) And 1&) = TimerIdx) Then
        If FifoBCount > 0 Then
            b = FifoB(FifoBRead)
            FifoBRead = (FifoBRead + 1) And 31&
            FifoBCount = FifoBCount - 1
            If b >= 128 Then FifoBLatch = CLng(b) - 256& Else FifoBLatch = CLng(b)
        End If
        If FifoBCount <= 16 Then RequestSoundFifoDMA &H40000A4
    End If
End Sub

Private Sub StepFrameSequencer()
    ' 256Hz Length Counter
    If (FrameSeqStep And 1&) = 0 Then
        If Ch1.LengthEnable And Ch1.LengthCounter > 0 Then
            Ch1.LengthCounter = Ch1.LengthCounter - 1
            If Ch1.LengthCounter = 0 Then Ch1.Enabled = False
        End If
        If Ch2.LengthEnable And Ch2.LengthCounter > 0 Then
            Ch2.LengthCounter = Ch2.LengthCounter - 1
            If Ch2.LengthCounter = 0 Then Ch2.Enabled = False
        End If
        If Ch3LengthEnable And Ch3Length > 0 Then
            Ch3Length = Ch3Length - 1
            If Ch3Length = 0 Then Ch3Enabled = False
        End If
        If Ch4LengthEnable And Ch4Length > 0 Then
            Ch4Length = Ch4Length - 1
            If Ch4Length = 0 Then Ch4Enabled = False
        End If
    End If
    
    ' 128Hz Sweep (Ch1)
    If FrameSeqStep = 2 Or FrameSeqStep = 6 Then
        If Ch1.Enabled And Ch1.SweepPeriod > 0 Then
            Ch1.SweepTimer = Ch1.SweepTimer - 1
            If Ch1.SweepTimer <= 0 Then
                Ch1.SweepTimer = Ch1.SweepPeriod
                Dim Delta As Long: Delta = Ch1.FreqReg \ Pow2(Ch1.SweepShift)
                Dim NewFreq As Long
                If Ch1.SweepNegate Then NewFreq = Ch1.FreqReg - Delta Else NewFreq = Ch1.FreqReg + Delta
                If NewFreq > 2047 Then
                    Ch1.Enabled = False
                ElseIf NewFreq >= 0 And Ch1.SweepShift > 0 Then
                    Ch1.FreqReg = NewFreq
                End If
            End If
        End If
    End If
    
    ' 64Hz Envelope (Ch1, Ch2, Ch4)
    If FrameSeqStep = 7 Then
        UpdateEnvelope Ch1
        UpdateEnvelope Ch2
        If Ch4Enabled And Ch4EnvPeriod > 0 Then
            Ch4EnvTimer = Ch4EnvTimer - 1
            If Ch4EnvTimer <= 0 Then
                Ch4EnvTimer = Ch4EnvPeriod
                If Ch4EnvDir = 1 And Ch4Volume < 15 Then
                    Ch4Volume = Ch4Volume + 1
                ElseIf Ch4EnvDir = 0 And Ch4Volume > 0 Then
                    Ch4Volume = Ch4Volume - 1
                End If
            End If
        End If
    End If
    
    FrameSeqStep = (FrameSeqStep + 1) And 7&
End Sub

Private Sub UpdateEnvelope(ByRef Ch As PSGChannel)
    If Not Ch.Enabled Or Ch.EnvPeriod = 0 Then Exit Sub
    Ch.EnvTimer = Ch.EnvTimer - 1
    If Ch.EnvTimer <= 0 Then
        Ch.EnvTimer = Ch.EnvPeriod
        If Ch.EnvDir = 1 And Ch.Volume < 15 Then
            Ch.Volume = Ch.Volume + 1
        ElseIf Ch.EnvDir = 0 And Ch.Volume > 0 Then
            Ch.Volume = Ch.Volume - 1
        End If
    End If
End Sub

Private Sub GenerateSample(ByVal MasterOn As Boolean)
    Dim RawL As Single, RawR As Single
    
    If MasterOn Then
        Dim Out1 As Long, Out2 As Long, Out3 As Long, Out4 As Long
        Out1 = StepSquareWave(Ch1)
        Out2 = StepSquareWave(Ch2)
        Out3 = StepWaveChannel()
        Out4 = StepNoiseChannel()
        
        Dim SndLLo As Long, SndLHi As Long, SndHLo As Long, SndHHi As Long
        SndLLo = IORAM(&H80)
        SndLHi = IORAM(&H81)
        SndHLo = IORAM(&H82)
        SndHHi = IORAM(&H83)
        
        ' PSG 4채널 좌/우 라우팅 (IORAM(&H81) Bits 4~7: Left, Bits 0~3: Right)
        Dim LeftPsg As Long, RightPsg As Long
        If (SndLHi And &H10&) <> 0 Then LeftPsg = LeftPsg + Out1
        If (SndLHi And &H20&) <> 0 Then LeftPsg = LeftPsg + Out2
        If (SndLHi And &H40&) <> 0 Then LeftPsg = LeftPsg + Out3
        If (SndLHi And &H80&) <> 0 Then LeftPsg = LeftPsg + Out4
        
        If (SndLHi And &H1&) <> 0 Then RightPsg = RightPsg + Out1
        If (SndLHi And &H2&) <> 0 Then RightPsg = RightPsg + Out2
        If (SndLHi And &H4&) <> 0 Then RightPsg = RightPsg + Out3
        If (SndLHi And &H8&) <> 0 Then RightPsg = RightPsg + Out4
        
        ' GBA 10비트 하드웨어 믹서 스케일 (-512 ~ +511 기준)
        Dim VolL As Long, VolR As Long, PsgShift As Long
        VolL = ((SndLLo \ 16&) And 7&) + 1
        VolR = (SndLLo And 7&) + 1
        PsgShift = 2 - (SndHLo And 3&)
        If PsgShift < 0 Then PsgShift = 0
        
        Dim MixL As Long, MixR As Long
        MixL = (LeftPsg * VolL) \ Pow2(PsgShift)
        MixR = (RightPsg * VolR) \ Pow2(PsgShift)
        
        ' Direct Sound A (100% = x4, 50% = x2)
        Dim DmaA As Long, DmaB As Long
        If (SndHLo And &H4&) <> 0 Then DmaA = FifoALatch * 4& Else DmaA = FifoALatch * 2&
        If (SndHHi And &H2&) <> 0 Then MixL = MixL + DmaA
        If (SndHHi And &H1&) <> 0 Then MixR = MixR + DmaA
        
        ' Direct Sound B (100% = x4, 50% = x2)
        If (SndHLo And &H8&) <> 0 Then DmaB = FifoBLatch * 4& Else DmaB = FifoBLatch * 2&
        If (SndHHi And &H20&) <> 0 Then MixL = MixL + DmaB
        If (SndHHi And &H10&) <> 0 Then MixR = MixR + DmaB
        
        ' 10비트 하드웨어 믹서 범위를 16비트 PCM 스케일로 변환 (여유 헤드룸 확보)
        RawL = CSng(MixL) * 44!
        RawR = CSng(MixR) * 44!
    Else
        RawL = 0!: RawR = 0!
    End If
    
    ' 1차 로우패스 필터 (Direct Sound 8비트 계단 노이즈 제거)
    LpfStateL = LpfStateL + LPF_ALPHA * (RawL - LpfStateL)
    LpfStateR = LpfStateR + LPF_ALPHA * (RawR - LpfStateR)
    
    ' DC 블로커 (사운드 ON/OFF 및 일시정지 팝 노이즈 제거)
    Dim OutL As Single, OutR As Single
    OutL = LpfStateL - DcPrevInL + DC_COEFF * DcPrevOutL
    DcPrevInL = LpfStateL
    DcPrevOutL = OutL
    
    OutR = LpfStateR - DcPrevInR + DC_COEFF * DcPrevOutR
    DcPrevInR = LpfStateR
    DcPrevOutR = OutR
    
    Dim FinalL As Long, FinalR As Long
    FinalL = CLng(OutL)
    FinalR = CLng(OutR)
    If FinalL > 32767 Then FinalL = 32767 Else If FinalL < -32768 Then FinalL = -32768
    If FinalR > 32767 Then FinalR = 32767 Else If FinalR < -32768 Then FinalR = -32768
    
    If BufferIdx <= 4094 Then
        AudioBuffer(BufferIdx) = CInt(FinalL)
        AudioBuffer(BufferIdx + 1) = CInt(FinalR)
        BufferIdx = BufferIdx + 2
    End If
End Sub

Private Function StepSquareWave(ByRef Ch As PSGChannel) As Long
    If Not Ch.Enabled Or Ch.Volume = 0 Then Exit Function
    
    Ch.Timer = Ch.Timer - CurCyclesPerSample
    While Ch.Timer <= 0#
        Dim Period As Double: Period = (2048 - Ch.FreqReg) * 16#
        If Period < 16# Then Period = 16#
        Ch.Timer = Ch.Timer + Period
        Ch.DutyStep = (Ch.DutyStep + 1) And 7&
    Wend
    
    If DutyTable(Ch.Duty, Ch.DutyStep) = 1 Then
        StepSquareWave = Ch.Volume
    Else
        StepSquareWave = -Ch.Volume
    End If
End Function

Private Function StepWaveChannel() As Long
    If (Not Ch3Enabled) Or (Not Ch3DacEnable) Then Exit Function
    
    Ch3Timer = Ch3Timer - CurCyclesPerSample
    While Ch3Timer <= 0#
        Dim Period As Double: Period = (2048 - Ch3FreqReg) * 8#
        If Period < 8# Then Period = 8#
        Ch3Timer = Ch3Timer + Period
        Ch3Pos = Ch3Pos + 1
        If Ch3Pos >= 32 Then
            Ch3Pos = 0
            If Ch3Dim64 Then Ch3CurBank = 1 - Ch3CurBank Else Ch3CurBank = Ch3BankSelect
        End If
    Wend
    
    Dim b As Byte, Nib As Long, Sample As Long
    b = WaveRAM(Ch3CurBank, Ch3Pos \ 2&)
    If (Ch3Pos And 1&) = 0 Then Nib = b \ 16& Else Nib = b And &HF&
    
    ' 0..15를 -15..+15 대칭 파형으로 변환
    Sample = (Nib * 2&) - 15&
    If Ch3Force75 Then
        StepWaveChannel = (Sample * 3&) \ 4&
    Else
        Select Case Ch3VolCode
            Case 0: StepWaveChannel = 0
            Case 1: StepWaveChannel = Sample
            Case 2: StepWaveChannel = Sample \ 2&
            Case 3: StepWaveChannel = Sample \ 4&
        End Select
    End If
End Function

Private Function StepNoiseChannel() As Long
    If Not Ch4Enabled Or Ch4Volume = 0 Or Ch4ShiftClock >= 14 Then Exit Function
    
    Dim Period As Double, XorBit As Long
    Period = GetCh4Period()
    Ch4Timer = Ch4Timer - CurCyclesPerSample
    While Ch4Timer <= 0#
        Ch4Timer = Ch4Timer + Period
        XorBit = (Ch4LFSR And 1&) Xor ((Ch4LFSR \ 2&) And 1&)
        Ch4LFSR = (Ch4LFSR \ 2&) Or (XorBit * 16384&)
        If Ch4Width7 Then
            Ch4LFSR = (Ch4LFSR And (Not 64&)) Or (XorBit * 64&)
        End If
    Wend
    
    If (Ch4LFSR And 1&) = 0 Then
        StepNoiseChannel = Ch4Volume
    Else
        StepNoiseChannel = -Ch4Volume
    End If
End Function

Public Sub FlushAudioFrame()
    If BufferIdx > 0 Then
        ' 동적 레이트 제어(DRC): 큐가 목표(10KB)보다 많으면 샘플 생성을 미세 감소, 적으면 미세 증가
        Dim Queued As Long, Diff As Long, Adj As Double
        Queued = GetQueuedAudioBytes()
        Diff = Queued - TARGET_QUEUE_BYTES
        
        Adj = CDbl(Diff) / 1500000# ' ±9KB 편차 시 최대 ±0.6%
        If Adj > 0.006 Then Adj = 0.006
        If Adj < -0.006 Then Adj = -0.006
        CurCyclesPerSample = BASE_CYCLES_PER_SAMPLE * (1# + Adj)
        
        PushAudioBuffer AudioBuffer, BufferIdx * 2
        BufferIdx = 0
    End If
End Sub
