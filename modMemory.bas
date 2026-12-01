Attribute VB_Name = "modMemory"
Option Explicit

Public BIOS(0 To 16383) As Byte      ' 16KB (0x00000000)
Public EWRAM(0 To 262143) As Byte    ' 256KB (0x02000000)
Public IWRAM(0 To 32767) As Byte     ' 32KB (0x03000000)
Public IORAM(0 To 1023) As Byte      ' 1KB (0x04000000)
Public PALRAM(0 To 1023) As Byte     ' 1KB (0x05000000)
Public VRAM(0 To 98303) As Byte      ' 96KB (0x06000000)
Public OAM(0 To 1023) As Byte        ' 1KB (0x07000000)

Public GameROM() As Byte
Public GameROMSize As Long
Public IsROMLoaded As Boolean

' DMA 내부 래치 레지스터 (Sound FIFO / VBlank / HBlank 반복 전송용)
Private DMASrcLatch(0 To 3) As Long
Private DMADstLatch(0 To 3) As Long
Private DMACntLatch(0 To 3) As Long

Public Sub InitMemory()
    Dim i As Long
    Erase EWRAM: Erase IWRAM: Erase IORAM
    Erase PALRAM: Erase VRAM: Erase OAM
    For i = 0 To 3
        DMASrcLatch(i) = 0: DMADstLatch(i) = 0: DMACntLatch(i) = 0
    Next i
    PalDirty = True
    If Not IsROMLoaded Then
        GameROMSize = 256
        ReDim GameROM(0 To 255) As Byte
    End If
End Sub

Public Function LoadBIOS(ByVal FilePath As String) As Boolean
    On Error GoTo ErrHandler
    Dim fNum As Integer
    If Dir$(FilePath) = "" Then Exit Function
    If FileLen(FilePath) <> 16384 Then Exit Function
    fNum = FreeFile
    Open FilePath For Binary Access Read Shared As #fNum
    Get #fNum, , BIOS
    Close #fNum
    LoadBIOS = True
    Exit Function
ErrHandler:
    If fNum <> 0 Then Close #fNum
    LoadBIOS = False
End Function

Public Function LoadGbaROM(ByVal FilePath As String) As Boolean
    On Error GoTo ErrHandler
    Dim fNum As Integer, fSize As Long, i As Long, Chk As Long
    If Dir$(FilePath) = "" Then Exit Function
    
    ' 다른 ROM으로 교체 전 미저장 세이브가 있으면 먼저 저장
    FlushSaveIfDirty
    
    fNum = FreeFile
    Open FilePath For Binary Access Read Shared As #fNum
    fSize = LOF(fNum)
    If fSize <= 0 Then Close #fNum: Exit Function
    If fSize > 33554432 Then fSize = 33554432
    ReDim GameROM(0 To fSize - 1) As Byte
    Get #fNum, 1, GameROM
    Close #fNum
    
    GameROMSize = fSize
    IsROMLoaded = True
    
    If GameROMSize >= &HC0 Then
        GameROM(&HB2) = &H96
        For i = &HA0 To &HBC: Chk = Chk - GameROM(i): Next i
        GameROM(&HBD) = CByte((Chk - &H19) And &HFF&)
    End If
    
    ' 세이브 타입 자동 감지 및 기존 .sav 파일 자동 불러오기
    InitSaveForROM FilePath
    
    LoadGbaROM = True
    Exit Function
ErrHandler:
    If fNum <> 0 Then Close #fNum
    LoadGbaROM = False
End Function

Public Function Read8(ByVal Addr As Long) As Byte
    Dim Region As Long, Off As Long
    If Addr < 0 Then Exit Function
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H0: Read8 = BIOS(Addr And &H3FFF&)
        Case &H2: Read8 = EWRAM(Addr And &H3FFFF)
        Case &H3: Read8 = IWRAM(Addr And &H7FFF&)
        Case &H4
            Off = Addr And &H3FF&
            If Off >= &H100& And Off <= &H10F& Then
                Read8 = ReadTimerByte(Off)
            ElseIf Off = &H84& Or (Off >= &H90& And Off <= &H9F&) Then
                Read8 = ReadAPUByte(Off)
            Else
                Read8 = IORAM(Off)
            End If
        Case &H5: Read8 = PALRAM(Addr And &H3FF&)
        Case &H6
            Off = Addr And &H1FFFF
            If Off >= &H18000 Then Off = Off - &H8000&
            Read8 = VRAM(Off)
        Case &H7: Read8 = OAM(Addr And &H3FF&)
        Case &H8 To &HD
            If Region = &HD Then
                If IsEepromAddr(Addr) Then Read8 = 1: Exit Function
            End If
            Off = Addr And &H1FFFFFF
            If Off < GameROMSize Then Read8 = GameROM(Off) Else Read8 = &HFF
        Case &HE, &HF
            Read8 = ReadSave8(Addr)
    End Select
End Function

Public Function Read16(ByVal Addr As Long) As Long
    Dim Region As Long, Off As Long
    If Addr < 0 Then Exit Function
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H0
            Off = Addr And &H3FFE&
            Read16 = CLng(BIOS(Off)) Or (CLng(BIOS(Off + 1)) * 256&)
        Case &H2
            Off = Addr And &H3FFFE
            Read16 = CLng(EWRAM(Off)) Or (CLng(EWRAM(Off + 1)) * 256&)
        Case &H3
            Off = Addr And &H7FFE&
            Read16 = CLng(IWRAM(Off)) Or (CLng(IWRAM(Off + 1)) * 256&)
        Case &H4
            Off = Addr And &H3FE&
            If Off >= &H100& And Off <= &H10E& Then
                Read16 = CLng(ReadTimerByte(Off)) Or (CLng(ReadTimerByte(Off + 1)) * 256&)
            ElseIf Off = &H84& Or (Off >= &H90& And Off <= &H9E&) Then
                Read16 = CLng(ReadAPUByte(Off)) Or (CLng(ReadAPUByte(Off + 1)) * 256&)
            Else
                Read16 = CLng(IORAM(Off)) Or (CLng(IORAM(Off + 1)) * 256&)
            End If
        Case &H5
            Off = Addr And &H3FE&
            Read16 = CLng(PALRAM(Off)) Or (CLng(PALRAM(Off + 1)) * 256&)
        Case &H6
            Off = Addr And &H1FFFE
            If Off >= &H18000 Then Off = Off - &H8000&
            Read16 = CLng(VRAM(Off)) Or (CLng(VRAM(Off + 1)) * 256&)
        Case &H7
            Off = Addr And &H3FE&
            Read16 = CLng(OAM(Off)) Or (CLng(OAM(Off + 1)) * 256&)
        Case &H8 To &HD
            If Region = &HD Then
                If IsEepromAddr(Addr) Then Read16 = 1: Exit Function
            End If
            Off = Addr And &H1FFFFFE
            If Off + 1 < GameROMSize Then
                Read16 = CLng(GameROM(Off)) Or (CLng(GameROM(Off + 1)) * 256&)
            Else
                Read16 = &HFFFF&
            End If
        Case &HE, &HF
            Read16 = CLng(ReadSave8(Addr)) * &H101&
    End Select
End Function

Public Function Read32(ByVal Addr As Long) As Long
    Dim Region As Long, Off As Long, b3 As Long, sb As Long
    If Addr < 0 Then Exit Function
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H0
            Off = Addr And &H3FFC&
            b3 = BIOS(Off + 3)
            Read32 = CLng(BIOS(Off)) Or (CLng(BIOS(Off + 1)) * &H100&) Or (CLng(BIOS(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H2
            Off = Addr And &H3FFFC
            b3 = EWRAM(Off + 3)
            Read32 = CLng(EWRAM(Off)) Or (CLng(EWRAM(Off + 1)) * &H100&) Or (CLng(EWRAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H3
            Off = Addr And &H7FFC&
            b3 = IWRAM(Off + 3)
            Read32 = CLng(IWRAM(Off)) Or (CLng(IWRAM(Off + 1)) * &H100&) Or (CLng(IWRAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H4
            Off = Addr And &H3FC&
            If Off >= &H100& And Off <= &H10C& Then
                b3 = ReadTimerByte(Off + 3)
                Read32 = CLng(ReadTimerByte(Off)) Or (CLng(ReadTimerByte(Off + 1)) * &H100&) Or (CLng(ReadTimerByte(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            ElseIf Off = &H84& Or (Off >= &H90& And Off <= &H9C&) Then
                b3 = ReadAPUByte(Off + 3)
                Read32 = CLng(ReadAPUByte(Off)) Or (CLng(ReadAPUByte(Off + 1)) * &H100&) Or (CLng(ReadAPUByte(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            Else
                b3 = IORAM(Off + 3)
                Read32 = CLng(IORAM(Off)) Or (CLng(IORAM(Off + 1)) * &H100&) Or (CLng(IORAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            End If
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H5
            Off = Addr And &H3FC&
            b3 = PALRAM(Off + 3)
            Read32 = CLng(PALRAM(Off)) Or (CLng(PALRAM(Off + 1)) * &H100&) Or (CLng(PALRAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H6
            Off = Addr And &H1FFFC
            If Off >= &H18000 Then Off = Off - &H8000&
            b3 = VRAM(Off + 3)
            Read32 = CLng(VRAM(Off)) Or (CLng(VRAM(Off + 1)) * &H100&) Or (CLng(VRAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H7
            Off = Addr And &H3FC&
            b3 = OAM(Off + 3)
            Read32 = CLng(OAM(Off)) Or (CLng(OAM(Off + 1)) * &H100&) Or (CLng(OAM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
            If b3 >= 128 Then Read32 = Read32 Or &H80000000
        Case &H8 To &HD
            If Region = &HD Then
                If IsEepromAddr(Addr) Then Read32 = 1: Exit Function
            End If
            Off = Addr And &H1FFFFFC
            If Off + 3 < GameROMSize Then
                b3 = GameROM(Off + 3)
                Read32 = CLng(GameROM(Off)) Or (CLng(GameROM(Off + 1)) * &H100&) Or (CLng(GameROM(Off + 2)) * &H10000) Or ((b3 And &H7F&) * &H1000000)
                If b3 >= 128 Then Read32 = Read32 Or &H80000000
            Else
                Read32 = &HFFFFFFFF
            End If
        Case &HE, &HF
            sb = ReadSave8(Addr)
            Read32 = sb Or (sb * &H100&) Or (sb * &H10000) Or ((sb And &H7F&) * &H1000000)
            If sb >= 128 Then Read32 = Read32 Or &H80000000
    End Select
End Function

Public Sub Write8(ByVal Addr As Long, ByVal Value As Byte)
    Dim Region As Long, Off As Long
    If Addr < 0 Then Exit Sub
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H2: EWRAM(Addr And &H3FFFF) = Value
        Case &H3: IWRAM(Addr And &H7FFF&) = Value
        Case &H4
            Off = Addr And &H3FF&
            If Off >= &H60 And Off <= &H9F Then
                WriteAPURegister Off, Value
            ElseIf Off >= &HA0 And Off <= &HA3 Then
                PushFifoAByte Value
            ElseIf Off >= &HA4 And Off <= &HA7 Then
                PushFifoBByte Value
            ElseIf Off >= &H100 And Off <= &H10F Then
                WriteTimerReg Off, Value
            ElseIf Off = &H130 Or Off = &H131 Then
                Exit Sub
            ElseIf Off = &H202 Or Off = &H203 Then
                IORAM(Off) = IORAM(Off) And (Not Value)
            ElseIf Off = &H301 Then
                IORAM(Off) = Value
                CPU_Halted = True
            ElseIf Off = &HBB Then
                HandleDMACtrlWrite 0, Value
            ElseIf Off = &HC7 Then
                HandleDMACtrlWrite 1, Value
            ElseIf Off = &HD3 Then
                HandleDMACtrlWrite 2, Value
            ElseIf Off = &HDF Then
                HandleDMACtrlWrite 3, Value
            Else
                IORAM(Off) = Value
                If Off >= &H28 And Off <= &H2B Then ReloadBG2X
                If Off >= &H2C And Off <= &H2F Then ReloadBG2Y
                If Off >= &H38 And Off <= &H3B Then ReloadBG3X
                If Off >= &H3C And Off <= &H3F Then ReloadBG3Y
            End If
        Case &H5
            PALRAM(Addr And &H3FF&) = Value
            PalDirty = True
        Case &H6
            Off = Addr And &H1FFFF
            If Off >= &H18000 Then Off = Off - &H8000&
            VRAM(Off) = Value
        Case &H7: OAM(Addr And &H3FF&) = Value
        Case &HE, &HF: WriteSave8 Addr, Value
    End Select
End Sub

Public Sub Write16(ByVal Addr As Long, ByVal Value As Long)
    Dim Region As Long, Off As Long, b0 As Byte, b1 As Byte
    If Addr < 0 Then Exit Sub
    b0 = Value And &HFF&
    b1 = (Value \ 256&) And &HFF&
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H2
            Off = Addr And &H3FFFE
            EWRAM(Off) = b0: EWRAM(Off + 1) = b1
        Case &H3
            Off = Addr And &H7FFE&
            IWRAM(Off) = b0: IWRAM(Off + 1) = b1
        Case &H5
            Off = Addr And &H3FE&
            PALRAM(Off) = b0: PALRAM(Off + 1) = b1
            PalDirty = True
        Case &H6
            Off = Addr And &H1FFFE
            If Off >= &H18000 Then Off = Off - &H8000&
            VRAM(Off) = b0: VRAM(Off + 1) = b1
        Case &H7
            Off = Addr And &H3FE&
            OAM(Off) = b0: OAM(Off + 1) = b1
        Case &HE, &HF
            ' 백업 메모리는 8비트 버스이므로 1바이트만 기록
            WriteSave8 Addr, b0
        Case Else
            Dim A As Long: A = Addr And &HFFFFFFFE
            Write8 A, b0: Write8 A + 1, b1
    End Select
End Sub

Public Sub Write32(ByVal Addr As Long, ByVal Value As Long)
    Dim Region As Long, Off As Long
    Dim b0 As Byte, b1 As Byte, b2 As Byte, b3 As Byte
    If Addr < 0 Then Exit Sub
    b0 = Value And &HFF&
    b1 = (Value And &HFF00&) \ &H100&
    b2 = (Value And &HFF0000) \ &H10000
    If Value < 0 Then
        b3 = (((Value And &H7F000000) \ &H1000000) Or &H80&)
    Else
        b3 = (Value And &H7F000000) \ &H1000000
    End If
    Region = (Addr And &H7F000000) \ &H1000000
    Select Case Region
        Case &H2
            Off = Addr And &H3FFFC
            EWRAM(Off) = b0: EWRAM(Off + 1) = b1: EWRAM(Off + 2) = b2: EWRAM(Off + 3) = b3
        Case &H3
            Off = Addr And &H7FFC&
            IWRAM(Off) = b0: IWRAM(Off + 1) = b1: IWRAM(Off + 2) = b2: IWRAM(Off + 3) = b3
        Case &H5
            Off = Addr And &H3FC&
            PALRAM(Off) = b0: PALRAM(Off + 1) = b1: PALRAM(Off + 2) = b2: PALRAM(Off + 3) = b3
            PalDirty = True
        Case &H6
            Off = Addr And &H1FFFC
            If Off >= &H18000 Then Off = Off - &H8000&
            VRAM(Off) = b0: VRAM(Off + 1) = b1: VRAM(Off + 2) = b2: VRAM(Off + 3) = b3
        Case &H7
            Off = Addr And &H3FC&
            OAM(Off) = b0: OAM(Off + 1) = b1: OAM(Off + 2) = b2: OAM(Off + 3) = b3
        Case &HE, &HF
            WriteSave8 Addr, b0
        Case Else
            Dim A As Long: A = Addr And &HFFFFFFFC
            Write8 A, b0: Write8 A + 1, b1: Write8 A + 2, b2: Write8 A + 3, b3
    End Select
End Sub

Private Sub HandleDMACtrlWrite(ByVal Ch As Long, ByVal Value As Byte)
    Dim BaseOff As Long, OldHi As Byte, Timing As Long
    BaseOff = &HB0& + (Ch * 12&)
    OldHi = IORAM(BaseOff + 11)
    IORAM(BaseOff + 11) = Value
    
    If ((OldHi And &H80) = 0) And ((Value And &H80) <> 0) Then
        DMASrcLatch(Ch) = Read32(&H4000000 + BaseOff) And &HFFFFFFE
        DMADstLatch(Ch) = Read32(&H4000000 + BaseOff + 4) And &HFFFFFFE
        DMACntLatch(Ch) = CLng(IORAM(BaseOff + 8)) Or (CLng(IORAM(BaseOff + 9)) * 256&)
        
        Timing = (Value \ 16&) And 3&
        If Timing = 0 Then RunDMA Ch
    End If
End Sub

Public Sub TriggerDMAByTiming(ByVal TimingMode As Long)
    Dim Ch As Long, BaseOff As Long, HiByte As Byte
    For Ch = 0 To 3
        BaseOff = &HB0& + (Ch * 12&)
        HiByte = IORAM(BaseOff + 11)
        If (HiByte And &H80) <> 0 Then
            If ((HiByte \ 16&) And 3&) = TimingMode Then RunDMA Ch
        End If
    Next Ch
End Sub

Public Sub RequestSoundFifoDMA(ByVal TargetFifoAddr As Long)
    Dim Ch As Long, BaseOff As Long, Ctrl As Long, i As Long, w As Long
    For Ch = 1 To 2
        BaseOff = &HB0& + (Ch * 12&)
        Ctrl = CLng(IORAM(BaseOff + 10)) Or (CLng(IORAM(BaseOff + 11)) * 256&)
        If (Ctrl And &H8000&) <> 0 Then
            If ((Ctrl \ 4096&) And 3&) = 3 Then
                If (DMADstLatch(Ch) And &HFFFFFFFC) = TargetFifoAddr Then
                    Dim Src As Long: Src = DMASrcLatch(Ch) And &HFFFFFFFC
                    For i = 1 To 4
                        w = Read32(Src)
                        If TargetFifoAddr = &H40000A0 Then
                            PushFifoAByte CByte(w And &HFF&)
                            PushFifoAByte CByte((w And &HFF00&) \ &H100&)
                            PushFifoAByte CByte((w And &HFF0000) \ &H10000)
                            If w < 0 Then
                                PushFifoAByte CByte(((w And &H7F000000) \ &H1000000) Or &H80&)
                            Else
                                PushFifoAByte CByte((w And &H7F000000) \ &H1000000)
                            End If
                        Else
                            PushFifoBByte CByte(w And &HFF&)
                            PushFifoBByte CByte((w And &HFF00&) \ &H100&)
                            PushFifoBByte CByte((w And &HFF0000) \ &H10000)
                            If w < 0 Then
                                PushFifoBByte CByte(((w And &H7F000000) \ &H1000000) Or &H80&)
                            Else
                                PushFifoBByte CByte((w And &H7F000000) \ &H1000000)
                            End If
                        End If
                        Src = Src + 4
                    Next i
                    DMASrcLatch(Ch) = Src
                    If (Ctrl And &H4000&) <> 0 Then RequestIRQ Pow2(8 + Ch)
                End If
            End If
        End If
    Next Ch
End Sub

Private Sub RunDMA(ByVal Ch As Long)
    Dim BaseOff As Long, Src As Long, Dst As Long, Count As Long, Ctrl As Long
    Dim DstCtrl As Long, SrcCtrl As Long, Is32Bit As Boolean, IsRepeat As Boolean
    Dim Timing As Long, i As Long
    
    BaseOff = &HB0& + (Ch * 12&)
    Ctrl = CLng(IORAM(BaseOff + 10)) Or (CLng(IORAM(BaseOff + 11)) * 256&)
    
    Src = DMASrcLatch(Ch)
    Dst = DMADstLatch(Ch)
    Count = DMACntLatch(Ch)
    
    If Ch < 3 Then
        Count = Count And &H3FFF&
        If Count = 0 Then Count = &H4000&
    Else
        If Count = 0 Then Count = &H10000
    End If
    
    DstCtrl = (Ctrl \ 32&) And 3&
    SrcCtrl = (Ctrl \ 128&) And 3&
    IsRepeat = ((Ctrl And &H200&) <> 0)
    Is32Bit = ((Ctrl And &H400&) <> 0)
    Timing = (Ctrl \ 4096&) And 3&
    
    ' DMA3 EEPROM 직렬 통신 분기
    If Ch = 3 And SaveType = SAVE_EEPROM Then
        If IsEepromAddr(Dst) Then
            EepromWriteDMA (Src And &HFFFFFFFE), Count
            IORAM(BaseOff + 11) = IORAM(BaseOff + 11) And &H7F
            If (Ctrl And &H4000&) <> 0 Then RequestIRQ Pow2(11)
            Exit Sub
        ElseIf IsEepromAddr(Src) Then
            EepromReadDMA (Dst And &HFFFFFFFE), Count
            IORAM(BaseOff + 11) = IORAM(BaseOff + 11) And &H7F
            If (Ctrl And &H4000&) <> 0 Then RequestIRQ Pow2(11)
            Exit Sub
        End If
    End If
    
    If Is32Bit Then
        Src = Src And &HFFFFFFFC: Dst = Dst And &HFFFFFFFC
        For i = 1 To Count
            Write32 Dst, Read32(Src)
            If SrcCtrl = 0 Then Src = Src + 4 Else If SrcCtrl = 1 Then Src = Src - 4
            If DstCtrl = 0 Or DstCtrl = 3 Then Dst = Dst + 4 Else If DstCtrl = 1 Then Dst = Dst - 4
        Next i
    Else
        Src = Src And &HFFFFFFFE: Dst = Dst And &HFFFFFFFE
        For i = 1 To Count
            Write16 Dst, Read16(Src)
            If SrcCtrl = 0 Then Src = Src + 2 Else If SrcCtrl = 1 Then Src = Src - 2
            If DstCtrl = 0 Or DstCtrl = 3 Then Dst = Dst + 2 Else If DstCtrl = 1 Then Dst = Dst - 2
        Next i
    End If
    
    DMASrcLatch(Ch) = Src
    If IsRepeat And Timing <> 0 Then
        If DstCtrl = 3 Then DMADstLatch(Ch) = Read32(&H4000000 + BaseOff + 4) And &HFFFFFFE
        DMACntLatch(Ch) = CLng(IORAM(BaseOff + 8)) Or (CLng(IORAM(BaseOff + 9)) * 256&)
    Else
        IORAM(BaseOff + 11) = IORAM(BaseOff + 11) And &H7F
    End If
    
    If (Ctrl And &H4000&) <> 0 Then RequestIRQ Pow2(8 + Ch)
End Sub
