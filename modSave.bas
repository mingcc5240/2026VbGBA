Attribute VB_Name = "modSave"
Option Explicit

Public Const SAVE_NONE     As Long = 0
Public Const SAVE_SRAM     As Long = 1
Public Const SAVE_FLASH64  As Long = 2
Public Const SAVE_FLASH128 As Long = 3
Public Const SAVE_EEPROM   As Long = 4

' Flash 커맨드 상태 머신
Private Const FLASH_IDLE        As Long = 0
Private Const FLASH_CMD1        As Long = 1
Private Const FLASH_CMD2        As Long = 2
Private Const FLASH_ERASE_PREP  As Long = 3
Private Const FLASH_ERASE_CMD1  As Long = 4
Private Const FLASH_ERASE_CMD2  As Long = 5
Private Const FLASH_WRITE_BYTE  As Long = 6
Private Const FLASH_BANK_SWITCH As Long = 7

Public SaveType As Long
Public SaveSize As Long
Public SaveFilePath As String
Public SaveDirty As Boolean

Private SaveBuf(0 To 131071) As Byte ' 최대 128KB (Flash 1M 대응)
Private SaveDirtyFrames As Long

' Flash 내부 상태
Private FlashState As Long
Private FlashIdMode As Boolean
Private FlashBank As Long

' EEPROM 내부 상태
Private EepromAddrBits As Long
Private EepromReadAddr As Long

' ============================================================================
' 1. ROM 로드 시 세이브 타입 감지 및 .sav 자동 로드
' ============================================================================

Public Sub InitSaveForROM(ByVal RomPath As String)
    Dim i As Long
    
    SaveFilePath = BuildSavPath(RomPath)
    SaveType = DetectSaveType()
    SaveDirty = False
    SaveDirtyFrames = 0
    
    FlashState = FLASH_IDLE
    FlashIdMode = False
    FlashBank = 0
    EepromAddrBits = 0
    EepromReadAddr = 0
    
    Select Case SaveType
        Case SAVE_SRAM:     SaveSize = 32768
        Case SAVE_FLASH64:  SaveSize = 65536
        Case SAVE_FLASH128: SaveSize = 131072
        Case SAVE_EEPROM:   SaveSize = 8192
        Case Else
            SaveType = SAVE_SRAM
            SaveSize = 32768
    End Select
    
    For i = 0 To 131071
        SaveBuf(i) = &HFF
    Next i
    
    ' 기존 .sav 파일이 있으면 자동 불러오기
    If Len(SaveFilePath) > 0 Then
        If Dir$(SaveFilePath) <> "" Then
            LoadBatteryFile SaveFilePath
        End If
    End If
End Sub

Public Function GetSaveTypeName() As String
    Select Case SaveType
        Case SAVE_SRAM:     GetSaveTypeName = "SRAM"
        Case SAVE_FLASH64:  GetSaveTypeName = "FL64"
        Case SAVE_FLASH128: GetSaveTypeName = "FL128"
        Case SAVE_EEPROM:   GetSaveTypeName = "EEPR"
        Case Else:          GetSaveTypeName = "NONE"
    End Select
End Function

Private Function BuildSavPath(ByVal RomPath As String) As String
    Dim DotPos As Long, SlashPos As Long
    DotPos = InStrRev(RomPath, ".")
    SlashPos = InStrRev(RomPath, "\")
    If DotPos > SlashPos Then
        BuildSavPath = Left$(RomPath, DotPos - 1) & ".sav"
    Else
        BuildSavPath = RomPath & ".sav"
    End If
End Function

Private Function DetectSaveType() As Long
    Dim i As Long, b0 As Byte, b1 As Byte, Limit As Long
    If GameROMSize < 16 Then DetectSaveType = SAVE_SRAM: Exit Function
    
    Limit = GameROMSize - 12
    ' 1차: 공식 GBA SDK 기준 4바이트 정렬 고속 스캔
    For i = 0 To Limit Step 4
        b0 = GameROM(i)
        If b0 = 69 Then ' 'E'
            If GameROM(i + 1) = 69 Then
                If MatchAscii(i, "EEPROM_V") Then DetectSaveType = SAVE_EEPROM: Exit Function
            End If
        ElseIf b0 = 83 Then ' 'S'
            If GameROM(i + 1) = 82 Then
                If MatchAscii(i, "SRAM_V") Or MatchAscii(i, "SRAM_F_V") Then
                    DetectSaveType = SAVE_SRAM: Exit Function
                End If
            End If
        ElseIf b0 = 70 Then ' 'F'
            If GameROM(i + 1) = 76 Then
                If MatchAscii(i, "FLASH1M_V") Then DetectSaveType = SAVE_FLASH128: Exit Function
                If MatchAscii(i, "FLASH512_V") Or MatchAscii(i, "FLASH_V") Then
                    DetectSaveType = SAVE_FLASH64: Exit Function
                End If
            End If
        End If
    Next i
    
    ' 2차: 비정렬(한글패치/개조 ROM) 대비 전체 바이트 스캔
    For i = 0 To Limit
        b0 = GameROM(i)
        If b0 = 69 Or b0 = 83 Or b0 = 70 Then
            b1 = GameROM(i + 1)
            If b0 = 69 And b1 = 69 Then
                If MatchAscii(i, "EEPROM_V") Then DetectSaveType = SAVE_EEPROM: Exit Function
            ElseIf b0 = 83 And b1 = 82 Then
                If MatchAscii(i, "SRAM_V") Or MatchAscii(i, "SRAM_F_V") Then
                    DetectSaveType = SAVE_SRAM: Exit Function
                End If
            ElseIf b0 = 70 And b1 = 76 Then
                If MatchAscii(i, "FLASH1M_V") Then DetectSaveType = SAVE_FLASH128: Exit Function
                If MatchAscii(i, "FLASH512_V") Or MatchAscii(i, "FLASH_V") Then
                    DetectSaveType = SAVE_FLASH64: Exit Function
                End If
            End If
        End If
    Next i
    
    DetectSaveType = SAVE_SRAM
End Function

Private Function MatchAscii(ByVal StartIdx As Long, ByVal Pattern As String) As Boolean
    Dim pLen As Long, k As Long
    pLen = Len(Pattern)
    If StartIdx + pLen > GameROMSize Then Exit Function
    For k = 1 To pLen
        If GameROM(StartIdx + k - 1) <> Asc(Mid$(Pattern, k, 1)) Then Exit Function
    Next k
    MatchAscii = True
End Function

' ============================================================================
' 2. .sav 파일 디스크 저장 / 불러오기 및 프레임 자동 플러시
' ============================================================================

Public Function SaveBatteryFile(Optional ByVal CustomPath As String = "") As Boolean
    On Error GoTo ErrHandler
    Dim TargetPath As String
    Dim OutBuf() As Byte
    Dim fNum As Integer, i As Long
    
    If Not IsROMLoaded Or SaveSize <= 0 Then Exit Function
    
    If Len(CustomPath) > 0 Then
        TargetPath = CustomPath
    Else
        TargetPath = SaveFilePath
    End If
    If Len(TargetPath) = 0 Then Exit Function
    
    ReDim OutBuf(0 To SaveSize - 1) As Byte
    For i = 0 To SaveSize - 1
        OutBuf(i) = SaveBuf(i)
    Next i
    
    fNum = FreeFile
    Open TargetPath For Binary Access Write As #fNum
    Put #fNum, 1, OutBuf
    Close #fNum
    
    SaveDirty = False
    SaveDirtyFrames = 0
    SaveBatteryFile = True
    Exit Function

ErrHandler:
    If fNum <> 0 Then Close #fNum
    SaveBatteryFile = False
End Function

Public Function LoadBatteryFile(ByVal FilePath As String) As Boolean
    On Error GoTo ErrHandler
    Dim fNum As Integer, fSize As Long, CopyLen As Long, i As Long
    Dim InBuf() As Byte
    
    If Dir$(FilePath) = "" Then Exit Function
    
    fNum = FreeFile
    Open FilePath For Binary Access Read Shared As #fNum
    fSize = LOF(fNum)
    If fSize <= 0 Then
        Close #fNum
        Exit Function
    End If
    
    If fSize > 131072 Then fSize = 131072
    ReDim InBuf(0 To fSize - 1) As Byte
    Get #fNum, 1, InBuf
    Close #fNum
    
    ' 기존 .sav 크기에 맞춰 용량 자동 보정
    If SaveType = SAVE_EEPROM Then
        If fSize <= 512 Then
            SaveSize = 512: EepromAddrBits = 6
        Else
            SaveSize = 8192: EepromAddrBits = 14
        End If
    ElseIf SaveType = SAVE_SRAM And fSize = 65536 Then
        SaveSize = 65536
    ElseIf SaveType = SAVE_FLASH64 And fSize = 131072 Then
        SaveType = SAVE_FLASH128: SaveSize = 131072
    End If
    
    For i = 0 To 131071
        SaveBuf(i) = &HFF
    Next i
    
    CopyLen = fSize
    If CopyLen > SaveSize Then CopyLen = SaveSize
    For i = 0 To CopyLen - 1
        SaveBuf(i) = InBuf(i)
    Next i
    
    SaveDirty = False
    SaveDirtyFrames = 0
    LoadBatteryFile = True
    Exit Function

ErrHandler:
    If fNum <> 0 Then Close #fNum
    LoadBatteryFile = False
End Function

' 매 프레임 호출: 세이브 쓰기 완료 후 약 1초(60프레임) 경과 시 자동 저장
Public Sub TickAutoSave()
    If Not SaveDirty Then Exit Sub
    SaveDirtyFrames = SaveDirtyFrames + 1
    If SaveDirtyFrames >= 60 Then
        SaveBatteryFile
    End If
End Sub

Public Sub FlushSaveIfDirty()
    If SaveDirty Then SaveBatteryFile
End Sub

' ============================================================================
' 3. SRAM / Flash 8비트 백업 버스 읽기·쓰기 (0x0E000000 ~ 0x0E00FFFF)
' ============================================================================

Public Function ReadSave8(ByVal Addr As Long) As Byte
    Dim Off As Long
    Off = Addr And &HFFFF&
    
    Select Case SaveType
        Case SAVE_SRAM
            If SaveSize = 65536 Then
                ReadSave8 = SaveBuf(Off)
            Else
                ReadSave8 = SaveBuf(Off And &H7FFF&)
            End If
            
        Case SAVE_FLASH64, SAVE_FLASH128
            If FlashIdMode Then
                If Off = 0 Then
                    If SaveType = SAVE_FLASH128 Then ReadSave8 = &H62 Else ReadSave8 = &HC2
                    Exit Function
                ElseIf Off = 1 Then
                    If SaveType = SAVE_FLASH128 Then ReadSave8 = &H13 Else ReadSave8 = &H1C
                    Exit Function
                End If
            End If
            ReadSave8 = SaveBuf((FlashBank * 65536) + Off)
            
        Case Else
            ReadSave8 = &HFF
    End Select
End Function

Public Sub WriteSave8(ByVal Addr As Long, ByVal Value As Byte)
    Dim Off As Long, SecBase As Long, i As Long
    Off = Addr And &HFFFF&
    
    Select Case SaveType
        Case SAVE_SRAM
            If SaveSize = 65536 Then
                SaveBuf(Off) = Value
            Else
                SaveBuf(Off And &H7FFF&) = Value
            End If
            SaveDirty = True
            SaveDirtyFrames = 0
            
        Case SAVE_FLASH64, SAVE_FLASH128
            If FlashState = FLASH_WRITE_BYTE Then
                SaveBuf((FlashBank * 65536) + Off) = Value
                SaveDirty = True
                SaveDirtyFrames = 0
                FlashState = FLASH_IDLE
                Exit Sub
            ElseIf FlashState = FLASH_BANK_SWITCH Then
                If Off = 0 And SaveType = SAVE_FLASH128 Then
                    FlashBank = Value And 1&
                End If
                FlashState = FLASH_IDLE
                Exit Sub
            End If
            
            Select Case FlashState
                Case FLASH_IDLE
                    If Off = &H5555& And Value = &HAA Then
                        FlashState = FLASH_CMD1
                    ElseIf Value = &HF0 Then
                        FlashIdMode = False
                    End If
                    
                Case FLASH_CMD1
                    If Off = &H2AAA& And Value = &H55 Then
                        FlashState = FLASH_CMD2
                    Else
                        FlashState = FLASH_IDLE
                    End If
                    
                Case FLASH_CMD2
                    If Off = &H5555& Then
                        Select Case Value
                            Case &H90: FlashIdMode = True: FlashState = FLASH_IDLE
                            Case &HF0: FlashIdMode = False: FlashState = FLASH_IDLE
                            Case &H80: FlashState = FLASH_ERASE_PREP
                            Case &HA0: FlashState = FLASH_WRITE_BYTE
                            Case &HB0: FlashState = FLASH_BANK_SWITCH
                            Case Else: FlashState = FLASH_IDLE
                        End Select
                    Else
                        FlashState = FLASH_IDLE
                    End If
                    
                Case FLASH_ERASE_PREP
                    If Off = &H5555& And Value = &HAA Then
                        FlashState = FLASH_ERASE_CMD1
                    Else
                        FlashState = FLASH_IDLE
                    End If
                    
                Case FLASH_ERASE_CMD1
                    If Off = &H2AAA& And Value = &H55 Then
                        FlashState = FLASH_ERASE_CMD2
                    Else
                        FlashState = FLASH_IDLE
                    End If
                    
                Case FLASH_ERASE_CMD2
                    If Off = &H5555& And Value = &H10 Then
                        ' 칩 전체 소거
                        For i = 0 To SaveSize - 1
                            SaveBuf(i) = &HFF
                        Next i
                        SaveDirty = True
                        SaveDirtyFrames = 0
                    ElseIf Value = &H30 Then
                        ' 4KB 섹터 소거
                        SecBase = (FlashBank * 65536) + (Off And &HF000&)
                        For i = SecBase To SecBase + 4095
                            SaveBuf(i) = &HFF
                        Next i
                        SaveDirty = True
                        SaveDirtyFrames = 0
                    End If
                    FlashState = FLASH_IDLE
            End Select
    End Select
End Sub

' ============================================================================
' 4. EEPROM 직렬 프로토콜 (DMA3 전용, 512B / 8KB 자동 판별)
' ============================================================================

Public Function IsEepromAddr(ByVal Addr As Long) As Boolean
    If SaveType <> SAVE_EEPROM Then Exit Function
    If GameROMSize <= &H1000000 Then
        IsEepromAddr = ((Addr And &HFF000000) = &HD000000)
    Else
        IsEepromAddr = ((Addr And &HFFFFFF00) = &HDFFFF00)
    End If
End Function

Public Sub EepromWriteDMA(ByVal SrcAddr As Long, ByVal WordCount As Long)
    Dim Cmd As Long, BlockAddr As Long, MaxBlocks As Long
    Dim i As Long, bIdx As Long, bitIdx As Long, bVal As Long, CurAddr As Long
    
    If WordCount < 9 Then Exit Sub
    
    ' 최초 DMA 전송 길이로 512B(6비트 주소) vs 8KB(14비트 주소) 자동 확정
    If EepromAddrBits = 0 Then
        If WordCount = 9 Or WordCount = 73 Then
            EepromAddrBits = 6: SaveSize = 512
        ElseIf WordCount = 17 Or WordCount = 81 Then
            EepromAddrBits = 14: SaveSize = 8192
        Else
            Exit Sub
        End If
    End If
    
    MaxBlocks = SaveSize \ 8&
    Cmd = ((Read16(SrcAddr) And 1&) * 2&) Or (Read16(SrcAddr + 2&) And 1&)
    CurAddr = SrcAddr + 4&
    
    BlockAddr = 0
    For i = 1 To EepromAddrBits
        BlockAddr = (BlockAddr * 2&) Or (Read16(CurAddr) And 1&)
        CurAddr = CurAddr + 2&
    Next i
    BlockAddr = BlockAddr And (MaxBlocks - 1)
    
    If Cmd = 3 Then
        ' 읽기 주소 설정 (11 + Addr + 0)
        EepromReadAddr = BlockAddr
    ElseIf Cmd = 2 Then
        ' 64비트(8바이트) 블록 쓰기 (10 + Addr + 64bits + 0)
        For bIdx = 0 To 7
            bVal = 0
            For bitIdx = 0 To 7
                bVal = (bVal * 2&) Or (Read16(CurAddr) And 1&)
                CurAddr = CurAddr + 2&
            Next bitIdx
            SaveBuf((BlockAddr * 8&) + bIdx) = CByte(bVal)
        Next bIdx
        SaveDirty = True
        SaveDirtyFrames = 0
    End If
End Sub

Public Sub EepromReadDMA(ByVal DstAddr As Long, ByVal WordCount As Long)
    Dim CurAddr As Long, Written As Long
    Dim bIdx As Long, bitIdx As Long, bVal As Byte
    
    CurAddr = DstAddr
    ' 선두 4개 더미 비트(0) 출력
    For Written = 1 To 4
        If Written > WordCount Then Exit Sub
        Write16 CurAddr, 0
        CurAddr = CurAddr + 2&
    Next Written
    
    ' 64비트 블록 데이터 출력 (MSB 우선)
    Written = 4
    For bIdx = 0 To 7
        bVal = SaveBuf((EepromReadAddr * 8&) + bIdx)
        For bitIdx = 7 To 0 Step -1
            Written = Written + 1
            If Written > WordCount Then Exit Sub
            If (bVal And Pow2(bitIdx)) <> 0 Then
                Write16 CurAddr, 1
            Else
                Write16 CurAddr, 0
            End If
            CurAddr = CurAddr + 2&
        Next bitIdx
    Next bIdx
End Sub
