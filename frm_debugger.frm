VERSION 5.00
Begin VB.Form frmDebugger 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "VB6 GBA 실시간 디버거 (ARM7TDMI / Memory)"
   ClientHeight    =   8415
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11895
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   ScaleHeight     =   8415
   ScaleWidth      =   11895
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrRefresh 
      Interval        =   150
      Left            =   11280
      Top             =   120
   End
   Begin VB.Frame fraControl 
      Caption         =   "실행 제어 및 중단점 (단축키: F9 정지/재개, F7 1명령, F8 1프레임)"
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   11655
      Begin VB.CheckBox chkAutoRefresh 
         Caption         =   "실시간 갱신"
         Height          =   255
         Left            =   10200
         TabIndex        =   7
         Top             =   300
         Value           =   1  'Checked
         Width           =   1335
      End
      Begin VB.TextBox txtBP 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   8400
         MaxLength       =   8
         TabIndex        =   6
         Text            =   "08000000"
         Top             =   270
         Width           =   1215
      End
      Begin VB.CheckBox chkBP 
         Caption         =   "중단점 PC:"
         Height          =   255
         Left            =   7140
         TabIndex        =   5
         Top             =   300
         Width           =   1215
      End
      Begin VB.CommandButton cmdRefresh 
         Caption         =   "갱신"
         Height          =   375
         Left            =   5760
         TabIndex        =   4
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton cmdStepFrame 
         Caption         =   "1프레임 (F8)"
         Height          =   375
         Left            =   3960
         TabIndex        =   3
         Top             =   240
         Width           =   1695
      End
      Begin VB.CommandButton cmdStep 
         Caption         =   "1명령 실행 (F7)"
         Height          =   375
         Left            =   2040
         TabIndex        =   2
         Top             =   240
         Width           =   1815
      End
      Begin VB.CommandButton cmdPauseResume 
         Caption         =   "일시정지 (F9)"
         Height          =   375
         Left            =   180
         TabIndex        =   1
         Top             =   240
         Width           =   1755
      End
   End
   Begin VB.Frame fraCPU 
      Caption         =   "ARM7TDMI 레지스터 / 플래그"
      Height          =   5055
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   3735
      Begin VB.TextBox txtRegs 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4695
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   240
         Width           =   3495
      End
   End
   Begin VB.Frame fraIO 
      Caption         =   "하드웨어 I/O 상태"
      Height          =   2175
      Left            =   120
      TabIndex        =   10
      Top             =   6120
      Width           =   3735
      Begin VB.TextBox txtIO 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1815
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   11
         Top             =   240
         Width           =   3495
      End
   End
   Begin VB.Frame fraDisasm 
      Caption         =   "역어셈블리 (ARM / Thumb)"
      Height          =   3615
      Left            =   3960
      TabIndex        =   12
      Top             =   960
      Width           =   7815
      Begin VB.TextBox txtDisasm 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3255
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   13
         Top             =   240
         Width           =   7575
      End
   End
   Begin VB.Frame fraMem 
      Caption         =   "메모리 Hex / ASCII 뷰어"
      Height          =   3615
      Left            =   3960
      TabIndex        =   14
      Top             =   4680
      Width           =   7815
      Begin VB.CommandButton cmdMemNext 
         Caption         =   "다음 ▶"
         Height          =   315
         Left            =   6840
         TabIndex        =   19
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton cmdMemPrev 
         Caption         =   "◀ 이전"
         Height          =   315
         Left            =   5880
         TabIndex        =   18
         Top             =   240
         Width           =   855
      End
      Begin VB.CommandButton cmdMemGo 
         Caption         =   "이동"
         Height          =   315
         Left            =   4920
         TabIndex        =   17
         Top             =   240
         Width           =   855
      End
      Begin VB.TextBox txtMemAddr 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3480
         MaxLength       =   8
         TabIndex        =   16
         Text            =   "03000000"
         Top             =   240
         Width           =   1335
      End
      Begin VB.ComboBox cboMemRegion 
         Height          =   300
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   15
         Top             =   240
         Width           =   3255
      End
      Begin VB.TextBox txtMemDump 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   120
         Locked          =   -1  'True
         MultiLine       =   -1  'True
         TabIndex        =   20
         Top             =   600
         Width           =   7575
      End
   End
End
Attribute VB_Name = "frmDebugger"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private MemViewAddr As Long

' ============================================================================
' 1. 폼 초기화 및 단축키 / 버튼 이벤트
' ============================================================================

Private Sub Form_Load()
    cboMemRegion.AddItem "00000000 - BIOS (16KB)"
    cboMemRegion.AddItem "02000000 - EWRAM (256KB)"
    cboMemRegion.AddItem "03000000 - IWRAM (32KB)"
    cboMemRegion.AddItem "04000000 - I/O Registers (1KB)"
    cboMemRegion.AddItem "05000000 - PALRAM (1KB)"
    cboMemRegion.AddItem "06000000 - VRAM (96KB)"
    cboMemRegion.AddItem "07000000 - OAM (1KB)"
    cboMemRegion.AddItem "08000000 - GameROM"
    cboMemRegion.AddItem "현재 스택 포인터 (SP / R13)"
    cboMemRegion.ListIndex = 2 ' 기본: IWRAM
    
    MemViewAddr = &H3000000
    txtMemAddr.Text = Hex8(MemViewAddr)
    txtBP.Text = Hex8(BreakpointAddr)
    If BreakpointEnabled Then chkBP.Value = vbChecked Else chkBP.Value = vbUnchecked
    
    SyncPauseButtonUI
    RefreshAllViews
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' 디버거 창을 닫을 때 일시정지 상태라면 자동으로 재개
    If IsPaused Then
        IsPaused = False
        ClearAudioQueue
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    Select Case KeyCode
        Case vbKeyF7
            cmdStep_Click
            KeyCode = 0
        Case vbKeyF8
            cmdStepFrame_Click
            KeyCode = 0
        Case vbKeyF9
            cmdPauseResume_Click
            KeyCode = 0
    End Select
End Sub

Private Sub cmdPauseResume_Click()
    IsPaused = Not IsPaused
    If IsPaused Then ClearAudioQueue
    SyncPauseButtonUI
    RefreshAllViews
End Sub

Private Sub cmdStep_Click()
    If Not IsPaused Then
        IsPaused = True
        ClearAudioQueue
        SyncPauseButtonUI
    End If
    StepSingleInstruction
    RefreshAllViews
End Sub

Private Sub cmdStepFrame_Click()
    If Not IsPaused Then
        IsPaused = True
        ClearAudioQueue
        SyncPauseButtonUI
    End If
    
    ' 1프레임만 실행 (실행 중 중단점에 걸리면 자동 중단)
    Dim SavedPaused As Boolean
    SavedPaused = IsPaused
    IsPaused = False
    RunFrame
    IsPaused = True
    ClearAudioQueue
    
    Form1.RefreshScreenNow
    SyncPauseButtonUI
    RefreshAllViews
End Sub

Private Sub cmdRefresh_Click()
    RefreshAllViews
End Sub

Private Sub chkBP_Click()
    BreakpointAddr = ParseHex32(txtBP.Text)
    txtBP.Text = Hex8(BreakpointAddr)
    BreakpointEnabled = (chkBP.Value = vbChecked)
End Sub

Private Sub txtBP_LostFocus()
    BreakpointAddr = ParseHex32(txtBP.Text)
    txtBP.Text = Hex8(BreakpointAddr)
End Sub

Private Sub txtBP_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        BreakpointAddr = ParseHex32(txtBP.Text)
        txtBP.Text = Hex8(BreakpointAddr)
        chkBP.Value = vbChecked
        BreakpointEnabled = True
        KeyAscii = 0
    End If
End Sub

Private Sub cboMemRegion_Click()
    Select Case cboMemRegion.ListIndex
        Case 0: MemViewAddr = &H0&
        Case 1: MemViewAddr = &H2000000
        Case 2: MemViewAddr = &H3000000
        Case 3: MemViewAddr = &H4000000
        Case 4: MemViewAddr = &H5000000
        Case 5: MemViewAddr = &H6000000
        Case 6: MemViewAddr = &H7000000
        Case 7: MemViewAddr = &H8000000
        Case 8: MemViewAddr = R(13) And &HFFFFFFF0
    End Select
    txtMemAddr.Text = Hex8(MemViewAddr)
    RefreshMemoryDump
End Sub

Private Sub cmdMemGo_Click()
    MemViewAddr = ParseHex32(txtMemAddr.Text) And &HFFFFFFF0
    txtMemAddr.Text = Hex8(MemViewAddr)
    RefreshMemoryDump
End Sub

Private Sub txtMemAddr_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
        cmdMemGo_Click
        KeyAscii = 0
    End If
End Sub

Private Sub cmdMemPrev_Click()
    MemViewAddr = ALU_Sub32(MemViewAddr, &H100&, 1, False) And &HFFFFFFF0
    txtMemAddr.Text = Hex8(MemViewAddr)
    RefreshMemoryDump
End Sub

Private Sub cmdMemNext_Click()
    MemViewAddr = ALU_Add32(MemViewAddr, &H100&, 0, False) And &HFFFFFFF0
    txtMemAddr.Text = Hex8(MemViewAddr)
    RefreshMemoryDump
End Sub

Private Sub tmrRefresh_Timer()
    SyncPauseButtonUI
    If chkAutoRefresh.Value = vbChecked Then
        RefreshAllViews
    End If
End Sub

Public Sub SyncPauseButtonUI()
    If IsPaused Then
        cmdPauseResume.Caption = "재개 (F9)"
    Else
        cmdPauseResume.Caption = "일시정지 (F9)"
    End If
End Sub

Public Sub RefreshAllViews()
    RefreshRegisters
    RefreshIOStatus
    RefreshDisassembly
    RefreshMemoryDump
End Sub

' ============================================================================
' 2. 레지스터 / I/O / 메모리 뷰어 갱신
' ============================================================================

Private Sub RefreshRegisters()
    Dim s As String
    Dim ModeStr As String, StateStr As String, FlagStr As String
    
    Select Case (CPSR And &H1F&)
        Case MODE_USR: ModeStr = "USR"
        Case MODE_FIQ: ModeStr = "FIQ"
        Case MODE_IRQ: ModeStr = "IRQ"
        Case MODE_SVC: ModeStr = "SVC"
        Case MODE_ABT: ModeStr = "ABT"
        Case MODE_UND: ModeStr = "UND"
        Case MODE_SYS: ModeStr = "SYS"
        Case Else:     ModeStr = Hex2(CPSR And &H1F&)
    End Select
    
    If (CPSR And FLAG_T) <> 0 Then StateStr = "THUMB" Else StateStr = "ARM  "
    
    FlagStr = IIf((CPSR And FLAG_N) <> 0, "N", "-") & _
              IIf((CPSR And FLAG_Z) <> 0, "Z", "-") & _
              IIf((CPSR And FLAG_C) <> 0, "C", "-") & _
              IIf((CPSR And FLAG_V) <> 0, "V", "-") & " " & _
              IIf((CPSR And FLAG_I) <> 0, "I", "-") & _
              IIf((CPSR And FLAG_F) <> 0, "F", "-") & _
              IIf((CPSR And FLAG_T) <> 0, "T", "-")
    
    s = "R0  " & Hex8(R(0)) & "  R8  " & Hex8(R(8)) & vbCrLf & _
        "R1  " & Hex8(R(1)) & "  R9  " & Hex8(R(9)) & vbCrLf & _
        "R2  " & Hex8(R(2)) & "  R10 " & Hex8(R(10)) & vbCrLf & _
        "R3  " & Hex8(R(3)) & "  R11 " & Hex8(R(11)) & vbCrLf & _
        "R4  " & Hex8(R(4)) & "  R12 " & Hex8(R(12)) & vbCrLf & _
        "R5  " & Hex8(R(5)) & "  SP  " & Hex8(R(13)) & vbCrLf & _
        "R6  " & Hex8(R(6)) & "  LR  " & Hex8(R(14)) & vbCrLf & _
        "R7  " & Hex8(R(7)) & "  PC  " & Hex8(R(15)) & vbCrLf & _
        "----------------------------" & vbCrLf & _
        "CPSR: " & Hex8(CPSR) & " [" & ModeStr & "/" & StateStr & "]" & vbCrLf & _
        "SPSR: " & Hex8(SPSR) & vbCrLf & _
        "FLAG: " & FlagStr & vbCrLf & _
        "STAT: " & IIf(IsPaused, "PAUSED", "RUNNING") & _
        IIf(CPU_Halted, " (HALTED)", "")
        
    txtRegs.Text = s
End Sub

Private Sub RefreshIOStatus()
    Dim DispCnt As Long, DispStat As Long, VCount As Long
    Dim IME As Long, IE As Long, IFReg As Long, KeyIn As Long
    
    DispCnt = CLng(IORAM(&H0)) Or (CLng(IORAM(&H1)) * 256&)
    DispStat = CLng(IORAM(&H4)) Or (CLng(IORAM(&H5)) * 256&)
    VCount = IORAM(&H6)
    IME = IORAM(&H208) And 1&
    IE = CLng(IORAM(&H200)) Or (CLng(IORAM(&H201)) * 256&)
    IFReg = CLng(IORAM(&H202)) Or (CLng(IORAM(&H203)) * 256&)
    KeyIn = CLng(IORAM(&H130)) Or (CLng(IORAM(&H131)) * 256&)
    
    txtIO.Text = _
        "DISPCNT : " & Hex4(DispCnt) & " (Mode " & (DispCnt And 7&) & ")" & vbCrLf & _
        "DISPSTAT: " & Hex4(DispStat) & " VCNT:" & Right$("000" & CStr(VCount), 3) & vbCrLf & _
        "IME     : " & CStr(IME) & "    IE:" & Hex4(IE) & " IF:" & Hex4(IFReg) & vbCrLf & _
        "KEYINPUT: " & Hex4(KeyIn) & vbCrLf & _
        "SOUNDCNT: X=" & Hex2(IORAM(&H84)) & " H=" & Hex4(CLng(IORAM(&H82)) Or (CLng(IORAM(&H83)) * 256&))
End Sub

Private Sub RefreshMemoryDump()
    Dim Row As Long, Col As Long, Addr As Long, b As Byte
    Dim LineHex As String, LineAsc As String, OutText As String
    
    For Row = 0 To 11 ' 12줄 x 16바이트 = 192바이트 표시
        Addr = ALU_Add32(MemViewAddr, Row * 16&, 0, False)
        LineHex = Hex8(Addr) & ": "
        LineAsc = " "
        
        For Col = 0 To 15
            b = Read8(ALU_Add32(Addr, Col, 0, False))
            LineHex = LineHex & Hex2(b) & " "
            If b >= 32 And b <= 126 Then
                LineAsc = LineAsc & Chr$(b)
            Else
                LineAsc = LineAsc & "."
            End If
        Next Col
        
        OutText = OutText & LineHex & LineAsc
        If Row < 11 Then OutText = OutText & vbCrLf
    Next Row
    
    txtMemDump.Text = OutText
End Sub

' ============================================================================
' 3. 경량 ARM (32-bit) / Thumb (16-bit) 역어셈블러
' ============================================================================

Private Sub RefreshDisassembly()
    Dim IsThumb As Boolean, StepSz As Long, CurPC As Long, StartAddr As Long
    Dim i As Long, Addr As Long, Op As Long
    Dim Prefix As String, LineStr As String, OutText As String
    
    IsThumb = ((CPSR And FLAG_T) <> 0)
    If IsThumb Then
        StepSz = 2&
        CurPC = R(15) And &HFFFFFFFE
        StartAddr = ALU_Sub32(CurPC, 8&, 1, False)
    Else
        StepSz = 4&
        CurPC = R(15) And &HFFFFFFFC
        StartAddr = ALU_Sub32(CurPC, 16&, 1, False)
    End If
    
    For i = 0 To 13
        Addr = ALU_Add32(StartAddr, i * StepSz, 0, False)
        If Addr = CurPC Then Prefix = "=> " Else Prefix = "   "
        
        If IsThumb Then
            Op = Read16(Addr) And &HFFFF&
            LineStr = Prefix & Hex8(Addr) & "  " & Hex4(Op) & "      " & DisasmThumb(Addr, Op)
        Else
            Op = Read32(Addr)
            LineStr = Prefix & Hex8(Addr) & "  " & Hex8(Op) & "  " & DisasmARM(Addr, Op)
        End If
        
        OutText = OutText & LineStr
        If i < 13 Then OutText = OutText & vbCrLf
    Next i
    
    txtDisasm.Text = OutText
End Sub

Private Function CondName(ByVal c As Long) As String
    Select Case (c And &HF&)
        Case 0: CondName = "EQ": Case 1: CondName = "NE"
        Case 2: CondName = "CS": Case 3: CondName = "CC"
        Case 4: CondName = "MI": Case 5: CondName = "PL"
        Case 6: CondName = "VS": Case 7: CondName = "VC"
        Case 8: CondName = "HI": Case 9: CondName = "LS"
        Case 10: CondName = "GE": Case 11: CondName = "LT"
        Case 12: CondName = "GT": Case 13: CondName = "LE"
        Case 14: CondName = "":  Case 15: CondName = "NV"
    End Select
End Function

Private Function RegName(ByVal rIdx As Long) As String
    Select Case (rIdx And &HF&)
        Case 13: RegName = "SP"
        Case 14: RegName = "LR"
        Case 15: RegName = "PC"
        Case Else: RegName = "R" & CStr(rIdx And &HF&)
    End Select
End Function

Private Function DisasmARM(ByVal Addr As Long, ByVal Op As Long) As String
    Dim Cond As String, Rn As Long, Rd As Long, Rm As Long, Rs As Long
    Cond = CondName(LSR32(Op, 28))
    
    If (Op And &HFFFFFF0) = &H12FFF10 Then
        DisasmARM = "BX" & Cond & " " & RegName(Op And &HF&)
        Exit Function
    End If
    
    If (Op And &HF000000) = &HF000000 Then
        DisasmARM = "SWI" & Cond & " #" & Hex2(LSR32(Op, 16) And &HFF&)
        Exit Function
    End If
    
    If (Op And &HFBF0FFF) = &H10F0000 Then
        DisasmARM = "MRS" & Cond & " " & RegName(LSR32(Op, 12)) & ", " & IIf((Op And &H400000) <> 0, "SPSR", "CPSR")
        Exit Function
    End If
    
    If (Op And &HFB0FFF0) = &H120F000 Or (Op And &HFB0F000) = &H320F000 Then
        DisasmARM = "MSR" & Cond & " " & IIf((Op And &H400000) <> 0, "SPSR", "CPSR") & ", " & _
                    IIf((Op And &H2000000) <> 0, "#0x" & Hex$(Op And &HFF&), RegName(Op And &HF&))
        Exit Function
    End If
    
    If (Op And &HFC000F0) = &H90& Then
        Rd = LSR32(Op, 16) And &HF&: Rn = LSR32(Op, 12) And &HF&
        Rs = LSR32(Op, 8) And &HF&: Rm = Op And &HF&
        If (Op And &H200000) <> 0 Then
            DisasmARM = "MLA" & Cond & " " & RegName(Rd) & ", " & RegName(Rm) & ", " & RegName(Rs) & ", " & RegName(Rn)
        Else
            DisasmARM = "MUL" & Cond & " " & RegName(Rd) & ", " & RegName(Rm) & ", " & RegName(Rs)
        End If
        Exit Function
    End If
    
    Select Case (LSR32(Op, 25) And 7&)
        Case 0, 1
            Dim AluOp As Long, Mn As String, SStr As String, Op2Str As String
            AluOp = LSR32(Op, 21) And &HF&
            Rn = LSR32(Op, 16) And &HF&: Rd = LSR32(Op, 12) And &HF&
            If (Op And &H100000) <> 0 Then SStr = "S" Else SStr = ""
            Select Case AluOp
                Case 0: Mn = "AND": Case 1: Mn = "EOR": Case 2: Mn = "SUB": Case 3: Mn = "RSB"
                Case 4: Mn = "ADD": Case 5: Mn = "ADC": Case 6: Mn = "SBC": Case 7: Mn = "RSC"
                Case 8: Mn = "TST": Case 9: Mn = "TEQ": Case 10: Mn = "CMP": Case 11: Mn = "CMN"
                Case 12: Mn = "ORR": Case 13: Mn = "MOV": Case 14: Mn = "BIC": Case 15: Mn = "MVN"
            End Select
            If (Op And &H2000000) <> 0 Then
                Dim DummyC As Long, ImmVal As Long
                ImmVal = BarrelShift(Op And &HFF&, SHIFT_ROR, (LSR32(Op, 8) And &HF&) * 2&, True, DummyC)
                Op2Str = "#0x" & Hex$(ImmVal)
            Else
                Op2Str = RegName(Op And &HF&)
            End If
            If AluOp >= 8 And AluOp <= 11 Then
                DisasmARM = Mn & Cond & " " & RegName(Rn) & ", " & Op2Str
            ElseIf AluOp = 13 Or AluOp = 15 Then
                DisasmARM = Mn & Cond & SStr & " " & RegName(Rd) & ", " & Op2Str
            Else
                DisasmARM = Mn & Cond & SStr & " " & RegName(Rd) & ", " & RegName(Rn) & ", " & Op2Str
            End If
            
        Case 2, 3
            Dim LdrStr As String, BStr As String, Off12 As Long
            Rn = LSR32(Op, 16) And &HF&: Rd = LSR32(Op, 12) And &HF&
            LdrStr = IIf((Op And &H100000) <> 0, "LDR", "STR")
            BStr = IIf((Op And &H400000) <> 0, "B", "")
            If (Op And &H2000000) = 0 Then
                Off12 = Op And &HFFF&
                DisasmARM = LdrStr & Cond & BStr & " " & RegName(Rd) & ", [" & RegName(Rn) & _
                            IIf(Off12 = 0, "]", ", #" & IIf((Op And &H800000) <> 0, "", "-") & "0x" & Hex$(Off12) & "]")
            Else
                DisasmARM = LdrStr & Cond & BStr & " " & RegName(Rd) & ", [" & RegName(Rn) & ", " & RegName(Op And &HF&) & "]"
            End If
            
        Case 4
            Rn = LSR32(Op, 16) And &HF&
            DisasmARM = IIf((Op And &H100000) <> 0, "LDM", "STM") & Cond & " " & RegName(Rn) & _
                        IIf((Op And &H200000) <> 0, "!", "") & ", {0x" & Hex4(Op And &HFFFF&) & "}"
            
        Case 5
            Dim Off24 As Long, Target As Long
            Off24 = Op And &HFFFFFF
            If (Off24 And &H800000) <> 0 Then Off24 = Off24 Or &HFF000000
            Target = ALU_Add32(ALU_Add32(Addr, 8&, 0, False), LSL32(Off24, 2), 0, False)
            DisasmARM = IIf((Op And &H1000000) <> 0, "BL", "B") & Cond & " 0x" & Hex8(Target)
            
        Case Else
            DisasmARM = "DATA 0x" & Hex8(Op)
    End Select
End Function

Private Function DisasmThumb(ByVal Addr As Long, ByVal Op As Long) As String
    Dim Hi As Long, Rd As Long, Rs As Long, Rn As Long, Imm As Long, Target As Long
    Hi = Op \ 256&
    
    Select Case Hi
        Case &H0 To &H17
            Rd = Op And 7&: Rs = (Op \ 8&) And 7&: Imm = (Op \ 64&) And &H1F&
            Select Case ((Op \ 2048&) And 3&)
                Case 0: DisasmThumb = "LSL R" & Rd & ", R" & Rs & ", #" & Imm
                Case 1: DisasmThumb = "LSR R" & Rd & ", R" & Rs & ", #" & Imm
                Case 2: DisasmThumb = "ASR R" & Rd & ", R" & Rs & ", #" & Imm
            End Select
            
        Case &H18 To &H1F
            Rd = Op And 7&: Rs = (Op \ 8&) And 7&: Rn = (Op \ 64&) And 7&
            DisasmThumb = IIf((Op And &H200&) <> 0, "SUB", "ADD") & " R" & Rd & ", R" & Rs & ", " & _
                          IIf((Op And &H400&) <> 0, "#" & Rn, "R" & Rn)
                          
        Case &H20 To &H3F
            Rd = (Op \ 256&) And 7&: Imm = Op And &HFF&
            Select Case ((Op \ 2048&) And 3&)
                Case 0: DisasmThumb = "MOV R" & Rd & ", #0x" & Hex2(Imm)
                Case 1: DisasmThumb = "CMP R" & Rd & ", #0x" & Hex2(Imm)
                Case 2: DisasmThumb = "ADD R" & Rd & ", #0x" & Hex2(Imm)
                Case 3: DisasmThumb = "SUB R" & Rd & ", #0x" & Hex2(Imm)
            End Select
            
        Case &H40 To &H43
            Dim AluNames As Variant
            AluNames = Array("AND", "EOR", "LSL", "LSR", "ASR", "ADC", "SBC", "ROR", _
                             "TST", "NEG", "CMP", "CMN", "ORR", "MUL", "BIC", "MVN")
            Rd = Op And 7&: Rs = (Op \ 8&) And 7&
            DisasmThumb = AluNames((Op \ 64&) And &HF&) & " R" & Rd & ", R" & Rs
            
        Case &H44 To &H47
            Rd = (Op And 7&) Or IIf((Op And &H80&) <> 0, 8&, 0&)
            Rs = ((Op \ 8&) And 7&) Or IIf((Op And &H40&) <> 0, 8&, 0&)
            Select Case ((Op \ 256&) And 3&)
                Case 0: DisasmThumb = "ADD " & RegName(Rd) & ", " & RegName(Rs)
                Case 1: DisasmThumb = "CMP " & RegName(Rd) & ", " & RegName(Rs)
                Case 2: DisasmThumb = "MOV " & RegName(Rd) & ", " & RegName(Rs)
                Case 3: DisasmThumb = "BX " & RegName(Rs)
            End Select
            
        Case &H48 To &H4F
            Rd = (Op \ 256&) And 7&
            Target = ALU_Add32((ALU_Add32(Addr, 4&, 0, False) And &HFFFFFFFC), (Op And &HFF&) * 4&, 0, False)
            DisasmThumb = "LDR R" & Rd & ", [0x" & Hex8(Target) & "]"
            
        Case &H50 To &H5F
            Rd = Op And 7&: Rs = (Op \ 8&) And 7&: Rn = (Op \ 64&) And 7&
            Dim Ls5 As Variant
            Ls5 = Array("STR", "STRH", "STRB", "LDSB", "LDR", "LDRH", "LDRB", "LDSH")
            DisasmThumb = Ls5((Op \ 512&) And 7&) & " R" & Rd & ", [R" & Rs & ", R" & Rn & "]"
            
        Case &H60 To &H8F
            Rd = Op And 7&: Rs = (Op \ 8&) And 7&: Imm = (Op \ 64&) And &H1F&
            If Hi >= &H80 Then
                DisasmThumb = IIf((Op And &H800&) <> 0, "LDRH", "STRH") & " R" & Rd & ", [R" & Rs & ", #0x" & Hex$(Imm * 2&) & "]"
            ElseIf Hi >= &H70 Then
                DisasmThumb = IIf((Op And &H800&) <> 0, "LDRB", "STRB") & " R" & Rd & ", [R" & Rs & ", #0x" & Hex$(Imm) & "]"
            Else
                DisasmThumb = IIf((Op And &H800&) <> 0, "LDR", "STR") & " R" & Rd & ", [R" & Rs & ", #0x" & Hex$(Imm * 4&) & "]"
            End If
            
        Case &H90 To &H9F
            Rd = (Op \ 256&) And 7&
            DisasmThumb = IIf((Op And &H800&) <> 0, "LDR", "STR") & " R" & Rd & ", [SP, #0x" & Hex$((Op And &HFF&) * 4&) & "]"
            
        Case &HA0 To &HAF
            Rd = (Op \ 256&) And 7&
            DisasmThumb = "ADD R" & Rd & ", " & IIf((Op And &H800&) <> 0, "SP", "PC") & ", #0x" & Hex$((Op And &HFF&) * 4&)
            
        Case &HB0
            DisasmThumb = IIf((Op And &H80&) <> 0, "SUB", "ADD") & " SP, #0x" & Hex$((Op And &H7F&) * 4&)
            
        Case &HB4, &HB5
            DisasmThumb = "PUSH {0x" & Hex2(Op And &HFF&) & IIf((Op And &H100&) <> 0, ", LR}", "}")
            
        Case &HBC, &HBD
            DisasmThumb = "POP {0x" & Hex2(Op And &HFF&) & IIf((Op And &H100&) <> 0, ", PC}", "}")
            
        Case &HC0 To &HCF
            Rd = (Op \ 256&) And 7&
            DisasmThumb = IIf((Op And &H800&) <> 0, "LDMIA", "STMIA") & " R" & Rd & "!, {0x" & Hex2(Op And &HFF&) & "}"
            
        Case &HD0 To &HDE
            Target = ALU_Add32(ALU_Add32(Addr, 4&, 0, False), SignExtend8(Op And &HFF&) * 2&, 0, False)
            DisasmThumb = "B" & CondName(Hi And &HF&) & " 0x" & Hex8(Target)
            
        Case &HDF
            DisasmThumb = "SWI #0x" & Hex2(Op And &HFF&)
            
        Case &HE0 To &HE7
            Dim Off11 As Long: Off11 = Op And &H7FF&
            If (Off11 And &H400&) <> 0 Then Off11 = Off11 Or &HFFFFF800
            Target = ALU_Add32(ALU_Add32(Addr, 4&, 0, False), Off11 * 2&, 0, False)
            DisasmThumb = "B 0x" & Hex8(Target)
            
        Case &HF0 To &HFF
            If (Op And &H800&) = 0 Then
                DisasmThumb = "BL (Hi) #0x" & Hex4(Op And &H7FF&)
            Else
                DisasmThumb = "BL (Lo) #0x" & Hex4((Op And &H7FF&) * 2&)
            End If
            
        Case Else
            DisasmThumb = "DCW 0x" & Hex4(Op)
    End Select
End Function

' ============================================================================
' 4. Hex 변환 유틸리티 (VB6 32비트 부호 오버플로 안전)
' ============================================================================

Private Function Hex8(ByVal v As Long) As String
    Hex8 = Right$("00000000" & Hex$(v), 8)
End Function

Private Function Hex4(ByVal v As Long) As String
    Hex4 = Right$("0000" & Hex$(v And &HFFFF&), 4)
End Function

Private Function Hex2(ByVal v As Long) As String
    Hex2 = Right$("00" & Hex$(v And &HFF&), 2)
End Function

Private Function ParseHex32(ByVal s As String) As Long
    Dim i As Long, ch As String, d As Long, res As Long
    s = UCase$(Trim$(s))
    If Left$(s, 2) = "0X" Or Left$(s, 2) = "&H" Then s = Mid$(s, 3)
    
    res = 0
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            d = Asc(ch) - 48
        ElseIf ch >= "A" And ch <= "F" Then
            d = Asc(ch) - 55
        Else
            Exit For
        End If
        res = LSL32(res, 4) Or d
    Next i
    ParseHex32 = res
End Function