VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "GBA Emulator"
   ClientHeight    =   8730
   ClientLeft      =   165
   ClientTop       =   810
   ClientWidth     =   10350
   LinkTopic       =   "Form1"
   ScaleHeight     =   8730
   ScaleWidth      =   10350
   StartUpPosition =   3  'Windows 기본값
   Begin VB.PictureBox picScreen 
      Height          =   7935
      Left            =   240
      ScaleHeight     =   7875
      ScaleWidth      =   9195
      TabIndex        =   0
      Top             =   120
      Width           =   9255
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File(&F)"
      Begin VB.Menu mnuOpenROM 
         Caption         =   "ROM Open(&O)..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuSepSave 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSaveBattery 
         Caption         =   "Save File (&S)"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuLoadBattery 
         Caption         =   "Load Save File(&L)..."
      End
      Begin VB.Menu mnuSepReset 
         Caption         =   "-"
      End
      Begin VB.Menu mnuReset 
         Caption         =   "Reset(&R)"
         Shortcut        =   ^R
      End
      Begin VB.Menu mnuSepExit 
         Caption         =   "-"
      End
      Begin VB.Menu mmuDebugger 
         Caption         =   "Debugger"
         Shortcut        =   {F12}
      End
      Begin VB.Menu mnuExit 
         Caption         =   "Exit(&X)"
      End
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Private Declare Function GetOpenFileNameA Lib "comdlg32.dll" (pOpenfilename As OPENFILENAME) As Long

Private CurrentRomName As String

Private ScreenW As Long
Private ScreenH As Long
Private KeepAspectRatio As Boolean

Private Sub Form_Resize()
    If Me.WindowState = vbMinimized Then Exit Sub
    If Me.ScaleWidth <= 0 Or Me.ScaleHeight <= 0 Then Exit Sub
    
    picScreen.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
    ScreenW = picScreen.ScaleWidth
    ScreenH = picScreen.ScaleHeight
    picScreen.Cls ' 창 크기 변경 시 이전 프레임 잔상 제거
End Sub

Private Sub Form_Load()
    Dim BiosPath As String
    
    InitBitOps
    InitSDL2Audio
    
    
    '''''
    Me.BackColor = vbBlack
    picScreen.BorderStyle = 0       ' PictureBox 테두리 제거 (여백 없이 밀착)
    picScreen.BackColor = vbBlack   ' 3:2 비율 유지 모드 시 레터박스 색상
    picScreen.ScaleMode = vbPixels
    picScreen.AutoRedraw = False
    
    KeepAspectRatio = False         ' False = 폼에 완전 꽉 채우기 / True = 3:2 비율 유지
    
    ' 시작 시 기본 폼 크기(예: 3배 = 720x480 기준)로 맞추고 싶으면 아래 2줄 사용
    Me.Width = (240 * 3 * Screen.TwipsPerPixelX) + (Me.Width - Me.ScaleWidth)
    Me.Height = (160 * 3 * Screen.TwipsPerPixelY) + (Me.Height - Me.ScaleHeight)
    '''
    'picScreen.ScaleMode = vbPixels
    'picScreen.Move 0, 0, 240 * 2 * Screen.TwipsPerPixelX, 160 * 2 * Screen.TwipsPerPixelY
    'picScreen.AutoRedraw = False
    
    BiosPath = App.Path
    If Right$(BiosPath, 1) <> "\" Then BiosPath = BiosPath & "\"
    BiosPath = BiosPath & "gba_bios.bin"
    
    If Not LoadBIOS(BiosPath) Then
        MsgBox "BIOS 파일을 불러올 수 없습니다." & vbCrLf & _
               "경로: " & BiosPath & vbCrLf & _
               "(파일 존재 여부 및 정확히 16,384바이트인지 확인하세요.)", vbCritical
        QuitSDL2
        End
    End If
    
    CurrentRomName = "BIOS"
    ResetEmulatorState
    Me.Show
    StartEmulationLoop
End Sub

Private Sub mmuDebugger_Click()
 frmDebugger.Show vbModeless, Me
End Sub

Public Sub RefreshScreenNow()
    RenderFrameFit picScreen.hDC, ScreenW, ScreenH, KeepAspectRatio
End Sub

Private Sub mnuOpenROM_Click()
    Dim SelectedPath As String, SlashPos As Long
    SelectedPath = ShowOpenFileDialog("GBA ROM 파일 선택", _
        "GBA ROM Files (*.gba)" & Chr$(0) & "*.gba" & Chr$(0) & _
        "All Files (*.*)" & Chr$(0) & "*.*" & Chr$(0) & Chr$(0))
    If Len(SelectedPath) = 0 Then Exit Sub
    
    If LoadGbaROM(SelectedPath) Then
        SlashPos = InStrRev(SelectedPath, "\")
        If SlashPos > 0 Then
            CurrentRomName = Mid$(SelectedPath, SlashPos + 1)
        Else
            CurrentRomName = SelectedPath
        End If
        ResetEmulatorState
    Else
        MsgBox "ROM 파일을 불러오지 못했습니다.", vbExclamation, "오류"
    End If
End Sub

Private Sub mnuSaveBattery_Click()
    If Not IsROMLoaded Then
        MsgBox "먼저 .gba ROM 파일을 열어주세요.", vbInformation, "알림"
        Exit Sub
    End If
    If SaveBatteryFile() Then
        MsgBox "세이브 파일이 저장되었습니다." & vbCrLf & SaveFilePath, vbInformation, "세이브 저장"
    Else
        MsgBox "세이브 파일 저장에 실패했습니다.", vbExclamation, "오류"
    End If
End Sub

Private Sub mnuLoadBattery_Click()
    If Not IsROMLoaded Then
        MsgBox "먼저 .gba ROM 파일을 열어주세요.", vbInformation, "알림"
        Exit Sub
    End If
    
    Dim SelectedPath As String
    SelectedPath = ShowOpenFileDialog("세이브 파일(.sav) 선택", _
        "GBA Save Files (*.sav)" & Chr$(0) & "*.sav" & Chr$(0) & _
        "All Files (*.*)" & Chr$(0) & "*.*" & Chr$(0) & Chr$(0))
    If Len(SelectedPath) = 0 Then Exit Sub
    
    If LoadBatteryFile(SelectedPath) Then
        SaveBatteryFile ' 불러온 데이터를 현재 ROM의 .sav 경로에도 동기화
        ResetEmulatorState
    Else
        MsgBox "세이브 파일을 불러오지 못했습니다.", vbExclamation, "오류"
    End If
End Sub

Private Sub mnuReset_Click()
    FlushSaveIfDirty
    ResetEmulatorState
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Function ShowOpenFileDialog(ByVal Title As String, ByVal FilterStr As String) As String
    Dim ofn As OPENFILENAME
    Dim NullPos As Long
    
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = Me.hWnd
    ofn.lpstrFilter = FilterStr
    ofn.lpstrFile = String$(260, 0)
    ofn.nMaxFile = 260
    ofn.lpstrTitle = Title
    ofn.flags = &H1000 Or &H4 ' OFN_FILEMUSTEXIST Or OFN_HIDEREADONLY
    
    If GetOpenFileNameA(ofn) <> 0 Then
        NullPos = InStr(ofn.lpstrFile, Chr$(0))
        If NullPos > 1 Then
            ShowOpenFileDialog = Left$(ofn.lpstrFile, NullPos - 1)
        Else
            ShowOpenFileDialog = Trim$(ofn.lpstrFile)
        End If
    End If
End Function

Private Sub StartEmulationLoop()
    Dim Freq As Currency, StartTime As Currency, EndTime As Currency
    Dim LastFpsTime As Currency, FrameCount As Long
    Dim FrameDuration As Double, DispCnt As Long
    Dim FpsText As String, SndText As String, SavText As String
    
    QueryPerformanceFrequency Freq
    QueryPerformanceCounter LastFpsTime
    FrameDuration = 1# / 59.7275
    If AudioDeviceID <> 0 Then SndText = "ON" Else SndText = "OFF"
    IsRunning = True
    
   Do While IsRunning
        If IsPaused Then
            DoEvents
            Sleep 16
        Else
            QueryPerformanceCounter StartTime
            
            UpdateKeypad Me.hWnd
            RunFrame
            If IsPaused Then
                RenderFrameFit picScreen.hDC, ScreenW, ScreenH, KeepAspectRatio
                ClearAudioQueue
            Else
                FlushAudioFrame
                RenderFrameFit picScreen.hDC, ScreenW, ScreenH, KeepAspectRatio
                TickAutoSave
                
                FrameCount = FrameCount + 1
                QueryPerformanceCounter EndTime
                If ((EndTime - LastFpsTime) / Freq) >= 0.5 Then
                    FpsText = format$(FrameCount / ((EndTime - LastFpsTime) / Freq), "0.0")
                    DispCnt = CLng(IORAM(0)) Or (CLng(IORAM(1)) * 256&)
                    If IsROMLoaded Then SavText = GetSaveTypeName() Else SavText = "-"
                    Me.Caption = "VB6 GBA [" & CurrentRomName & "] | " & FpsText & " FPS | SND:" & SndText & _
                                 " | SAV:" & SavText & " | PC:" & Right$("0000000" & Hex$(r(15)), 8) & _
                                 " | DISP:" & Right$("000" & Hex$(DispCnt), 4)
                    FrameCount = 0
                    LastFpsTime = EndTime
                End If
                
                DoEvents
                Do
                    QueryPerformanceCounter EndTime
                    If ((EndTime - StartTime) / Freq) >= FrameDuration Then Exit Do
                    If ((EndTime - StartTime) / Freq) < (FrameDuration - 0.002) Then Sleep 1
                Loop
            End If
        End If
    Loop
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim f As Form
    IsRunning = False
    IsPaused = False
    FlushSaveIfDirty
    QuitSDL2
    For Each f In Forms
        If f.Name <> Me.Name Then Unload f
    Next f
End Sub

