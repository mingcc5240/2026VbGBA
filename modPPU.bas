Attribute VB_Name = "modPPU"
Option Explicit

Public Declare Function StretchDIBits Lib "gdi32" ( _
    ByVal hDC As Long, ByVal X As Long, ByVal Y As Long, _
    ByVal dx As Long, ByVal dy As Long, ByVal SrcX As Long, _
    ByVal SrcY As Long, ByVal wSrcWidth As Long, ByVal wSrcHeight As Long, _
    lpBits As Any, lpBitsInfo As BITMAPINFO, ByVal wUsage As Long, _
    ByVal dwRop As Long) As Long

Public Type BITMAPINFOHEADER
    biSize As Long: biWidth As Long: biHeight As Long: biPlanes As Integer
    biBitCount As Integer: biCompression As Long: biSizeImage As Long
    biXPelsPerMeter As Long: biYPelsPerMeter As Long
    biClrUsed As Long: biClrImportant As Long
End Type

Public Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
End Type

Public ColorLUT(0 To 32767) As Long
Public FrameBuffer(0 To 38399) As Long
Public BG2X_Internal As Long
Public BG2Y_Internal As Long
Public BG3X_Internal As Long
Public BG3Y_Internal As Long
Public PalDirty As Boolean

Private bmi As BITMAPINFO
Private PalCache(0 To 511) As Long
Private ObjWidth(0 To 2, 0 To 3) As Long
Private ObjHeight(0 To 2, 0 To 3) As Long

Private ObjWinMask(0 To 239) As Boolean
Private TopLayerBit(0 To 239) As Long
Private BackColor(0 To 239) As Long
Private BackLayerBit(0 To 239) As Long
Private IsSemiObj(0 To 239) As Boolean
Private HasSemiObj As Boolean

Private PrioObjList(0 To 3, 0 To 127) As Long
Private PrioObjCount(0 To 3) As Long
Private WinObjList(0 To 127) As Long
Private WinObjCount As Long
' === modPPU.bas 상단 선언부에 추가 ===
Private Declare Function SetStretchBltMode Lib "gdi32" (ByVal hDC As Long, ByVal nStretchMode As Long) As Long
Private Const COLORONCOLOR As Long = 3

' === modPPU.bas 하단에 추가 ===
' KeepAspect = False : 여백 없이 폼 전체에 100% 꽉 채우기
' KeepAspect = True  : GBA 원본 3:2 비율 유지 (좌우/상하 검은 레터박스)
Public Sub RenderFrameFit(ByVal TargetHDC As Long, ByVal DstW As Long, ByVal DstH As Long, _
                          Optional ByVal KeepAspect As Boolean = False)
    Dim DrawX As Long, DrawY As Long, DrawW As Long, DrawH As Long
    If DstW <= 0 Or DstH <= 0 Then Exit Sub
    
    If KeepAspect Then
        If DstW * 160& > DstH * 240& Then
            DrawH = DstH
            DrawW = (DstH * 240&) \ 160&
            DrawX = (DstW - DrawW) \ 2&
            DrawY = 0
        Else
            DrawW = DstW
            DrawH = (DstW * 160&) \ 240&
            DrawX = 0
            DrawY = (DstH - DrawH) \ 2&
        End If
    Else
        DrawX = 0: DrawY = 0
        DrawW = DstW: DrawH = DstH
    End If
    
    SetStretchBltMode TargetHDC, COLORONCOLOR
    StretchDIBits TargetHDC, DrawX, DrawY, DrawW, DrawH, _
                  0, 0, 240, 160, FrameBuffer(0), bmi, 0, vbSrcCopy
End Sub

Public Sub InitPPU()
    Dim c As Long, r As Long, g As Long, b As Long
    For c = 0 To 32767
        r = ((c And &H1F&) * 255&) \ 31&
        g = (((c \ 32&) And &H1F&) * 255&) \ 31&
        b = (((c \ 1024&) And &H1F&) * 255&) \ 31&
        ColorLUT(c) = (r * &H10000) Or (g * &H100&) Or b
    Next c
    
    With bmi.bmiHeader
        .biSize = 40: .biWidth = 240: .biHeight = -160
        .biPlanes = 1: .biBitCount = 32: .biCompression = 0
    End With
    
    PalDirty = True
    InitOBJTables
End Sub

Public Sub InitOBJTables()
    ObjWidth(0, 0) = 8:  ObjHeight(0, 0) = 8
    ObjWidth(0, 1) = 16: ObjHeight(0, 1) = 16
    ObjWidth(0, 2) = 32: ObjHeight(0, 2) = 32
    ObjWidth(0, 3) = 64: ObjHeight(0, 3) = 64
    
    ObjWidth(1, 0) = 16: ObjHeight(1, 0) = 8
    ObjWidth(1, 1) = 32: ObjHeight(1, 1) = 8
    ObjWidth(1, 2) = 32: ObjHeight(1, 2) = 16
    ObjWidth(1, 3) = 64: ObjHeight(1, 3) = 32
    
    ObjWidth(2, 0) = 8:  ObjHeight(2, 0) = 16
    ObjWidth(2, 1) = 8:  ObjHeight(2, 1) = 32
    ObjWidth(2, 2) = 16: ObjHeight(2, 2) = 32
    ObjWidth(2, 3) = 32: ObjHeight(2, 3) = 64
End Sub

Private Sub SyncPaletteCache()
    Dim i As Long, p As Long
    p = 0
    For i = 0 To 511
        PalCache(i) = ColorLUT((CLng(PALRAM(p)) Or (CLng(PALRAM(p + 1)) * 256&)) And &H7FFF&)
        p = p + 2
    Next i
    PalDirty = False
End Sub

Public Sub RenderScanline(ByVal Y As Long)
    If Y < 0 Or Y >= 160 Then Exit Sub
    If Y = 0 Or PalDirty Then SyncPaletteCache
    
    Dim DispCnt As Long, BGMode As Long, BackdropColor As Long
    Dim X As Long, Prio As Long, bg As Long, RowOff As Long
    Dim HasWin As Boolean, ObjEnabled As Boolean, Mapping1D As Boolean
    
    RowOff = Y * 240&
    DispCnt = CLng(IORAM(0)) Or (CLng(IORAM(1)) * 256&)
    BGMode = DispCnt And &H7&
    
    If (DispCnt And &H80&) <> 0 Then
        For X = RowOff To RowOff + 239
            FrameBuffer(X) = &HFFFFFF
        Next X
        Exit Sub
    End If
    
    HasWin = ((DispCnt And &HE000&) <> 0)
    ObjEnabled = ((DispCnt And &H1000&) <> 0)
    Mapping1D = ((DispCnt And &H40&) <> 0)
    HasSemiObj = False
    
    BackdropColor = PalCache(0)
    For X = 0 To 239
        FrameBuffer(RowOff + X) = BackdropColor
        BackColor(X) = BackdropColor
        TopLayerBit(X) = &H20&
        BackLayerBit(X) = &H20&
        IsSemiObj(X) = False
        ObjWinMask(X) = False
    Next X
    
    ' 1. 활성 OAM 1회 사전 스캔 및 OBJ Window 마스크 계산
    If ObjEnabled Then
        CollectLineOBJs Y, ((DispCnt And &H8000&) <> 0)
        If WinObjCount > 0 Then
            RenderOBJBucket Y, RowOff, Mapping1D, DispCnt, HasWin, -1, True
        End If
    End If
    
    ' 2. 우선순위 3 -> 0 순으로 BG 및 OBJ 합성
    For Prio = 3 To 0 Step -1
        Select Case BGMode
            Case 0
                For bg = 3 To 0 Step -1
                    If (DispCnt And Pow2(8 + bg)) <> 0 Then
                        If (IORAM(&H8 + bg * 2) And 3&) = Prio Then
                            RenderTextBG Y, RowOff, bg, DispCnt, HasWin
                        End If
                    End If
                Next bg
            Case 1
                If (DispCnt And &H400&) <> 0 Then
                    If (IORAM(&HC) And 3&) = Prio Then RenderAffineBG Y, RowOff, 2, DispCnt, HasWin
                End If
                For bg = 1 To 0 Step -1
                    If (DispCnt And Pow2(8 + bg)) <> 0 Then
                        If (IORAM(&H8 + bg * 2) And 3&) = Prio Then
                            RenderTextBG Y, RowOff, bg, DispCnt, HasWin
                        End If
                    End If
                Next bg
            Case 2
                If (DispCnt And &H800&) <> 0 Then
                    If (IORAM(&HE) And 3&) = Prio Then RenderAffineBG Y, RowOff, 3, DispCnt, HasWin
                End If
                If (DispCnt And &H400&) <> 0 Then
                    If (IORAM(&HC) And 3&) = Prio Then RenderAffineBG Y, RowOff, 2, DispCnt, HasWin
                End If
            Case 3
                If (DispCnt And &H400&) <> 0 Then
                    If (IORAM(&HC) And 3&) = Prio Then RenderMode3 Y, RowOff
                End If
        End Select
        
        If ObjEnabled Then
            If PrioObjCount(Prio) > 0 Then
                RenderOBJBucket Y, RowOff, Mapping1D, DispCnt, HasWin, Prio, False
            End If
        End If
    Next Prio
    
    ' 3. BLDCNT / BLDALPHA / BLDY 색상 효과 적용
    ApplyColorEffects Y, RowOff, DispCnt, HasWin
    
    ' 4. 아핀 모드일 때만 기준점 증분
    If BGMode = 1 Or BGMode = 2 Then
        BG2X_Internal = BG2X_Internal + SignExtend16(CLng(IORAM(&H22)) Or (CLng(IORAM(&H23)) * 256&))
        BG2Y_Internal = BG2Y_Internal + SignExtend16(CLng(IORAM(&H26)) Or (CLng(IORAM(&H27)) * 256&))
        If BGMode = 2 Then
            BG3X_Internal = BG3X_Internal + SignExtend16(CLng(IORAM(&H32)) Or (CLng(IORAM(&H33)) * 256&))
            BG3Y_Internal = BG3Y_Internal + SignExtend16(CLng(IORAM(&H36)) Or (CLng(IORAM(&H37)) * 256&))
        End If
    End If
End Sub

Private Sub CollectLineOBJs(ByVal Y As Long, ByVal NeedWin As Boolean)
    Dim i As Long, Base As Long, Attr0Hi As Byte
    Dim ObjMode As Long, Shape As Long, size As Long
    Dim Height As Long, HalfH As Long, ObjY As Long
    Dim GfxMode As Long, ObjPrio As Long
    
    PrioObjCount(0) = 0: PrioObjCount(1) = 0: PrioObjCount(2) = 0: PrioObjCount(3) = 0
    WinObjCount = 0
    
    For i = 127 To 0 Step -1
        Base = i * 8&
        Attr0Hi = OAM(Base + 1)
        ObjMode = Attr0Hi And 3&
        If ObjMode <> 2 Then
            Shape = (Attr0Hi \ 64&) And 3&
            If Shape < 3 Then
                size = (OAM(Base + 3) \ 64&) And 3&
                Height = ObjHeight(Shape, size)
                If ObjMode = 3 Then HalfH = Height Else HalfH = Height \ 2&
                
                ObjY = OAM(Base)
                If ObjY >= 160 Then ObjY = ObjY - 256
                If Y >= ObjY And Y < (ObjY + HalfH * 2&) Then
                    GfxMode = (Attr0Hi \ 4&) And 3&
                    If GfxMode = 2 Then
                        If NeedWin Then
                            WinObjList(WinObjCount) = i
                            WinObjCount = WinObjCount + 1
                        End If
                    ElseIf GfxMode <= 1 Then
                        ObjPrio = (OAM(Base + 5) \ 4&) And 3&
                        PrioObjList(ObjPrio, PrioObjCount(ObjPrio)) = i
                        PrioObjCount(ObjPrio) = PrioObjCount(ObjPrio) + 1
                    End If
                End If
            End If
        End If
    Next i
End Sub

Private Function InWindow(ByVal X As Long, ByVal Y As Long, _
                          ByVal X1 As Long, ByVal X2 As Long, _
                          ByVal Y1 As Long, ByVal Y2 As Long) As Boolean
    Dim InX As Boolean, InY As Boolean
    If X1 <= X2 Then InX = (X >= X1 And X < X2) Else InX = (X >= X1 Or X < X2)
    If Y1 <= Y2 Then InY = (Y >= Y1 And Y < Y2) Else InY = (Y >= Y1 Or Y < Y2)
    InWindow = InX And InY
End Function

Private Function GetWinMask(ByVal X As Long, ByVal Y As Long, ByVal DispCnt As Long) As Long
    If (DispCnt And &H2000&) <> 0 Then
        If InWindow(X, Y, IORAM(&H41), IORAM(&H40), IORAM(&H45), IORAM(&H44)) Then
            GetWinMask = IORAM(&H48): Exit Function
        End If
    End If
    If (DispCnt And &H4000&) <> 0 Then
        If InWindow(X, Y, IORAM(&H43), IORAM(&H42), IORAM(&H47), IORAM(&H46)) Then
            GetWinMask = IORAM(&H49): Exit Function
        End If
    End If
    If (DispCnt And &H8000&) <> 0 Then
        If ObjWinMask(X) Then
            GetWinMask = IORAM(&H4B): Exit Function
        End If
    End If
    GetWinMask = IORAM(&H4A)
End Function

Private Sub RenderTextBG(ByVal Y As Long, ByVal RowOff As Long, ByVal BgNum As Long, _
                         ByVal DispCnt As Long, ByVal HasWin As Boolean)
    Dim CntOff As Long, HofsOff As Long, VofsOff As Long, LayerMask As Long
    Dim BGCnt As Long, CharBase As Long, ScreenBase As Long
    Dim Is256Color As Boolean, ScreenSize As Long, Hofs As Long, Vofs As Long
    Dim WidthMask As Long, HeightMask As Long
    
    CntOff = &H8& + BgNum * 2&
    HofsOff = &H10& + BgNum * 4&
    VofsOff = &H12& + BgNum * 4&
    LayerMask = Pow2(BgNum)
    
    BGCnt = CLng(IORAM(CntOff)) Or (CLng(IORAM(CntOff + 1)) * 256&)
    CharBase = ((BGCnt \ 4&) And 3&) * &H4000&
    Is256Color = ((BGCnt And &H80&) <> 0)
    ScreenBase = ((BGCnt \ 256&) And &H1F&) * &H800&
    ScreenSize = (BGCnt \ 16384&) And 3&
    
    Hofs = (CLng(IORAM(HofsOff)) Or (CLng(IORAM(HofsOff + 1)) * 256&)) And &H1FF&
    Vofs = (CLng(IORAM(VofsOff)) Or (CLng(IORAM(VofsOff + 1)) * 256&)) And &H1FF&
    
    Select Case ScreenSize
        Case 0: WidthMask = 255: HeightMask = 255
        Case 1: WidthMask = 511: HeightMask = 255
        Case 2: WidthMask = 255: HeightMask = 511
        Case 3: WidthMask = 511: HeightMask = 511
    End Select
    
    Dim bgY As Long, TileY As Long, SubYBase As Long, ScreenBlockY As Long, TileRowOff As Long
    bgY = (Y + Vofs) And HeightMask
    TileY = bgY \ 8&
    SubYBase = bgY And 7&
    If TileY >= 32 Then
        If ScreenSize = 3 Then ScreenBlockY = 2 Else ScreenBlockY = 1
    End If
    TileRowOff = (TileY And 31&) * 32&
    
    Dim X As Long, bgX As Long, TileX As Long, StartSubX As Long, Span As Long
    Dim MapAddr As Long, MapEntry As Long, TileNum As Long
    Dim HFlip As Boolean, SubY As Long, TileRowAddr As Long, PalBase As Long
    Dim k As Long, SubX As Long, ColIdx As Long, px As Long, fbIdx As Long
    Dim PackedByte As Byte
    
    X = 0
    Do While X < 240
        bgX = (X + Hofs) And WidthMask
        TileX = bgX \ 8&
        StartSubX = bgX And 7&
        Span = 8 - StartSubX
        If X + Span > 240 Then Span = 240 - X
        
        MapAddr = (ScreenBase + (ScreenBlockY + (TileX \ 32&)) * &H800& + (TileRowOff + (TileX And 31&)) * 2&) And &HFFFF&
        MapEntry = CLng(VRAM(MapAddr)) Or (CLng(VRAM(MapAddr + 1)) * 256&)
        
        TileNum = MapEntry And &H3FF&
        HFlip = ((MapEntry And &H400&) <> 0)
        If (MapEntry And &H800&) <> 0 Then SubY = 7 - SubYBase Else SubY = SubYBase
        
        If Is256Color Then
            TileRowAddr = CharBase + (TileNum * 64&) + (SubY * 8&)
            If TileRowAddr + 7 < &H10000 Then
                If Not HasWin Then
                    For k = 0 To Span - 1
                        If HFlip Then SubX = 7 - (StartSubX + k) Else SubX = StartSubX + k
                        ColIdx = VRAM(TileRowAddr + SubX)
                        If ColIdx <> 0 Then
                            px = X + k: fbIdx = RowOff + px
                            BackColor(px) = FrameBuffer(fbIdx)
                            BackLayerBit(px) = TopLayerBit(px)
                            FrameBuffer(fbIdx) = PalCache(ColIdx)
                            TopLayerBit(px) = LayerMask
                            IsSemiObj(px) = False
                        End If
                    Next k
                Else
                    For k = 0 To Span - 1
                        px = X + k
                        If (GetWinMask(px, Y, DispCnt) And LayerMask) <> 0 Then
                            If HFlip Then SubX = 7 - (StartSubX + k) Else SubX = StartSubX + k
                            ColIdx = VRAM(TileRowAddr + SubX)
                            If ColIdx <> 0 Then
                                fbIdx = RowOff + px
                                BackColor(px) = FrameBuffer(fbIdx)
                                BackLayerBit(px) = TopLayerBit(px)
                                FrameBuffer(fbIdx) = PalCache(ColIdx)
                                TopLayerBit(px) = LayerMask
                                IsSemiObj(px) = False
                            End If
                        End If
                    Next k
                End If
            End If
        Else
            TileRowAddr = CharBase + (TileNum * 32&) + (SubY * 4&)
            If TileRowAddr + 3 < &H10000 Then
                PalBase = ((MapEntry \ 4096&) And &HF&) * 16&
                If Not HasWin Then
                    For k = 0 To Span - 1
                        If HFlip Then SubX = 7 - (StartSubX + k) Else SubX = StartSubX + k
                        PackedByte = VRAM(TileRowAddr + (SubX \ 2&))
                        If (SubX And 1&) = 0 Then ColIdx = PackedByte And &HF& Else ColIdx = PackedByte \ 16&
                        If ColIdx <> 0 Then
                            px = X + k: fbIdx = RowOff + px
                            BackColor(px) = FrameBuffer(fbIdx)
                            BackLayerBit(px) = TopLayerBit(px)
                            FrameBuffer(fbIdx) = PalCache(PalBase + ColIdx)
                            TopLayerBit(px) = LayerMask
                            IsSemiObj(px) = False
                        End If
                    Next k
                Else
                    For k = 0 To Span - 1
                        px = X + k
                        If (GetWinMask(px, Y, DispCnt) And LayerMask) <> 0 Then
                            If HFlip Then SubX = 7 - (StartSubX + k) Else SubX = StartSubX + k
                            PackedByte = VRAM(TileRowAddr + (SubX \ 2&))
                            If (SubX And 1&) = 0 Then ColIdx = PackedByte And &HF& Else ColIdx = PackedByte \ 16&
                            If ColIdx <> 0 Then
                                fbIdx = RowOff + px
                                BackColor(px) = FrameBuffer(fbIdx)
                                BackLayerBit(px) = TopLayerBit(px)
                                FrameBuffer(fbIdx) = PalCache(PalBase + ColIdx)
                                TopLayerBit(px) = LayerMask
                                IsSemiObj(px) = False
                            End If
                        End If
                    Next k
                End If
            End If
        End If
        
        X = X + Span
    Loop
End Sub

Private Sub RenderAffineBG(ByVal Y As Long, ByVal RowOff As Long, ByVal BgNum As Long, _
                           ByVal DispCnt As Long, ByVal HasWin As Boolean)
    Dim CntOff As Long, ParamBase As Long, LayerMask As Long
    Dim CurX As Long, CurY As Long
    
    If BgNum = 2 Then
        CntOff = &HC: ParamBase = &H20: LayerMask = &H4&
        CurX = BG2X_Internal: CurY = BG2Y_Internal
    Else
        CntOff = &HE: ParamBase = &H30: LayerMask = &H8&
        CurX = BG3X_Internal: CurY = BG3Y_Internal
    End If
    
    Dim BGCnt As Long, CharBase As Long, ScreenBase As Long
    Dim ScreenSize As Long, Wraparound As Boolean, MapDim As Long, PixDim As Long
    BGCnt = CLng(IORAM(CntOff)) Or (CLng(IORAM(CntOff + 1)) * 256&)
    CharBase = ((BGCnt \ 4&) And 3&) * &H4000&
    ScreenBase = ((BGCnt \ 256&) And &H1F&) * &H800&
    Wraparound = ((BGCnt And &H2000&) <> 0)
    ScreenSize = (BGCnt \ 16384&) And 3&
    PixDim = 128& * Pow2(ScreenSize): MapDim = PixDim \ 8&
    
    Dim pa As Long, PC As Long
    pa = SignExtend16(CLng(IORAM(ParamBase)) Or (CLng(IORAM(ParamBase + 1)) * 256&))
    PC = SignExtend16(CLng(IORAM(ParamBase + 4)) Or (CLng(IORAM(ParamBase + 5)) * 256&))
    
    Dim X As Long, TexX As Long, TexY As Long, MapAddr As Long, TileAddr As Long
    Dim TileIdx As Long, ColIdx As Long, fbIdx As Long
    For X = 0 To 239
        If (Not HasWin) Or ((GetWinMask(X, Y, DispCnt) And LayerMask) <> 0) Then
            TexX = ASR8(CurX)
            TexY = ASR8(CurY)
            If Wraparound Then
                TexX = TexX And (PixDim - 1): TexY = TexY And (PixDim - 1)
            End If
            If TexX >= 0 And TexX < PixDim And TexY >= 0 And TexY < PixDim Then
                MapAddr = ScreenBase + ((TexY \ 8&) * MapDim) + (TexX \ 8&)
                If MapAddr < &H10000 Then
                    TileIdx = VRAM(MapAddr)
                    TileAddr = CharBase + (TileIdx * 64&) + ((TexY And 7&) * 8&) + (TexX And 7&)
                    If TileAddr < &H10000 Then
                        ColIdx = VRAM(TileAddr)
                        If ColIdx <> 0 Then
                            fbIdx = RowOff + X
                            BackColor(X) = FrameBuffer(fbIdx)
                            BackLayerBit(X) = TopLayerBit(X)
                            FrameBuffer(fbIdx) = PalCache(ColIdx)
                            TopLayerBit(X) = LayerMask
                            IsSemiObj(X) = False
                        End If
                    End If
                End If
            End If
        End If
        CurX = CurX + pa: CurY = CurY + PC
    Next X
End Sub

Private Sub RenderOBJBucket(ByVal Y As Long, ByVal RowOff As Long, ByVal Mapping1D As Boolean, _
                            ByVal DispCnt As Long, ByVal HasWin As Boolean, _
                            ByVal TargetPrio As Long, ByVal WinPass As Boolean)
    Dim idx As Long, cnt As Long, i As Long, Base As Long
    Dim Attr0 As Long, Attr1 As Long, Attr2 As Long
    Dim ObjY As Long, ObjX As Long, ObjMode As Long, GfxMode As Long
    Dim Shape As Long, size As Long, Width As Long, Height As Long, HalfW As Long, HalfH As Long
    Dim IsAffine As Boolean, Is256Color As Boolean
    Dim HFlip As Boolean, VFlip As Boolean, TileNum As Long, PalBase As Long
    Dim pa As Long, pb As Long, PC As Long, pd As Long
    Dim MatBase As Long, LocalY As Long, LocalX As Long, ScreenX As Long
    Dim TexX As Long, TexY As Long, TileX As Long, TileY As Long
    Dim CurTile As Long, ColIdx As Long, SubX As Long, SubY As Long
    Dim PackedByte As Byte, fbIdx As Long, WidthTiles As Long
    
    If WinPass Then cnt = WinObjCount Else cnt = PrioObjCount(TargetPrio)
    
    For idx = 0 To cnt - 1
        If WinPass Then i = WinObjList(idx) Else i = PrioObjList(TargetPrio, idx)
        Base = i * 8&
        Attr0 = CLng(OAM(Base)) Or (CLng(OAM(Base + 1)) * 256&)
        Attr1 = CLng(OAM(Base + 2)) Or (CLng(OAM(Base + 3)) * 256&)
        Attr2 = CLng(OAM(Base + 4)) Or (CLng(OAM(Base + 5)) * 256&)
        
        ObjMode = (Attr0 \ 256&) And 3&
        GfxMode = (Attr0 \ 1024&) And 3&
        Shape = (Attr0 \ 16384&) And 3&
        size = (Attr1 \ 16384&) And 3&
        
        Width = ObjWidth(Shape, size)
        Height = ObjHeight(Shape, size)
        WidthTiles = Width \ 8&
        IsAffine = (ObjMode = 1 Or ObjMode = 3)
        If ObjMode = 3 Then
            HalfW = Width: HalfH = Height
        Else
            HalfW = Width \ 2&: HalfH = Height \ 2&
        End If
        
        ObjY = Attr0 And &HFF&
        If ObjY >= 160 Then ObjY = ObjY - 256
        ObjX = Attr1 And &H1FF&
        If (ObjX And &H100&) <> 0 Then ObjX = ObjX - 512
        
        Is256Color = ((Attr0 And &H2000&) <> 0)
        TileNum = Attr2 And &H3FF&
        If Is256Color Then
            PalBase = 256&
        Else
            PalBase = 256& + (((Attr2 \ 4096&) And &HF&) * 16&)
        End If
        
        If IsAffine Then
            MatBase = ((Attr1 \ 512&) And &H1F&) * 32&
            pa = SignExtend16(CLng(OAM(MatBase + 6)) Or (CLng(OAM(MatBase + 7)) * 256&))
            pb = SignExtend16(CLng(OAM(MatBase + 14)) Or (CLng(OAM(MatBase + 15)) * 256&))
            PC = SignExtend16(CLng(OAM(MatBase + 22)) Or (CLng(OAM(MatBase + 23)) * 256&))
            pd = SignExtend16(CLng(OAM(MatBase + 30)) Or (CLng(OAM(MatBase + 31)) * 256&))
        Else
            HFlip = ((Attr1 And &H1000&) <> 0)
            VFlip = ((Attr1 And &H2000&) <> 0)
        End If
        
        LocalY = Y - (ObjY + HalfH)
        For LocalX = -HalfW To HalfW - 1
            ScreenX = ObjX + HalfW + LocalX
            If ScreenX >= 0 And ScreenX < 240 Then
                If IsAffine Then
                    TexX = ASR8(pa * LocalX + pb * LocalY) + (Width \ 2&)
                    TexY = ASR8(PC * LocalX + pd * LocalY) + (Height \ 2&)
                Else
                    TexX = LocalX + HalfW
                    TexY = LocalY + HalfH
                    If HFlip Then TexX = (Width - 1) - TexX
                    If VFlip Then TexY = (Height - 1) - TexY
                End If
                
                If TexX >= 0 And TexX < Width And TexY >= 0 And TexY < Height Then
                    TileX = TexX \ 8&: TileY = TexY \ 8&
                    If Mapping1D Then
                        If Is256Color Then
                            CurTile = TileNum + (TileY * WidthTiles + TileX) * 2&
                        Else
                            CurTile = TileNum + (TileY * WidthTiles + TileX)
                        End If
                    Else
                        If Is256Color Then
                            CurTile = (TileNum And &H3FE&) + (TileY * 32&) + (TileX * 2&)
                        Else
                            CurTile = TileNum + (TileY * 32&) + TileX
                        End If
                    End If
                    
                    SubX = TexX And 7&: SubY = TexY And 7&
                    If Is256Color Then
                        ColIdx = VRAM(&H10000 + ((CurTile And &H3FF&) * 32&) + (SubY * 8&) + SubX)
                    Else
                        PackedByte = VRAM(&H10000 + ((CurTile And &H3FF&) * 32&) + (SubY * 4&) + (SubX \ 2&))
                        If (SubX And 1&) = 0 Then ColIdx = PackedByte And &HF& Else ColIdx = PackedByte \ 16&
                    End If
                    
                    If ColIdx <> 0 Then
                        If WinPass Then
                            ObjWinMask(ScreenX) = True
                        ElseIf (Not HasWin) Or ((GetWinMask(ScreenX, Y, DispCnt) And &H10&) <> 0) Then
                            fbIdx = RowOff + ScreenX
                            If TopLayerBit(ScreenX) <> &H10& Then
                                BackColor(ScreenX) = FrameBuffer(fbIdx)
                                BackLayerBit(ScreenX) = TopLayerBit(ScreenX)
                            End If
                            FrameBuffer(fbIdx) = PalCache(PalBase + ColIdx)
                            TopLayerBit(ScreenX) = &H10&
                            If GfxMode = 1 Then
                                IsSemiObj(ScreenX) = True
                                HasSemiObj = True
                            Else
                                IsSemiObj(ScreenX) = False
                            End If
                        End If
                    End If
                End If
            End If
        Next LocalX
    Next idx
End Sub

Private Sub ApplyColorEffects(ByVal Y As Long, ByVal RowOff As Long, ByVal DispCnt As Long, ByVal HasWin As Boolean)
    Dim BldCnt As Long, BldMode As Long, SecondMask As Long
    Dim EvA As Long, EvB As Long, EvY As Long
    Dim X As Long, fbIdx As Long, TopBit As Long, Col1 As Long, Col2 As Long
    Dim r1 As Long, g1 As Long, b1 As Long, r2 As Long, g2 As Long, b2 As Long
    Dim DoAlpha As Boolean
    
    BldCnt = CLng(IORAM(&H50)) Or (CLng(IORAM(&H51)) * 256&)
    BldMode = (BldCnt \ 64&) And 3&
    If BldMode = 0 And (Not HasSemiObj) Then Exit Sub
    
    SecondMask = BldCnt \ 256&
    EvA = IORAM(&H52) And &H1F&: If EvA > 16 Then EvA = 16
    EvB = IORAM(&H53) And &H1F&: If EvB > 16 Then EvB = 16
    EvY = IORAM(&H54) And &H1F&: If EvY > 16 Then EvY = 16
    
    For X = 0 To 239
        TopBit = TopLayerBit(X)
        DoAlpha = False
        If HasSemiObj Then
            If IsSemiObj(X) Then
                If (SecondMask And BackLayerBit(X)) <> 0 Then DoAlpha = True
            End If
        End If
        
        If DoAlpha Then
            fbIdx = RowOff + X
            Col1 = FrameBuffer(fbIdx): Col2 = BackColor(X)
            r1 = (((Col1 \ &H10000) And &HFF&) * EvA + ((Col2 \ &H10000) And &HFF&) * EvB) \ 16&
            g1 = (((Col1 \ &H100&) And &HFF&) * EvA + ((Col2 \ &H100&) And &HFF&) * EvB) \ 16&
            b1 = ((Col1 And &HFF&) * EvA + (Col2 And &HFF&) * EvB) \ 16&
            If r1 > 255 Then r1 = 255
            If g1 > 255 Then g1 = 255
            If b1 > 255 Then b1 = 255
            FrameBuffer(fbIdx) = (r1 * &H10000) Or (g1 * &H100&) Or b1
        ElseIf BldMode <> 0 Then
            If (BldCnt And TopBit) <> 0 Then
                If (Not HasWin) Or ((GetWinMask(X, Y, DispCnt) And &H20&) <> 0) Then
                    fbIdx = RowOff + X
                    Col1 = FrameBuffer(fbIdx)
                    r1 = (Col1 \ &H10000) And &HFF&
                    g1 = (Col1 \ &H100&) And &HFF&
                    b1 = Col1 And &HFF&
                    Select Case BldMode
                        Case 1
                            If (SecondMask And BackLayerBit(X)) <> 0 Then
                                Col2 = BackColor(X)
                                r2 = (Col2 \ &H10000) And &HFF&
                                g2 = (Col2 \ &H100&) And &HFF&
                                b2 = Col2 And &HFF&
                                r1 = (r1 * EvA + r2 * EvB) \ 16&
                                g1 = (g1 * EvA + g2 * EvB) \ 16&
                                b1 = (b1 * EvA + b2 * EvB) \ 16&
                                If r1 > 255 Then r1 = 255
                                If g1 > 255 Then g1 = 255
                                If b1 > 255 Then b1 = 255
                                FrameBuffer(fbIdx) = (r1 * &H10000) Or (g1 * &H100&) Or b1
                            End If
                        Case 2
                            r1 = r1 + ((255 - r1) * EvY) \ 16&
                            g1 = g1 + ((255 - g1) * EvY) \ 16&
                            b1 = b1 + ((255 - b1) * EvY) \ 16&
                            FrameBuffer(fbIdx) = (r1 * &H10000) Or (g1 * &H100&) Or b1
                        Case 3
                            r1 = r1 - (r1 * EvY) \ 16&
                            g1 = g1 - (g1 * EvY) \ 16&
                            b1 = b1 - (b1 * EvY) \ 16&
                            FrameBuffer(fbIdx) = (r1 * &H10000) Or (g1 * &H100&) Or b1
                    End Select
                End If
            End If
        End If
    Next X
End Sub

Private Sub RenderMode3(ByVal Y As Long, ByVal RowOff As Long)
    Dim X As Long, Off As Long
    Off = RowOff * 2&
    For X = 0 To 239
        FrameBuffer(RowOff + X) = ColorLUT((CLng(VRAM(Off)) Or (CLng(VRAM(Off + 1)) * 256&)) And &H7FFF&)
        Off = Off + 2
    Next X
End Sub

Public Sub ReloadBG2X()
    Dim RawX As Long
    RawX = (IORAM(&H28) Or LSL32(IORAM(&H29), 8) Or LSL32(IORAM(&H2A), 16) Or LSL32(IORAM(&H2B), 24)) And &HFFFFFFF
    If (RawX And &H8000000) <> 0 Then RawX = RawX Or &HF0000000
    BG2X_Internal = RawX
End Sub

Public Sub ReloadBG2Y()
    Dim RawY As Long
    RawY = (IORAM(&H2C) Or LSL32(IORAM(&H2D), 8) Or LSL32(IORAM(&H2E), 16) Or LSL32(IORAM(&H2F), 24)) And &HFFFFFFF
    If (RawY And &H8000000) <> 0 Then RawY = RawY Or &HF0000000
    BG2Y_Internal = RawY
End Sub

Public Sub ReloadBG3X()
    Dim RawX As Long
    RawX = (IORAM(&H38) Or LSL32(IORAM(&H39), 8) Or LSL32(IORAM(&H3A), 16) Or LSL32(IORAM(&H3B), 24)) And &HFFFFFFF
    If (RawX And &H8000000) <> 0 Then RawX = RawX Or &HF0000000
    BG3X_Internal = RawX
End Sub

Public Sub ReloadBG3Y()
    Dim RawY As Long
    RawY = (IORAM(&H3C) Or LSL32(IORAM(&H3D), 8) Or LSL32(IORAM(&H3E), 16) Or LSL32(IORAM(&H3F), 24)) And &HFFFFFFF
    If (RawY And &H8000000) <> 0 Then RawY = RawY Or &HF0000000
    BG3Y_Internal = RawY
End Sub

Public Sub ReloadAffineReferencePoints()
ReloadBG2X:     ReloadBG2Y
ReloadBG3X:     ReloadBG3Y
End Sub

Private Function ASR8(ByVal Val As Long) As Long
    ASR8 = (Val And &H7FFFFFFF) \ 256&
    If Val < 0 Then ASR8 = ASR8 Or &HFF800000
End Function

Public Sub RenderFrame(ByVal TargetHDC As Long, ByVal ScaleFactor As Long)
    StretchDIBits TargetHDC, 0, 0, 240 * ScaleFactor, 160 * ScaleFactor, _
                  0, 0, 240, 160, FrameBuffer(0), bmi, 0, vbSrcCopy
End Sub

