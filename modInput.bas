Attribute VB_Name = "modInput"
Option Explicit

Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetForegroundWindow Lib "user32" () As Long

Public KeyInputState As Long

Public Sub InitInput()
    KeyInputState = &H3FF&
    IORAM(&H130) = &HFF
    IORAM(&H131) = &H3
End Sub

Public Sub UpdateKeypad(ByVal TargetHwnd As Long)
    Dim State As Long
    State = &H3FF& ' Active-Low 기본값 (모두 릴리즈)
    
    If GetForegroundWindow() = TargetHwnd Then
        If (GetAsyncKeyState(vbKeyZ) And &H8000) <> 0 Then State = State And (Not &H1&)     ' A
        If (GetAsyncKeyState(vbKeyX) And &H8000) <> 0 Then State = State And (Not &H2&)     ' B
        If (GetAsyncKeyState(vbKeyBack) And &H8000) <> 0 Then State = State And (Not &H4&)  ' Select
        If (GetAsyncKeyState(vbKeyReturn) And &H8000) <> 0 Then State = State And (Not &H8&) ' Start
        If (GetAsyncKeyState(vbKeyRight) And &H8000) <> 0 Then State = State And (Not &H10&) ' Right
        If (GetAsyncKeyState(vbKeyLeft) And &H8000) <> 0 Then State = State And (Not &H20&)  ' Left
        If (GetAsyncKeyState(vbKeyUp) And &H8000) <> 0 Then State = State And (Not &H40&)    ' Up
        If (GetAsyncKeyState(vbKeyDown) And &H8000) <> 0 Then State = State And (Not &H80&)  ' Down
        If (GetAsyncKeyState(vbKeyS) And &H8000) <> 0 Then State = State And (Not &H100&)    ' R
        If (GetAsyncKeyState(vbKeyA) And &H8000) <> 0 Then State = State And (Not &H200&)    ' L
    End If
    
    KeyInputState = State
    IORAM(&H130) = CByte(State And &HFF&)
    IORAM(&H131) = CByte(LSR32(State, 8) And &H3&)
    
    CheckKeypadIRQ
End Sub

Private Sub CheckKeypadIRQ()
    Dim KeyCnt As Long, Mask As Long, Pressed As Long, Trigger As Boolean
    
    KeyCnt = (IORAM(&H132) Or LSL32(IORAM(&H133), 8)) And &HFFFF&
    If (KeyCnt And &H4000&) = 0 Then Exit Sub ' Bit 14: Keypad IRQ Enable
    
    Mask = KeyCnt And &H3FF&
    If Mask = 0 Then Exit Sub
    
    Pressed = (Not KeyInputState) And &H3FF&
    If (KeyCnt And &H8000&) <> 0 Then
        Trigger = ((Pressed And Mask) = Mask) ' AND 조건
    Else
        Trigger = ((Pressed And Mask) <> 0)   ' OR 조건
    End If
    
    If Trigger Then RequestIRQ IRQ_KEYPAD
End Sub
