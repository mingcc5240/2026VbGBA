Attribute VB_Name = "modSDL2"
Option Explicit

Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As Long
Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, ByVal lpProcName As String) As Long
Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
Private Declare Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As Long, ByVal oVft As Long, ByVal cc As Long, _
    ByVal vtReturn As Integer, ByVal cActuals As Long, prgvt As Integer, _
    prgpvarg As Long, pvargResult As Variant) As Long

Private Const CC_CDECL As Long = 1
Public Const SDL_INIT_AUDIO As Long = &H10&
Public Const AUDIO_S16LSB As Integer = &H8010

Public Type SDL_AudioSpec
    freq As Long
    format As Integer
    channels As Byte
    silence As Byte
    Samples As Integer
    padding As Integer
    size As Long
    callback As Long
    userdata As Long
End Type

Private hSDL2 As Long
Private pSDL_Init As Long
Private pSDL_Quit As Long
Private pSDL_OpenAudioDevice As Long
Private pSDL_PauseAudioDevice As Long
Private pSDL_QueueAudio As Long
Private pSDL_GetQueuedAudioSize As Long
Private pSDL_ClearQueuedAudio As Long
Private pSDL_CloseAudioDevice As Long

Public AudioDeviceID As Long

Public Function InitSDL2Audio() As Boolean
    Dim DllPath As String
    DllPath = App.Path
    If Right$(DllPath, 1) <> "\" Then DllPath = DllPath & "\"
    
    hSDL2 = LoadLibrary(DllPath & "SDL2.dll")
    If hSDL2 = 0 Then hSDL2 = LoadLibrary("SDL2.dll")
    If hSDL2 = 0 Then Exit Function
    
    pSDL_Init = GetProcAddress(hSDL2, "SDL_Init")
    pSDL_Quit = GetProcAddress(hSDL2, "SDL_Quit")
    pSDL_OpenAudioDevice = GetProcAddress(hSDL2, "SDL_OpenAudioDevice")
    pSDL_PauseAudioDevice = GetProcAddress(hSDL2, "SDL_PauseAudioDevice")
    pSDL_QueueAudio = GetProcAddress(hSDL2, "SDL_QueueAudio")
    pSDL_GetQueuedAudioSize = GetProcAddress(hSDL2, "SDL_GetQueuedAudioSize")
    pSDL_ClearQueuedAudio = GetProcAddress(hSDL2, "SDL_ClearQueuedAudio")
    pSDL_CloseAudioDevice = GetProcAddress(hSDL2, "SDL_CloseAudioDevice")
    
    If pSDL_Init = 0 Or pSDL_OpenAudioDevice = 0 Or pSDL_QueueAudio = 0 Then Exit Function
    If CLng(CallCdecl(pSDL_Init, vbLong, SDL_INIT_AUDIO)) <> 0 Then Exit Function
    
    Dim Desired As SDL_AudioSpec, Obtained As SDL_AudioSpec
    With Desired
        .freq = 44100
        .format = AUDIO_S16LSB
        .channels = 2
        .Samples = 512 ' 저지연 안정 버퍼 (약 11.6ms)
        .callback = 0
    End With
    
    AudioDeviceID = CLng(CallCdecl(pSDL_OpenAudioDevice, vbLong, 0&, 0&, VarPtr(Desired), VarPtr(Obtained), 0&))
    If AudioDeviceID = 0 Then Exit Function
    
    CallCdecl pSDL_PauseAudioDevice, vbEmpty, AudioDeviceID, 0&
    InitSDL2Audio = True
End Function

Public Function GetQueuedAudioBytes() As Long
    If AudioDeviceID = 0 Or pSDL_GetQueuedAudioSize = 0 Then Exit Function
    GetQueuedAudioBytes = CLng(CallCdecl(pSDL_GetQueuedAudioSize, vbLong, AudioDeviceID))
End Function

Public Sub ClearAudioQueue()
    If AudioDeviceID = 0 Or pSDL_ClearQueuedAudio = 0 Then Exit Sub
    CallCdecl pSDL_ClearQueuedAudio, vbEmpty, AudioDeviceID
End Sub

Public Sub PushAudioBuffer(ByRef Samples() As Integer, ByVal ByteLen As Long)
    If AudioDeviceID = 0 Or ByteLen <= 0 Then Exit Sub
    ' DRC가 정상 큐(~10KB)를 유지하므로, 창 이동/일시정지 등 극단적 지연(32KB 초과)에만 리셋
    If GetQueuedAudioBytes() > 32768 Then ClearAudioQueue
    CallCdecl pSDL_QueueAudio, vbLong, AudioDeviceID, VarPtr(Samples(0)), ByteLen
End Sub

Public Sub QuitSDL2()
    If AudioDeviceID <> 0 And pSDL_CloseAudioDevice <> 0 Then
        CallCdecl pSDL_CloseAudioDevice, vbEmpty, AudioDeviceID
        AudioDeviceID = 0
    End If
    If pSDL_Quit <> 0 Then CallCdecl pSDL_Quit, vbEmpty
    If hSDL2 <> 0 Then FreeLibrary hSDL2: hSDL2 = 0
End Sub

Public Function CallCdecl(ByVal FuncPtr As Long, ByVal RetType As Integer, ParamArray Args() As Variant) As Variant
    Dim ArgCount As Long: ArgCount = UBound(Args) - LBound(Args) + 1
    Dim vTypes() As Integer, vPtrs() As Long, vValues() As Variant, i As Long
    If ArgCount > 0 Then
        ReDim vTypes(0 To ArgCount - 1): ReDim vPtrs(0 To ArgCount - 1): ReDim vValues(0 To ArgCount - 1)
        For i = 0 To ArgCount - 1
            vValues(i) = Args(LBound(Args) + i)
            vTypes(i) = VarType(vValues(i))
            vPtrs(i) = VarPtr(vValues(i))
        Next i
        DispCallFunc 0, FuncPtr, CC_CDECL, RetType, ArgCount, vTypes(0), vPtrs(0), CallCdecl
    Else
        Dim DummyVt As Integer, DummyPtr As Long
        DispCallFunc 0, FuncPtr, CC_CDECL, RetType, 0, DummyVt, DummyPtr, CallCdecl
    End If
End Function

