Attribute VB_Name = "RKAudio"
Option Explicit

' ---------------------------------------------------------------------------
' P1 audio output backend: waveOut, 44.1 kHz mono S16, 4 x 882-sample ring
' (80 ms at 50 Hz). The sample source is AudMachine (P6); until then
' NextRawSample() returns silence. Audio is generated on the game thread and
' is fully deterministic: nothing here reads the wall clock.
'
' Reference semantics (src/rd1/syssnd.c):
'   - TICK fires every 882 samples, before that sample is generated;
'   - output = (raw * volume) / 10 with C truncation toward zero;
'   - mute writes zeros and does not advance the machine.
' ---------------------------------------------------------------------------

Private Const AUD_RATE As Long = 44100
Private Const AUD_PER_TICK As Long = 882
Private Const AUD_BUFFERS As Long = 6
Private Const AUD_CHUNK As Long = 882

Private Const WAVE_FORMAT_PCM As Long = 1
Private Const CALLBACK_NULL As Long = 0
Private Const WAVE_MAPPER As Long = -1
Private Const WHDR_DONE As Long = &H1
Private Const WHDR_PREPARED As Long = &H2

Private Type WAVEFORMATEX
    wFormatTag As Integer
    nChannels As Integer
    nSamplesPerSec As Long
    nAvgBytesPerSec As Long
    nBlockAlign As Integer
    wBitsPerSample As Integer
    cbSize As Integer
End Type

Private Type WAVEHDR
    lpData As Long
    dwBufferLength As Long
    dwBytesRecorded As Long
    dwUser As Long
    dwFlags As Long
    dwLoops As Long
    lpNext As Long
    reserved As Long
End Type

Private Declare Function waveOutOpen Lib "winmm" (ByRef phwo As Long, ByVal uDeviceID As Long, ByRef pwfx As WAVEFORMATEX, ByVal dwCallback As Long, ByVal dwInstance As Long, ByVal fdwOpen As Long) As Long
Private Declare Function waveOutClose Lib "winmm" (ByVal hwo As Long) As Long
Private Declare Function waveOutPrepareHeader Lib "winmm" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Private Declare Function waveOutUnprepareHeader Lib "winmm" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Private Declare Function waveOutWrite Lib "winmm" (ByVal hwo As Long, ByRef pwh As WAVEHDR, ByVal cbwh As Long) As Long
Private Declare Function waveOutReset Lib "winmm" (ByVal hwo As Long) As Long
Private Declare Sub CopyMem Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)

' --- public state (kept from the silent v1 so existing call sites compile) ---
Public gAudioMuted As Boolean
Public gAudioTrack As Long
Public gAudioD1 As Long
Public gAudioCalls As Long

' --- device state ---
Private mActive As Boolean
Private mHandle As Long
Private mVol As Long
Private mHdr(0 To AUD_BUFFERS - 1) As WAVEHDR
' One flat buffer: VB6 SAFEARRAYs are column-major, so a 2D mBuf(i, n) is
' not contiguous in n and must never be handed to waveOut (Pico8VB6 7b04a1a).
Private mBuf(0 To AUD_BUFFERS * AUD_CHUNK - 1) As Integer
Private mTickCountdown As Long
Private mUnderruns As Long
Private mRendered As Long

' --- dump state (deterministic PCM capture for gates) ---
Private mDumpOpen As Boolean
Private mDumpF As Long
Private mDumpChunk() As Byte

Private mMachineOn As Boolean
Private mPaused As Boolean
Private mPrimed As Boolean
Private mNextSlot As Long
Private mAudioGame As Long

' ---------------------------------------------------------------------------
' lifecycle
' ---------------------------------------------------------------------------

Public Sub RKAudioInit()
    Dim wf As WAVEFORMATEX
    Dim rc As Long
    Dim i As Long
    Dim wantDevice As Boolean

    gAudioMuted = False
    gAudioTrack = -1
    gAudioD1 = 0
    gAudioCalls = 0
    mActive = False
    mHandle = 0
    mVol = gAudioVolume
    mTickCountdown = AUD_PER_TICK
    mUnderruns = 0
    mRendered = 0
    mMachineOn = False
    mPaused = False
    mPrimed = False
    mNextSlot = 0
    mAudioGame = gGame

    ' Dump works with or without a device (deterministic gates use -nosound).
    If Len(gAudioDumpPath) > 0 Then Call RKAudioDumpStart(gAudioDumpPath)

    wantDevice = gSoundEnabled And Not gFastMode
    If Not wantDevice And Not mDumpOpen Then
        If Not gSoundEnabled Then
            Call RKLogLine("audio: disabled by -nosound")
        Else
            Call RKLogLine("audio: disabled in fast mode")
        End If
        Exit Sub
    End If

    ' Start the emulated ST machine and upload the selected game's engine.
    Call AudMachineStartup(AUD_RATE)
    If gGame = RK_GAME_RD1 Then
        If AudMachineLoadRD1(RKAppDir() & "data\rd1\st\sndh_engine.bin") Then
            mMachineOn = True
            Call RKLogLine("audio: ST engine ready (RD1)")
        Else
            Call RKLogLine("audio: could not load RD1 engine")
        End If
    Else
        If AudMachineLoadRD2(RKAppDir() & "data\rd2\program.bin") Then
            mMachineOn = True
            Call RKLogLine("audio: ST engine ready (RD2)")
        Else
            Call RKLogLine("audio: could not load RD2 engine")
        End If
    End If

    If Not wantDevice Then
        Call RKLogLine("audio: dump-only (engine running)")
        Exit Sub
    End If

    wf.wFormatTag = WAVE_FORMAT_PCM
    wf.nChannels = 1
    wf.nSamplesPerSec = AUD_RATE
    wf.nAvgBytesPerSec = AUD_RATE * 2
    wf.nBlockAlign = 2
    wf.wBitsPerSample = 16
    wf.cbSize = 0

    rc = waveOutOpen(mHandle, WAVE_MAPPER, wf, 0, 0, CALLBACK_NULL)
    If rc <> 0 Then
        Call RKLogLine("audio: waveOutOpen failed rc=" & CStr(rc))
        mHandle = 0
        Exit Sub
    End If

    For i = 0 To AUD_BUFFERS - 1
        mHdr(i).lpData = VarPtr(mBuf(i * AUD_CHUNK))
        mHdr(i).dwBufferLength = AUD_CHUNK * 2
        mHdr(i).dwBytesRecorded = 0
        mHdr(i).dwUser = 0
        mHdr(i).dwFlags = 0
        mHdr(i).dwLoops = 0
        mHdr(i).lpNext = 0
        mHdr(i).reserved = 0
        rc = waveOutPrepareHeader(mHandle, mHdr(i), Len(mHdr(i)))
        If rc <> 0 Then
            Call RKLogLine("audio: waveOutPrepareHeader failed rc=" & CStr(rc))
            Call CloseDevice
            Exit Sub
        End If
    Next i

    mActive = True
    mPrimed = False

    Call RKLogLine("audio: waveOut " & CStr(AUD_RATE) & " Hz mono S16, " & _
                   CStr(AUD_BUFFERS) & "x" & CStr(AUD_CHUNK) & " samples (" & _
                   CStr(AUD_BUFFERS * AUD_CHUNK * 1000 \ AUD_RATE) & " ms)")
End Sub

Public Sub RKAudioShutdown()
    If mDumpOpen Then Call RKAudioDumpStop
    Call CloseDevice
    Call AudMachineDestroy
    mMachineOn = False
    gAudioTrack = -1
End Sub

Private Sub CloseDevice()
    Dim i As Long

    If mHandle <> 0 Then
        Call waveOutReset(mHandle)
        If mActive Then
            For i = 0 To AUD_BUFFERS - 1
                If (mHdr(i).dwFlags And WHDR_PREPARED) <> 0 Then
                    Call waveOutUnprepareHeader(mHandle, mHdr(i), Len(mHdr(i)))
                End If
            Next i
        End If
        Call waveOutClose(mHandle)
        mHandle = 0
    End If
    mActive = False
End Sub

' ---------------------------------------------------------------------------
' public API used by game code
' ---------------------------------------------------------------------------

Public Sub RKAudioPlayTrack(ByVal track As Long, ByVal d1 As Long)
    gAudioTrack = track
    gAudioD1 = d1
    gAudioCalls = gAudioCalls + 1
    If mMachineOn Then Call AudMachinePlay(track, d1)
End Sub

Public Sub RKAudioPause(ByVal pause As Boolean, ByVal clear As Boolean)
    If clear And mMachineOn Then
        If mAudioGame = RK_GAME_RD2 Then
            Call AudMachineStopRD2
        Else
            Call AudMachineJsr(RD1_FN_RESET, 0)
        End If
    End If
    mPaused = pause
End Sub

' RD2 engine dispatch ($1a6aa), stop ($1a5d0) and shared-cell reads.
Public Sub RKAudioPlayRD2(ByVal id As Long, ByVal param As Long, _
                          ByVal demo As Long, ByVal idRemap As Long)
    If mMachineOn Then Call AudMachinePlayRD2(id, param, demo, idRemap)
End Sub

Public Sub RKAudioStopRD2()
    If mMachineOn Then Call AudMachineStopRD2
End Sub

Public Function RKAudioReadRD2Cell(ByVal addr As Long) As Long
    If mMachineOn Then
        RKAudioReadRD2Cell = AudMachineRead16(addr)
    Else
        RKAudioReadRD2Cell = 0
    End If
End Function

Public Sub RKAudioVolume(ByVal delta As Long)
    mVol = mVol + delta
    If mVol < 0 Then mVol = 0
    If mVol > 10 Then mVol = 10
End Sub

Public Sub RKAudioToggleMute()
    gAudioMuted = Not gAudioMuted
    Call RKLogLine("audio: mute=" & CStr(gAudioMuted))
End Sub

Public Function RKAudioVolumeValue() As Long
    RKAudioVolumeValue = mVol
End Function

' ---------------------------------------------------------------------------
' sample pump
' ---------------------------------------------------------------------------

' Refill every finished device buffer. Called once per rendered game frame.
Public Sub RKAudioTick()
    Dim i As Long
    Dim done As Long

    If Not mActive Then Exit Sub

    If Not mPrimed Then
        ' First game frame: queue a full ring so startup work cannot underrun.
        For i = 0 To AUD_BUFFERS - 1
            Call RenderChunk(i)
            Call waveOutWrite(mHandle, mHdr(i), Len(mHdr(i)))
        Next i
        mNextSlot = 0
        mPrimed = True
        Exit Sub
    End If

    ' Refill strictly in playback order. Scanning 0..NBUF reorders chunks when
    ' the ring wraps (e.g. slots 5 and 0 both finish), which clicks.
    done = 0
    Do While done < AUD_BUFFERS
        If (mHdr(mNextSlot).dwFlags And WHDR_DONE) = 0 Then Exit Do
        Call RenderChunk(mNextSlot)
        Call waveOutWrite(mHandle, mHdr(mNextSlot), Len(mHdr(mNextSlot)))
        mNextSlot = (mNextSlot + 1) Mod AUD_BUFFERS
        done = done + 1
    Loop

    If done = AUD_BUFFERS Then
        mUnderruns = mUnderruns + 1
        If (mUnderruns Mod 50) = 1 Then
            Call RKLogLine("audio: underrun (all buffers done), total=" & CStr(mUnderruns))
        End If
    End If
End Sub

' Render `count` samples straight into the dump (and the device if active).
' Used by deterministic gates; not tied to the wall clock.
Public Sub RKAudioPump(ByVal count As Long)
    Dim i As Long
    Dim chunk As Long
    Dim slot As Long

    If Not (gSoundEnabled Or mDumpOpen) Then Exit Sub
    i = 0
    slot = 0
    Do While i < count
        chunk = count - i
        If chunk > AUD_CHUNK Then chunk = AUD_CHUNK
        Call RenderInto(slot, chunk)
        Call DumpChunk(slot, chunk)
        slot = (slot + 1) Mod AUD_BUFFERS
        i = i + chunk
    Loop
End Sub

Private Sub RenderChunk(ByVal slot As Long)
    Call RenderInto(slot, AUD_CHUNK)
    Call DumpChunk(slot, AUD_CHUNK)
End Sub

Private Sub RenderInto(ByVal slot As Long, ByVal count As Long)
    Dim j As Long
    Dim raw As Long
    Dim out As Long
    Dim base As Long

    base = slot * AUD_CHUNK
    For j = 0 To count - 1
        If mPaused Then
            mBuf(base + j) = 0
        Else
        ' TICK before the sample, exactly as the reference callback.
        mTickCountdown = mTickCountdown - 1
        If mTickCountdown = 0 Then
            If mMachineOn Then
                If mAudioGame = RK_GAME_RD2 Then
                    Call AudMachineTickRD2
                Else
                    Call AudMachineTick
                End If
            End If
            mTickCountdown = AUD_PER_TICK
        End If

        If gAudioMuted Then
            ' Reference: muted output does not call next_sample at all.
            mBuf(base + j) = 0
        Else
            raw = NextRawSample()
            out = (raw * mVol) \ 10
            If out > 32767 Then out = 32767
            If out < -32768 Then out = -32768
            mBuf(base + j) = CInt(out)
        End If
        End If
        mRendered = mRendered + 1
    Next j
End Sub

Private Function NextRawSample() As Long
    If mMachineOn Then
        NextRawSample = AudMachineNextSample()
    Else
        NextRawSample = 0
    End If
End Function

' ---------------------------------------------------------------------------
' deterministic PCM dump (raw S16 LE, exactly what is sent to the device)
' ---------------------------------------------------------------------------

Public Sub RKAudioDumpStart(ByVal path As String)
    If mDumpOpen Then Call RKAudioDumpStop
    mDumpF = FreeFile
    On Error Resume Next
    Kill path
    On Error GoTo 0
    Open path For Binary Access Write As #mDumpF
    mDumpOpen = True
    Call RKLogLine("audio: dumping PCM to " & path)
End Sub

Public Sub RKAudioDumpStop()
    If Not mDumpOpen Then Exit Sub
    Close #mDumpF
    mDumpOpen = False
    Call RKLogLine("audio: dump closed, " & CStr(mRendered) & " samples rendered")
End Sub

Private Sub DumpChunk(ByVal slot As Long, ByVal count As Long)
    Dim nbytes As Long

    If Not mDumpOpen Then Exit Sub
    nbytes = count * 2
    ReDim mDumpChunk(0 To nbytes - 1)
    Call CopyMem(VarPtr(mDumpChunk(0)), VarPtr(mBuf(slot * AUD_CHUNK)), nbytes)
    Put #mDumpF, , mDumpChunk
End Sub
