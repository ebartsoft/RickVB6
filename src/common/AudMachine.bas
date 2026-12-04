Attribute VB_Name = "AudMachine"
Option Explicit

' ---------------------------------------------------------------------------
' Atari ST machine integration, ported from src/audio_engine/AtariMachine.cpp.
' 4 MB RAM, YM2149 at $FF8800, MFP at $FFFA00, PAL/low-res register stubs,
' reset/RTE sentinels, and per-sample MFP timer dispatch.
'
' The reference drives timers from the host sample clock, so no CPU cycle
' accounting is needed. JSR/JmpBinary semantics are preserved by the sentinel
' at $500/$502 (RESET/RTE).
' ---------------------------------------------------------------------------

Private Const RAM_SIZE As Long = &H400000
Private Const RTE_ADDR As Long = &H500&
Private Const RESET_ADDR As Long = &H502&
Private Const GEMDOS_MALLOC_BUFFER As Long = &H300000

Private m_ivector(0 To 4) As Long
Private m_nextMalloc As Long
Private mMuteMask As Long
Private mReady As Boolean
Private mHostRate As Long

Public gAudRam() As Byte

Public Const RD1_ENGINE_BASE As Long = &H42BBC
Public Const RD1_ENGINE_END As Long = &H511FC
Public Const RD1_FN_RESET As Long = &H42BBC
Public Const RD1_FN_PLAY As Long = &H42C7A
Public Const RD1_FN_TICK As Long = &H42DB8
Public Const RD1_FN_TIMERA As Long = &H42FB2
Public Const RD1_FN_SILENCE As Long = &H434D4

' RD2: engine is the pristine program-image region $19E96-$31EB0.
Public Const RD2_PROG_BASE As Long = &HF8B8&
Public Const RD2_SND_BASE As Long = &H19E96
Public Const RD2_SND_END As Long = &H31EB0
Public Const RD2_FN_STOP As Long = &H1A5D0
Public Const RD2_FN_PLAY As Long = &H1A6AA
Public Const RD2_FN_TICK As Long = &H1A866
Public Const RD2_FN_INSTALL As Long = &H1A978
Public Const RD2_DEMO_CELL As Long = &H3EFB6
Public Const RD2_IDREMAP_CELL As Long = &H1A5CE
Public Const RD2_BUSY_CELL As Long = &H1AA08

' ---------------------------------------------------------------------------
' accessors
' ---------------------------------------------------------------------------

Public Sub AudMachineStartup(ByVal hostReplayRate As Long)
    ' ReDim (without Preserve) reallocates and zeroes 4 MB efficiently.
    ReDim gAudRam(0 To RAM_SIZE - 1)

    mHostRate = hostReplayRate
    m_ivector(0) = &H134&
    m_ivector(1) = &H120&
    m_ivector(2) = &H114&
    m_ivector(3) = &H110&
    m_ivector(4) = &H13C&

    Call AudYmReset(hostReplayRate)
    Call AudMfpReset(hostReplayRate)
    Call AudCpuResetRegs

    m_nextMalloc = GEMDOS_MALLOC_BUFFER
    mMuteMask = 0
    Call AudYmMuteVoices(0)

    ' Cookie jar for SNDH players (harmless for the game engine).
    Call AudMemWrite32(&H900&, &H5F534E44)
    Call AudMemWrite32(&H904&, &H3&)
    Call AudMemWrite32(&H908&, &H5F4D4348)
    Call AudMemWrite32(&H90C&, &H10000)
    Call AudMemWrite32(&H910&, 0)
    Call AudMemWrite32(&H5A0&, &H900&)

    Call AudMemWrite16(RESET_ADDR, &H4E70&)
    Call AudMemWrite16(RTE_ADDR, &H4E73&)
    Call AudMemWrite32(&H114&, RTE_ADDR)

    mReady = True
End Sub

Public Function AudMachineReady() As Boolean
    AudMachineReady = mReady
End Function

Public Sub AudMachineDestroy()
    mReady = False
End Sub

Public Function AudMachineUpload(ByRef src() As Byte, ByVal addr As Long, ByVal size As Long) As Boolean
    Dim i As Long

    If Not mReady Then Exit Function
    If addr < 0 Or size <= 0 Then Exit Function
    If addr + size > RAM_SIZE Then Exit Function
    For i = 0 To size - 1
        gAudRam(addr + i) = src(i)
    Next i
    AudMachineUpload = True
End Function

' ---------------------------------------------------------------------------
' memory map
' ---------------------------------------------------------------------------

Public Function AudMemRead8(ByVal addr As Long) As Long
    addr = addr And &HFFFFFF
    If addr < RAM_SIZE Then
        AudMemRead8 = gAudRam(addr)
    ElseIf addr >= &HFF8800 And addr < &HFF8900 Then
        AudMemRead8 = AudYmReadPort(addr And &HFF&)
    ElseIf addr = &HFF8260 Then
        AudMemRead8 = 0
    ElseIf addr = &HFF820A Then
        AudMemRead8 = 2
    ElseIf addr >= &HFFFA00 And addr < &HFFFA26 Then
        AudMemRead8 = AudMfpRead8(addr - &HFFFA00)
    Else
        AudMemRead8 = &HFF&
    End If
End Function

Public Function AudMemRead16(ByVal addr As Long) As Long
    addr = addr And &HFFFFFF
    If addr < RAM_SIZE - 1 Then
        AudMemRead16 = (CLng(gAudRam(addr)) * 256) Or gAudRam(addr + 1)
    ElseIf addr >= &HFF8800 And addr < &HFF8900 Then
        AudMemRead16 = AudYmReadPort(addr And &HFE&) * 256
    ElseIf addr >= &HFFFA00 And addr < &HFFFA26 Then
        AudMemRead16 = AudMfpRead16(addr - &HFFFA00)
    Else
        AudMemRead16 = &HFFFF&
    End If
End Function

Public Function AudMemRead32(ByVal addr As Long) As Long
    Dim hi As Long
    Dim lo As Long

    Dim d As Double

    hi = AudMemRead16(addr)
    lo = AudMemRead16(addr + 2)
    d = CDbl(hi) * 65536# + CDbl(lo)
    If d >= 2147483648# Then d = d - 4294967296#
    AudMemRead32 = CLng(d)
End Function

Public Sub AudMemWrite8(ByVal addr As Long, ByVal value As Long)
    addr = addr And &HFFFFFF
    If addr < RAM_SIZE Then
        gAudRam(addr) = value And &HFF&
    ElseIf addr >= &HFF8800 And addr < &HFF8900 Then
        Call AudYmWritePort(addr And &HFE&, value And &HFF&)
    ElseIf addr >= &HFFFA00 And addr < &HFFFA26 Then
        Call AudMfpWrite8(addr - &HFFFA00, value And &HFF&)
    End If
End Sub

Public Sub AudMemWrite16(ByVal addr As Long, ByVal value As Long)
    addr = addr And &HFFFFFF
    If addr < RAM_SIZE - 1 Then
        gAudRam(addr) = (value \ 256) And &HFF&
        gAudRam(addr + 1) = value And &HFF&
    ElseIf addr >= &HFF8800 And addr < &HFF8900 Then
        Call AudYmWritePort(addr And &HFE&, (value \ 256) And &HFF&)
    ElseIf addr >= &HFFFA00 And addr < &HFFFA26 Then
        Call AudMfpWrite16(addr - &HFFFA00, value And &HFFFF&)
    End If
End Sub

Public Sub AudMemWrite32(ByVal addr As Long, ByVal value As Long)
    Call AudMemWrite16(addr, High16(value))
    Call AudMemWrite16(addr + 2, value And &HFFFF&)
End Sub

Private Function High16(ByVal v As Long) As Long
    High16 = ((v And &H7FFF0000) \ 65536) Or IIf(v < 0, &H8000&, 0&)
End Function

' ---------------------------------------------------------------------------
' CPU entry points
' ---------------------------------------------------------------------------

Private Sub ConfigureReturnByRts()
    Call AudMemWrite32(RAM_SIZE - 4, RESET_ADDR)
    Call AudMemWrite32(0, RAM_SIZE - 4)
End Sub

Private Sub ConfigureReturnByRte()
    Call AudMemWrite32(RAM_SIZE - 4, RESET_ADDR)
    Call AudMemWrite16(RAM_SIZE - 6, &H2300&)
    Call AudMemWrite32(0, RAM_SIZE - 6)
End Sub

Private Function RunAt(ByVal addr As Long, ByVal maxInstr As Long) As Boolean
    RunAt = AudCpuRunFrom(addr, maxInstr)
End Function

Public Function AudMachineJsr(ByVal addr As Long, ByVal d0 As Long) As Boolean
    On Error GoTo eh
    If Not mReady Then Exit Function
    Call ConfigureReturnByRts
    gCpuD(0) = d0
    AudMachineJsr = RunAt(addr, 500000)
    Exit Function
eh:
    Call RKLogLine("jsr: error addr=" & Hex$(addr) & " " & CStr(Err.Number) & " " & Err.Description)
    AudMachineJsr = False
End Function

Public Function AudMachineJsrTimer(ByVal addr As Long) As Boolean
    If Not mReady Then Exit Function
    Call ConfigureReturnByRte
    AudMachineJsrTimer = RunAt(addr, 300000)
End Function

' ---------------------------------------------------------------------------
' audio sample
' ---------------------------------------------------------------------------

Public Function AudMachineNextSample() As Long
    Dim level As Long
    Dim out As Long
    Dim t As Long
    Dim pc As Long

    If Not mReady Then
        AudMachineNextSample = 0
        Exit Function
    End If

    level = AudYmNextSample()
    If level > 32767 Then level = 32767
    If level < -32768 Then level = -32768
    out = level

    For t = 0 To 4
        If AudMfpTick(t) Then
            pc = AudMemRead32(m_ivector(t))
            Call ConfigureReturnByRte
            Call AudYmInsideTimerIrq(True)
            If Not RunAt(pc, 300000) Then out = 0
            Call AudYmInsideTimerIrq(False)
        End If
    Next t

    AudMachineNextSample = out
End Function

Public Sub AudMachineMuteVoices(ByVal mask As Long)
    mMuteMask = mask
    Call AudYmMuteVoices(mask)
End Sub

' ---------------------------------------------------------------------------
' RD1 engine wiring
' ---------------------------------------------------------------------------


Public Function AudMachineLoadRD1(ByVal blobPath As String) As Boolean
    Dim f As Long
    Dim n As Long
    Dim blob() As Byte
    Dim tramp(0 To 15) As Byte
    Dim stage As String

    stage = "start"
    On Error GoTo eh
    If Not mReady Then
        Call RKLogLine("machine: not ready")
        Exit Function
    End If

    If Not LoadPakFile(blobPath, blob, n) Then

        f = FreeFile
        Open blobPath For Binary Access Read As #f
        n = LOF(f)
        If n <= 0 Then
            Call RKLogLine("machine: empty blob " & blobPath)
            Close #f
            Exit Function
        End If
        ReDim blob(0 To n - 1)
        Get #f, , blob
        Close #f
    
    End If

    If Not AudMachineUpload(blob, RD1_ENGINE_BASE, n) Then
        Call RKLogLine("machine: upload failed size=" & CStr(n))
        Exit Function
    End If

    ' moveq #0,d1 ; jmp play_music  /  moveq #1,d1 ; jmp play_music
    tramp(0) = &H72: tramp(1) = &H0: tramp(2) = &H4E: tramp(3) = &HF9
    tramp(4) = (RD1_FN_PLAY \ &H1000000) And &HFF
    tramp(5) = (RD1_FN_PLAY \ &H10000) And &HFF
    tramp(6) = (RD1_FN_PLAY \ &H100) And &HFF
    tramp(7) = RD1_FN_PLAY And &HFF
    tramp(8) = &H72: tramp(9) = &H1: tramp(10) = &H4E: tramp(11) = &HF9
    tramp(12) = (RD1_FN_PLAY \ &H1000000) And &HFF
    tramp(13) = (RD1_FN_PLAY \ &H10000) And &HFF
    tramp(14) = (RD1_FN_PLAY \ &H100) And &HFF
    tramp(15) = RD1_FN_PLAY And &HFF

    If Not AudMachineUpload(tramp, RD1_ENGINE_END, 16) Then Exit Function

    ' Exact reference init: throwaway RESET, RESET, SILENCE, TIMERA.
    stage = "reset1": Call AudMachineJsr(RD1_FN_RESET, 0)
    stage = "reset2": Call AudMachineJsr(RD1_FN_RESET, 0)
    stage = "silence": Call AudMachineJsr(RD1_FN_SILENCE, 0)
    stage = "timera": Call AudMachineJsr(RD1_FN_TIMERA, 0)
    stage = "done"
    AudMachineLoadRD1 = True
    Exit Function

eh:
    Dim eN As Long
    Dim ed As String
    eN = Err.Number
    ed = Err.Description
    On Error Resume Next
    Close #f
    Call RKLogLine("machine: load failed stage=" & stage & " n=" & CStr(n) & " err=" & CStr(eN) & " " & ed)
    AudMachineLoadRD1 = False
End Function

Public Function AudMachineLoadRD2(ByVal programPath As String, _
                                  Optional ByVal demo As Long = 0, _
                                  Optional ByVal idRemap As Long = 0) As Boolean
    Dim f As Long
    Dim n As Long
    Dim p() As Byte
    Dim e() As Byte
    Dim Off As Long, size As Long, i As Long

    On Error GoTo eh
    If Not mReady Then Exit Function
    Off = RD2_SND_BASE - RD2_PROG_BASE
    size = RD2_SND_END - RD2_SND_BASE
    
    
    If Not LoadPakFile(programPath, p, n) Then

        f = FreeFile
        Open programPath For Binary Access Read As #f
        n = LOF(f)
        If n < Off + size Then Close #f: Exit Function
        ReDim p(0 To n - 1)
        Get #f, , p
        Close #f
    
    End If
    
    ReDim e(0 To size - 1)
    For i = 0 To size - 1
        e(i) = p(Off + i)
    Next i
    If Not AudMachineUpload(e, RD2_SND_BASE, size) Then Exit Function

    ' Fresh machine, reference init order: demo cell, throwaway stop, installer.
    Call AudMemWrite16(RD2_DEMO_CELL, demo And &HFFFF)
    Call AudMemWrite16(RD2_IDREMAP_CELL, idRemap And &HFFFF)
    Call AudMachineJsr(RD2_FN_STOP, 0)
    Call AudMachineJsr(RD2_FN_INSTALL, 0)
    AudMachineLoadRD2 = True
    Exit Function

eh:
    On Error Resume Next
    Close #f
    Call RKLogLine("machine: RD2 load failed " & CStr(Err.Number) & " " & Err.Description)
End Function

Public Function AudMachinePlayRD2(ByVal id As Long, ByVal param As Long, _
                                  ByVal demo As Long, ByVal idRemap As Long) As Boolean
    Dim t(0 To 7) As Byte

    If Not mReady Then Exit Function
    Call AudMemWrite16(RD2_DEMO_CELL, demo And &HFFFF)
    Call AudMemWrite16(RD2_IDREMAP_CELL, idRemap And &HFFFF)
    t(0) = &H72: t(1) = param And &HFF          ' moveq #param,d1
    t(2) = &H4E: t(3) = &HF9                    ' jmp $1a6aa
    t(4) = (RD2_FN_PLAY \ &H1000000) And &HFF
    t(5) = (RD2_FN_PLAY \ &H10000) And &HFF
    t(6) = (RD2_FN_PLAY \ &H100) And &HFF
    t(7) = RD2_FN_PLAY And &HFF
    If Not AudMachineUpload(t, RD2_SND_END, 8) Then Exit Function
    AudMachinePlayRD2 = AudMachineJsr(RD2_SND_END, id And &HFFFF)
End Function

Public Function AudMachineTickRD2() As Boolean
    AudMachineTickRD2 = AudMachineJsr(RD2_FN_TICK, 0)
End Function

Public Function AudMachineStopRD2() As Boolean
    AudMachineStopRD2 = AudMachineJsr(RD2_FN_STOP, 0)
End Function

Public Function AudMachineRead16(ByVal addr As Long) As Long
    AudMachineRead16 = AudMemRead16(addr)
End Function

Public Function AudMachinePlay(ByVal track As Long, ByVal d1 As Long) As Boolean
    If d1 <> 0 Then
        AudMachinePlay = AudMachineJsr(RD1_ENGINE_END + 8, track)
    Else
        AudMachinePlay = AudMachineJsr(RD1_ENGINE_END, track)
    End If
End Function

Public Function AudMachineTick() As Boolean
    AudMachineTick = AudMachineJsr(RD1_FN_TICK, 0)
End Function

' Offline engine gate: mirrors tools/audio/audioprobe exactly.
Private Sub DumpRam(ByVal path As String)
    Dim f As Long
    Dim i As Long
    Dim buf(0 To &H11FFF) As Byte

    f = FreeFile
    On Error Resume Next
    Kill path
    On Error GoTo 0
    Open path For Binary Access Write As #f
    For i = 0 To &H11FFF
        buf(i) = gAudRam(&H40000 + i)
    Next i
    Put #f, , buf
    Close #f
End Sub

Private Sub DumpYm(ByVal path As String)
    Dim f As Long
    Dim i As Long
    Dim buf(0 To 36) As Long

    f = FreeFile
    On Error Resume Next
    Kill path
    On Error GoTo 0
    Open path For Binary Access Write As #f
    For i = 0 To 36
        buf(i) = AudYmDebugState(i)
    Next i
    Put #f, , buf
    Close #f
End Sub

' Offline RD2 engine gate, mirroring tools/audio/rd2audioprobe.
Public Function AudEngineRunRD2(ByVal programPath As String, ByVal id As Long, ByVal param As Long, _
                                ByVal demo As Long, ByVal idRemap As Long, _
                                ByVal seconds As Double, ByVal outPath As String) As Boolean
    Dim f As Long
    Dim total As Long
    Dim i As Long
    Dim cd As Long
    Dim v As Long
    Dim buf(0 To 16383) As Byte
    Dim n As Long
    Dim part() As Byte

    Call AudMachineStartup(44100)
    If Not AudMachineLoadRD2(programPath, demo, idRemap) Then Exit Function
    If Not AudMachinePlayRD2(id, param, demo, idRemap) Then Exit Function

    f = FreeFile
    On Error Resume Next
    Kill outPath
    On Error GoTo 0
    Open outPath For Binary Access Write As #f
    total = CLng(seconds * 44100#)
    cd = 44100 \ 50
    n = 0
    For i = 1 To total
        cd = cd - 1
        If cd = 0 Then
            Call AudMachineTickRD2
            cd = 44100 \ 50
        End If
        v = AudMachineNextSample()
        buf(n) = v And &HFF&
        buf(n + 1) = ((v And &H7FFF&) \ 256) Or IIf(v < 0, &H80&, 0&)
        n = n + 2
        If n >= 16384 Then
            Put #f, , buf
            n = 0
        End If
    Next i
    If n > 0 Then
        ReDim part(0 To n - 1)
        For i = 0 To n - 1
            part(i) = buf(i)
        Next i
        Put #f, , part
    End If
    Close #f
    AudEngineRunRD2 = True
End Function

Public Function AudEngineRun(ByVal blobPath As String, ByVal track As Long, ByVal d1 As Long, _
                             ByVal seconds As Double, ByVal outPath As String, _
                             Optional ByVal tracePath As String = "") As Boolean
    Dim f As Long
    Dim total As Long
    Dim i As Long
    Dim cd As Long
    Dim v As Long
    Dim buf(0 To 16383) As Byte
    Dim n As Long
    Dim part() As Byte
    Dim lo As Long
    Dim hi As Long
    Dim traced As Boolean
    Dim tickNo As Long
    Call AudMachineStartup(44100)
    If Not AudMachineLoadRD1(blobPath) Then Exit Function
    Call AudMachinePlay(track, d1)

    f = FreeFile
    On Error Resume Next
    Kill outPath
    On Error GoTo 0
    Open outPath For Binary Access Write As #f
    total = CLng(seconds * 44100#)
    cd = 44100 \ 50
    n = 0
    For i = 1 To total
        cd = cd - 1
        If cd = 0 Then
            tickNo = tickNo + 1
            If Len(gDumpRamPath) > 0 And tickNo = gDumpRamTick Then
                Call DumpRam(gDumpRamPath)
            End If
            If Len(gDumpYmPath) > 0 And tickNo = gDumpRamTick Then
                Call DumpYm(gDumpYmPath)
            End If
            If Len(tracePath) > 0 And tickNo = gCpuTraceTick Then
                Call AudCpuTraceStart(tracePath, 20000)
                Call AudMachineTick
                Call AudCpuTraceStop
            Else
                Call AudMachineTick
            End If
            cd = 44100 \ 50
        End If
        v = AudMachineNextSample()
        buf(n) = v And &HFF&
        buf(n + 1) = ((v And &H7FFF&) \ 256) Or IIf(v < 0, &H80&, 0&)
        n = n + 2
        If n >= 16384 Then
            Put #f, , buf
            n = 0
        End If
    Next i
    If n > 0 Then
        ReDim part(0 To n - 1)
        For i = 0 To n - 1
            part(i) = buf(i)
        Next i
        Put #f, , part
    End If
    Close #f
    AudEngineRun = True
End Function
