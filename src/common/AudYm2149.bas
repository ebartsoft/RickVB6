Attribute VB_Name = "AudYm2149"
Option Explicit

' ---------------------------------------------------------------------------
' Exact port of src/audio_engine/ym2149c.cpp (Atari Audio Library v1.10).
'
' The chip state machine runs at the YM clock / 8 (250 kHz) and each host
' sample averages the tone/noise/envelope state, exactly as the reference.
' All counters are VB6 Long (signed 32-bit); every value in this module is
' kept below 2^31, except the DC-adjust sum which peaks at ~67M.
' ---------------------------------------------------------------------------

Private Const DC_HISTORY_BIT As Long = 11
Private Const DC_HISTORY As Long = 2048

Private Const EDGE_MASK_0 As Long = &H1F&
Private Const EDGE_MASK_1 As Long = &H3E0&
Private Const EDGE_MASK_2 As Long = &H7C00&
Private Const VOICE_MASK_0 As Long = &H1F&
Private Const VOICE_MASK_1 As Long = &H3E0&
Private Const VOICE_MASK_2 As Long = &H7C00&

Private m_regs(0 To 13) As Long
Private m_selectedReg As Long
Private m_ymClockOneEighth As Long
Private m_hostReplayRate As Long
Private m_toneCounter(0 To 2) As Long
Private m_tonePeriod(0 To 2) As Long
Private m_toneEdges As Long
Private m_envCounter As Long
Private m_envPos As Long
Private m_envPeriod As Long
Private m_envIndex As Long
Private m_noiseCounter As Long
Private m_noisePeriod As Long
Private m_toneMask As Long
Private m_noiseMask As Long
Private m_noiseRndRack As Long
Private m_currentNoiseMask As Long
Private m_currentVisualLevels As Long
Private m_dcAdjustBuffer(0 To DC_HISTORY - 1) As Long
Private m_dcAdjustPos As Long
Private m_dcAdjustSum As Long
Private m_innerCycle As Long
Private m_noiseHalf As Long
Private m_enableMask As Long
Private m_insideTimerIrq As Boolean
Private m_edgeNeedReset(0 To 2) As Boolean

Private m_dataReady As Boolean
Private m_rndInit As Boolean
Private m_rndSeed As Long

Public Sub AudYmReset(ByVal hostReplayRate As Long, Optional ByVal ymClock As Long = 2000000)
    Dim v As Long
    Dim r As Long
    Dim i As Long

    If Not m_dataReady Then
        Call AudYmDataInit
        m_dataReady = True
    End If

    For v = 0 To 2
        m_toneCounter(v) = 0
        m_tonePeriod(v) = 0
    Next v

    Call AudYmMuteVoices(0)

    ' The reference's RNG seed is a static that persists across Reset() calls:
    ' the throwaway RESET and the real RESET consume two different values.
    If Not m_rndInit Then
        m_rndSeed = 1
        m_rndInit = True
    End If
    m_toneEdges = (AudYmRand15() And &H421&) * &H1F&

    m_insideTimerIrq = False
    m_hostReplayRate = hostReplayRate
    m_ymClockOneEighth = ymClock \ 8
    m_noiseRndRack = 1
    m_noiseHalf = 0
    For r = 0 To 13
        If r = 7 Then
            Call AudYmWriteReg(r, &H3F)
        Else
            Call AudYmWriteReg(r, 0)
        End If
    Next r
    m_selectedReg = 0
    m_innerCycle = 0
    m_envPos = 0
    m_currentVisualLevels = 0
    m_dcAdjustPos = 0
    m_dcAdjustSum = 0
    For i = 0 To DC_HISTORY - 1
        m_dcAdjustBuffer(i) = 0
    Next i
    For i = 0 To 2
        m_edgeNeedReset(i) = False
    Next i
End Sub

' 32-bit wrapping LCG from the reference (stdLibRand). VB6 Long overflows on
' multiply, so do the arithmetic in Double, which is exact below 2^53.
Private Function AudYmRand15() As Long
    Dim d As Double

    d = CDbl(m_rndSeed) * 214013# + 2531011#
    d = d - Int(d / 4294967296#) * 4294967296#
    If d >= 2147483648# Then d = d - 4294967296#
    m_rndSeed = CLng(d)

    d = CDbl(m_rndSeed)
    If d < 0# Then d = d + 4294967296#
    d = Int(d / 65536#)
    AudYmRand15 = CLng(d) And &H7FFF&
End Function

Public Sub AudYmWritePort(ByVal port As Long, ByVal value As Long)
    If (port And 2) <> 0 Then
        Call AudYmWriteReg(m_selectedReg, value And &HFF)
    Else
        m_selectedReg = value And &HFF
    End If
End Sub

Public Function AudYmReadPort(ByVal port As Long) As Long
    If (port And 2) = 0 Then
        If m_selectedReg >= 0 And m_selectedReg <= 13 Then
            AudYmReadPort = m_regs(m_selectedReg)
        Else
            AudYmReadPort = 0
        End If
    Else
        AudYmReadPort = &HFF
    End If
End Function

Private Sub AudYmWriteReg(ByVal reg As Long, ByVal value As Long)
    Dim masks(0 To 7) As Long
    Dim shapeToEnv(0 To 15) As Long
    Dim voice As Long

    If reg < 0 Or reg > 13 Then Exit Sub

    Select Case reg
    Case 0, 1, 2, 3, 4, 5
        ' regMask: even tone registers are 8-bit, odd ones only 4-bit.
        If (reg And 1) = 0 Then
            m_regs(reg) = value And &HFF
        Else
            m_regs(reg) = value And &HF
        End If
    Case 6
        m_regs(reg) = value And &H1F
    Case 7
        m_regs(reg) = value And &H3F
    Case 8, 9, 10
        m_regs(reg) = value And &H1F
    Case 11, 12
        m_regs(reg) = value And &HFF
    Case 13
        m_regs(reg) = value And &H0F
    End Select

    Select Case reg
    Case 0, 1, 2, 3, 4, 5
        voice = reg \ 2
        m_tonePeriod(voice) = (m_regs(voice * 2 + 1) * 256) Or m_regs(voice * 2)
        If m_tonePeriod(voice) <= 1 Then
            If m_insideTimerIrq Then m_edgeNeedReset(voice) = True
        End If
    Case 6
        m_noisePeriod = m_regs(6)
    Case 7
        masks(0) = &H0&
        masks(1) = &H1F&
        masks(2) = &H3E0&
        masks(3) = &H3FF&
        masks(4) = &H7C00&
        masks(5) = &H7C1F&
        masks(6) = &H7FE0&
        masks(7) = &H7FFF&
        m_toneMask = masks(value And 7)
        m_noiseMask = masks((value \ 8) And 7)
    Case 11, 12
        m_envPeriod = (m_regs(12) * 256) Or m_regs(11)
    Case 13
        shapeToEnv(0) = 0
        shapeToEnv(1) = 0
        shapeToEnv(2) = 0
        shapeToEnv(3) = 0
        shapeToEnv(4) = 1
        shapeToEnv(5) = 1
        shapeToEnv(6) = 1
        shapeToEnv(7) = 1
        shapeToEnv(8) = 2
        shapeToEnv(9) = 3
        shapeToEnv(10) = 4
        shapeToEnv(11) = 5
        shapeToEnv(12) = 6
        shapeToEnv(13) = 7
        shapeToEnv(14) = 8
        shapeToEnv(15) = 9
        m_envIndex = shapeToEnv(m_regs(13)) * 128
        m_envPos = -64
        m_envCounter = 0
    End Select
End Sub

Public Sub AudYmMuteVoices(ByVal muteMask As Long)
    Dim i As Long

    m_enableMask = 0
    For i = 0 To 2
        If (muteMask And (1& * 2 ^ i)) = 0 Then
            Select Case i
            Case 0: m_enableMask = m_enableMask Or VOICE_MASK_0
            Case 1: m_enableMask = m_enableMask Or VOICE_MASK_1
            Case 2: m_enableMask = m_enableMask Or VOICE_MASK_2
            End Select
        End If
    Next i
End Sub

Public Function AudYmNextSample() As Long
    Dim highMask As Long
    Dim envLevel As Long
    Dim levels As Long
    Dim shiftA As Long
    Dim shiftB As Long
    Dim shiftC As Long
    Dim levelA As Long
    Dim levelB As Long
    Dim levelC As Long
    Dim vmask As Long
    Dim v As Long
    Dim total As Long

    highMask = 0
    ' Inlined AudYmTick(): this is the hottest loop in the engine (~6 ticks
    ' per output sample at 44.1 kHz), so avoid a function call per tick.
    Do
        vmask = (m_toneEdges Or m_toneMask) And (m_currentNoiseMask Or m_noiseMask)

        For v = 0 To 2
            m_toneCounter(v) = m_toneCounter(v) + 1
            If m_toneCounter(v) >= m_tonePeriod(v) Then
                Select Case v
                Case 0: m_toneEdges = m_toneEdges Xor EDGE_MASK_0
                Case 1: m_toneEdges = m_toneEdges Xor EDGE_MASK_1
                Case 2: m_toneEdges = m_toneEdges Xor EDGE_MASK_2
                End Select
                m_toneCounter(v) = 0
            End If
        Next v

        m_envCounter = m_envCounter + 1
        If m_envCounter >= m_envPeriod Then
            m_envPos = m_envPos + 1
            If m_envPos > 0 Then m_envPos = m_envPos And 63
            m_envCounter = 0
        End If

        m_noiseHalf = m_noiseHalf Xor 1
        If m_noiseHalf <> 0 Then
            m_noiseCounter = m_noiseCounter + 1
            If m_noiseCounter >= m_noisePeriod Then
                If ((m_noiseRndRack Xor (m_noiseRndRack \ 4)) And 1) <> 0 Then
                    m_currentNoiseMask = -1
                Else
                    m_currentNoiseMask = 0
                End If
                m_noiseRndRack = (m_noiseRndRack \ 2) Or ((m_currentNoiseMask And 1) * 65536)
                m_noiseCounter = 0
            End If
        End If

        highMask = highMask Or vmask
        m_innerCycle = m_innerCycle + m_hostReplayRate
    Loop While m_innerCycle < m_ymClockOneEighth
    m_innerCycle = m_innerCycle - m_ymClockOneEighth

    envLevel = gAudYmEnv(m_envIndex + m_envPos + 64)

    If (m_regs(8) And &H10) <> 0 Then
        levels = envLevel
    Else
        levels = m_regs(8) * 2
    End If
    If (m_regs(9) And &H10) <> 0 Then
        levels = levels Or (envLevel * 32)
    Else
        levels = levels Or ((m_regs(9) * 2) * 32)
    End If
    If (m_regs(10) And &H10) <> 0 Then
        levels = levels Or (envLevel * 1024)
    Else
        levels = levels Or ((m_regs(10) * 2) * 1024)
    End If
    levels = levels And highMask
    levels = levels And m_enableMask
    m_currentVisualLevels = levels

    If (m_tonePeriod(0) > 1) Or ((m_regs(7) And 1) <> 0) Then shiftA = 0 Else shiftA = 1
    If (m_tonePeriod(1) > 1) Or ((m_regs(7) And 2) <> 0) Then shiftB = 0 Else shiftB = 1
    If (m_tonePeriod(2) > 1) Or ((m_regs(7) And 4) <> 0) Then shiftC = 0 Else shiftC = 1

    levelA = gAudYmLogLevels(levels And 31)
    If shiftA <> 0 Then levelA = levelA \ 2
    levelB = gAudYmLogLevels((levels \ 32) And 31)
    If shiftB <> 0 Then levelB = levelB \ 2
    levelC = gAudYmLogLevels((levels \ 1024) And 31)
    If shiftC <> 0 Then levelC = levelC \ 2

    total = levelA + levelB + levelC
    m_dcAdjustSum = m_dcAdjustSum - m_dcAdjustBuffer(m_dcAdjustPos)
    m_dcAdjustSum = m_dcAdjustSum + total
    m_dcAdjustBuffer(m_dcAdjustPos) = total
    m_dcAdjustPos = m_dcAdjustPos + 1
    m_dcAdjustPos = m_dcAdjustPos And (DC_HISTORY - 1)
    AudYmNextSample = total - (m_dcAdjustSum \ DC_HISTORY)
End Function

Public Sub AudYmInsideTimerIrq(ByVal inside As Boolean)
    Dim v As Long

    If Not inside Then
        For v = 0 To 2
            If m_edgeNeedReset(v) Then
                Select Case v
                Case 0: m_toneEdges = m_toneEdges Xor EDGE_MASK_0
                Case 1: m_toneEdges = m_toneEdges Xor EDGE_MASK_1
                Case 2: m_toneEdges = m_toneEdges Xor EDGE_MASK_2
                End Select
                m_toneCounter(v) = 0
                m_edgeNeedReset(v) = False
            End If
        Next v
    End If
    m_insideTimerIrq = inside
End Sub

Public Function AudYmVisualLevels() As Long
    AudYmVisualLevels = m_currentVisualLevels
End Function

Public Function AudYmDebugState(ByVal i As Long) As Long
    Select Case i
    Case 0 To 13: AudYmDebugState = m_regs(i)
    Case 14: AudYmDebugState = m_toneCounter(0)
    Case 15: AudYmDebugState = m_toneCounter(1)
    Case 16: AudYmDebugState = m_toneCounter(2)
    Case 17: AudYmDebugState = m_tonePeriod(0)
    Case 18: AudYmDebugState = m_tonePeriod(1)
    Case 19: AudYmDebugState = m_tonePeriod(2)
    Case 20: AudYmDebugState = m_toneEdges
    Case 21: AudYmDebugState = m_envCounter
    Case 22: AudYmDebugState = m_envPos
    Case 23: AudYmDebugState = m_envPeriod
    Case 24: AudYmDebugState = m_noiseCounter
    Case 25: AudYmDebugState = m_noisePeriod
    Case 26: AudYmDebugState = m_toneMask
    Case 27: AudYmDebugState = m_noiseMask
    Case 28: AudYmDebugState = m_noiseRndRack
    Case 29: AudYmDebugState = m_currentNoiseMask
    Case 30: AudYmDebugState = m_innerCycle
    Case 31: AudYmDebugState = m_noiseHalf
    Case 32: AudYmDebugState = m_enableMask
    Case 33: AudYmDebugState = m_dcAdjustPos
    Case 34: AudYmDebugState = m_dcAdjustSum
    Case 35: AudYmDebugState = m_selectedReg
    Case 36: AudYmDebugState = m_envIndex
    Case Else: AudYmDebugState = 0
    End Select
End Function
