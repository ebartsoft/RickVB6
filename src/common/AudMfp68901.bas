Attribute VB_Name = "AudMfp68901"
Option Explicit

' ---------------------------------------------------------------------------
' Exact port of src/audio_engine/Mk68901.cpp (Atari Audio Library v1.10).
' MFP registers are addressed by their low byte (0x00-0xff); the machine maps
' $FFFA00-$FFFA25 to this module. Only timer A is used by the RD1 engine, but
' all four timers and GPI7 are implemented so the behaviour matches everywhere.
' ---------------------------------------------------------------------------

Private Const MFP_CLOCK As Long = 2457600

Private Type MFP_TIMER
    enable As Boolean
    mask As Boolean
    controlRegister As Long
    dataRegister As Long
    dataRegisterInit As Long
    innerClock As Long
    externalEvent As Boolean
End Type

Private m_regs(0 To 255) As Long
Private m_timers(0 To 4) As MFP_TIMER
Private m_hostReplayRate As Long
Private m_prescale(0 To 7) As Long

Public Sub AudMfpReset(ByVal hostReplayRate As Long)
    Dim i As Long
    Dim t As Long

    For i = 0 To 255
        m_regs(i) = 0
    Next i
    For t = 0 To 4
        Call AudMfpTimerReset(t)
    Next t

    ' Atari OS leaves timer C enabled and masked.
    m_timers(2).enable = True
    m_timers(2).mask = True

    ' GPI7 is an event timer with count 1.
    m_timers(4).controlRegister = 8
    m_timers(4).dataRegisterInit = 1
    m_timers(4).dataRegister = 1

    m_hostReplayRate = hostReplayRate

    m_prescale(0) = 0
    m_prescale(1) = MFP_CLOCK \ 4
    m_prescale(2) = MFP_CLOCK \ 10
    m_prescale(3) = MFP_CLOCK \ 16
    m_prescale(4) = MFP_CLOCK \ 50
    m_prescale(5) = MFP_CLOCK \ 64
    m_prescale(6) = MFP_CLOCK \ 100
    m_prescale(7) = MFP_CLOCK \ 200
End Sub

Private Sub AudMfpTimerReset(ByVal t As Long)
    m_timers(t).controlRegister = 0
    m_timers(t).dataRegister = 0
    m_timers(t).enable = False
    m_timers(t).mask = False
    m_timers(t).innerClock = 0
    m_timers(t).externalEvent = False
End Sub

Private Sub AudMfpRestart(ByVal t As Long)
    m_timers(t).innerClock = 0
    m_timers(t).dataRegister = m_timers(t).dataRegisterInit
End Sub

Private Function AudMfpIsCounterMode(ByVal t As Long) As Boolean
    AudMfpIsCounterMode = ((m_timers(t).controlRegister And 7) <> 0) And _
                          ((m_timers(t).controlRegister And 8) = 0)
End Function

Private Sub AudMfpSetER(ByVal t As Long, ByVal enable As Boolean)
    If (m_timers(t).enable Xor enable) And enable And AudMfpIsCounterMode(t) Then
        Call AudMfpRestart(t)
    End If
    m_timers(t).enable = enable
End Sub

Private Sub AudMfpSetDR(ByVal t As Long, ByVal data As Long)
    m_timers(t).dataRegisterInit = data And &HFF
    If m_timers(t).controlRegister = 0 Then Call AudMfpRestart(t)
End Sub

Public Sub AudMfpWrite8(ByVal port As Long, ByVal data As Long)
    port = port And &HFF
    data = data And &HFF

    If (port And 1) = 0 Then Exit Sub

    Select Case port
    Case &H19
        m_timers(0).controlRegister = data And &H0F
    Case &H1B
        m_timers(1).controlRegister = data And &H0F
    Case &H1D
        m_timers(2).controlRegister = (data \ 16) And 7
        m_timers(3).controlRegister = data And 7
    Case &H1F, &H21, &H23, &H25
        Call AudMfpSetDR((port - &H1F) \ 2, data)
    Case &H07
        Call AudMfpSetER(0, (data And 32) <> 0)
        Call AudMfpSetER(1, (data And 1) <> 0)
        Call AudMfpSetER(4, (data And 128) <> 0)
    Case &H09
        Call AudMfpSetER(2, (data And 32) <> 0)
        Call AudMfpSetER(3, (data And 16) <> 0)
    Case &H13
        m_timers(0).mask = (data And 32) <> 0
        m_timers(1).mask = (data And 1) <> 0
        m_timers(4).mask = (data And 128) <> 0
    Case &H15
        m_timers(2).mask = (data And 32) <> 0
        m_timers(3).mask = (data And 16) <> 0
    End Select

    m_regs(port) = data
End Sub

Public Function AudMfpRead8(ByVal port As Long) As Long
    Dim data As Long

    port = port And &HFF
    data = &HFF
    If (port And 1) <> 0 Then
        data = m_regs(port)
        Select Case port
        Case &H01
            data = (m_regs(&H01) And &H7F) Or &H80
        Case &H1F, &H21, &H23, &H25
            data = m_timers((port - &H1F) \ 2).dataRegister
        End Select
    End If
    AudMfpRead8 = data
End Function

Public Function AudMfpRead16(ByVal port As Long) As Long
    AudMfpRead16 = &HFF00 Or AudMfpRead8(port + 1)
End Function

Public Sub AudMfpWrite16(ByVal port As Long, ByVal data As Long)
    Call AudMfpWrite8(port + 1, data And &HFF)
End Sub

' Returns True when the timer fires AND is unmasked (exactly like the reference).
Public Function AudMfpTick(ByVal timerId As Long) As Boolean
    Dim ret As Boolean
    Dim t As Long

    If Not m_timers(timerId).enable Then Exit Function
    t = timerId

    If (m_timers(t).controlRegister And 8) <> 0 Then
        If m_timers(t).externalEvent Then
            m_timers(t).dataRegister = (m_timers(t).dataRegister - 1) And &HFF
            If m_timers(t).dataRegister = 0 Then
                m_timers(t).dataRegister = m_timers(t).dataRegisterInit
                ret = True
            End If
            m_timers(t).externalEvent = False
        End If
    ElseIf (m_timers(t).controlRegister And 7) <> 0 Then
        m_timers(t).innerClock = m_timers(t).innerClock + m_prescale(m_timers(t).controlRegister And 7)
        Do While m_timers(t).innerClock >= m_hostReplayRate
            m_timers(t).dataRegister = (m_timers(t).dataRegister - 1) And &HFF
            If m_timers(t).dataRegister = 0 Then
                m_timers(t).dataRegister = m_timers(t).dataRegisterInit
                ret = True
            End If
            m_timers(t).innerClock = m_timers(t).innerClock - m_hostReplayRate
        Loop
    End If

    AudMfpTick = ret And m_timers(t).mask
End Function

Public Sub AudMfpSetSteDacExternalEvent()
    m_timers(0).externalEvent = True
    m_timers(4).externalEvent = True
End Sub

Public Function AudMfpTimerData(ByVal timerId As Long) As Long
    AudMfpTimerData = m_timers(timerId).dataRegister
End Function
