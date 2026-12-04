Attribute VB_Name = "RD2Group"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 5-actor group (mini-boss) and its shot (rd2_group.c, $15b3c-$15f0c).
' Actor slots 0-4 ($16b6a..) hold the group, slot 5 ($16d22) its shot. The hit
' tests swap the two boxes with exg d0-d3/d4-d7, so r() = d0-d3 and s() = d4-d7
' keep that exact order.
'
' $15bc0 runs right after the spawn scan and before $14d48 in a game frame.
' $161fe (point probe) is not public yet, so a private copy lives here; $17810
' is RD2Score17810. Sound ($1a6aa) and the rd2_sys_box debug-highlight calls
' are skipped.
' ---------------------------------------------------------------------------

Private Const GROUP_ARMED As Long = &H144C2&
Private Const GROUP_HP As Long = &H15B38&
Private Const SHOT_TIMER As Long = &H15B3A&

Private Const ACTOR_BASE As Long = &H16B6A&
Private Const REC_SIZE As Long = &H58&
Private Const OBJECT_BASE As Long = &H167A2&

' Slot 5 record: state +$00, x +$02, y +$06, dx +$0a, dy +$0c, frame +$0e.
Private Const SHOT As Long = &H16D22&

Private Const RICK_X As Long = &H1695C&
Private Const RICK_Y As Long = &H16960&
Private Const RICK_HIT As Long = &H12E2C&
Private Const LASER_ACTIVE As Long = &H16902&

' Probe cells written by $161fe.
Private Const RD2_PX As Long = &H15F0E&
Private Const RD2_PY As Long = &H15F10&
Private Const RD2_PRES As Long = &H15F14&

Private Const ATTR As Long = &H65200&

' 16-bit wrap, signed result like the C W() macro.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' asr.w #1: VB's \ truncates toward zero.
Private Function Asr1(ByVal v As Long) As Long
    If v >= 0 Then
        Asr1 = v \ 2
    Else
        Asr1 = -(((-v) + 1) \ 2)
    End If
End Function

' exg d0-d3/d4-d7: swap the two boxes in place.
Private Sub Exg(r() As Long, s() As Long)
    Dim i As Long
    Dim t As Long

    For i = 0 To 3
        t = r(i)
        r(i) = s(i)
        s(i) = t
    Next i
End Sub

' $15b3c init_actor_group: five copies of the group template at $1586e.
Public Sub RD2Group15b3c()
    Dim a6 As Long, a0 As Long
    Dim d7 As Long

    RD2Ww GROUP_HP, &H14&
    a0 = &H1586E&
    a6 = ACTOR_BASE
    d7 = 4
    Do
        RD2Ww a6 + &H0&, 1
        RD2Ww a6 + &H2&, RD2Rw(a0)
        a0 = a0 + 2
        RD2Ww a6 + &H6&, RD2Rw(a0)
        a0 = a0 + 2
        RD2Ww a6 + &H12&, 1
        RD2Ww a6 + &H10&, 0
        RD2Wl a6 + &H1E&, RD2Rl(a0)
        a0 = a0 + 4
        RD2Ww a6 + &H22&, 0
        Call RD2Actors171bc(a6)
        RD2Ww a6 + &H22&, 0
        RD2Wl a6 + &H16&, RD2Rl(a0)
        a0 = a0 + 4
        RD2Ww a6 + &H1A&, 0
        RD2Ww a6 + &H1C&, 0
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
    RD2Ww SHOT, 0
    RD2Ww SHOT + &H10&, 0
    RD2Ww SHOT + &H12&, 1
    RD2Ww SHOT_TIMER, 0
End Sub

' $15eca group hit: flash, one hit point less (true = defeated).
Private Function Group15eca() As Long
    Dim a6 As Long
    Dim d7 As Long

    Group15eca = 0
    Call RD2Snd(&H18&, 0)
    a6 = ACTOR_BASE
    d7 = 4
    Do
        RD2Ww a6 + &H10&, 1
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
    RD2Ww GROUP_HP, W16(RD2Rw(GROUP_HP) - 1)
    If RD2Rw(GROUP_HP) = 0 Then Group15eca = 1
End Function

' $15d84 shot timer: fire at Rick.
Private Sub Group15d84()
    Dim d0 As Long, d1 As Long, d2 As Long, d3 As Long

    If RD2Rw(SHOT_TIMER) <> 0 Then
        RD2Ww SHOT_TIMER, W16(RD2Rw(SHOT_TIMER) - 1)
        Exit Sub
    End If
    Call RD2Snd(&H22&, 0)
    RD2Ww SHOT_TIMER, &H32&
    RD2Ww SHOT, 1
    RD2Ww SHOT + &HE&, &H6C&
    d0 = W16(RD2Rws(RICK_X) + &HC&)
    d1 = W16(RD2Rws(RICK_Y) + &HA&)
    d2 = W16(RD2Rws(ACTOR_BASE + &H2&) - &H1C&)
    RD2Ww SHOT + &H2&, d2
    d3 = W16(RD2Rws(ACTOR_BASE + &H6&) + &H2C&)
    RD2Ww SHOT + &H6&, d3
    d0 = W16(d0 - d2)
    d2 = d0
    d1 = W16(d1 - d3)
    d3 = d1
    Do
        If Not (d0 > 4 Or d0 < -4 Or d1 > 4 Or d1 < -4) Then Exit Do
        d0 = Asr1(d0)
        d1 = Asr1(d1)
        If d0 = 0 And d1 = 0 Then
            d0 = 4
            d1 = 4
            If d2 < 0 Then d0 = W16(-d0)
            If d3 < 0 Then d1 = W16(-d1)
            Exit Do
        End If
    Loop
    RD2Ww SHOT + &HA&, d0
    RD2Ww SHOT + &HC&, d1
End Sub

' $15e48 move the group's shot.
Private Sub Group15e48()
    Dim d0 As Long, d1 As Long

    RD2Ww SHOT_TIMER, W16(RD2Rw(SHOT_TIMER) - 1)
    If RD2Rws(SHOT_TIMER) < 0 Then RD2Ww SHOT_TIMER, 0
    d0 = W16(RD2Rws(SHOT + &H2&) + RD2Rws(SHOT + &HA&))
    RD2Ww SHOT + &H2&, d0
    d1 = W16(RD2Rws(SHOT + &H6&) + RD2Rws(SHOT + &HC&))
    RD2Ww SHOT + &H6&, d1
    d0 = W16(d0 + 4)
    If d0 < 0 Or d0 >= &H104& Then GoTo Off
    d1 = W16(d1 + 4)
    RD2Ww RD2_PX, d0
    RD2Ww RD2_PY, d1
    Call Group161fe
    If (RD2Rb(RD2_PRES) And &H2&) <> 0 Then GoTo Off
    If RD2Collide14b7a(W16(d0 - 2), W16(d1 - 2), 4, 4) = 0 Then Exit Sub
    RD2Ww RICK_HIT, &HFFFF&
Off:
    RD2Ww SHOT, 0
End Sub

' $161fe point probe (private copy of rd2_collide.c rd2_161fe).
Private Sub Group161fe()
    Dim d7 As Long
    Dim a0 As Long, a1 As Long
    Dim d0 As Long
    Dim st As Long

    d7 = 0
    a1 = RD2Collide1643e(d7)
    d0 = RD2Rb(ATTR + RD2Rb(a1))
    RD2Wb RD2_PRES, d0
    If (d0 And &H2&) <> 0 Then Exit Sub
    a0 = ACTOR_BASE
    Do
        st = RD2Rws(a0)
        If st < 0 Then Exit Sub
        If st <> 0 Then
            If (RD2Rb(a0 + &H1&) And &HC0&) = &HC0& Then
                If RD2Collide14c8c(RD2Rws(a0 + &H2&), RD2Rws(a0 + &H6&), _
                                   RD2Rws(a0 + &H26&), RD2Rws(a0 + &H28&), _
                                   RD2Rws(RD2_PX), RD2Rws(RD2_PY)) <> 0 Then
                    RD2Wb RD2_PRES, RD2Rb(RD2_PRES) Or &H2&
                    Exit Sub
                End If
            End If
        End If
        a0 = a0 + REC_SIZE
    Loop
End Sub

' $15bc0 update_actor_group.
Public Sub RD2Group15bc0()
    Dim a6 As Long, a0 As Long
    Dim d7 As Long
    Dim dx As Long, dy As Long
    Dim r(0 To 3) As Long
    Dim s(0 To 3) As Long

    If RD2Rw(GROUP_ARMED) = 0 Or RD2Rw(ACTOR_BASE) = 0 Then Exit Sub
    Call RD2Actors1726e(ACTOR_BASE, dx, dy)
    a6 = ACTOR_BASE
    d7 = 4
    Do
        RD2Ww a6 + &H2&, W16(RD2Rw(a6 + &H2&) + dx)
        RD2Ww a6 + &H6&, W16(RD2Rw(a6 + &H6&) + dy)
        Call RD2Actors171bc(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
    r(0) = RD2Rws(ACTOR_BASE + &H2&)
    r(1) = RD2Rws(ACTOR_BASE + &H6&)
    r(2) = &H1C&
    r(3) = &H3E&
    s(0) = W16(r(0) - &H14&)
    s(1) = W16(r(1) + &H18&)
    s(2) = &H14&
    s(3) = &H20&
    If RD2Collide14b7a(r(0), r(1), r(2), r(3)) <> 0 Then
        RD2Ww RICK_HIT, &HFFFF&
    Else
        Exg r, s
        If RD2Collide14b7a(r(0), r(1), r(2), r(3)) <> 0 Then RD2Ww RICK_HIT, &HFFFF&
    End If
    ' $15c38
    If RD2Collide14bee(r(0), r(1), r(2), r(3)) <> 0 Then
        RD2Ww LASER_ACTIVE, 0
        If Group15eca() <> 0 Then GoTo Defeated
    Else
        Exg r, s
        If RD2Collide14bee(r(0), r(1), r(2), r(3)) <> 0 Then
            RD2Ww LASER_ACTIVE, 0
            If Group15eca() <> 0 Then GoTo Defeated
        End If
    End If
    ' $15c6e
    r(0) = W16(r(0) - &H10&)
    r(1) = W16(r(1) - &HE&)
    r(2) = W16(r(2) + &H20&)
    r(3) = W16(r(3) + &H1D&)
    If RD2Collide14c20(r(0), r(1), r(2), r(3)) <> 0 Then
        If Group15eca() <> 0 Then GoTo Defeated
    Else
        Exg r, s
        r(0) = W16(r(0) - &H10&)
        r(1) = W16(r(1) - &HE&)
        r(2) = W16(r(2) + &H20&)
        r(3) = W16(r(3) + &H1D&)
        If RD2Collide14c20(r(0), r(1), r(2), r(3)) <> 0 Then
            If Group15eca() <> 0 Then GoTo Defeated
        End If
    End If
    ' $15cb4
    If RD2Rw(SHOT) = 0 Then
        Call Group15d84
    Else
        Call Group15e48
    End If
    Exit Sub

Defeated:                                                    ' $15cc8
    Call RD2Score17810(&H5000&)
    RD2Ww GROUP_ARMED, 0
    a0 = &H15A2C&
    a6 = ACTOR_BASE
    d7 = 4
    Do
        RD2Ww a6 + &H0&, &H11&
        RD2Wb a6 + &H2E&, &H60&
        RD2Wl a6 + &H2A&, 0
        RD2Ww a6 + &H22&, 0
        RD2Wl a6 + &H1E&, RD2Rl(a0)
        a0 = a0 + 4
        RD2Ww a6 + &H1A&, 0
        RD2Ww a6 + &H1C&, 0
        RD2Wl a6 + &H16&, RD2Rl(a0)
        a0 = a0 + 4
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
    a6 = OBJECT_BASE                                         ' object slot 0 flies off
    RD2Ww a6 + &H0&, 1
    RD2Ww a6 + &H2&, RD2Rw(ACTOR_BASE + &H2&)
    RD2Ww a6 + &H6&, RD2Rw(ACTOR_BASE + &H6&)
    RD2Ww a6 + &H3E&, &H4B&
    RD2Ww a6 + &H4E&, &HFFFF&
    RD2Ww a6 + &H12&, 0
    RD2Ww a6 + &H22&, 0
    RD2Ww a6 + &H8&, 0
    RD2Ww a6 + &HC&, &HFB00&
    RD2Ww a6 + &HA&, &HFFFE&
    Call RD2Snd(&HB&, 0)
    RD2Wl a6 + &H2A&, 0
    RD2Ww SHOT, 0
End Sub
