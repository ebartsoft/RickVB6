Attribute VB_Name = "RD2Actors"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 actors (rd2_actors.c): $14d48-$150a1, $1704c-$17115 (state only),
' $171a4-$17391, $15740-$157aa.
'
' $14998/$149f0/$14a12/$14a3c (spawn) and the $14b7a/$14bee/$14c20/$14c5a/
' $14cb4/$14d04 collision probes are not ported into their own modules yet, so
' private copies with the same RAM addresses and word wrapping live here.
' Drawing, sound and the host rd2_sys_box highlight calls are skipped.
' ---------------------------------------------------------------------------

Private Const ACTOR_BASE As Long = &H16B6A&
Private Const OBJECT_BASE As Long = &H167A2&
Private Const REC_SIZE As Long = &H58&
Private Const GROUP_ARMED As Long = &H144C2&
Private Const SCROLL As Long = &H16462&

Private Const RICK_X As Long = &H1695C&
Private Const RICK_Y As Long = &H16960&
Private Const RICK_DEAD As Long = &H12E2A&
Private Const RICK_HIT As Long = &H12E2C&
Private Const RICK_CROUCH As Long = &H12E18&

Private Const SHOT_HIT As Long = &H115DC&

Private Const LASER_ACTIVE As Long = &H16902&
Private Const LASER_X As Long = &H12EFA&
Private Const LASER_Y As Long = &H12EFC&
Private Const MELEE_TIMER As Long = &H12EF4&
Private Const MELEE_X As Long = &H12EF6&
Private Const MELEE_Y As Long = &H12EF8&
Private Const BOMB_STATE As Long = &H16B12&
Private Const BOMB_X As Long = &H16B14&
Private Const BOMB_Y As Long = &H16B18&
Private Const BOMB_BLAST As Long = &H16B5E&
Private Const EXPL_ACTIVE As Long = &H12EFE&
Private Const EXPL_X As Long = &H12F02&
Private Const EXPL_Y As Long = &H12F04&

Private Const LASER_AMMO As Long = &H176F4&
Private Const LASER_DIRTY As Long = &H176F2&
Private Const BOMB_AMMO As Long = &H17702&
Private Const BOMB_DIRTY As Long = &H17700&

Private Const DEMO_FLAG As Long = &H3EFB6&
Private Const SCORE_TMP As Long = &H17896&
Private Const SCORE_B0 As Long = &H176E4&
Private Const SCORE_B1 As Long = &H176E5&
Private Const SCORE_B2 As Long = &H176E6&
Private Const SCORE_DIRTY As Long = &H176F0&

' $171bc animation step (carry = a jump was taken).
Public Function RD2Actors171bc(ByVal a6 As Long) As Long
    Dim a0 As Long
    Dim d0 As Long
    Dim jumped As Long

    RD2Actors171bc = 0
    If RD2Rl(a6 + &H1E&) = 0 Then Exit Function
    If RD2Rw(a6 + &H22&) <> 0 Then
        RD2Ww a6 + &H22&, W16(RD2Rw(a6 + &H22&) - 1)
        Exit Function
    End If
    jumped = 0
    a0 = RD2Rl(a6 + &H1E&)
    Do
        d0 = RD2Rws(a0)
        If d0 >= 0 Then                                       ' frame
            RD2Ww a6 + &H0E&, d0
            a0 = a0 + 2
            RD2Wl a6 + &H1E&, a0
            Exit Do
        End If
        If d0 = -1 Then                                       ' jump, relative to this record
            a0 = a0 + Extw(RD2Rw(a0 + 2))
            RD2Wl a6 + &H1E&, a0
            jumped = -1
        ElseIf d0 = -3 Then                                   ' sound
            If RD2Rws(a6 + &H06&) >= &H23& And RD2Rws(a6 + &H06&) <= &H148& Then
                Call RD2Snd(RD2Rw(a0 + 2), 0)
            End If
            a0 = a0 + 4
        Else
            RD2Ww a6 + &H22&, W16(RD2Rw(a0 + 2) - 1)          ' show frame for n calls
            RD2Ww a6 + &H0E&, RD2Rw(a0 + 4)
            a0 = a0 + 6
            RD2Wl a6 + &H1E&, a0
            Exit Do
        End If
    Loop
    If jumped <> 0 Then RD2Actors171bc = 1
End Function

' $172fa movement step: dx, dy (sign-extended), carry = a jump was taken.
Public Function RD2Actors172fa(ByVal a6 As Long, ByRef dx As Long, ByRef dy As Long) As Long
    Dim a0 As Long

    RD2Actors172fa = 0
    dx = 0
    dy = 0
    If RD2Rl(a6 + &H16&) = 0 Then Exit Function
    a0 = RD2Rl(a6 + &H16&)
    If RD2Rw(a6 + &H1A&) = 0 Then
        Do
            If RD2Rw(a0) = 0 Then                             ' jump, relative to this record
                a0 = a0 + Extw(RD2Rw(a0 + 2))
                RD2Wl a6 + &H16&, a0
                RD2Actors172fa = 1
                Exit Function
            End If
            If RD2Rw(a0) <> &HFFFF& Then Exit Do
            If RD2Rws(a6 + &H06&) >= &H23& And RD2Rws(a6 + &H06&) <= &H148& Then
                Call RD2Snd(RD2Rw(a0 + 2), 0)
            End If
            a0 = a0 + 4
        Loop
        RD2Ww a6 + &H1A&, RD2Rw(a0)
    End If
    dx = Extb(RD2Rb(a0 + 2))
    dy = Extb(RD2Rb(a0 + 3))
    RD2Ww a6 + &H1A&, W16(RD2Rw(a6 + &H1A&) - 1)
    If RD2Rw(a6 + &H1A&) = 0 Then a0 = a0 + 4
    RD2Wl a6 + &H16&, a0
End Function

' $1726e group/scene movement step: jump taken eagerly with this step's dx/dy.
Public Function RD2Actors1726e(ByVal a6 As Long, ByRef dx As Long, ByRef dy As Long) As Long
    Dim a0 As Long

    RD2Actors1726e = 0
    dx = 0
    dy = 0
    If RD2Rl(a6 + &H16&) = 0 Then Exit Function
    a0 = RD2Rl(a6 + &H16&)
    Do
        If RD2Rw(a6 + &H1A&) <> 0 Then Exit Do
        If RD2Rws(a0) >= 0 Then
            RD2Ww a6 + &H1A&, RD2Rw(a0)
            Exit Do
        End If
        If RD2Rws(a6 + &H06&) >= &H23& And RD2Rws(a6 + &H06&) <= &H148& Then
            Call RD2Snd(RD2Rw(a0 + 2), 0)
        End If
        a0 = a0 + 4
    Loop
    dx = Extb(RD2Rb(a0 + 2))
    dy = Extb(RD2Rb(a0 + 3))
    RD2Ww a6 + &H1A&, W16(RD2Rw(a6 + &H1A&) - 1)
    If RD2Rw(a6 + &H1A&) <> 0 Then
        RD2Wl a6 + &H16&, a0
        Exit Function
    End If
    a0 = a0 + 4
    If RD2Rw(a0) <> 0 Then
        RD2Wl a6 + &H16&, a0
        Exit Function
    End If
    a0 = a0 + Extw(RD2Rw(a0 + 2))
    RD2Wl a6 + &H16&, a0
    RD2Actors1726e = 1
End Function

' $1704c clear every record from a6 until a negative +0 word.
Public Sub RD2Actors1704c(ByVal a6 As Long)
    Do While RD2Rws(a6) >= 0
        RD2Ww a6 + &H00&, 0
        RD2Wl a6 + &H16&, 0
        RD2Ww a6 + &H1A&, 0
        RD2Ww a6 + &H1C&, 0
        RD2Wl a6 + &H1E&, 0
        RD2Ww a6 + &H22&, 0
        RD2Ww a6 + &H10&, 0
        a6 = a6 + REC_SIZE
    Loop
End Sub

' $171a4 y += d0 for every live record of the chain.
Public Sub RD2Actors171a4(ByVal d0 As Long)
    Dim a6 As Long
    Dim st As Long

    a6 = OBJECT_BASE
    Do
        st = RD2Rws(a6)
        If st < 0 Then Exit Sub
        If st <> 0 Then RD2Ww a6 + &H06&, W16(RD2Rw(a6 + &H06&) + d0)
        a6 = a6 + REC_SIZE
    Loop
End Sub

' $15740 objects inside the box are marked hit.
Private Sub Act15740(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long)
    Dim a2 As Long
    Dim d7 As Long

    a2 = OBJECT_BASE
    d7 = 3
    Do
        If RD2Rw(a2) <> 0 Then
            If RD2Rw(a2 + &H4E&) = 0 Then
                If RD2Rw(a2 + &H4C&) = 0 Then
                    If Act14cb4(d0, d1, d2, d3, a2) <> 0 Then
                        RD2Ww a2 + &H4C&, &HFFFF&
                    End If
                End If
            End If
        End If
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a2 = a2 + REC_SIZE
    Loop
End Sub

' $15776 a falling bomb inside the box explodes.
Private Sub Act15776(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long)
    If RD2Rw(BOMB_STATE) <> 1 Then Exit Sub
    If RD2Collide161ce(d0, d1, d2, d3, W16(RD2Rws(BOMB_X) + 8), RD2Rws(BOMB_Y), 8, &H10&) <> 0 Then
        RD2Ww BOMB_BLAST, &HFFFF&
    End If
End Sub

' $14ed4 swap in the alternate profile.
Private Sub ActSwapProfile(ByVal a6 As Long)
    Dim f As Long
    Dim t As Long

    f = RD2Rb(a6 + &H01&)
    RD2Wb a6 + &H01&, RD2Rb(a6 + &H30&)
    RD2Wb a6 + &H30&, f
    t = RD2Rl(a6 + &H16&)
    RD2Wl a6 + &H16&, RD2Rl(a6 + &H32&)
    RD2Wl a6 + &H32&, t
    t = RD2Rl(a6 + &H1E&)
    RD2Wl a6 + &H1E&, RD2Rl(a6 + &H36&)
    RD2Wl a6 + &H36&, t
    RD2Ww a6 + &H1A&, 0
    RD2Ww a6 + &H22&, 0
End Sub

' $14f24 static actors (modes $20/$28/$2c).
Private Sub ActUpdateStatic(ByVal a6 As Long)
    Dim d0 As Long
    Dim d1 As Long
    Dim d2 As Long
    Dim d3 As Long
    Dim mode As Long

    If RD2Rw(a6 + &H4E&) <> 0 Then GoTo LblDying
    If RD2Actors14998(a6) <> 0 Then
        Call RD2Actors149f0(a6)
        Exit Sub
    End If
    Call RD2Actors171bc(a6)
    d0 = RD2Rws(a6 + &H02&)
    d1 = RD2Rws(a6 + &H06&)
    d2 = &H18&
    d3 = &H15&
    If Act14b7a(d0, d1, d2, d3) <> 0 Then                       ' $14f90: touched by Rick
        mode = RD2Rb(a6 + &H01&) And &H3C&
        If mode = &H20& Then
            Call Act17810(&H500&)
            Call RD2Snd(&H15&, 0)
            RD2Ww a6 + &H4E&, &HFFFF&
            RD2Ww a6 + &H12&, 0
            RD2Wl a6 + &H1E&, &H14696&
            RD2Ww a6 + &H22&, 0
            GoTo LblDying
        End If
        If mode = &H28& Then
            RD2Ww LASER_AMMO, 6                               ' laser ammo
            RD2Ww LASER_DIRTY, &HFFFF&
        Else
            RD2Ww BOMB_AMMO, 6                                ' bombs
            RD2Ww BOMB_DIRTY, &HFFFF&
        End If
        Call RD2Snd(&H14&, 0)
        Call RD2Actors14a12(a6)
        Exit Sub
    End If
    If (RD2Rb(a6 + &H01&) And &H3C&) = &H20& Then Exit Sub
    If Act14bee(d0, d1, d2, d3) <> 0 Then
        RD2Ww SHOT_HIT, &HFFFF&
        GoTo LblDestroyed
    End If
    If Act14c5a(d0, d1, d2, d3) <> 0 Then GoTo LblDestroyed
    d0 = W16(d0 - &H10&)
    d1 = W16(d1 - &H0E&)
    d2 = W16(d2 + &H20&)
    d3 = W16(d3 + &H1D&)
    If Act14c20(d0, d1, d2, d3) <> 0 Then GoTo LblDestroyed
    Exit Sub

LblDestroyed:                                                    ' $15028
    Call RD2Snd(&H13&, 0)
    RD2Ww a6 + &H4E&, &HFFFF&
    RD2Wb a6 + &H01&, RD2Rb(a6 + &H01&) Or &H40&
    RD2Wl a6 + &H1E&, &H12ED6&
    RD2Ww a6 + &H22&, 0

LblDying:                                                        ' $15054
    If RD2Actors14998(a6) <> 0 Then
        Call RD2Actors14a12(a6)
        Exit Sub
    End If
    If RD2Actors171bc(a6) <> 0 Then
        Call RD2Actors14a12(a6)
        Exit Sub
    End If
    If (RD2Rb(a6 + &H01&) And &H3C&) = &H20& Then
        RD2Ww a6 + &H06&, W16(RD2Rw(a6 + &H06&) - 2)
        Exit Sub
    End If
    If Act14b7a(RD2Rws(a6 + &H02&), RD2Rws(a6 + &H06&), &H18&, &H15&) <> 0 Then
        RD2Ww RICK_HIT, &HFFFF&
    End If
End Sub

' $14d70 update_actor_ai.
Private Sub ActUpdateAI(ByVal a6 As Long)
    Dim d0 As Long
    Dim d1 As Long
    Dim d2 As Long
    Dim d3 As Long
    Dim m As Long

    m = RD2Rb(a6 + &H01&) And &H3C&
    If m = &H20& Or m = &H28& Or m = &H2C& Then
        Call ActUpdateStatic(a6)
        Exit Sub
    End If
    If ActFTst(a6, 1) <> 0 Then                                 ' frozen
        d0 = RD2Rws(a6 + &H02&)
        d1 = RD2Rws(a6 + &H06&)
    Else
        Do
            If RD2Actors172fa(a6, d0, d1) = 0 Then Exit Do     ' $14da4: a jump was taken
            If ActSTst(a6, 5) <> 0 Then
                Call RD2Actors14a12(a6)
                Exit Sub
            End If
            If ActSTst(a6, 4) <> 0 Then
                If ActSTst(a6, 3) <> 0 Then
                    Call ActSClr(a6, 3)
                Else
                    Call ActSClr(a6, 4)
                End If
                If (RD2Rb(a6 + &H01&) And &H1C&) = &H14& Then Call ActSSet(a6, 5)
                Call ActSwapProfile(a6)
                Exit Sub
            End If
        Loop
        RD2Ww a6 + &H3A&, W16(d0)
        RD2Ww a6 + &H3C&, W16(d1)
        d0 = W16(d0 + RD2Rws(a6 + &H02&))
        d1 = W16(d1 + RD2Rws(a6 + &H06&))
        RD2Ww a6 + &H02&, W16(d0)
        RD2Ww a6 + &H06&, W16(d1)
        If RD2Actors14998(a6) <> 0 Then
            Call RD2Actors149f0(a6)
            Exit Sub
        End If
        Call RD2Actors171bc(a6)
    End If

    ' $14e10: contact with Rick
    If RD2Rw(RICK_DEAD) = 0 Then
        If ActFTst(a6, 6) <> 0 Then
            If RD2Rw(a6 + &H0E&) <> &HFE& Then
                d2 = RD2Rws(a6 + &H26&)
                d3 = RD2Rws(a6 + &H28&)
                If ActFTst(a6, 7) <> 0 Then Call Act15776(d0, d1, d2, d3)
                Call Act15740(d0, d1, d2, d3)
                If Act14b7a(d0, d1, d2, d3) <> 0 Then RD2Ww RICK_HIT, &HFFFF&
            End If
        End If
    End If

    ' $14e56: own trigger boxes
    If ActSTst(a6, 6) <> 0 Then Exit Sub
    If ActSTst(a6, 4) <> 0 Then
        If ActFTst(a6, 5) <> 0 Then Exit Sub
    End If
    If RD2Actors14a3c(RD2Rl(a6 + &H2A&), a6) = 0 Then
        If (RD2Rb(a6 + &H01&) And &H1C&) = &H1C& Then Call RD2Actors14a12(a6)
        Exit Sub
    End If
    m = RD2Rb(a6 + &H01&) And &H1C&
    If m = 0 Then
        RD2Wb a6 + &H01&, RD2Rb(a6 + &H01&) Xor &H02&
        Exit Sub
    End If
    If m = &H1C& Then Exit Sub
    If m = &H0C& Then
        Call RD2Actors14a12(a6)
        Exit Sub
    End If
    If (m And &H08&) <> 0 Then
        Call ActSSet(a6, 6)
        If (m And &H10&) <> 0 Then Call ActSSet(a6, 5)
        Call ActSwapProfile(a6)
        Exit Sub
    End If
    Call ActSSet(a6, 4)
    If ActFTst(a6, 5) <> 0 Then Call ActSSet(a6, 3)
End Sub

' $14d48 update actors.
Public Sub RD2Actors14d48()
    Dim a6 As Long
    Dim d7 As Long

    If RD2Rw(GROUP_ARMED) <> 0 Then Exit Sub
    a6 = ACTOR_BASE
    d7 = 5
    Do
        If RD2Rw(a6) <> 0 Then Call ActUpdateAI(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
End Sub

' $14998 off-screen test (carry).
Public Function RD2Actors14998(ByVal a6 As Long) As Long
    Dim d0 As Long

    RD2Actors14998 = 0
    d0 = RD2Rws(a6 + &H06&)
    If d0 < 0 Then
        RD2Actors14998 = 1
        Exit Function
    End If
    If d0 >= &H128& Then
        RD2Actors14998 = 1
        Exit Function
    End If
    d0 = RD2Rws(a6 + &H02&)
    If d0 < 0 Then
        RD2Actors14998 = 1
        Exit Function
    End If
    If d0 > &HE8& Then RD2Actors14998 = 1
End Function

' $149f0 despawn (forced).
Public Sub RD2Actors149f0(ByVal a6 As Long)
    Dim a0 As Long

    If RD2Rw(a6) = 0 Then Exit Sub
    RD2Ww a6, 0
    a0 = RD2Rl(a6 + &H2A&)
    If a0 <> 0 Then RD2Wb a0, RD2Rb(a0) And &H7F&
End Sub

' $14a12 despawn: the record's spawned bit is cleared only if its b3 bit 6 is clear.
Public Sub RD2Actors14a12(ByVal a6 As Long)
    Dim a0 As Long

    If RD2Rw(a6) = 0 Then Exit Sub
    RD2Ww a6, 0
    a0 = RD2Rl(a6 + &H2A&)
    If a0 <> 0 Then
        If (RD2Rb(a0 + 3) And &H40&) = 0 Then RD2Wb a0, RD2Rb(a0) And &H7F&
    End If
End Sub

' $149c2 despawn the 4 objects and the 6 actors.
Public Sub RD2Actors149c2()
    Dim a6 As Long
    Dim d7 As Long

    a6 = OBJECT_BASE
    d7 = 3
    Do
        Call RD2Actors149f0(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
    a6 = ACTOR_BASE
    d7 = 5
    Do
        Call RD2Actors149f0(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
End Sub

' $14a3c dispatch_spawn_record: trigger boxes of record a0; a6 = calling record or 0.
Public Function RD2Actors14a3c(ByVal a0 As Long, ByVal a6 As Long) As Long
    Dim a1 As Long
    Dim d0 As Long
    Dim d1 As Long
    Dim d2 As Long
    Dim d3 As Long
    Dim d7 As Long
    Dim m As Long

    RD2Actors14a3c = 0
    d7 = RD2Rb(a0 + 3) And 3
    If d7 = 0 Then Exit Function
    d7 = d7 - 1
    a1 = a0 + 4
LblRecLoop:
    d3 = W16(((RD2Rb(a1 + 2) \ 16) + 1) * 8)
    d1 = W16((RD2Rb(a1 + 1) * 8) - (RD2Rw(SCROLL) And &HFFF8&))
    If d1 < 0 Then                                             ' bpl
        d3 = W16(d3 + d1)
        If d3 < 0 Then GoTo LblClearRec                        ' bmi
        d1 = 0
    End If
    d2 = W16(((RD2Rb(a1 + 2) And &H0F&) + 1) * 8)
    d0 = RD2Rb(a1)
    m = RD2Rb(a1 + 3)
    ' rd2_sys_box(RD2_BOX_TRIGGER, d0, d1, d2, d3) skipped (host highlight cheat)
    If (m And &H01&) <> 0 Then
        If Act14b7a(d0, d1, d2, d3) <> 0 Then GoTo LblHitRec
    End If
    If (m And &H02&) <> 0 Then
        If Act14bee(d0, d1, d2, d3) <> 0 Then
            RD2Ww SHOT_HIT, &HFFFF&
            GoTo LblHitRec
        End If
    End If
    If (m And &H04&) <> 0 Then
        If Act14c20(d0, d1, d2, d3) <> 0 Then GoTo LblHitRec
    End If
    If (m And &H08&) <> 0 Then
        If Act14c5a(d0, d1, d2, d3) <> 0 Then GoTo LblHitRec
    End If
    If (m And &H10&) <> 0 Then
        If ActScanObjects(d0, d1, d2, d3, a6) <> 0 Then GoTo LblHitRec
    End If
    If (RD2Rb(a1 + 3) And &H20&) <> 0 Then
        If ActScanActors(d0, d1, d2, d3, a6) <> 0 Then GoTo LblHitRec
    End If
LblClearRec:                                                    ' $14b28
    RD2Wb a1 + 3, RD2Rb(a1 + 3) And &H7F&
LblNextRec:                                                     ' $14b2e
    a1 = a1 + 4
    d7 = d7 - 1
    If d7 = -1 Then Exit Function
    GoTo LblRecLoop
LblHitRec:                                                      ' $14b40
    If (RD2Rb(a1 + 3) And &H80&) <> 0 Then GoTo LblNextRec
    If (RD2Rb(a1 + 3) And &H40&) <> 0 Then
        RD2Actors14a3c = 1
        Exit Function
    End If
    RD2Wb a1 + 3, RD2Rb(a1 + 3) Or &H80&
    If (RD2Rb(a1 + 3) And &H08&) <> 0 Then
        Call RD2Snd(&H17&, 0)
    End If
    RD2Actors14a3c = 1
End Function

' $14b7a check_box_vs_player.
Private Function Act14b7a(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Dim d7 As Long

    Act14b7a = 0
    ' rd2_sys_box(RD2_BOX_HURT, ...) skipped (host highlight cheat)
    If RD2Rw(RICK_DEAD) <> 0 Then Exit Function
    d7 = W16(RD2Rws(RICK_X) + &H14&)
    If d0 >= d7 Then Exit Function
    d7 = W16(d7 - &H10&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(RICK_Y) + &H15&)
    If d1 >= d7 Then Exit Function
    If RD2Rw(RICK_CROUCH) = 0 Then
        d7 = RD2Rws(RICK_Y)
        If W16(d1 + d3) <= d7 Then Exit Function
        Act14b7a = 1
        Exit Function
    End If
    d7 = W16(d7 - &H10&)
    If W16(d1 + d3) < d7 Then Exit Function                 ' blt: inclusive
    Act14b7a = 1
End Function

' $14bee laser shot front point.
Private Function Act14bee(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Act14bee = 0
    If RD2Rw(LASER_ACTIVE) = 0 Then Exit Function
    Act14bee = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(LASER_X), RD2Rws(LASER_Y))
End Function

' $14c20 bomb explosion point.
Private Function Act14c20(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Act14c20 = 0
    If RD2Rw(BOMB_STATE) = 0 Then Exit Function
    If RD2Rw(EXPL_ACTIVE) = 0 Then Exit Function
    Act14c20 = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(EXPL_X), RD2Rws(EXPL_Y))
End Function

' $14c5a melee point.
Private Function Act14c5a(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Act14c5a = 0
    If RD2Rw(MELEE_TIMER) = 0 Then Exit Function
    Act14c5a = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(MELEE_X), RD2Rws(MELEE_Y))
End Function

' $14cb4 box vs object record a2 (fixed 16x21).
Private Function Act14cb4(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                          ByVal a2 As Long) As Long
    Dim d7 As Long

    Act14cb4 = 0
    If RD2Rw(a2 + &H4E&) <> 0 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H02&) + &H14&)
    If d0 >= d7 Then Exit Function
    d7 = W16(d7 - &H10&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H06&) + &H15&)
    If d1 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H06&)
    If W16(d1 + d3) <= d7 Then Exit Function
    Act14cb4 = 1
End Function

' $14d04 box vs actor record a2 (its own size).
Private Function Act14d04(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                          ByVal a2 As Long) As Long
    Dim d7 As Long

    Act14d04 = 0
    d7 = W16(RD2Rws(a2 + &H02&) + RD2Rws(a2 + &H26&))
    If d0 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H02&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H06&) + RD2Rws(a2 + &H28&))
    If d1 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H06&)
    If W16(d1 + d3) <= d7 Then Exit Function
    Act14d04 = 1
End Function

' Object scan of $14a3c.
Private Function ActScanObjects(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                                ByVal a6 As Long) As Long
    Dim a2 As Long
    Dim d6 As Long

    ActScanObjects = 0
    a2 = OBJECT_BASE
    d6 = 3
    Do
        If RD2Rw(a2) <> 0 Then
            If a2 <> a6 Then
                If Act14cb4(d0, d1, d2, d3, a2) <> 0 Then
                    ActScanObjects = 1
                    Exit Function
                End If
            End If
        End If
        d6 = d6 - 1
        If d6 = -1 Then Exit Do
        a2 = a2 + REC_SIZE
    Loop
End Function

' Actor scan of $14a3c.
Private Function ActScanActors(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                               ByVal a6 As Long) As Long
    Dim a2 As Long
    Dim d6 As Long

    ActScanActors = 0
    a2 = ACTOR_BASE
    d6 = 5
    Do
        If RD2Rw(a2) <> 0 Then
            If a2 <> a6 Then
                If Act14d04(d0, d1, d2, d3, a2) <> 0 Then
                    ActScanActors = 1
                    Exit Function
                End If
            End If
        End If
        d6 = d6 - 1
        If d6 = -1 Then Exit Do
        a2 = a2 + REC_SIZE
    Loop
End Function

' $17810 add score, d0 = BCD long (low 3 bytes added).
Private Sub Act17810(ByVal d0 As Long)
    Dim x As Long
    Dim b As Long

    If RD2Rw(DEMO_FLAG) = 0 Then
        RD2Wl SCORE_TMP, d0
        x = 0
        RD2Wb SCORE_B2, ActAbcd(RD2Rb(SCORE_B2), RD2Rb(SCORE_TMP + 3), x)
        RD2Wb SCORE_B1, ActAbcd(RD2Rb(SCORE_B1), RD2Rb(SCORE_TMP + 2), x)
        RD2Wb SCORE_B0, ActAbcd(RD2Rb(SCORE_B0), RD2Rb(SCORE_TMP + 1), x)
        b = RD2Rb(SCORE_B2)
        RD2Wb SCORE_B0 + 9, b And &H0F&
        RD2Wb SCORE_B0 + 8, b \ 16
        b = RD2Rb(SCORE_B1)
        RD2Wb SCORE_B0 + 7, b And &H0F&
        RD2Wb SCORE_B0 + 6, b \ 16
        b = RD2Rb(SCORE_B0)
        RD2Wb SCORE_B0 + 5, b And &H0F&
        RD2Wb SCORE_B0 + 4, b \ 16
    End If
    RD2Ww SCORE_DIRTY, &HFFFF&
End Sub

' Packed-BCD add with the X flag.
Private Function ActAbcd(ByVal dst As Long, ByVal src As Long, ByRef x As Long) As Long
    Dim lo As Long
    Dim hi As Long

    lo = (dst And &H0F&) + (src And &H0F&) + x
    hi = (dst \ 16) + (src \ 16)
    If lo > 9 Then
        lo = lo - 10
        hi = hi + 1
    End If
    x = 0
    If hi > 9 Then
        x = 1
        hi = hi - 10
    End If
    ActAbcd = ((hi * 16) + lo) And &HFF&
End Function

' S_SET(a6,b): set status bit b at +$2e.
Private Sub ActSSet(ByVal a6 As Long, ByVal b As Long)
    RD2Wb a6 + &H2E&, RD2Rb(a6 + &H2E&) Or CLng(2 ^ b)
End Sub

' S_CLR(a6,b): clear status bit b at +$2e.
Private Sub ActSClr(ByVal a6 As Long, ByVal b As Long)
    RD2Wb a6 + &H2E&, RD2Rb(a6 + &H2E&) And ((&HFF& Xor CLng(2 ^ b)))
End Sub

' S_TST(a6,b): status bit b at +$2e.
Private Function ActSTst(ByVal a6 As Long, ByVal b As Long) As Long
    If (RD2Rb(a6 + &H2E&) And CLng(2 ^ b)) <> 0 Then ActSTst = 1 Else ActSTst = 0
End Function

' F_TST(a6,b): flag bit b at +$01.
Private Function ActFTst(ByVal a6 As Long, ByVal b As Long) As Long
    If (RD2Rb(a6 + &H01&) And CLng(2 ^ b)) <> 0 Then ActFTst = 1 Else ActFTst = 0
End Function

' 16-bit wrap, signed result like the C W() macro.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' Explicit signed-word conversion.
Private Function S16(ByVal v As Long) As Long
    S16 = W16(v)
End Function

' Signed byte extension.
Private Function Extb(ByVal v As Long) As Long
    v = v And &HFF&
    If v >= &H80& Then Extb = v - &H100& Else Extb = v
End Function

' Signed word extension.
Private Function Extw(ByVal v As Long) As Long
    Extw = W16(v)
End Function
