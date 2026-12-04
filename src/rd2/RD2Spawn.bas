Attribute VB_Name = "RD2Spawn"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 spawn machinery (rd2_spawn.c, $14542-$14b79) plus the box tests it
' dispatches to ($14b7a/$14bee/$14c20/$14c5a/$14cb4/$14d04 from rd2_collide.c)
' and the $1570e object helper from rd2_objects.c.
'
' Spawn and box records are read and written in the level image in RAM at
' $53400. Actor records start at $16b6a (6 slots), object records at $167a2
' (4 slots), both $58 bytes apart and terminated by a negative state word.
' Word arithmetic wraps to 16 bits (W16) and signed comparisons use RD2Rws,
' matching the bxx tests of the 68000 code.
'
' Skipped: sound ($1a6aa) and the rd2_sys_box debug-highlight calls.
' $171bc/$15b3c are provided by RD2Actors/RD2Group; $157be/$157f4 and $17810
' by RD2Score.
'
' $14542 also exists in RD2Level as the private RD2Level14542 (duplicate, kept
' so the level-start path does not depend on this module yet).
' ---------------------------------------------------------------------------

Private Const SCROLL As Long = &H16462&
Private Const SPAWNTAB As Long = &H144C4&
Private Const SPAWNPTR As Long = &H144C8&
Private Const FORCED As Long = &H14592&
Private Const GROUP As Long = &H144C2&

Private Const OBJ_BASE As Long = &H167A2&
Private Const ACT_BASE As Long = &H16B6A&

' RD2_SHOT_HIT (word) from rd2_game.h.
Private Const SHOT_HIT As Long = &H115DC&

' 16-bit wrap, signed result like the C W() macro.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' record length: 4 + 4 * (b3 & 3) (andi.b #3 ; lsl.b #2 ; adda.w ; lea 4)
Private Function NextRec(ByVal a0 As Long) As Long
    NextRec = a0 + ((RD2Rb(a0 + 3) And 3) * 4) + 4
End Function

' $14542: seek the spawn table to the first record at or below the scroll.
' Duplicate of RD2Level.RD2Level14542 (see header).
Public Sub RD2Spawn14542()
    Dim a0 As Long

    a0 = RD2Rl(SPAWNTAB)
    If a0 <> 0 Then
        Do While RD2Rb(a0) <> 0
            If W16(RD2Rb(a0 + 1) * 8) >= RD2Rws(SCROLL) Then Exit Do
            a0 = NextRec(a0)
        Loop
    End If
    RD2Wl SPAWNPTR, a0
End Sub

' $14594 scan_enemy_spawn_list
Public Sub RD2Spawn14594()
    Dim a0 As Long
    Dim d7 As Long, d1 As Long
    Dim b0 As Long

    If RD2Rw(GROUP) <> 0 Then
        If RD2Rw(ACT_BASE) = 0 Then Call RD2Group15b3c
        Exit Sub
    End If
    a0 = RD2Rl(SPAWNPTR)
    If a0 = 0 Then Exit Sub
    d7 = W16(RD2Rws(SCROLL) + &H128&)
    Do
        b0 = RD2Rb(a0)
        If b0 = 0 Then Exit Sub
        d1 = W16(RD2Rb(a0 + 1) * 8)
        If d1 >= d7 Then Exit Sub
        If (b0 And &H80&) = 0 Then
            If (RD2Rb(a0 + 2) And &H80&) <> 0 Then       ' actor record
                If RD2Rw(FORCED) = 0 Then
                    d1 = W16(d1 - RD2Rws(SCROLL))
                    If d1 < &H28& Or d1 >= &H110& Then
                        Call RD2Spawn14636(a0)
                    End If
                Else
                    Call RD2Spawn14636(a0)
                End If
            ElseIf RD2Spawn14a3c(a0, 0) <> 0 Then
                Call RD2Spawn14636(a0)
            End If
        End If
        a0 = NextRec(a0)
    Loop
End Sub

' $14636 spawn dispatch
Private Sub RD2Spawn14636(ByVal a0 As Long)
    Dim d0 As Long

    d0 = RD2Rb(a0)
    If d0 = &H78& Then
        Call RD2Score157be(a0)
    ElseIf d0 = &H7C& Then
        Call RD2Score157f4(a0)
    ElseIf W16(d0) < 1 Then
        ' nothing
    ElseIf W16(d0) <= &H74& Then
        Call RD2Spawn146a0(a0)
    Else
        Call RD2Spawn14862(a0)
    End If
End Sub

' $146a0 monster constructor, a0 = spawn record
Private Sub RD2Spawn146a0(ByVal a0 As Long)
    Dim a6 As Long, a1 As Long
    Dim d0 As Long
    Dim d1 As Long
    Dim md As Long

    ' d0.w on entry = b0 (moveq #0 ; move.b (a0) in $14636); $14962 preserves d0.
    d0 = RD2Rb(a0)
    If RD2Spawn14962(a6) = 0 Then Exit Sub
    RD2Wb a6 + &H2E&, 0
    RD2Wl a6 + &H2A&, a0
    md = RD2Rb(a0 + 3) And &H3C&
    ' move.b (3,a0),d0 ; andi.b #$3c -- high byte of d0 is zero here
    d0 = md
    If md = &H20& Then                                  ' $14820
        RD2Wl a6 + &H1E&, &H1466E&
        If RD2Rw(&H1239C&) = 4 Then RD2Wl a6 + &H1E&, &H1468A&
        RD2Ww a6 + &HE&, &H40&
        GoTo StaticRec
    End If
    If md = &H28& Then                                  ' $14800
        RD2Wl a6 + &H1E&, 0
        RD2Ww a6 + &HE&, &H27&
        GoTo StaticRec
    End If
    If md = &H2C& Then                                  ' $14810
        RD2Wl a6 + &H1E&, 0
        RD2Ww a6 + &HE&, &H28&
        GoTo StaticRec
    End If

    ' moveq #0 ; andi.b ; subi.b #1
    d0 = ((RD2Rb(a0) And &H7F&) - 1) And &HFF&
    d0 = (d0 * 2) And &HFFFF&                           ' lsl.w #1
    a1 = &H53400& + RD2Extw(d0)                         ' adda.w
    a1 = a1 + RD2Extw(RD2Rw(a1))                        ' adda.w (a1),a1
    RD2Ww a6 + &H26&, RD2Rb(a1)
    RD2Ww a6 + &H28&, RD2Rb(a1 + 1)
    d1 = RD2Rb(a1 + 2) And &HC0&
    md = RD2Rb(a0 + 3) And &H3C&
    If md = &H10& Then
        RD2Wb a6 + &H2E&, &H60
        If (RD2Rb(a0 + 3) And &H40&) <> 0 Then RD2Wl a6 + &H2A&, 0
    End If
    md = md Or 1 Or d1
    RD2Wb a6 + &H1&, md
    RD2Wb a6 + &H30&, (md And &H3F&) Or ((RD2Rb(a1 + 2) * 4) And &HFF&)
    RD2Wl a6 + &H16&, a1 + RD2Extw(RD2Rw(a1 + 4))
    RD2Ww a6 + &H1A&, 0
    RD2Wl a6 + &H1E&, a1 + RD2Extw(RD2Rw(a1 + 6))
    RD2Ww a6 + &H22&, 0
    Call RD2Actors171bc(a6)
    ' d0 kept by $171bc
    RD2Wl a6 + &H1E&, a1 + RD2Extw(RD2Rw(a1 + 6))
    RD2Ww a6 + &H22&, 0
    RD2Wl a6 + &H32&, a1 + RD2Extw(RD2Rw(a1 + 8))
    RD2Wl a6 + &H36&, a1 + RD2Extw(RD2Rw(a1 + 10))
    GoTo CommonRec

StaticRec:                                              ' $14840
    RD2Ww a6 + &H22&, 0
    RD2Ww a6 + &H0&, d0
    RD2Ww a6 + &H4E&, 0

CommonRec:                                              ' $14796
    d0 = ((RD2Rb(a0 + 2) And &H1F&) * 8) And &HFFFF&
    If (RD2Rb(a0 + 2) And &H20&) <> 0 Then d0 = (d0 + 4) And &HFFFF&
    RD2Ww a6 + &H2&, d0
    d0 = (RD2Rb(a0 + 1) * 8) And &HFFFF&
    d0 = (d0 - (RD2Rw(SCROLL) And &HFFF8&)) And &HFFFF&   ' andi.b #$f8,d1 ; sub.w
    If (RD2Rb(a0 + 2) And &H40&) <> 0 Then d0 = (d0 + 3) And &HFFFF&
    RD2Ww a6 + &H6&, d0
    RD2Ww a6 + &H10&, 0
    RD2Ww a6 + &H14&, 0
    RD2Ww a6 + &H12&, 0
    If (RD2Rb(a0 + 3) And &H80&) <> 0 Then RD2Ww a6 + &H12&, &HFFFF&
    RD2Wb a0, RD2Rb(a0) Or &H80&
End Sub

' $14862 object constructor
Private Sub RD2Spawn14862(ByVal a0 As Long)
    Dim a6 As Long, a1 As Long
    Dim d0 As Long
    Dim d1 As Long
    Dim b As Long

    If RD2Spawn14970(a6) = 0 Then Exit Sub
    RD2Ww a6 + &H4C&, 0
    RD2Ww a6 + &H4E&, 0
    d0 = RD2Rb(a0)
    d1 = d0
    d0 = d0 And &H3&
    RD2Ww a6 + &H0&, d0
    d1 = (((d1 And &HC&) - 4) And &HFF&) \ 2            ' andi.b ; subi.b ; lsr.b
    a1 = &H14854& + d1                                  ' adda.w, d1.w < $80
    RD2Ww a6 + &HE&, RD2Rw(a1)
    RD2Ww a6 + &H3E&, RD2Rw(a1)
    If d0 = 1 Then
        b = (((RD2Rb(a0 + 3) And &H3C&) * 2) + 8) And &HFF&   ' byte arithmetic
        RD2Ww a6 + &H54&, b
        RD2Ww a6 + &H52&, 0
    End If
    RD2Ww a6 + &H8&, 0
    RD2Ww a6 + &HC&, &H100&
    RD2Ww a6 + &HA&, 2
    RD2Ww a6 + &H42&, 0
    RD2Ww a6 + &H44&, 0
    RD2Ww a6 + &H46&, 0
    RD2Ww a6 + &H48&, 0
    RD2Ww a6 + &H50&, 0
    RD2Ww a6 + &H4A&, 0
    RD2Ww a6 + &H56&, 0
    d0 = ((RD2Rb(a0 + 2) And &H1F&) * 8) And &HFFFF&
    If (RD2Rb(a0 + 2) And &H20&) <> 0 Then d0 = (d0 + 4) And &HFFFF&
    RD2Ww a6 + &H2&, d0
    d0 = (RD2Rb(a0 + 1) * 8) And &HFFFF&
    d0 = (d0 - (RD2Rw(SCROLL) And &HFFF8&)) And &HFFFF&
    d0 = (d0 + 3) And &HFFFF&
    RD2Ww a6 + &H6&, d0
    RD2Ww a6 + &H10&, 0
    RD2Ww a6 + &H14&, 0
    RD2Ww a6 + &H12&, 0
    If (RD2Rb(a0 + 3) And &H80&) <> 0 Then RD2Ww a6 + &H12&, &HFFFF&
    RD2Wl a6 + &H2A&, a0
    RD2Wb a0, RD2Rb(a0) Or &H80&
End Sub

' $14962 first free slot of the actor table (carry = found)
Public Function RD2Spawn14962(ByRef a6 As Long) As Long
    Dim d0 As Long
    Dim st As Long

    a6 = ACT_BASE
    d0 = 5
    Do
        st = RD2Rws(a6)
        If st < 0 Then Exit Function
        If st = 0 Then
            RD2Spawn14962 = 1
            Exit Function
        End If
        a6 = a6 + &H58&
        d0 = d0 - 1
        If d0 = -1 Then Exit Function
    Loop
End Function

' $14970 first free slot of the object table (carry = found)
Public Function RD2Spawn14970(ByRef a6 As Long) As Long
    Dim d0 As Long
    Dim st As Long

    a6 = OBJ_BASE
    d0 = 3
    Do
        st = RD2Rws(a6)
        If st < 0 Then Exit Function
        If st = 0 Then
            RD2Spawn14970 = 1
            Exit Function
        End If
        a6 = a6 + &H58&
        d0 = d0 - 1
        If d0 = -1 Then Exit Function
    Loop
End Function

' $14998 off-screen test (carry)
Public Function RD2Spawn14998(ByVal a6 As Long) As Long
    Dim d0 As Long

    d0 = RD2Rws(a6 + &H6&)
    If d0 < 0 Or d0 >= &H128& Then
        RD2Spawn14998 = 1
        Exit Function
    End If
    d0 = RD2Rws(a6 + &H2&)
    If d0 < 0 Or d0 > &HE8& Then
        RD2Spawn14998 = 1
        Exit Function
    End If
End Function

' $149f0 despawn (forced)
Public Sub RD2Spawn149f0(ByVal a6 As Long)
    Dim a0 As Long

    If RD2Rw(a6) = 0 Then Exit Sub
    RD2Ww a6, 0
    a0 = RD2Rl(a6 + &H2A&)
    If a0 <> 0 Then RD2Wb a0, RD2Rb(a0) And &H7F&
End Sub

' $14a12 despawn: the record's spawned bit is cleared only if its b3 bit 6 is clear
Public Sub RD2Spawn14a12(ByVal a6 As Long)
    Dim a0 As Long

    If RD2Rw(a6) = 0 Then Exit Sub
    RD2Ww a6, 0
    a0 = RD2Rl(a6 + &H2A&)
    If a0 <> 0 Then
        If (RD2Rb(a0 + 3) And &H40&) = 0 Then RD2Wb a0, RD2Rb(a0) And &H7F&
    End If
End Sub

' $149c2: despawn the 4 objects and the 6 actors
Public Sub RD2Spawn149c2()
    Dim a6 As Long
    Dim d7 As Long

    a6 = OBJ_BASE
    d7 = 3
    Do
        Call RD2Spawn149f0(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + &H58&
    Loop
    a6 = ACT_BASE
    d7 = 5
    Do
        Call RD2Spawn149f0(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + &H58&
    Loop
End Sub

' $14a3c dispatch_spawn_record: trigger boxes of record a0; a6 = calling
' record or 0 (carry = fired)
Public Function RD2Spawn14a3c(ByVal a0 As Long, ByVal a6 As Long) As Long
    Dim a1 As Long, a2 As Long
    Dim d7 As Long, d6 As Long
    Dim d0 As Long, d1 As Long, d2 As Long, d3 As Long
    Dim m As Long

    d7 = RD2Rb(a0 + 3) And 3
    If d7 = 0 Then Exit Function
    d7 = d7 - 1
    a1 = a0 + 4
    Do
        d3 = W16((((RD2Rb(a1 + 2) \ 16) And &HF&) + 1) * 8)
        d1 = W16(RD2Rb(a1 + 1) * 8)
        d1 = W16(d1 - (RD2Rws(SCROLL) And &HFFF8&))
        If d1 < 0 Then                                ' bpl
            d3 = W16(d3 + d1)
            If d3 < 0 Then GoTo ClearBox                 ' bmi
            d1 = 0
        End If
        d2 = W16(((RD2Rb(a1 + 2) And &HF&) + 1) * 8)
        d0 = RD2Rb(a1)
        m = RD2Rb(a1 + 3)
        ' rd2_sys_box(RD2_BOX_TRIGGER, ...) host highlight skipped
        If (m And &H1&) <> 0 Then
            If RD2Collide14b7a(d0, d1, d2, d3) <> 0 Then GoTo HitBox
        End If
        If (m And &H2&) <> 0 Then
            If RD2Collide14bee(d0, d1, d2, d3) <> 0 Then
                RD2Ww SHOT_HIT, &HFFFF&
                GoTo HitBox
            End If
        End If
        If (m And &H4&) <> 0 Then
            If RD2Collide14c20(d0, d1, d2, d3) <> 0 Then GoTo HitBox
        End If
        If (m And &H8&) <> 0 Then
            If RD2Collide14c5a(d0, d1, d2, d3) <> 0 Then GoTo HitBox
        End If
        If (m And &H10&) <> 0 Then
            a2 = OBJ_BASE
            d6 = 3
            Do
                If RD2Rw(a2) <> 0 Then
                    If a2 <> a6 Then
                        If RD2Collide14cb4(d0, d1, d2, d3, a2) <> 0 Then GoTo HitBox
                    End If
                End If
                d6 = d6 - 1
                If d6 = -1 Then Exit Do
                a2 = a2 + &H58&
            Loop
        End If
        If (RD2Rb(a1 + 3) And &H20&) <> 0 Then
            a2 = ACT_BASE
            d6 = 5
            Do
                If RD2Rw(a2) <> 0 Then
                    If a2 <> a6 Then
                        If RD2Collide14d04(d0, d1, d2, d3, a2) <> 0 Then GoTo HitBox
                    End If
                End If
                d6 = d6 - 1
                If d6 = -1 Then Exit Do
                a2 = a2 + &H58&
            Loop
        End If
ClearBox:                                           ' $14b28
        RD2Wb a1 + 3, RD2Rb(a1 + 3) And &H7F&
        GoTo NextBox
HitBox:                                             ' $14b40
        If (RD2Rb(a1 + 3) And &H80&) <> 0 Then GoTo NextBox
        If (RD2Rb(a1 + 3) And &H40&) <> 0 Then
            RD2Spawn14a3c = 1
            Exit Function
        End If
        RD2Wb a1 + 3, RD2Rb(a1 + 3) Or &H80&
        Call RD2Snd(&H17&, 0)
        RD2Spawn14a3c = 1
        Exit Function
NextBox:                                            ' $14b2e
        a1 = a1 + 4
        d7 = d7 - 1
        If d7 = -1 Then Exit Function
    Loop
End Function

' $14b7a check_box_vs_player
Public Function RD2Collide14b7a(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Dim d7 As Long

    ' rd2_sys_box(RD2_BOX_HURT, ...) host highlight skipped
    If RD2Rw(&H12E2A&) <> 0 Then Exit Function
    d7 = W16(RD2Rws(&H1695C&) + &H14&)
    If d0 >= d7 Then Exit Function
    d7 = W16(d7 - &H10&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(&H16960&) + &H15&)
    If d1 >= d7 Then Exit Function
    If RD2Rw(&H12E18&) = 0 Then
        d7 = RD2Rws(&H16960&)
        If W16(d1 + d3) <= d7 Then Exit Function
        RD2Collide14b7a = 1
        Exit Function
    End If
    d7 = W16(d7 - &H10&)
    If W16(d1 + d3) < d7 Then Exit Function            ' blt: inclusive
    RD2Collide14b7a = 1
End Function

' $14bee laser shot front point
Public Function RD2Collide14bee(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    If RD2Rw(&H16902&) = 0 Then Exit Function
    RD2Collide14bee = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(&H12EFA&), RD2Rws(&H12EFC&))
End Function

' $14c20 bomb explosion point
Public Function RD2Collide14c20(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    If RD2Rw(&H16B12&) = 0 Then Exit Function
    If RD2Rw(&H12EFE&) = 0 Then Exit Function
    RD2Collide14c20 = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(&H12F02&), RD2Rws(&H12F04&))
End Function

' $14c5a melee point
Public Function RD2Collide14c5a(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    If RD2Rw(&H12EF4&) = 0 Then Exit Function
    RD2Collide14c5a = RD2Collide14c8c(d0, d1, d2, d3, RD2Rws(&H12EF6&), RD2Rws(&H12EF8&))
End Function

' $14cb4 box vs object record a2 (fixed 16x21)
Public Function RD2Collide14cb4(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, ByVal a2 As Long) As Long
    Dim d7 As Long

    If RD2Rw(a2 + &H4E&) <> 0 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H2&) + &H14&)
    If d0 >= d7 Then Exit Function
    d7 = W16(d7 - &H10&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H6&) + &H15&)
    If d1 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H6&)
    If W16(d1 + d3) <= d7 Then Exit Function
    RD2Collide14cb4 = 1
End Function

' $14d04 box vs actor record a2 (its own size)
Public Function RD2Collide14d04(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, ByVal a2 As Long) As Long
    Dim d7 As Long

    d7 = W16(RD2Rws(a2 + &H2&) + RD2Rws(a2 + &H26&))
    If d0 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H2&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(a2 + &H6&) + RD2Rws(a2 + &H28&))
    If d1 >= d7 Then Exit Function
    d7 = RD2Rws(a2 + &H6&)
    If W16(d1 + d3) <= d7 Then Exit Function
    RD2Collide14d04 = 1
End Function

' $1570e: at x & $f == 4, 1 chance in 4 (PRNG) -- carry
' (rd2_objects.c helper, used by the object updater).
Public Function RD2Objects1570e(ByVal a6 As Long) As Long
    If (RD2Rb(a6 + &H3&) And &HF&) <> 4 Then Exit Function
    Call RD2Render18538
    If (RD2Rb(&H18569&) And 3) = 0 Then RD2Objects1570e = 1
End Function

' $157be/$157f4 now provided by RD2Score.
' $15b3c init_actor_group now provided by RD2Group.
' $171bc now provided by RD2Actors.
