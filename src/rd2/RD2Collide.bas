Attribute VB_Name = "RD2Collide"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 collision probes and hit tests (rd2_collide.c): $1643e, $15ffc, $16052,
' $161ce, $14c8c, $15fba, $15f1e, plus the actor probe part ($160a6-$161c2 and
' $1632a-$16436) and the two shot probes $16278 (8-px bomb probe) and $161fe
' (point probe). Sound and the rd2_sys_box debug calls are skipped.
'
' The probe cells $15f0e-$15f1c, $161ca/$161cc and $12e16 are RAM, so they
' persist between callers as on the ST. Word arithmetic wraps to 16 bits
' (W16) and signed compares use RD2Rws, like the bxx of the 68000 code.
' ---------------------------------------------------------------------------

Private Const ATTR As Long = &H65200&
Private Const WIN As Long = &H65300&

Private Const RD2_PX As Long = &H15F0E&
Private Const RD2_PY As Long = &H15F10&
Private Const RD2_PVY As Long = &H15F12&
Private Const RD2_PRES As Long = &H15F14&
Private Const RD2_PACT As Long = &H15F16&
Private Const RD2_PPLY As Long = &H15F18&
Private Const RD2_PPDX As Long = &H15F1A&
Private Const RD2_PPDY As Long = &H15F1C&
Private Const RD2_BOXDY As Long = &H161CA&
Private Const RD2_BOXH As Long = &H161CC&

' $12e16: crouch "head hit" flag written by $15f1e.
Private Const RD2_CROUCHHIT As Long = &H12E16&

' (0,a0,d4.w) after moveq #0,d4 ; move.b (a1),d4
Private Function Rd2Attr(ByVal a1 As Long) As Long
    Rd2Attr = RD2Rb(ATTR + RD2Rb(a1))
End Function

' Signed byte extension (private copy; RD2Extb is public in RD2Flow).
Private Function ExtbC(ByVal v As Long) As Long
    v = v And &HFF
    If v >= &H80 Then ExtbC = v - &H100 Else ExtbC = v
End Function

' 16-bit wrap, signed result like the C W() macro.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' asr.w #3: arithmetic shift right, VB's \ truncates toward zero.
Private Function Asr3(ByVal v As Long) As Long
    v = W16(v)
    If v >= 0 Then
        Asr3 = v \ 8
    Else
        Asr3 = -(((-v) + 7) \ 8)
    End If
End Function

' $1643e compute_tile_map_ptr: in d7 = x offset; out a1, d7
Public Function RD2Collide1643e(ByRef d7 As Long) As Long
    Dim a1 As Long
    Dim d6 As Long

    a1 = WIN
    d6 = W16((RD2Rw(RD2_PY) And &HFFF8&) * 4)              ' andi.w #$fff8 ; add.w x2
    a1 = a1 + d6                                           ' adda.w
    d7 = W16(d7 + RD2Rws(RD2_PX))
    d6 = Asr3(d7)                                          ' asr.w #3
    a1 = a1 + d6
    RD2Collide1643e = a1
End Function

' $161ce aabb_overlap_test: box (d0,d1,d2,d3) vs box (d4,d5,d6,d7)
Public Function RD2Collide161ce(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                                ByVal d4 As Long, ByVal d5 As Long, ByVal d6 As Long, ByVal d7 As Long) As Long
    RD2Collide161ce = 0
    If W16(d6 + d4) <= d0 Then Exit Function
    If W16(d2 + d0) <= d4 Then Exit Function
    If W16(d7 + d5) <= d1 Then Exit Function
    If W16(d3 + d1) <= d5 Then Exit Function
    RD2Collide161ce = 1
End Function

' $14c8c point_in_box: point (d6,d7) vs box (d0,d1,d2,d3)
Public Function RD2Collide14c8c(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                                ByVal d6 As Long, ByVal d7 As Long) As Long
    RD2Collide14c8c = 0
    d6 = W16(d6 - d0)
    If d6 < 0 Then Exit Function                            ' bmi
    If d6 > d2 Then Exit Function                           ' bgt
    d7 = W16(d7 - d1)
    If d7 < 0 Then Exit Function
    If d7 > d3 Then Exit Function
    RD2Collide14c8c = 1
End Function

' actor part: $160a6-$161c2 (bomb = 0) and $1632a-$16436 (bomb = 1)
Private Sub ProbeActors(ByVal bomb As Long)
    Dim a0 As Long
    Dim st As Long
    Dim d0 As Long, d1 As Long, d2 As Long, d3 As Long, d5 As Long

    If RD2Rw(RD2_PACT) = 0 Then Exit Sub
    a0 = &H16B6A&
    Do
        st = RD2Rws(a0)
        If st < 0 Then Exit Sub                             ' bmi
        If st <> 0 Then
            If (st And &H80) <> 0 Then                      ' btst #7,d0 (byte +1)
                d0 = RD2Rws(a0 + &H2&)
                d1 = RD2Rws(a0 + &H6&)
                d2 = RD2Rws(a0 + &H26&)
                If (st And &H40) <> 0 Then                  ' solid
                    d3 = RD2Rws(a0 + &H28&)
                    If bomb = 0 Then
                        If RD2Collide161ce(d0, d1, d2, d3, W16(RD2Rws(RD2_PX) + 4), _
                                           W16(RD2Rws(RD2_PY) + RD2Rws(RD2_BOXDY)), &H10&, _
                                           RD2Rws(RD2_BOXH)) = 0 Then GoTo NextActor
                    Else
                        If RD2Collide161ce(d0, d1, d2, d3, W16(RD2Rws(RD2_PX) + 8), _
                                           RD2Rws(RD2_PY), 8, &H10&) = 0 Then GoTo NextActor
                    End If
                    RD2Wb RD2_PRES, RD2Rb(RD2_PRES) Or &H2       ' bset #1
                    If d1 > RD2Rws(RD2_PPLY) Then GoTo NextActor
                    If bomb = 0 Then
                        d5 = W16(RD2Rws(RD2_PY) + &H14&)
                    Else
                        d5 = W16(RD2Rws(RD2_PY) + &HF&)
                    End If
                    d3 = W16(ExtbC(RD2Rb(RD2_PVY)) + 8)          ' move.b ; ext.w ; addq #8
                    d3 = W16(d3 + d1)
                    If d5 > d3 Then GoTo NextActor
                    RD2Ww RD2_PPLY, d1
                    RD2Ww RD2_PPDX, 0
                    RD2Ww RD2_PPDY, 0
                    RD2Wb RD2_PRES, RD2Rb(RD2_PRES) Or &H40     ' bset #6
                Else                                        ' one-way platform
                    If RD2Rws(RD2_PVY) < 0 Then GoTo NextActor
                    d3 = W16(RD2Rb(RD2_PVY) + 8)                ' moveq #0 ; move.b ; addq #8
                    If bomb = 0 Then
                        If RD2Collide161ce(d0, d1, d2, d3, W16(RD2Rws(RD2_PX) + 4), _
                                           W16(RD2Rws(RD2_PY) + &H14&), &H10&, 1) = 0 Then GoTo NextActor
                    Else
                        If RD2Collide161ce(d0, d1, d2, d3, W16(RD2Rws(RD2_PX) + 8), _
                                           W16(RD2Rws(RD2_PY) + &HF&), 8, 1) = 0 Then GoTo NextActor
                    End If
                    If d1 > RD2Rws(RD2_PPLY) Then GoTo NextActor
                    RD2Wb RD2_PRES, RD2Rb(RD2_PRES) Or &H40
                    RD2Ww RD2_PPLY, d1
                    RD2Ww RD2_PPDX, RD2Rw(a0 + &H3A&)
                    RD2Ww RD2_PPDY, RD2Rw(a0 + &H3C&)
                End If
            End If
        End If
NextActor:
        a0 = a0 + &H58&
    Loop
End Sub

' $1608e / $16312: vy < 0 clears bit 2 of the result, then the actor part
Private Sub ProbeSignActors(ByVal bomb As Long)
    If RD2Rws(RD2_PVY) < 0 Then RD2Wb RD2_PRES, RD2Rb(RD2_PRES) And &HFB
    Call ProbeActors(bomb)
End Sub

' $15ffc: unaligned (3 columns); a1 = first body row, d2 = dbf count
Public Sub RD2Collide15ffc(ByVal a1 As Long, ByVal d2 As Long)
    Dim d0 As Long, d1 As Long, d3 As Long

    d0 = 0
    d1 = 0
    Do While d2 > 0
        d2 = d2 - 1
        d0 = d0 Or Rd2Attr(a1)
        d1 = d1 Or Rd2Attr(a1 + 1)
        d0 = d0 Or Rd2Attr(a1 + 2)
        a1 = a1 + &H20&
    Loop
    d3 = (d0 And &H22) Or (d1 And &H2A)
    d0 = Rd2Attr(a1) Or Rd2Attr(a1 + 2)
    d1 = Rd2Attr(a1 + 1)
    d3 = d3 Or (d0 And &H27) Or (d1 And &H7F)
    RD2Wb RD2_PRES, d3
    Call ProbeSignActors(0)
End Sub

' $16052: aligned (2 columns)
Public Sub RD2Collide16052(ByVal a1 As Long, ByVal d2 As Long)
    Dim d0 As Long, d3 As Long

    d0 = 0
    Do While d2 > 0
        d2 = d2 - 1
        d0 = d0 Or Rd2Attr(a1)
        d0 = d0 Or Rd2Attr(a1 + 1)
        a1 = a1 + &H20&
    Loop
    d3 = d0 And &H2A
    d0 = Rd2Attr(a1) Or Rd2Attr(a1 + 1)
    d3 = d3 Or (d0 And &H7F)
    RD2Wb RD2_PRES, d3
    Call ProbeSignActors(0)
End Sub

' $15fba query_tile_and_actor_collision
Public Sub RD2CollideProbe()
    Dim d2 As Long, d7 As Long
    Dim a1 As Long

    RD2Ww RD2_BOXDY, 0
    RD2Ww RD2_BOXH, &H15&
    RD2Ww RD2_PPLY, &H7FFF&
    d2 = 3
    If (RD2Rws(RD2_PY) And 7) < 4 Then d2 = 2
    d7 = 4
    a1 = RD2Collide1643e(d7)
    If (d7 And 7) = 0 Then
        Call RD2Collide16052(a1, d2)
    Else
        Call RD2Collide15ffc(a1, d2)
    End If
End Sub

' $15f1e crouch probe
Public Sub RD2CollideCrouch()
    Dim d2 As Long, d7 As Long
    Dim a1 As Long
    Dim d0 As Long

    RD2Ww RD2_BOXDY, 5
    RD2Ww RD2_BOXH, &H10&
    RD2Ww RD2_PPLY, &H7FFF&
    RD2Ww RD2_CROUCHHIT, 0
    d2 = 2
    If (RD2Rws(RD2_PY) And 7) < 4 Then d2 = 1
    d7 = 4
    a1 = RD2Collide1643e(d7)
    If (d7 And 7) <> 0 Then
        d0 = Rd2Attr(a1) Or Rd2Attr(a1 + 1) Or Rd2Attr(a1 + 2)
        a1 = a1 + &H20&                                     ' (a1)+ x2 ; lea $1e
        If (d0 And &H2) <> 0 Then RD2Ww RD2_CROUCHHIT, &HFFFF&
        Call RD2Collide15ffc(a1, d2)
    Else
        d0 = Rd2Attr(a1) Or Rd2Attr(a1 + 1)
        a1 = a1 + &H20&                                     ' (a1)+ ; lea $1f
        If (d0 And &H2) <> 0 Then RD2Ww RD2_CROUCHHIT, &HFFFF&
        Call RD2Collide16052(a1, d2)
    End If
End Sub

' $16278 8-px probe (bomb)
Public Sub RD2Collide16278()
    Dim d2 As Long, d7 As Long
    Dim a1 As Long
    Dim d0 As Long, d3 As Long

    RD2Ww RD2_PPLY, &H7FFF&
    d2 = 1
    If (RD2Rws(RD2_PY) And 7) <> 0 Then d2 = 2
    d7 = 8
    a1 = RD2Collide1643e(d7)
    d0 = 0
    If (d7 And 7) <> 0 Then                                 ' 2 columns
        Do While d2 > 0
            d2 = d2 - 1
            d0 = d0 Or Rd2Attr(a1)
            d0 = d0 Or Rd2Attr(a1 + 1)
            a1 = a1 + &H20&
        Loop
        d3 = d0 And &H23&
        d0 = Rd2Attr(a1) Or Rd2Attr(a1 + 1)
        d3 = d3 Or (d0 And &H27&)
    Else                                                    ' 1 column
        Do While d2 > 0
            d2 = d2 - 1
            d0 = d0 Or Rd2Attr(a1)
            a1 = a1 + &H20&
        Loop
        d3 = d0 And &H2B&
        d3 = d3 Or (Rd2Attr(a1) And &H27&)
    End If
    RD2Wb RD2_PRES, d3
    Call ProbeSignActors(1)
End Sub

' $161fe point probe
Public Sub RD2Collide161fe()
    Dim d7 As Long
    Dim a0 As Long, a1 As Long
    Dim d0 As Long
    Dim st As Long

    d7 = 0
    a1 = RD2Collide1643e(d7)
    d0 = Rd2Attr(a1)
    RD2Wb RD2_PRES, d0
    If (d0 And &H2) <> 0 Then Exit Sub
    a0 = &H16B6A&
    Do
        st = RD2Rws(a0)
        If st < 0 Then Exit Sub                             ' bmi
        If st <> 0 Then
            If (RD2Rb(a0 + 1) And &HC0&) = &HC0& Then
                If RD2Collide14c8c(RD2Rws(a0 + &H2&), RD2Rws(a0 + &H6&), _
                                   RD2Rws(a0 + &H26&), RD2Rws(a0 + &H28&), _
                                   RD2Rws(RD2_PX), RD2Rws(RD2_PY)) <> 0 Then
                    RD2Wb RD2_PRES, RD2Rb(RD2_PRES) Or &H2
                    Exit Sub
                End If
            End If
        End If
        a0 = a0 + &H58&
    Loop
End Sub
