Attribute VB_Name = "RD2Objects"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 object table (rd2_objects.c): $150a2-$156ee plus the $1570e helper that
' RD2Spawn already carries as Public RD2Objects1570e.
'
' The 4-slot object table starts at $167a2; records are $58 bytes apart, a
' zero state word marks a free slot and a negative one a dead object. $150a2
' walks the slots with a dbf count of 3 (four records) and $150c0 updates one
' object against the player.
'
' d1 carries the object's y as a 16.16 value and is swapped as in the original,
' so it is kept in a 32-bit register model (the Reg* helpers below). Word
' arithmetic wraps to 16 bits (W16/NegW) and signed comparisons use RD2Rws,
' matching the bxx tests of the 68000 code.
'
' Skipped: sound ($1a6aa) and the rd2_sys_box debug-highlight calls.
' $17810 (add BCD score) is a private copy until RD2Score exists, as
' RD2Spawn/RD2Actors already do for their own score paths. $15fba is
' RD2CollideProbe; $149f0/$14a12 and the $14b7a-$14c5a probes come from
' RD2Spawn/RD2Collide.
' ---------------------------------------------------------------------------

Private Const OBJ_BASE As Long = &H167A2&
Private Const REC_SIZE As Long = &H58&

' probe cells shared with RD2Collide/RD2Player.
Private Const RD2_PX As Long = &H15F0E&
Private Const RD2_PY As Long = &H15F10&
Private Const RD2_PVY As Long = &H15F12&
Private Const RD2_PRES As Long = &H15F14&
Private Const RD2_PACT As Long = &H15F16&
Private Const RD2_PPLY As Long = &H15F18&
Private Const RD2_PPDX As Long = &H15F1A&
Private Const RD2_PPDY As Long = &H15F1C&

Private Const MAP_PLAYING As Long = &H1239C&
Private Const RICK_X As Long = &H1695C&
Private Const RICK_Y As Long = &H16960&
Private Const RICK_HIT As Long = &H12E2C&
Private Const LASER_ACTIVE As Long = &H16902&

' $1485a walk frames (bytes) and the $156f0 disassembly-sound table.
Private Const FRAMES1485A As Long = &H1485A&
Private Const DISSND156F0 As Long = &H156F0&

' $17810 score cells (rd2_score.c).
Private Const DEMO_FLAG As Long = &H3EFB6&
Private Const SCORE_TMP As Long = &H17896&
Private Const SCORE_B0 As Long = &H176E4&
Private Const SCORE_B1 As Long = &H176E5&
Private Const SCORE_B2 As Long = &H176E6&
Private Const SCORE_DIRTY As Long = &H176F0&

' ---------------------------------------------------------------------------
' 16-bit helpers
' ---------------------------------------------------------------------------

' 16-bit wrap, signed result like the C W() macro.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' SETW(r, -RWS(r)): negate the signed word, keep the result as a word.
Private Function NegW(ByVal v As Long) As Long
    NegW = (-W16(v)) And &HFFFF&
End Function

' ---------------------------------------------------------------------------
' 32-bit register helpers (d1 keeps a 16.16 y value and is swapped in place)
' ---------------------------------------------------------------------------

' Wrap a double to 0..$ffffffff, like a 32-bit register.
Private Function U32Wrap(ByVal v As Double) As Double
    U32Wrap = v - Int(v / 4294967296#) * 4294967296#
End Function

' Unsigned value of a signed 32-bit long.
Private Function U32Of(ByVal v As Long) As Double
    If v < 0 Then U32Of = v + 4294967296# Else U32Of = v
End Function

' SWAP Dn, with the result kept as 0..$ffffffff.
Private Function RegSwap(ByVal v As Double) As Double
    RegSwap = (v - Int(v / 65536#) * 65536#) * 65536# + Int(v / 65536#)
End Function

' SETW(r, v): keep the upper 16 bits, replace the low word.
Private Function RegSetW(ByVal v As Double, ByVal w As Long) As Double
    RegSetW = Int(v / 65536#) * 65536# + (w And &HFFFF&)
End Function

' SETB(r, v): keep the upper 24 bits, replace the low byte.
Private Function RegSetB(ByVal v As Double, ByVal b As Long) As Double
    RegSetB = Int(v / 256#) * 256# + (b And &HFF&)
End Function

Private Function RegLowW(ByVal v As Double) As Long
    RegLowW = CLng(v - Int(v / 65536#) * 65536#)
End Function

Private Function RegLowB(ByVal v As Double) As Long
    RegLowB = CLng(v - Int(v / 256#) * 256#)
End Function

' RWS(r): signed low word.
Private Function RegRws(ByVal v As Double) As Long
    RegRws = W16(RegLowW(v))
End Function

' EXTL Dn.
Private Function RegExtL(ByVal v As Double) As Double
    RegExtL = U32Wrap(RegRws(v))
End Function

' ASL.L #8, Dn.
Private Function RegAsl8(ByVal v As Double) As Double
    RegAsl8 = U32Wrap(v * 256#)
End Function

' Back to a signed VB long for RD2Wl.
Private Function RegToLong(ByVal v As Double) As Long
    If v >= 2147483648# Then RegToLong = CLng(v - 4294967296#) Else RegToLong = CLng(v)
End Function

' ---------------------------------------------------------------------------
' $150a2 update objects
' ---------------------------------------------------------------------------
Public Sub RD2Objects150a2()
    Dim a6 As Long
    Dim d7 As Long

    a6 = OBJ_BASE
    d7 = 3
    Do
        If RD2Rw(a6) <> 0 Then Call RD2Objects150c0(a6)
        d7 = d7 - 1
        If d7 = -1 Then Exit Do
        a6 = a6 + REC_SIZE
    Loop
End Sub

' ---------------------------------------------------------------------------
' $150c0 update one object; a6 = record address
' ---------------------------------------------------------------------------
Private Sub RD2Objects150c0(ByVal a6 As Long)
    Dim a0 As Long
    Dim d0 As Long
    Dim d1 As Double
    Dim d2 As Long
    Dim d3 As Long
    Dim d5 As Long
    Dim d6 As Long
    Dim d7 As Long
    Dim m As Long

    If RD2Rw(a6 + &H4C&) <> 0 Then GoTo L155e6
    RD2Ww a6 + &H40&, 0
    RD2Ww a6 + &H4A&, 0
    If RD2Rw(a6 + &H56&) <> 0 Then
        RD2Ww a6 + &H56&, (RD2Rw(a6 + &H56&) - 1) And &HFFFF&
    End If
    If RD2Rw(a6 + &H4E&) <> 0 Then GoTo L1568e
    If RD2Rw(a6 + &H50&) <> 0 Then GoTo L15590
    RD2Ww a6 + &H42&, 0
    RD2Ww a6 + &H44&, 0
    RD2Ww a6 + &H46&, 0
    RD2Ww a6 + &H48&, 0

    ' $150e8: vy += $80 clamped at $800 (as a word), then the signed y
    ' increment is shifted left 8 and added to the 16.16 y. After the swap the
    ' y integer part sits in the low word of d1.
    d1 = (RD2Rw(a6 + &HC&) + &H80&) And &HFFFF&
    If RegRws(d1) > &H800& Then d1 = RegSetW(d1, &H800&)
    RD2Ww a6 + &HC&, RegLowW(d1)
    RD2Ww RD2_PVY, RegLowW(d1)
    d1 = RegAsl8(RegExtL(d1))
    d1 = U32Wrap(d1 + U32Of(RD2Rl(a6 + &H6&)))
    d1 = RegSwap(d1)
    If RegRws(d1) < 0 Or RegRws(d1) > &H12B& Then GoTo L156ea
    RD2Ww RD2_PY, RegLowW(d1)
    RD2Ww RD2_PX, RD2Rw(a6 + &H2&)
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2CollideProbe

L15156:
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L155e6
    If (d7 And &H40&) = 0 Then GoTo L151da
    d1 = 0
    d1 = RegSetW(d1, RD2Rw(RD2_PPLY) - &H15&)
    RD2Ww RD2_PY, RegLowW(d1)
    RD2Ww a6 + &H42&, 1
    RD2Ww a6 + &H4A&, RD2Rw(RD2_PPDX)
    RD2Ww RD2_PACT, 0
    Call RD2CollideProbe
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L155e6
    If (d7 And &H06&) <> 0 Then
        d7 = RD2Rb(RD2_PRES)
        GoTo L151ee
    End If
    If (RD2Rw(RD2_PPDX) Or RD2Rw(RD2_PPDY)) <> 0 Then RD2Ww a6 + &H40&, 1
    d7 = RD2Rb(RD2_PRES)
    RD2Ww a6 + &HC&, &H100&
    GoTo L152a0

L151da:
    If (d7 And &H04&) <> 0 Then GoTo L15206
    If (d7 And &H02&) = 0 Then GoTo L152c8
    If RD2Rws(a6 + &HC&) >= 0 Then GoTo L15206

L151ee:
    ' head hit: y to the next tile row, fraction cleared
    d1 = RegSetB(d1, RegLowB(d1) Or &H7&)
    d1 = RegSetW(d1, RegLowW(d1) + 1)
    d1 = RegSwap(d1)
    d1 = RegSetW(d1, 0)
    d1 = RegSwap(d1)
    RD2Ww a6 + &HC&, &H100&
    GoTo L152c8

L15206:
    ' floor
    If RD2Rw(a6) = 3 And (d7 And &H10&) <> 0 And RegRws(d1) <= RD2Rws(RICK_Y) _
       And (RD2Rb(a6 + &H3&) And &H1F&) = 4 Then
        RD2Ww a6 + &H50&, 1
        RD2Ww a6 + &HC&, &H100&
        GoTo L152c8
    End If
    RD2Ww a6 + &H50&, 0
    RD2Ww a6 + &H42&, 1
    d1 = RegSetW(d1, RegLowW(d1) + &HC&)
    d1 = RegSetB(d1, RegLowB(d1) Or &H7&)
    d1 = RegSetW(d1, RegLowW(d1) - &H14&)
    d1 = RegSwap(d1)
    d1 = RegSetW(d1, 0)
    d1 = RegSwap(d1)
    RD2Ww a6 + &HC&, &H100&
    If (d7 And &H01&) <> 0 And RD2Rw(MAP_PLAYING) = 3 Then
        d6 = RD2Rw(a6 + &HC&)
        If W16(d6) >= &H200& Then
            d6 = NegW(d6)
            d6 = (d6 + &H60&) And &HFFFF&
            RD2Ww a6 + &HC&, d6
            Call RD2Snd(&H19&, 0)
            GoTo L152c8
        End If
        RD2Ww a6 + &HC&, &H100&
        GoTo L152c8
    End If

L152a0:
    If (d7 And &H01&) <> 0 And RD2Rw(MAP_PLAYING) = 5 Then
        Call RD2Snd(&H1A&, 0)
        RD2Ww a6 + &HC&, &HF781&
    End If

L152c8:
    d1 = RegSwap(d1)
    RD2Wl a6 + &H6&, RegToLong(d1)
    d1 = RegSwap(d1)
    If RD2Rw(a6) = 3 And (d7 And &H08&) <> 0 And (d7 And &H10&) = 0 _
       And RegRws(d1) > RD2Rws(RICK_Y) And (RD2Rb(a6 + &H3&) And &H1F&) = 4 Then
        RD2Ww a6 + &H50&, 1
    End If

    ' $15300: horizontal step
    If RD2Rw(a6 + &H56&) <> 0 Or RD2Rw(a6 + &H40&) <> 0 Then GoTo L15328
    If RD2Rws(a6 + &HC&) >= 0 And RD2Rw(a6 + &H42&) = 0 Then GoTo L15328
    If RD2Rw(a6) = 3 And RD2Rw(a6 + &H50&) <> 0 Then GoTo L15328
    GoTo L15332

L15328:
    d6 = 0
    d2 = RD2Rw(a6 + &H2&)
    GoTo L153b4

L15332:
    d6 = RD2Rw(a6 + &HA&)
    If (d7 And &H01&) <> 0 Then
        If RD2Rw(MAP_PLAYING) = 2 Then
            RD2Ww a6 + &H48&, 1
        ElseIf RD2Rw(MAP_PLAYING) = 4 Then
            RD2Ww a6 + &H46&, 1
            d6 = 1
            If RD2Rws(a6 + &HA&) < 0 Then d6 = NegW(d6)
            RD2Ww a6 + &H48&, 1
        End If
    End If
    If RD2Rw(a6) = 1 Then
        d5 = (RD2Rw(a6 + &H52&) + 1) And &HFFFF&
        If d5 = RD2Rw(a6 + &H54&) Then
            RD2Ww a6 + &H52&, 0
            d6 = NegW(d6)
        Else
            RD2Ww a6 + &H52&, d5
        End If
    ElseIf RD2Rw(a6) = 2 Then
        If RD2Objects1570e(a6) <> 0 Then
            d6 = 2
            If RD2Rws(a6 + &H2&) >= RD2Rws(RICK_X) Then d6 = NegW(2)
        End If
    ElseIf RD2Objects1570e(a6) <> 0 Then
        d6 = NegW(d6)
    End If

L153b4:
    d6 = (d6 + RD2Rw(a6 + &H4A&)) And &HFFFF&
    d2 = RD2Rw(a6 + &H2&)
    d2 = (d2 + d6) And &HFFFF&
    If W16(d6) <> 0 Then
        If W16(d6) < 0 Then
            If W16(d2) < 0 Then
                d2 = 0
                d6 = NegW(d6)
                RD2Ww a6 + &H52&, 0
            End If
        Else
            If W16(d2) >= &HE8& Then
                d2 = &HE8&
                d6 = NegW(d6)
                RD2Ww a6 + &H52&, 0
            End If
        End If
    End If
    RD2Ww RD2_PY, RD2Rw(a6 + &H6&)
    RD2Ww RD2_PVY, &HFFFF&
    RD2Ww RD2_PX, d2
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2CollideProbe
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L155e6
    If (d7 And &H02&) <> 0 Then
        ' wall: back off to the tile edge, turn round
        If W16(d6) < 0 Then
            d2 = (d2 + &HC&) And &HFFFF&
        Else
            d2 = (d2 + 3) And &HFFFF&
        End If
        d2 = d2 And &HFFF8&
        d2 = (d2 - 4) And &HFFFF&
        d6 = NegW(d6)
        RD2Ww a6 + &H52&, 0
    End If
    RD2Ww a6 + &H2&, d2
    If d6 <> 0 Then RD2Ww a6 + &HA&, d6
    If RD2Rw(a6) = 3 And (d7 And &H08&) = 0 Then RD2Ww a6 + &H50&, 0

    ' $1546e: frame
    If RD2Rw(a6 + &H40&) <> 0 Then GoTo L154be
    If RD2Rw(a6 + &H50&) <> 0 Then
        RD2Ww a6 + &HE&, 8
        If ((RD2Rw(a6 + &H6&) Xor RD2Rw(a6 + &H2&)) And &H4&) <> 0 Then
            RD2Ww a6 + &HE&, 9
        End If
        GoTo L15510
    End If
    If RD2Rw(a6 + &H42&) = 0 Then
        RD2Ww a6 + &HE&, 2
        RD2Ww a6 + &H22&, 0
        GoTo L15504
    End If
    If RD2Rw(a6 + &H56&) = 0 And RD2Rw(a6 + &H44&) = 0 Then
        d1 = 1
        If RD2Rw(a6 + &H46&) = 0 Then
            d1 = 4
            If RD2Rw(a6 + &H48&) = 0 Then d1 = 2
        End If
        d1 = RegSetW(d1, RegLowW(d1) + RD2Rw(a6 + &H22&))
        If RegRws(d1) >= &H20& Then d1 = RegSetW(d1, RegLowW(d1) - &H20&)
        RD2Ww a6 + &H22&, RegLowW(d1)
        d1 = RegSetW(d1, RegLowW(d1) \ 4)
        a0 = FRAMES1485A + RegRws(d1)
        RD2Ww a6 + &HE&, RD2Rb(a0)
        GoTo L15504
    End If

L154be:
    RD2Ww a6 + &HE&, 1
    RD2Ww a6 + &H22&, 0

L15504:
    If RD2Rws(a6 + &HA&) < 0 Then RD2Ww a6 + &HE&, (RD2Rw(a6 + &HE&) + 3) And &HFFFF&

L15510:
    RD2Ww a6 + &HE&, (RD2Rw(a6 + &HE&) + RD2Rw(a6 + &H3E&)) And &HFFFF&

    ' hits
    d0 = (RD2Rw(a6 + &H2&) + &H4&) And &HFFFF&
    d1 = RD2Rw(a6 + &H6&)
    d2 = &H10&
    d3 = &H15&
    If RD2Collide14c5a(W16(d0), RegRws(d1), &H10&, &H15&) <> 0 Then
        RD2Ww a6 + &H56&, &H28&
        RD2Ww a6 + &H10&, 1
        Call RD2Snd(&H18&, 0)
    ElseIf RD2Collide14b7a(W16(d0), RegRws(d1), &H10&, &H15&) <> 0 Then
        RD2Ww RICK_HIT, &HFFFF&
    End If
    If RD2Collide14bee(W16(d0), RegRws(d1), &H10&, &H15&) <> 0 Then
        RD2Ww LASER_ACTIVE, 0
        GoTo L155e6
    End If
    If RD2Collide14c20(W16(W16(d0) - &H10&), W16(RegRws(d1) - &HE&), _
                       W16(W16(d2) + &H20&), W16(W16(d3) + &H1D&)) = 0 Then Exit Sub
    Call RD2Objects17810(&H50&)
    GoTo L155e6

L15590:
    ' climbing
    RD2Wb a6 + &H3&, RD2Rb(a6 + &H3&) And &HFE&
    RD2Wb a6 + &H7&, RD2Rb(a6 + &H7&) And &HFE&
    d1 = RD2Rw(a6 + &H6&)
    d6 = 0
    If RD2Rw(a6 + &H56&) = 0 Then
        d5 = (RD2Rw(RICK_Y) + 1) And &HFFFE&
        If RegLowW(d1) <> d5 Then
            If RegRws(d1) > W16(d5) Then
                d6 = &HFFFE&
            Else
                d6 = 2
            End If
        End If
    End If
    RD2Ww a6 + &HC&, d6
    d1 = (RegLowW(d1) + d6) And &HFFFF&
    RD2Ww RD2_PVY, d6
    RD2Ww RD2_PY, RegLowW(d1)
    RD2Ww RD2_PX, RD2Rw(a6 + &H2&)
    Call RD2CollideProbe
    GoTo L15156

L155e6:
    ' destroyed
    If RD2Rw(a6 + &H4C&) <> 0 Then
        Call RD2Objects17810(&H100&)
        RD2Ww a6 + &H4C&, 0
    End If
    RD2Ww a6 + &H4E&, &HFFFF&
    RD2Ww a6 + &H12&, 0
    RD2Ww a6 + &H22&, 0
    RD2Ww a6 + &H08&, 0
    RD2Ww a6 + &HC&, &HFB00&
    RD2Ww a6 + &HA&, 2
    Call RD2Objects17810(&H50&)
    If RD2Rws(a6 + &H6&) >= &H23& And RD2Rws(a6 + &H6&) <= &H148& Then
        a0 = DISSND156F0
        m = ((RD2Rw(MAP_PLAYING) - 1) * 2) And &HFFFF&
        a0 = a0 + W16(m + m * 2)
        If (RD2Rb(a6 + &H3F&) And &H80&) <> 0 Then
            d0 = RD2Rw(a0 + 4)
        ElseIf RD2Rw(a6 + &H3E&) = &H41& Then
            d0 = RD2Rw(a0)
        Else
            d0 = RD2Rw(a0 + 2)
        End If
        Call RD2Snd(d0, 0)
    End If
    If RD2Rws(a6 + &H2&) >= &H74& Then RD2Ww a6 + &HA&, &HFFFE&

L1568e:
    ' dying: fly off
    RD2Ww a6 + &H2&, (RD2Rw(a6 + &H2&) + RD2Rw(a6 + &HA&)) And &HFFFF&
    d1 = RD2Rw(a6 + &H22&)
    d1 = RegSetB(d1, (RegLowB(d1) + 1) And &H3&)
    RD2Ww a6 + &H22&, RegLowW(d1)
    d1 = RegSetB(d1, RegLowB(d1) \ 2)
    d1 = RegSetW(d1, RegLowW(d1) + 6)
    d1 = RegSetW(d1, RegLowW(d1) + RD2Rw(a6 + &H3E&))
    RD2Ww a6 + &HE&, RegLowW(d1)
    RD2Ww a6 + &H14&, &HFFFF&
    d1 = (RD2Rw(a6 + &HC&) + &H80&) And &HFFFF&
    If RegRws(d1) > &H800& Then d1 = &H800
    RD2Ww a6 + &HC&, RegLowW(d1)
    d1 = RegAsl8(RegExtL(d1))
    d1 = U32Wrap(d1 + U32Of(RD2Rl(a6 + &H6&)))
    RD2Wl a6 + &H6&, RegToLong(d1)
    If RD2Rws(a6 + &H6&) >= &H12B& Then Call RD2Spawn14a12(a6)
    Exit Sub

L156ea:
    Call RD2Spawn149f0(a6)
End Sub

' ---------------------------------------------------------------------------
' $17810 add BCD score, d0 = packed BCD; the low three bytes are added to
' $176e4-$176e6 (private copy until RD2Score exists).
' ---------------------------------------------------------------------------
Private Sub RD2Objects17810(ByVal d0 As Long)
    Dim x As Long
    Dim b As Long

    If RD2Rw(DEMO_FLAG) = 0 Then
        RD2Wl SCORE_TMP, d0
        x = 0
        RD2Wb SCORE_B2, ObjAbcd(RD2Rb(SCORE_B2), RD2Rb(SCORE_TMP + 3), x)
        RD2Wb SCORE_B1, ObjAbcd(RD2Rb(SCORE_B1), RD2Rb(SCORE_TMP + 2), x)
        RD2Wb SCORE_B0, ObjAbcd(RD2Rb(SCORE_B0), RD2Rb(SCORE_TMP + 1), x)
        b = RD2Rb(SCORE_B2)
        RD2Wb SCORE_B0 + 9, b And &HF&
        RD2Wb SCORE_B0 + 8, b \ 16
        b = RD2Rb(SCORE_B1)
        RD2Wb SCORE_B0 + 7, b And &HF&
        RD2Wb SCORE_B0 + 6, b \ 16
        b = RD2Rb(SCORE_B0)
        RD2Wb SCORE_B0 + 5, b And &HF&
        RD2Wb SCORE_B0 + 4, b \ 16
    End If
    RD2Ww SCORE_DIRTY, &HFFFF&
End Sub

' Packed-BCD add with the X flag.
Private Function ObjAbcd(ByVal dst As Long, ByVal src As Long, ByRef x As Long) As Long
    Dim lo As Long
    Dim hi As Long

    lo = (dst And &HF&) + (src And &HF&) + x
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
    ObjAbcd = ((hi * 16) + lo) And &HFF&
End Function
