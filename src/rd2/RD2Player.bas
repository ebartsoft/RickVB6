Attribute VB_Name = "RD2Player"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 player controller (rd2_player.c $13096). Phase A: input, gravity,
' probe-cell setup and the standard collision probe. Movement/frame selection
' is added incrementally against the frame dumps.
' ---------------------------------------------------------------------------

Private Const RX As Long = &H1695C&
Private Const RY As Long = &H16960&
Private Const RVY As Long = &H16966&
Private Const RFRAME As Long = &H16968&
Private Const RWALK As Long = &H1697C&
Private Const RFACE As Long = &H1697E&

Private Const CROUCH As Long = &H12E18&
Private Const LADDER As Long = &H12E1A&
Private Const ONFLOOR As Long = &H12E1C&
Private Const TUNNEL As Long = &H12E14&

Private Const RD2_PX As Long = &H15F0E&
Private Const RD2_PY As Long = &H15F10&
Private Const RD2_PVY As Long = &H15F12&
Private Const RD2_PRES As Long = &H15F14&
Private Const RD2_PACT As Long = &H15F16&
Private Const RD2_PPLY As Long = &H15F18&
Private Const RD2_PPDX As Long = &H15F1A&
Private Const RD2_PPDY As Long = &H15F1C&

Public Sub RD2PlayerFrame()
    Dim d0 As Long
    Dim v As Long
    Dim longRY As Double
    Dim integ As Double
    Dim yword As Long
    Dim d7 As Long
    Dim d1 As Long
    Dim d2 As Long
    Dim d6 As Long
    Dim isFloor As Boolean
    Dim isHead As Boolean
    Dim a0 As Long
    Dim a6 As Long
    Dim n As Long

    On Error GoTo fail

    ' $13096 prologue
    RD2Ww &H12E10&, RD2Rw(RY)
    RD2Ww &H12E12&, RD2Rw(RX)
    RD2Ww &H14360&, 0
    RD2Ww &H12E2E&, 0

    d0 = RD2Rb(&H1A4FB&)
    If RD2Rw(&H12EF4&) <> 0 Then RD2Ww &H12EF4&, (RD2Rw(&H12EF4&) - 1) And &HFFFF&
    If (d0 And &HFF&) <> RD2Rb(&H12EF2&) Then
        RD2Wb &H12EF2&, 0
        RD2Ww &H12EF4&, 0
    End If

    ' $13096 dispatch
    If RD2Rw(&H12E2A&) <> 0 Then GoTo L13ace
    If RD2Rw(&H12E2C&) <> 0 Then GoTo L13a62
    If RD2Rw(TUNNEL) <> 0 Then GoTo L13b84
    If RD2Rw(LADDER) <> 0 Then
        ' $138c6 on a ladder
        RD2Wb &H1695D&, RD2Rb(&H1695D&) And &HFE&
        d1 = RD2Rw(RY)
        d6 = 0
        If (d0 And &H1&) <> 0 Then
            d6 = &HFFFE&
        ElseIf (d0 And &H2&) <> 0 Then
            d6 = 2
        End If
        RD2Ww RVY, d6
        d1 = (d1 + d6) And &HFFFF&
        RD2Ww RD2_PVY, d6
        RD2Ww RD2_PY, d1
        RD2Ww RD2_PX, RD2Rw(RX)
        RD2Ww RD2_PACT, &HFFFF&
        Call RD2CollideProbe
        integ = U32Wrap(d1 * 65536#)
        yword = d1
        GoTo L13194
    End If

    RD2Ww &H12E1C&, 0
    RD2Ww &H12E1E&, 0
    RD2Ww &H12E20&, 0
    RD2Ww &H12E22&, 0
    RD2Ww &H12E24&, 0
    RD2Ww &H12E28&, 0

    v = (RD2Rw(RVY) + &H80&) And &HFFFF&
    If v >= &H8000& Then v = v - &H10000&
    If v > &H800& Then v = &H800&
    RD2Ww RVY, v
    RD2Ww RD2_PVY, v

    ' d1 = (vy << 8) + long(RY); SWAP; probe y = high word of the sum.
    ' EXTL sign-extends the 16-bit velocity before the 32-bit <<8.
    longRY = U32OfLong(RD2Rl(RY))
    integ = U32Wrap(v * 256#)
    integ = U32Wrap(integ + longRY)
    yword = Int(integ / 65536#) And &HFFFF&
    RD2Ww RD2_PY, yword
    RD2Ww RD2_PX, RD2Rw(RX)
    RD2Ww RD2_PACT, &HFFFF

    If RD2Rw(CROUCH) <> 0 Then Call RD2CollideCrouch Else Call RD2CollideProbe

L13194:
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20) <> 0 Then GoTo L13a62

    ' $131b2 standing on an actor: y follows the platform
    If (d7 And &H40&) <> 0 Then
        d1 = (RD2Rw(RD2_PPLY) - &H15&) And &HFFFF&
        RD2Ww RD2_PY, d1
        RD2Wl RY, d1 * 65536#
        RD2Ww ONFLOOR, 1
        RD2Ww &H12E2E&, RD2Rw(RD2_PPDX)
        RD2Ww RD2_PACT, 0
        If RD2Rw(CROUCH) <> 0 Then Call RD2CollideCrouch Else Call RD2CollideProbe
        d7 = RD2Rb(RD2_PRES)
        If (d7 And &H20&) <> 0 Then GoTo L13a62
        yword = d1
        If (d7 And &H6&) <> 0 Then GoTo L13234
        d6 = &H100
        GoTo L13348
    End If

    ' ---- $13194 -> $1321e floor dispatch ----
    isFloor = ((d7 And &H4&) <> 0) Or ((d7 And &H2&) <> 0 And S16(RD2Rw(RVY)) >= 0)
    isHead = ((d7 And &H4&) = 0) And ((d7 And &H2&) <> 0) And (S16(RD2Rw(RVY)) < 0)
    If isFloor Then
        If RD2Rw(LADDER) <> 0 And (d7 And &H10&) <> 0 And RD2Rw(CROUCH) = 0 Then GoTo L13476
        ' $1327a ladder mount
        If (d7 And &H10&) <> 0 And RD2Rw(CROUCH) = 0 Then
            If (d0 And &H80&) = 0 And (d0 And &H2&) <> 0 Then
                d2 = RD2Rw(RX) And &H1F&
                If S16(d2) < &HA& Then
                    d2 = (RD2Rw(RX) And &HF0&) Or &H4&
                    RD2Ww RX, d2
                    RD2Ww LADDER, 1
                    GoTo L13476
                End If
            End If
        End If
        ' $1327a floor
        RD2Ww LADDER, 0
        RD2Ww ONFLOOR, 1
        ' y := aligned probe row ((y + $0c) | 7) - $14, fraction cleared
        yword = (((yword + &HC&) And &HFFFF&) Or &H7&)
        yword = (yword - &H14&) And &HFFFF&
        RD2Wl RY, yword * 65536#
        d6 = &H100
        ' $13348
L13348:
        RD2Ww RVY, d6
        d6 = &HFA00&
        If (d7 And &H1&) <> 0 Then
            If RD2Rw(&H1239C&) = 1 Then
                d6 = &HFE00&
            ElseIf RD2Rw(&H1239C&) = 5 Then
                RD2Ww RVY, &HF781&
            End If
        End If
        ' $13390
        If RD2Rw(CROUCH) <> 0 Then
            If RD2Rw(&H12E16&) <> 0 Then GoTo L134ac
            RD2Ww CROUCH, 0
            If (d0 And &H2&) <> 0 Then RD2Ww CROUCH, 1
            GoTo L134ac
        End If
        If (d0 And &H80&) <> 0 Then
            ' $133ee fire held
            If (d0 And &H1&) <> 0 Then GoTo L13912
            RD2Ww &H12E26&, 0
            If (d0 And &H2&) <> 0 Then GoTo L13976
            If (d0 And &HFF&) = RD2Rb(&H12EF2&) Then GoTo L1394e
            If (d0 And &H4&) <> 0 Then
                RD2Ww RFACE, 1
                Call RD2Snd(&H2D&, 0)
                RD2Ww &H12EF4&, &HA&
                RD2Wb &H12EF2&, d0 And &HFF
                GoTo L1394e
            End If
            If (d0 And &H8&) = 0 Then GoTo L134ac
            RD2Ww RFACE, 0
            Call RD2Snd(&H2D&, 0)
            RD2Ww &H12EF4&, &HA&
            RD2Wb &H12EF2&, d0 And &HFF
            GoTo L1394e
        End If
        If (d0 And &H1&) <> 0 Then
            RD2Ww RVY, d6
            If (d7 And &H10&) = 0 And (d7 And &H8&) <> 0 Then RD2Ww LADDER, 1
            GoTo L134ac
        End If
        If (d0 And &H2&) <> 0 Then RD2Ww CROUCH, 1
    ElseIf isHead Then
L13234:
        ' $13234 head hit: snap to the ladder column, then y to the next row
        If RD2Rw(LADDER) <> 0 Then
            d2 = RD2Rw(RX) And &H1F&
            If S16(d2) < &HA& Then
                d2 = (RD2Rw(RX) And &HF0&) Or &H4&
                RD2Ww RX, d2
            End If
        End If
        yword = ((yword Or &H7&) + 1) And &HFFFF&
        integ = U32Wrap(yword * 65536#)
        RD2Ww RVY, &H100
        GoTo L13476
    Else
        ' $13476 air/head: keep the integrated 16.16 y
L13476:
        RD2Wl RY, ToS32(integ)
        If RD2Rw(CROUCH) <> 0 And RD2Rw(&H12E16&) = 0 Then RD2Ww CROUCH, 0
        If (d0 And &H3&) <> 0 And (d7 And &H8&) <> 0 Then RD2Ww LADDER, 1
    End If

L134ac:
    If RD2Rw(LADDER) <> 0 And (d7 And &H8&) = 0 Then
        RD2Ww LADDER, 0
        If S16(RD2Rw(RVY)) < 0 Then RD2Ww RVY, &HFE00&
    End If

    ' horizontal input -> d6 displacement
    If (d0 And &H4&) <> 0 Then
        RD2Ww RFACE, 1
        d6 = &HFFFE
        If (d7 And &H1&) <> 0 Then
            If RD2Rw(&H1239C&) = 4 Then
                d6 = &HFFFF&
                RD2Ww &H12E20&, 1
            ElseIf RD2Rw(&H1239C&) = 2 Then
                RD2Ww &H12E22&, 1
            End If
        End If
    ElseIf (d0 And &H8&) <> 0 Then
        RD2Ww RFACE, 0
        d6 = 2
        If (d7 And &H1&) <> 0 Then
            If RD2Rw(&H1239C&) = 4 Then
                d6 = 1
                RD2Ww &H12E20&, 1
            ElseIf RD2Rw(&H1239C&) = 2 Then
                RD2Ww &H12E22&, 1
            End If
        End If
    Else
        d6 = 0
        If (d7 And &H1&) = 0 Or RD2Rw(&H1239C&) <> 2 Then
            RD2Ww RWALK, &HFFFF&
        Else
            RD2Ww &H12E1E&, 1
            d6 = 2
            If RD2Rw(RFACE) <> 0 Then d6 = &HFFFE&
        End If
    End If
    d6 = (d6 + RD2Rw(&H12E2E&)) And &HFFFF&
    d2 = (RD2Rw(RX) + d6) And &HFFFF&

    ' $1361c level-edge clamp: latch the exit side for $14362
    If S16(d6) <> 0 Then
        If S16(d6) < 0 Then
            If S16(d2) < 0 Then
                d2 = 0
                RD2Ww &H14360&, 1
            End If
        ElseIf S16(d2) >= &HE8& Then
            d2 = &HE8&
            RD2Ww &H14360&, 2
        End If
    End If

    RD2Ww RD2_PY, RD2Rw(RY)
    RD2Ww RD2_PVY, &HFFFF
    RD2Ww RD2_PX, d2
    RD2Ww RD2_PACT, &HFFFF
    If RD2Rw(CROUCH) <> 0 Then Call RD2CollideCrouch Else Call RD2CollideProbe
L13606:
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L13a62

    If (d7 And &H2&) <> 0 Then
        If S16(d6) < 0 Then
            d2 = (d2 + &HC&) And &HFFFF&
        Else
            d2 = (d2 + 3) And &HFFFF&
        End If
        d2 = d2 And &HFFF8&
        d2 = (d2 - 4) And &HFFFF&
        RD2Ww RX, d2
    Else
        RD2Ww RX, d2
        If RD2Rw(LADDER) <> 0 And (d7 And &H8&) = 0 Then RD2Ww LADDER, 0
    End If

    ' ---- $13662 frame choice ----
L13662:
    If RD2Rw(TUNNEL) <> 0 Then
        RD2Ww RFRAME, &HC&
        GoTo L138b0
    End If
    If RD2Rw(LADDER) <> 0 Then
        If RD2Rw(RX) <> RD2Rw(&H12E12&) Or RD2Rw(RY) <> RD2Rw(&H12E10&) Then
            RD2Ww &H12E30&, (RD2Rw(&H12E30&) + 1) And 3
            If RD2Rw(&H12E30&) = 0 Then Call RD2Snd(&H31&, 0)
        End If
        RD2Ww RFRAME, &H1A&
        If ((RD2Rw(RX) Xor RD2Rw(RY)) And &H4&) <> 0 Then RD2Ww RFRAME, &H1B&
        GoTo L13a4e
    End If
    If RD2Rw(ONFLOOR) = 0 Then
        RD2Ww RFRAME, 8
        If RD2Rw(CROUCH) <> 0 Then RD2Ww RFRAME, 6
        GoTo L138b0
    End If
    If RD2Rw(&H12EF4&) <> 0 Then
        ' melee animation frames
        If RD2Rw(RFACE) <> 0 Then
            RD2Ww &H12EF6&, RD2Rw(RX)
            RD2Ww &H12EF8&, (RD2Rw(RY) + 8) And &HFFFF&
            RD2Ww RFRAME, &H17&
        Else
            RD2Ww &H12EF6&, (RD2Rw(RX) + &H18&) And &HFFFF&
            RD2Ww &H12EF8&, (RD2Rw(RY) + 8) And &HFFFF&
            RD2Ww RFRAME, &HA&
        End If
        GoTo L13a4e
    End If
    If RD2Rw(&H12E24&) <> 0 Then
        RD2Ww RFRAME, 9
        GoTo L138b0
    End If
    If RD2Rw(&H12E28&) <> 0 Then
        RD2Ww RFRAME, 0
        If RD2Rw(&H16B36&) <> 0 Then RD2Ww RFRAME, &HB&
        GoTo L138b0
    End If
    If RD2Rw(&H12E1E&) <> 0 Then
        RD2Ww RFRAME, 6
        If RD2Rw(CROUCH) <> 0 Then GoTo L138b0
        a0 = &H12E4C&
        d1 = 3
        d2 = &H28&
        GoTo L13844
    End If
    If RD2Rb(&H12EF2&) <> 0 Then
        RD2Ww RFRAME, 0
        GoTo L138b0
    End If

    a0 = &H12E56&
    d2 = &H20&
    RD2Ww RFRAME, 6
    If RD2Rw(CROUCH) = 0 Then
        a0 = &H12E42&
        d2 = &H28&
        RD2Ww RFRAME, 0
    End If
    If RD2Rw(RWALK) = &HFFFF& Then
        RD2Ww RWALK, 0
        GoTo L138b0
    End If
    d1 = 1
    If RD2Rw(&H12E20&) = 0 Then
        d1 = 4
        If RD2Rw(&H12E22&) = 0 Then d1 = 2
    End If
L13844:
    d1 = (d1 + RD2Rw(RWALK)) And &HFFFF&
    If Not (S16(d1) < S16(d2)) Then d1 = (d1 - d2) And &HFFFF&
    RD2Ww RWALK, d1
    d1 = (d1 \ 4) And &HFFFF&
    If RD2Rw(CROUCH) <> 0 Then
        If (d1 And 1) <> 0 Then Call RD2Snd(&H32&, 0)
    Else
        If d1 = 2 Or d1 = 5 Or d1 = 7 Or d1 = 0 Then Call RD2Snd(&H31&, 0)
    End If
    RD2Ww RFRAME, RD2Rb(a0 + d1)

L138b0:
    If RD2Rw(RFACE) <> 0 Then RD2Ww RFRAME, (RD2Rw(RFRAME) + &HD&) And &HFFFF&

L13a4e:
    RD2Ww &H1662C&, (RD2Rw(RY) - RD2Rw(&H12E10&)) And &HFFFF&
    Exit Sub

L13912:
    ' fire + up: laser ($13912 / $13d58)
    Call RD2Snd(&H10&, 0)
    RD2Ww &H12E24&, 1
    If RD2Rw(&H12E26&) <> 0 Then GoTo L1394e
    If RD2Rw(&H176F4&) = 0 Then
        Call RD2Snd(&H30&, 0)
        RD2Ww &H12E26&, 1
        GoTo L1394e
    End If
    If RD2Rw(&H16902&) = 0 Then
        RD2Ww &H16902&, 1
        RD2Ww &H176F4&, (RD2Rw(&H176F4&) - 1) And &HFFFF&
        RD2Ww &H176F2&, &HFFFF&
        RD2Ww &H16908&, (RD2Rw(RY) + 7) And &HFFFF&
        If RD2Rw(RFACE) = 0 Then
            RD2Ww &H16926&, 8
            RD2Ww &H16904&, RD2Rw(RX)
            RD2Ww &H12E26&, &HFFFF&
            RD2Ww &H16910&, &H1F&
            If RD2Rw(TUNNEL) <> 0 Then RD2Ww &H16910&, &H92&
        Else
            RD2Ww &H16926&, &HFFF8&
            RD2Ww &H16904&, RD2Rw(RX)
            RD2Ww &H12E26&, &HFFFF&
            RD2Ww &H16910&, &H1E&
            If RD2Rw(TUNNEL) <> 0 Then RD2Ww &H16910&, &H93&
        End If
        GoTo L13662
    End If

L1394e:
    If (d7 And &H1&) = 0 Then GoTo L13662
    If RD2Rw(&H1239C&) <> 2 Then GoTo L13662
    RD2Ww &H12E1E&, 1
    GoTo L134ac

L13976:
    ' fire + down: bomb ($13976)
    RD2Ww &H12E28&, 1
    If RD2Rw(&H17702&) = 0 Then GoTo L1394e
    If RD2Rw(&H16B12&) <> 0 Then GoTo L1394e
    RD2Ww &H16B12&, 1
    RD2Ww &H17702&, (RD2Rw(&H17702&) - 1) And &HFFFF&
    RD2Ww &H17700&, &HFFFF&
    RD2Ww &H16B14&, RD2Rw(RX)
    RD2Ww &H16B16&, 0
    RD2Ww &H16B18&, (RD2Rw(RY) + 5) And &HFFFF&
    RD2Ww &H16B1A&, 0
    RD2Ww &H16B1E&, &H100&
    RD2Ww &H16B34&, 0
    RD2Wl &H16B30&, &H12E5E&
    RD2Ww &H16B36&, 0
    If (d0 And &H4&) <> 0 Then
        RD2Ww RFACE, 1
        RD2Ww &H16B36&, &HFE00&
        GoTo L13662
    End If
    If (d0 And &H8&) = 0 Then GoTo L13662
    RD2Ww RFACE, 0
    RD2Ww &H16B36&, &H200&
    GoTo L13662

L13a62:
    ' $13a62 death
    Call RD2Snd(&HA&, 0)
    RD2Ww &H12E2C&, 0
    RD2Ww &H12E2A&, &HFFFF&
    RD2Ww &H17710&, (RD2Rw(&H17710&) - 1) And &HFFFF&
    RD2Ww &H1770E&, &HFFFF&
    RD2Ww &H1696C&, 0
    RD2Ww RWALK, 0
    RD2Ww &H16962&, 0
    RD2Ww RVY, &HFB00&
    RD2Ww RFACE, 2
    If RD2Rws(RX) >= &H74& Then RD2Ww RFACE, &HFFFE&

L13ace:
    ' $13ace dead: fall
    v = (RD2Rw(RVY) + &H80&) And &HFFFF&
    If v >= &H8000& Then v = v - &H10000&
    If v > &H800& Then v = &H800&
    RD2Ww RVY, v
    integ = U32Wrap(v * 256#)
    integ = U32Wrap(integ + U32OfLong(RD2Rl(RY)))
    RD2Wl RY, ToS32(integ)
    RD2Ww RX, (RD2Rw(RX) + RD2Rw(RFACE)) And &HFFFF&
    d1 = RD2Rw(RWALK)
    d1 = (d1 And &HFF00&) Or (((d1 And &HFF&) + 1) And 3)
    RD2Ww RWALK, d1
    d1 = (d1 And &HFF00&) Or ((d1 And &HFF&) \ 2)
    If S16(RD2Rw(RVY)) < 0 Then
        RD2Ww RFRAME, (d1 + &H1C&) And &HFFFF&
        RD2Ww &H1696E&, &HFFFF&
        Exit Sub
    End If
    d1 = (d1 And &HFF00&) Or (((d1 And &HFF&) * 4) And &HFF&)
    d1 = (d1 + &H95&) And &HFFFF&
    a0 = &H13E04&
    a6 = &H169B2&
    For n = 0 To 3
        RD2Ww a6, 1
        RD2Ww a6 + &H14&, &HFFFF&
        RD2Ww a6 + &HE&, d1
        d1 = (d1 + 1) And &HFFFF&
        RD2Ww a6 + 2, (RD2Rw(RX) + RD2Rw(a0)) And &HFFFF&
        a0 = a0 + 2
        RD2Ww a6 + 6, (RD2Rw(RY) + RD2Rw(a0)) And &HFFFF&
        a0 = a0 + 2
        a6 = a6 + &H58&
    Next n
    RD2Ww &H1695A&, 0
    Exit Sub

L13b84:
    ' $13b84 tunnel
    RD2Ww &H12E1C&, 0
    RD2Ww &H12E1E&, 0
    RD2Ww &H12E20&, 0
    RD2Ww &H12E22&, 0
    RD2Ww &H12E24&, 0
    RD2Ww &H12E28&, 0
    RD2Ww LADDER, 0
    d1 = (RD2Rw(RVY) + &H40&) And &HFFFF&
    If S16(d1) > &H400& Then d1 = &H400&
    If (d0 And &H1&) <> 0 Then
        d1 = (d1 - &HC0&) And &HFFFF&
        If S16(d1) < -&H400& Then d1 = &HFC00&
    ElseIf (d0 And &H2&) <> 0 Then
        d1 = (d1 + &H80&) And &HFFFF&
        If S16(d1) > &H400& Then d1 = &H400&
    End If
    RD2Ww RVY, d1
    RD2Ww RD2_PVY, d1
    integ = U32Wrap(S16(d1) * 256#)
    integ = U32Wrap(integ + U32OfLong(RD2Rl(RY)))
    yword = Int(integ / 65536#) And &HFFFF&
    RD2Ww RD2_PY, yword
    RD2Ww RD2_PX, RD2Rw(RX)
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2CollideProbe
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L13a62
    If (d7 And &H4&) <> 0 Then GoTo L13c6a
    If (d7 And &H2&) = 0 Then GoTo L13c86
    If S16(RD2Rw(RVY)) >= 0 Then GoTo L13c6a
    yword = ((yword Or &H7&) + 1) And &HFFFF&
    integ = U32Wrap(yword * 65536#)
    RD2Ww RVY, 0
    GoTo L13c86

L13c6a:
    yword = (((yword + &HC&) And &HFFFF&) Or &H7&)
    yword = (yword - &H14&) And &HFFFF&
    integ = U32Wrap(yword * 65536#)
    RD2Ww RVY, 0

L13c86:
    RD2Wl RY, ToS32(integ)
    d6 = 0
    If (d0 And &H4&) <> 0 Then
        d6 = &HFFFC&
        RD2Ww RFACE, 1
        Call RD2Snd(&H32&, 0)
    ElseIf (d0 And &H8&) <> 0 Then
        d6 = 4
        RD2Ww RFACE, 0
        Call RD2Snd(&H32&, 0)
    End If
    d2 = (RD2Rw(RX) + d6) And &HFFFF&
    If S16(d6) <> 0 Then
        If S16(d6) < 0 Then
            If S16(d2) < 0 Then
                d2 = 0
                RD2Ww &H14360&, 1
            End If
        ElseIf S16(d2) >= &HE8& Then
            d2 = &HE8&
            RD2Ww &H14360&, 2
        End If
    End If
    RD2Ww RD2_PY, RD2Rw(RY)
    RD2Ww RD2_PVY, &HFFFF&
    RD2Ww RD2_PX, d2
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2CollideProbe
    GoTo L13606

fail:
    Call RKLogLine("rd2: player frame failed " & CStr(Err.Number) & ": " & Err.Description)
End Sub

Private Function S16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then S16 = v - &H10000& Else S16 = v
End Function

Private Function ToS32(ByVal u As Double) As Long
    u = u - Int(u / 4294967296#) * 4294967296#
    If u >= 2147483648# Then u = u - 4294967296#
    ToS32 = CLng(u)
End Function

Private Function U32Wrap(ByVal v As Double) As Double
    U32Wrap = v - Int(v / 4294967296#) * 4294967296#
End Function

Private Function U32OfLong(ByVal v As Long) As Double
    If v < 0 Then U32OfLong = v + 4294967296# Else U32OfLong = v
End Function
