Attribute VB_Name = "RD2Shots"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 laser shot and bomb (rd2_player.c, $13e14-$14220).
'
' The C code keeps the 68000 data registers as 32-bit variables and uses the
' rd2_cpu.h helpers for the width-sensitive operations. They are reproduced
' here exactly: SETW replaces the low word (upper half kept), SETB replaces the
' low byte, SWAP exchanges the two halves and EXTL (== W16) sign-extends the
' low word to 32 bits. All of that wraps at 32 bits, which VB6 Long arithmetic
' does not, so the helpers below work on a Double copy of the unsigned value.
'
' The bomb is a fake actor record based at $16b12 (+$02 x, +$06 y, +$0c vy,
' +$0e frame, +$1e script, +$22 timer). Its x and y at $16b14/$16b18 are
' 16.16 longs whose integer part ends up in the high word after SWAP, so they
' are read and written with RD2Rl/RD2Wl and kept in Long form.
'
' Scratch cells: laser $16902 (active), $16904 (x), $16908 (y), $16926 (dx),
' $12efa/$12efc (front point); bomb $16b1e (vy), $16b30/$16b34/$16b36 (script,
' timer, dx), $16b5e (blast flag), $12efe/$12f00/$12f02/$12f04/$12f06
' (explosion active, timer, x, y, dx).
'
' Skipped: sound ($1a6aa) and the rd2_sys_box debug-highlight call of $14b7a.
' ---------------------------------------------------------------------------

Private Const RX As Long = &H1695C&
Private Const RY As Long = &H16960&
Private Const RVY As Long = &H16966&

Private Const RD2_PX As Long = &H15F0E&
Private Const RD2_PY As Long = &H15F10&
Private Const RD2_PVY As Long = &H15F12&
Private Const RD2_PRES As Long = &H15F14&
Private Const RD2_PACT As Long = &H15F16&
Private Const RD2_PPLY As Long = &H15F18&
Private Const RD2_PPDX As Long = &H15F1A&
Private Const RD2_PPDY As Long = &H15F1C&

' rd2_rw(RD2_MAP_PLAYING): the map currently played, 1..5.
Private Const MAP_PLAYING As Long = &H1239C&

' Laser shot.
Private Const LASER_ACTIVE As Long = &H16902&
Private Const LASER_X As Long = &H16904&
Private Const LASER_Y As Long = &H16908&
Private Const LASER_DX As Long = &H16926&
Private Const LASER_HITX As Long = &H12EFA&
Private Const LASER_HITY As Long = &H12EFC&

' Bomb (record base $16b12) and its explosion.
Private Const BOMB_STATE As Long = &H16B12&
Private Const BOMB_X As Long = &H16B14&
Private Const BOMB_Y As Long = &H16B18&
Private Const BOMB_VY As Long = &H16B1E&
Private Const BOMB_SCRIPT As Long = &H16B30&
Private Const BOMB_TIMER As Long = &H16B34&
Private Const BOMB_DX As Long = &H16B36&
Private Const BOMB_BLAST As Long = &H16B5E&
Private Const EXPL_TIMER As Long = &H12F00&
Private Const EXPL_ACTIVE As Long = &H12EFE&
Private Const EXPL_X As Long = &H12F02&
Private Const EXPL_Y As Long = &H12F04&
Private Const EXPL_DX As Long = &H12F06&

' Rick state used by $14b7a.
Private Const RICK_DEAD As Long = &H12E2A&
Private Const RICK_HIT As Long = &H12E2C&
Private Const RICK_CROUCH As Long = &H12E18&

' 16-bit wrap, signed result like the C W() macro. Same as EXTL on a register.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' Unsigned 32-bit view of a Long.
Private Function U32(ByVal v As Long) As Double
    If v < 0 Then U32 = v + 4294967296# Else U32 = v
End Function

' Wrap an unsigned 32-bit value back into a Long.
Private Function Wrap32(ByVal u As Double) As Long
    u = u - Int(u / 4294967296#) * 4294967296#
    If u >= 2147483648# Then u = u - 4294967296#
    Wrap32 = CLng(u)
End Function

' SETW(r,v): replace the low word, keep the upper half.
Private Function Setw(ByVal r As Long, ByVal v As Long) As Long
    Setw = Wrap32(Int(U32(r) / 65536#) * 65536# + (v And &HFFFF&))
End Function

' SETB(r,v): replace the low byte, keep the upper bits.
Private Function Setb(ByVal r As Long, ByVal v As Long) As Long
    Setb = Wrap32(Int(U32(r) / 256#) * 256# + (v And &HFF&))
End Function

' SWAP: exchange the two halves.
Private Function Swap32(ByVal v As Long) As Long
    Dim u As Double
    Dim hi As Double
    Dim lo As Double

    u = U32(v)
    hi = Int(u / 65536#)
    lo = u - hi * 65536#
    Swap32 = Wrap32(lo * 65536# + hi)
End Function

' asl.l #8, with the 32-bit wrap.
Private Function Shl8(ByVal v As Long) As Long
    Shl8 = Wrap32(U32(v) * 256#)
End Function

' add.l, with the 32-bit wrap.
Private Function Add32(ByVal a As Long, ByVal b As Long) As Long
    Add32 = Wrap32(U32(a) + U32(b))
End Function

' $14b7a check_box_vs_player (rd2_sys_box debug highlight skipped).
Private Function Shots14b7a(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long) As Long
    Dim d7 As Long

    Shots14b7a = 0
    If RD2Rw(RICK_DEAD) <> 0 Then Exit Function
    d7 = W16(RD2Rws(RX) + &H14&)
    If d0 >= d7 Then Exit Function
    d7 = W16(d7 - &H10&)
    If W16(d0 + d2) <= d7 Then Exit Function
    d7 = W16(RD2Rws(RY) + &H15&)
    If d1 >= d7 Then Exit Function
    If RD2Rw(RICK_CROUCH) = 0 Then
        d7 = RD2Rws(RY)
        If W16(d1 + d3) <= d7 Then Exit Function
        Shots14b7a = 1
        Exit Function
    End If
    d7 = W16(d7 - &H10&)
    If W16(d1 + d3) < d7 Then Exit Function                 ' blt: inclusive
    Shots14b7a = 1
End Function

' $13e14 laser shot
Public Sub RD2Shots13e14()
    Dim d0 As Long

    If RD2Rw(LASER_ACTIVE) = 0 Then Exit Sub
    d0 = 4
    If RD2Rws(LASER_DX) >= 0 Then d0 = &H14&
    d0 = Setw(d0, (d0 And &HFFFF&) + RD2Rw(LASER_X))
    RD2Ww RD2_PX, d0 And &HFFFF&
    RD2Ww RD2_PY, RD2Rw(LASER_Y)
    RD2Ww RD2_PY, W16(RD2Rw(RD2_PY) + 4)
    Call RD2Collide161fe
    If (RD2Rb(RD2_PRES) And &H2&) <> 0 Then GoTo Off
    d0 = Setw(d0, (d0 And &HFFFF&) + RD2Rw(LASER_DX))
    If W16(d0) < 0 Or W16(d0) > &HFF& Then GoTo Off       ' RWS(d0)
    RD2Ww LASER_HITX, d0 And &HFFFF&
    RD2Ww LASER_HITY, RD2Rw(RD2_PY)
    RD2Ww LASER_X, W16(RD2Rw(LASER_X) + RD2Rw(LASER_DX))
    Exit Sub

Off:
    RD2Ww LASER_ACTIVE, 0
End Sub

' $13e98 bomb
Public Sub RD2Shots13e98()
    Dim d0 As Long
    Dim d1 As Long
    Dim d2 As Long
    Dim d3 As Long
    Dim d5 As Long
    Dim d6 As Long                                          ' C declares d6 = 0
    Dim d7 As Long
    Dim st As Long

    RD2Ww EXPL_ACTIVE, 0
    RD2Ww EXPL_DX, 0
    st = RD2Rws(BOMB_STATE)
    If st < 1 Then Exit Sub
    If st > 1 Then GoTo L14152

    If RD2Rw(BOMB_BLAST) <> 0 Then GoTo L1410e
    If RD2Actors171bc(BOMB_STATE) <> 0 Then GoTo L1410e

    d1 = W16(RD2Rw(BOMB_VY) + &H80&)
    If W16(d1) > &H800& Then d1 = Setw(d1, &H800&)
    RD2Ww BOMB_VY, d1 And &HFFFF&
    RD2Ww RD2_PVY, d1 And &HFFFF&
    d1 = W16(d1)                                            ' EXTL
    d1 = Shl8(d1)
    d1 = Add32(d1, RD2Rl(BOMB_Y))
    d1 = Swap32(d1)
    If W16(d1) > &H130& Or W16(d1) < 0 Then GoTo L141c2
    RD2Ww RD2_PY, d1 And &HFFFF&
    RD2Ww RD2_PX, RD2Rw(BOMB_X)
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2Collide16278
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H40&) = 0 Then GoTo L13f88

    ' on an actor
    d1 = 0
    d1 = Setw(d1, RD2Rw(RD2_PPLY) - &H10&)
    RD2Ww RD2_PY, d1 And &HFFFF&
    d1 = Swap32(d1)
    RD2Wl BOMB_Y, d1
    d1 = Swap32(d1)
    RD2Ww EXPL_DX, RD2Rw(RD2_PPDX)
    RD2Ww RD2_PACT, 0
    Call RD2Collide16278
    d7 = RD2Rb(RD2_PRES)
    If (d7 And &H20&) <> 0 Then GoTo L1410e
    d7 = d7 And &H06&
    If d7 <> 0 Then GoTo L13fa8
    RD2Ww BOMB_VY, &H100&
    GoTo L14024

L13f88:
    If (d7 And &H04&) <> 0 Then GoTo L13fba
    If (d7 And &H02&) = 0 Then
        d1 = Swap32(d1)
        RD2Wl BOMB_Y, d1
        GoTo L14024
    End If
    If RD2Rws(BOMB_VY) >= 0 Then GoTo L13fba
L13fa8:
    d1 = Setb(d1, (d1 And &HFF&) Or 7)
    d1 = Setw(d1, (d1 And &HFFFF&) + 1)
    d1 = Swap32(d1)
    d1 = Setw(d1, 0)
    d1 = Swap32(d1)
    GoTo L13fca

L13fba:
    d1 = Setw(d1, (d1 And &HFFFF&) - 1)
    d1 = Setb(d1, (d1 And &HFF&) And &HF8&)
    d1 = Swap32(d1)
    d1 = Setw(d1, 0)
    d1 = Swap32(d1)
L13fca:
    d1 = Swap32(d1)
    RD2Wl BOMB_Y, d1
    If (d7 And &H20&) <> 0 Then GoTo L1410e
    If (d7 And &H01&) <> 0 Then
        If RD2Rw(MAP_PLAYING) = 3 Then
            d6 = Setw(d6, RD2Rw(BOMB_VY))
            If W16(d6) >= &H200& Then
                d6 = Setw(d6, W16(-W16(d6)))
                d6 = Setw(d6, (d6 And &HFFFF&) + &H60&)
                RD2Ww BOMB_VY, d6 And &HFFFF&
                GoTo L14024
            End If
        ElseIf RD2Rw(MAP_PLAYING) = 5 Then
            d6 = Setw(d6, &HF781&)
            GoTo L1401e
        End If
    End If
    d6 = Setw(d6, &H100&)
L1401e:
    RD2Ww BOMB_VY, d6 And &HFFFF&
L14024:
    d6 = Setw(d6, RD2Rw(BOMB_DX))
    d5 = 8
    If (d7 And &H01&) <> 0 Then
        If RD2Rw(MAP_PLAYING) = 1 Then GoTo L14064
        If RD2Rw(MAP_PLAYING) = 2 Then GoTo L14076
        If RD2Rw(MAP_PLAYING) = 4 Then d5 = Setw(d5, &H10&)
    End If
    If W16(d6) >= 0 Then
        d6 = Setw(d6, (d6 And &HFFFF&) - (d5 And &HFFFF&))
        If W16(d6) >= 0 Then GoTo L14066
    Else
        d6 = Setw(d6, (d6 And &HFFFF&) + (d5 And &HFFFF&))
        If W16(d6) < 0 Then GoTo L14066
    End If
L14064:
    d6 = 0
L14066:
    RD2Ww BOMB_DX, d6 And &HFFFF&
    d5 = Setw(d5, RD2Rw(EXPL_DX))
    d5 = Setw(d5, W16((d5 And &HFFFF&) * 256&))             ' asl.w #8
    d6 = Setw(d6, (d6 And &HFFFF&) + (d5 And &HFFFF&))
L14076:
    d2 = RD2Rl(BOMB_X)
    RD2Ww RD2_PY, RD2Rw(BOMB_Y)
    RD2Ww RD2_PVY, &HFFFF&
    d5 = d6
    d5 = Setw(d5, d6 And &HFFFF&)
    d5 = W16(d5)                                            ' EXTL
    d5 = Shl8(d5)
    d2 = Add32(d2, d5)
    d2 = Swap32(d2)
    If W16(d2) > &HE8& Then
        d2 = 0
        d2 = Setw(d2, &HE8&)
        RD2Ww BOMB_DX, 0
    ElseIf W16(d2) < 0 Then
        d2 = 0
        RD2Ww BOMB_DX, 0
    End If
    RD2Ww RD2_PX, d2 And &HFFFF&
    RD2Ww RD2_PACT, &HFFFF&
    Call RD2Collide16278
    If (RD2Rb(RD2_PRES) And &H2&) <> 0 Then                 ' wall
        d2 = Swap32(d2)
        d2 = Setw(d2, 0)
        d2 = Swap32(d2)
        If W16(d6) < 0 Then
            d2 = Setw(d2, (d2 And &HFFFF&) Or 7)
            d2 = Setw(d2, (d2 And &HFFFF&) + 1)
        Else
            d2 = Setw(d2, (d2 And &HFFFF&) - 1)
            d2 = Setb(d2, (d2 And &HFF&) And &HF8&)
        End If
    End If
    d2 = Swap32(d2)
    RD2Wl BOMB_X, d2
    If (RD2Rb(RD2_PRES) And &H20&) = 0 Then Exit Sub

L1410e:                                                     ' explode
    Call RD2Snd(&H13&, 0)
    RD2Ww BOMB_BLAST, 0
    RD2Ww BOMB_STATE, 2
    RD2Ww BOMB_TIMER, 0
    RD2Wl BOMB_SCRIPT, &H12ED6&
    RD2Ww BOMB_Y, W16(RD2Rw(BOMB_Y) - 5)
    RD2Ww EXPL_TIMER, 0
L14152:
    RD2Ww EXPL_TIMER, W16(RD2Rw(EXPL_TIMER) + 1)
    If Not (RD2Rws(EXPL_TIMER) > 7) Then
        RD2Ww EXPL_ACTIVE, 1
        RD2Ww EXPL_X, W16(RD2Rw(BOMB_X) + &HC&)
        RD2Ww EXPL_Y, W16(RD2Rw(BOMB_Y) + &HA&)
        d0 = W16(RD2Rw(EXPL_X) - &H10&)
        d1 = W16(RD2Rw(EXPL_Y) - &HE&)
        d2 = &H20&
        d3 = &H1C&
        If Shots14b7a(W16(d0), W16(d1), W16(d2), W16(d3)) <> 0 Then RD2Ww RICK_HIT, &HFFFF&
    End If
    If RD2Actors171bc(BOMB_STATE) = 0 Then Exit Sub
L141c2:
    RD2Ww BOMB_STATE, 0
End Sub
