Attribute VB_Name = "RD2Render"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 level window renderer (rd2_render.c): $16474, $165a6, $165fc, $16630,
' animated background slots $175c6/$175f2/$18538 and $1856a/$185a6.
' ---------------------------------------------------------------------------

Private Const TILE_MASK_BASE As Long = &H56D00&
Private Const TILE_PIX_BASE As Long = &H57D00&
Private Const WINDOW_BASE As Long = &H65300&

' $16474 window generation.
Public Sub RD2Render16474()
    Dim a0 As Long, a1 As Long
    Dim d0 As Long, d1 As Long
    Dim d2 As Long

    On Error GoTo fail
    a0 = RD2Rl(&H1646A&)
    a1 = WINDOW_BASE
    d1 = ((RD2Rw(&H16462&) And &HFFF8&) \ 8) And &HFFFF&
    d0 = d1
    d1 = (((d1 And &HFFFC&) \ 4) * 8) And &HFFFF&
    a0 = a0 + d1
    RD2Wl &H1646E&, a0
    d0 = d0 And 3
    RD2Ww &H16472&, d0

    If d0 <> 0 Then
        Call RD2Render165a6(a0, a1, d0, 4 - d0)
        For d2 = 9 To 0 Step -1
            Call RD2Render165fc(a0, a1)
        Next d2
    Else
        For d2 = 9 To 0 Step -1
            Call RD2Render165fc(a0, a1)
        Next d2
    End If
    If RD2Rw(&H16472&) <> 0 Then
        Call RD2Render165a6(a0, a1, 0, RD2Rw(&H16472&))
    End If
    Exit Sub

fail:
    Call RKLogLine("rd2: 16474 fail a0=" & Hex$(a0) & " a1=" & Hex$(a1) & _
                   " d0=" & CStr(d0) & " d1=" & CStr(d1) & " d2=" & CStr(d2) & _
                   " err=" & CStr(Err.Number))
End Sub

' $165a6 partial block rows.
Private Sub RD2Render165a6(ByRef a0 As Long, ByRef a1 As Long, ByVal d0 As Long, ByVal d1 As Long)
    Dim a2 As Long, a3 As Long, a4 As Long, dst As Long
    Dim n As Long, k As Long
    Dim d2 As Long

    a4 = TILE_MASK_BASE + ((d0 And 3) * 4)
    dst = a1
    n = (d1 - 1) And 3
    For d2 = 0 To 7
        a2 = a4 + (RD2Rb(a0) * 16)
        a0 = a0 + 1
        a3 = dst
        For k = 0 To n
            RD2Wl a3, RD2Rl(a2)
            a2 = a2 + 4
            a3 = a3 + &H20&
        Next k
        dst = dst + 4
    Next d2
    a1 = a1 + ((n + 1) * &H20&)
End Sub

' $165fc full block row.
Private Sub RD2Render165fc(ByRef a0 As Long, ByRef a1 As Long)
    Dim a2 As Long
    Dim d2 As Long

    On Error GoTo fail
    For d2 = 0 To 7
        a2 = TILE_MASK_BASE + (RD2Rb(a0) * 16)
        a0 = a0 + 1
        RD2Wl a1, RD2Rl(a2)
        a1 = a1 + 4
        RD2Wl a1 + &H1C&, RD2Rl(a2 + 4)
        RD2Wl a1 + &H3C&, RD2Rl(a2 + 8)
        RD2Wl a1 + &H5C&, RD2Rl(a2 + 12)
    Next d2
    a1 = a1 + &H60&
    Exit Sub

fail:
    Call RKLogLine("rd2: 165fc fail a0=" & Hex$(a0) & " a1=" & Hex$(a1) & _
                   " a2=" & Hex$(a2) & " d2=" & CStr(d2) & " err=" & CStr(Err.Number))
End Sub

' $18dac every frame: advance the 8 animated-tile slots.
Public Sub RD2Render18dac()
    Dim a6 As Long
    Dim d0 As Long, d1 As Long
    Dim a0 As Long, a1 As Long, a2 As Long
    Dim r As Long

    If RD2Rw(&H17392&) = 0 Then Exit Sub
    a6 = RD2Rl(&H18DA8&)
    For d0 = 0 To 7
        If (RD2Rb(a6) And &H80) <> 0 Then
            a6 = &H17394&
        Else
            If RD2Rb(a6) <> 0 Then
                d1 = RD2Rb(a6 + 1)
                d1 = (d1 And &HFC) Or ((d1 + 1) And 3)
                RD2Wb a6 + 1, d1
                a0 = &H5A500& + 40 * d1
                a1 = RD2Rl(a6 + 6)
                a2 = RD2Rl(a6 + 10)
                For r = 0 To 7
                    RD2Wb a1, RD2Rb(a0)
                    RD2Wb a1 + 2, RD2Rb(a0 + 1)
                    RD2Wb a1 + 4, RD2Rb(a0 + 2)
                    RD2Wb a1 + 6, RD2Rb(a0 + 3)
                    RD2Wb a2, RD2Rb(a0 + 4)
                    a0 = a0 + 5
                    a1 = a1 + &H80&
                    a2 = a2 + &H28&
                Next r
            End If
            a6 = a6 + &HE&
        End If
    Next d0
    RD2Wl &H18DA8&, a6
End Sub

' $19316 text into the off-screen picture $68000.
Public Sub RD2Render19316(ByVal d0 As Long, ByVal d1 As Long, ByVal a0 As Long)
    Dim a1 As Long, a2 As Long, a3 As Long
    Dim g As Long
    Dim r As Long
    Dim dv As Long
    Dim low As Long, high As Long
    Dim u As Double

    a1 = &H68000& + RD2RenderTextOffset(d0, d1)
    Do
        g = RD2Rb(a0)
        a0 = a0 + 1
        If g = &HFF Then Exit Sub
        a3 = &H3CE54& + g * 32
        For r = 0 To 7
            dv = RD2Rl(a3 + 4 * r)
            u = U32(dv)
            a2 = a1 + &HA0& * r
            RD2Wb a2, Int(u / 16777216#) And &HFF
            RD2Wb a2 + 2, Int(u / 65536#) And &HFF
            RD2Wb a2 + 4, Int(u / 256#) And &HFF
            RD2Wb a2 + 6, CLng(u - Int(u / 256#) * 256#)
        Next r
        a1 = a1 Xor 1
        If (a1 And 1) = 0 Then
            low = a1 And &HFFFF&
            high = (a1 \ 65536) * 65536
            a1 = high + ((low + 8) And &HFFFF&)
        End If
    Loop
End Sub

Private Function RD2RenderTextOffset(ByVal d0 As Long, ByVal d1 As Long) As Long
    Dim d7 As Long

    d7 = d0 And 1
    d0 = d0 And &HFFFE&
    d7 = (d7 + ((d0 * 4) And &HFFFF&)) And &HFFFF&
    d1 = (d1 * 256) And &HFFFF&
    d7 = (d7 + d1) And &HFFFF&
    d1 = (d1 * 4) And &HFFFF&
    d7 = (d7 + d1) And &HFFFF&
    If d7 >= &H8000& Then d7 = d7 - &H10000&
    RD2RenderTextOffset = d7
End Function

' $16630 after level start.
Public Sub RD2Render16630()
    RD2Ww &H1662C&, 0
    RD2Ww &H1662E&, RD2Rw(&H16462&) And 7
    Call RD2Render175c6
    Call RD2Render1856a
End Sub

' $175c6 reset animated-tile slots.
Private Sub RD2Render175c6()
    Dim a6 As Long
    RD2Ww &H17392&, 0
    RD2Wl &H18DA8&, &H17394&
    a6 = &H17394&
    Do While (RD2Rb(a6) And &H80) = 0
        RD2Wb a6, 0
        a6 = a6 + &HE&
    Loop
End Sub

' $175f2 register an animated tile slot.
Private Sub RD2Render175f2(ByVal d0 As Long, ByVal a0 As Long, ByVal a3 As Long, ByVal a4 As Long)
    Dim a6 As Long
    Dim f As Long

    If RD2Rws(&H17392&) >= &H28 Then Exit Sub
    a6 = &H17394&
    Do
        f = RD2Rb(a6)
        If (f And &H80) <> 0 Then Exit Sub
        If f = 0 Then
            RD2Wb a6, 1
            d0 = ((d0 + 8) And &HFF) * 4
            d0 = d0 And &HFF
            Call RD2Render18538
            d0 = (d0 + (RD2Rb(&H18568&) And 3)) And &HFF
            RD2Wb a6 + 1, d0
            RD2Wl a6 + 2, a0
            RD2Wl a6 + 6, a3
            RD2Wl a6 + 10, a4
            RD2Ww &H17392&, (RD2Rw(&H17392&) + 1) And &HFFFF&
            Exit Sub
        End If
        a6 = a6 + &HE&
    Loop
End Sub

' $18538 PRNG step (byte-exact 32-bit rotate/sub/xor).
Public Sub RD2Render18538()
    Dim a0 As Long, a1 As Long, a2 As Long, a3 As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim lo As Long

    a0 = RD2Rb(&H18562&)
    a1 = RD2Rb(&H18563&)
    a2 = RD2Rb(&H18564&)
    a3 = RD2Rb(&H18565&)
    b0 = RD2Rb(&H18566&)
    b1 = RD2Rb(&H18567&)
    b2 = RD2Rb(&H18568&)
    b3 = RD2Rb(&H18569&)

    ' rol.l #3 on a
    Dim r0 As Long, r1 As Long, r2 As Long, r3 As Long
    r0 = ((a0 * 8) Or (a1 \ 32)) And &HFF
    r1 = ((a1 * 8) Or (a2 \ 32)) And &HFF
    r2 = ((a2 * 8) Or (a3 \ 32)) And &HFF
    r3 = ((a3 * 8) Or (a0 \ 32)) And &HFF

    lo = (r2 * 256) + r3
    lo = (lo - 7) And &HFFFF&
    lo = lo Xor ((b2 * 256) + b3)
    r2 = (lo \ 256) And &HFF
    r3 = lo And &HFF

    RD2Wb &H18562&, b0
    RD2Wb &H18563&, b1
    RD2Wb &H18564&, b2
    RD2Wb &H18565&, b3
    RD2Wb &H18566&, r0
    RD2Wb &H18567&, r1
    RD2Wb &H18568&, r2
    RD2Wb &H18569&, r3
End Sub

Private Function U32(ByVal v As Long) As Double
    If v < 0 Then U32 = v + 4294967296# Else U32 = v
End Function

Private Function ToS32(ByVal u As Double) As Long
    u = u - Int(u / 4294967296#) * 4294967296#
    If u >= 2147483648# Then u = u - 4294967296#
    ToS32 = CLng(u)
End Function

' $1856a full render.
Private Sub RD2Render1856a()
    Dim d2 As Long
    Dim a0 As Long, a1 As Long, a2 As Long

    a0 = &H65400&
    a1 = &H68000&
    a2 = &H65800&
    Call RD2Render185a6(&H653E0&, &H6FC00&, &H67EC0&)
    For d2 = &H19 To 0 Step -1
        Call RD2Render185a6(a0, a1, a2)
        a0 = a0 + 32
        a1 = a1 + &H400&
        a2 = a2 + &H140&
    Next d2
End Sub

' $185a6 row renderer.
Private Sub RD2Render185a6(ByVal a0 As Long, ByVal a1 As Long, ByVal a2 As Long)
    Dim d1 As Long, half As Long
    Dim a3 As Long, a4 As Long, a5 As Long
    Dim id As Long
    Dim r As Long

    a2 = a2 + 4
    For d1 = 0 To &HF
        For half = 0 To 1
            a3 = a1 + half
            a4 = a2 + half
            id = RD2Rb(a0)
            If id >= &HF8& Then Call RD2Render175f2(id, a0, a3, a4)
            a0 = a0 + 1
            a5 = TILE_PIX_BASE + 40 * id
            For r = 0 To 7
                RD2Wb a3, RD2Rb(a5)
                RD2Wb a3 + 2, RD2Rb(a5 + 1)
                RD2Wb a3 + 4, RD2Rb(a5 + 2)
                RD2Wb a3 + 6, RD2Rb(a5 + 3)
                a5 = a5 + 4
                RD2Wb a4, RD2Rb(a5)
                a5 = a5 + 1
                a3 = a3 + &H80&
                a4 = a4 + &H28&
            Next r
        Next half
        a1 = a1 + 8
        a2 = a2 + 2
    Next d1
End Sub

' ---------------------------------------------------------------------------
' Vertical scroll ($16658) and the submap slide transitions ($18abe/$18bb2).
' The window/bitmap copies are still to be added; their RAM-visible state is
' reproduced here.
' ---------------------------------------------------------------------------

Private Function S16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then S16 = v - &H10000& Else S16 = v
End Function

Private Function W16(ByVal v As Long) As Long
    W16 = v And &HFFFF&
End Function

Private Function Bit16(ByVal n As Long) As Long
    Bit16 = Int(32768# / (2 ^ n))
End Function

Private Function Bit8(ByVal n As Long) As Long
    Bit8 = Int(128# / (2 ^ n))
End Function

' $16658 every frame
Public Sub RD2Render16658()
    Dim d1 As Long

    If RD2Rw(&H12E2A&) <> 0 Then Exit Sub
    d1 = S16(RD2Rws(&H16960&) - (RD2Rw(&H16462&) And 7))
    If d1 < &H9B& Then
        If S16(RD2Rw(&H1662C&)) < 0 Then Call RD2Render166ae
        Exit Sub
    End If
    If d1 < &H86& Then Exit Sub
    If S16(RD2Rw(&H1662C&)) > 0 Then Call RD2Render16718
End Sub

' $166ae scroll up
Private Sub RD2Render166ae()
    Dim d0 As Long, d1 As Long

    d0 = S16(RD2Rw(&H16462&))
    d1 = d0
    d0 = S16(W16(d0 + S16(RD2Rw(&H1662C&))))
    If d0 < S16(RD2Rw(&H16466&)) Then
        RD2Ww &H1662C&, W16(RD2Rw(&H16466&) - RD2Rw(&H16462&))
        d0 = S16(RD2Rw(&H16466&))
    End If
    RD2Ww &H16462&, W16(d0)
    If d1 = d0 Then Exit Sub
    d1 = S16(W16((d1 And 7) + S16(RD2Rw(&H1662C&))))
    If d1 >= 0 Then
        Call RD2Render16786
        Exit Sub
    End If
    Call RD2RenderAnimShift(&H20&)
    Call RD2Render1653e
    Call RD2Render1884c
    Call RD2Render16786
    Call RD2Actors171a4(8)
    Call RD2Spawn14542
End Sub

' $16718 scroll down
Private Sub RD2Render16718()
    Dim d0 As Long, d1 As Long

    d0 = S16(RD2Rw(&H16462&))
    d1 = d0
    d0 = S16(W16(d0 + S16(RD2Rw(&H1662C&))))
    If d0 > S16(RD2Rw(&H16468&)) Then
        RD2Ww &H1662C&, W16(RD2Rw(&H16468&) - RD2Rw(&H16462&))
        d0 = S16(RD2Rw(&H16468&))
    End If
    RD2Ww &H16462&, W16(d0)
    If d1 = d0 Then Exit Sub
    d1 = S16(W16((d1 And 7) + S16(RD2Rw(&H1662C&))))
    If d1 <= 7 Then
        Call RD2Render16786
        Exit Sub
    End If
    Call RD2RenderAnimShift(-&H20&)
    Call RD2Render164de
    Call RD2Render1888e
    Call RD2Render16786
    Call RD2Actors171a4(-8)
    Call RD2Spawn14542
End Sub

' $16786 apply the pending scroll delta
Private Sub RD2Render16786()
    RD2Ww &H1662E&, (RD2Rw(&H1662E&) + RD2Rw(&H1662C&)) And &HFF&
End Sub

' $17644 / $17694: move the registered animated-slot window pointers.
Private Sub RD2RenderAnimShift(ByVal delta As Long)
    Dim a6 As Long
    Dim f As Long
    Dim d0 As Long

    If RD2Rw(&H17392&) = 0 Then Exit Sub
    a6 = &H17394&
    Do
        f = RD2Rb(a6)
        If f = 0 Then
            a6 = a6 + &HE&
        ElseIf (f And &H80&) <> 0 Then
            Exit Sub
        Else
            d0 = RD2Rl(a6 + 2) + delta
            If (delta > 0 And d0 >= &H65740&) Or (delta < 0 And d0 < &H65400&) Then
                RD2Wb a6, 0
                RD2Ww &H17392&, W16(RD2Rw(&H17392&) - 1)
            Else
                RD2Wl a6 + 2, d0
            End If
            a6 = a6 + &HE&
        End If
    Loop
End Sub

' $170ce/$170d4/$170f2: draw every live scene record into a1.
Private Sub RD2Render170ce(ByVal a6 As Long, ByVal a1 As Long)
    Call RD2Render170d4(a6, a1)
    Call RD2Render170f2(a6, a1)
End Sub

' $170d4: records with +$14 == 0
Private Sub RD2Render170d4(ByVal a6 As Long, ByVal a1 As Long)
    Dim st As Long

    Do
        st = RD2Rws(a6)
        If st < 0 Then Exit Sub
        If st <> 0 And RD2Rw(a6 + &H14&) = 0 Then Call RD2Render17116(a6, a1)
        a6 = a6 + &H58&
    Loop
End Sub

' $170f2: records with +$14 != 0 (clear the latch, then draw)
Private Sub RD2Render170f2(ByVal a6 As Long, ByVal a1 As Long)
    Dim st As Long

    Do
        st = RD2Rws(a6)
        If st < 0 Then Exit Sub
        If st <> 0 And RD2Rw(a6 + &H14&) <> 0 Then
            RD2Ww a6 + &H14&, 0
            Call RD2Render17116(a6, a1)
        End If
        a6 = a6 + &H58&
    Loop
End Sub

' $17116: locate a record's sprite and blit it.
Private Sub RD2Render17116(ByVal a6 As Long, ByVal a1 As Long)
    Dim a0 As Long, d7 As Long
    Dim d0 As Long, d1 As Long
    Dim masked As Long

    d7 = RD2Rw(a6 + &HE&)
    If d7 = &HFE& Then Exit Sub
    a0 = &H37274&
    If S16(d7) >= &HC0& Then
        a0 = &H5FE00&
        d7 = (d7 - &HC0&) And &HFFFF&
    ElseIf S16(d7) >= &H80& Then
        a0 = &H3A844&
        d7 = (d7 - &H80&) And &HFFFF&
    ElseIf S16(d7) >= &H40& Then
        a0 = &H5AA00&
        d7 = (d7 - &H40&) And &HFFFF&
    End If
    d7 = (d7 * 16) And &HFFFF&
    a0 = a0 + S16(d7)
    d7 = (d7 * 4) And &HFFFF&
    a0 = a0 + S16(d7)
    d7 = (d7 * 4) And &HFFFF&
    a0 = a0 + S16(d7)
    d0 = S16(W16(RD2Rws(a6 + &H2&) + &H20&))
    d1 = S16(W16(RD2Rws(a6 + &H6&) - &H38&))
    masked = 0
    If RD2Rw(a6 + &H12&) <> 0 Then masked = 1
    Call RD2RenderBlit(a6, d0, d1, a0, a1, masked)
End Sub

' blit: one 32-pixel-wide, 21-line sprite into the planar screen at a1.
Private Sub RD2RenderBlit(ByVal a6 As Long, ByVal sx As Long, ByVal sy As Long, _
                          ByVal a0 As Long, ByVal a1 As Long, ByVal masked As Long)
    Dim rows As Long, skip As Long, r As Long, i As Long
    Dim sil As Long
    Dim src As Long, line As Long, mline As Long
    Dim ph(0 To 3) As Long, plw(0 To 3) As Long
    Dim uh As Long, ul As Long, pv As Long
    Dim bit As Long, x As Long, ga As Long, m As Long, w As Long, pl As Long
    Dim sv As Long

    If RD2Rws(a6 + &H10&) < 0 Then
        RD2Ww a6 + &H10&, 0
        If (RD2Rb(&H18EDC&) And &H80&) <> 0 Then Exit Sub
    End If
    sy = S16(W16(sy - (RD2Rw(&H16462&) And 7)))
    If sy <= -13 Or sy >= &HC8& Or sx < 0 Or sx >= &H120& Then Exit Sub
    If sy < 8 Then
        skip = S16(W16(8 - sy))
        rows = S16(W16(13 + sy))
        sy = 8
    ElseIf sy > &HB3& Then
        rows = S16(W16(&HC8& - sy))
    Else
        rows = 21
    End If
    sil = 0
    If RD2Rw(a6 + &H10&) <> 0 Then
        sil = 1
        RD2Ww a6 + &H10&, 0
    End If
    For r = 0 To rows - 1
        src = a0 + 16 * (skip + r)
        For pl = 0 To 3
            ph(pl) = RD2Rw(src + 4 * pl)
            plw(pl) = RD2Rw(src + 4 * pl + 2)
        Next pl
        uh = ph(0) Or ph(1) Or ph(2) Or ph(3)
        ul = plw(0) Or plw(1) Or plw(2) Or plw(3)
        line = a1 + 160 * (sy + r)
        mline = &H65800& + 40 * ((RD2Rw(&H1662E&) - 8 + sy + r) And &HFF&)
        For i = 0 To 31
            bit = Bit16(i And 15)
            If i < 16 Then sv = uh Else sv = ul
            If (sv And bit) <> 0 Then
                x = S16(W16(sx + i))
                If x >= 32 And x < 288 Then
                    If masked = 0 Or ((RD2Rb(mline + (x \ 8)) And Bit8(x And 7)) <> 0) Then
                        ga = line + (x \ 16) * 8
                        m = Bit16(x And 15)
                        For pl = 0 To 3
                            pv = ph(pl)
                            If i >= 16 Then pv = plw(pl)
                            w = RD2Rw(ga + 2 * pl)
                            If sil <> 0 Or (pv And bit) <> 0 Then
                                w = w Or m
                            Else
                                w = w And (Not m And &HFFFF&)
                            End If
                            RD2Ww ga + 2 * pl, w
                        Next pl
                    End If
                End If
            End If
        Next i
    Next r
End Sub

' $18abe left exit
Public Sub RD2Render18abe(ByVal d0 As Long, ByVal d1 As Long)
    Dim n As Long

    Call RD2RenderTransitionCommon(d0, d1)
    RD2Ww &H18ED8&, 1
    For n = 0 To &HF&
        Call RD2Render18b5c(&H68588& - (n * 8))
        Call RD2Render19216
        Call RD2Render191e6
    Next n
    RD2Ww &H18ED8&, 2
    Call RD2Render16630
End Sub

' $18bb2 right exit
Public Sub RD2Render18bb2(ByVal d0 As Long, ByVal d1 As Long)
    Dim n As Long

    Call RD2RenderTransitionCommon(d0, d1)
    RD2Ww &H18ED8&, 1
    For n = 0 To &HF&
        Call RD2Render18c50(&H68510& + (n * 8))
        Call RD2Render19216
        Call RD2Render191e6
    Next n
    RD2Ww &H18ED8&, 2
    Call RD2Render16630
End Sub

' transition_common for both exits.
Private Sub RD2RenderTransitionCommon(ByVal d0 As Long, ByVal d1 As Long)
    Call RD2Render18782
    RD2Ww &H1695A&, 0
    RD2Ww &H16902&, 0
    Call RD2Render170ce(&H167A2&, RD2Rl(&H18EDE&))
    RD2Ww &H1695A&, 1
    RD2Ww &H16B12&, 0
    Call RD2Level14458(d0, d1)
    Call RD2Render16474
    Call RD2Render188d0
    ' $157b4 stop the bonus timer.
    RD2Ww &H157AC&, 0
    Call RD2Spawn149c2
    Call RD2Spawn14542
    RD2Ww &H14592&, &HFFFF&
    Call RD2Spawn14594
    RD2Ww &H14592&, 0
    Call RD2Render170ce(&H167A2&, &H68000&)
    Call RD2Render19216
    Call RD2Render191e6
End Sub

' $170b6: draw the scene records into the draw screen.
Public Sub RD2Render170b6()
    Call RD2Render170ce(&H167A2&, RD2Rl(&H18EDE&))
End Sub

' ---------------------------------------------------------------------------
' Bitmap path: background copy ($18782), new picture ($188d0), slide copies
' ($18b5c/$18c50) and window row shifts ($164de/$1653e/$1884c/$1888e).
' ---------------------------------------------------------------------------

Private Function SetW(ByVal r As Long, ByVal v As Long) As Long
    SetW = (r \ 65536) * 65536 + (v And &HFFFF&)
End Function

Private Sub RD2RenderCopyBytes(ByVal dst As Long, ByVal src As Long, ByVal n As Long)
    Call RD2Copy(dst, src, n)
End Sub

' $18818: d0 lines of 128 bytes, 128 pitch -> 160 pitch.
Private Sub RD2Render18818(ByVal d0 As Long, ByVal a0 As Long, ByVal a1 As Long)
    Dim n As Long

    n = S16(d0)
    Do
        n = n - 1
        If n = -1 Then Exit Do
        Call RD2Copy(a1, a0, 128)
        a0 = a0 + 128
        a1 = a1 + 160
    Loop
End Sub

' $18782 background to the draw screen.
Public Sub RD2Render18782()
    Dim s As Long, e As Long
    Dim dst As Long

    s = RD2Rw(&H1662E&)
    e = (s + &HC0&) And &HFF&
    dst = RD2Rl(&H18EDE&) + &H510&
    If S16(e) > S16(s) Then
        Call RD2Render18818(&HC0&, &H68000& + s * 128, dst)
        Exit Sub
    End If
    Call RD2Render18818(e, &H68000&, dst + S16((&H100& - s) * &HA0&))
    Call RD2Render18818((&H100& - s) And &HFF&, &H68000& + s * 128, dst)
End Sub

' $188d0 new picture ($68510, 160 pitch) and mask ($65804).
Private Sub RD2Render188d0()
    Dim a0 As Long, a2 As Long, a3 As Long, a4 As Long, a5 As Long, d3 As Long
    Dim d1 As Long, d2 As Long, d6 As Long
    Dim d4 As Long, d5 As Long
    Dim r As Long

    RD2Ww &H1662E&, 0
    a0 = &H65400&
    d3 = &H68510&
    a4 = &H65804&
    d2 = &H17&
    d4 = RD2Rw(&H16462&) And 7
    If d4 <> 0 Then
        d5 = d4 * 5
        d4 = d4 Xor 7
        For d1 = &H1F& To 0 Step -1
            a2 = &H57D00& + 40 * RD2Rb(a0) + d5
            a0 = a0 + 1
            a3 = d3
            a5 = a4
            For d6 = 0 To S16(d4)
                RD2Wb a3, RD2Rb(a2): a2 = a2 + 1
                RD2Wb a3 + 2, RD2Rb(a2): a2 = a2 + 1
                RD2Wb a3 + 4, RD2Rb(a2): a2 = a2 + 1
                RD2Wb a3 + 6, RD2Rb(a2): a2 = a2 + 1
                RD2Wb a5, RD2Rb(a2): a2 = a2 + 1
                a3 = a3 + &HA0&
                a5 = a5 + &H28&
            Next d6
            d3 = d3 Xor 1
            If (d3 And 1) = 0 Then d3 = SetW(d3, d3 + 8)
            a4 = a4 + 1
        Next d1
        a4 = a4 + 8
        d3 = SetW(d3, d3 + &H20&)
        a4 = a4 + 40 * d4
        d3 = SetW(d3, d3 + 160 * d4)
        GoTo LastRows
    End If
FullRows:
    For d1 = &H1F& To 0 Step -1
        a2 = &H57D00& + 40 * RD2Rb(a0)
        a0 = a0 + 1
        a3 = d3
        a5 = a4
        For r = 0 To 7
            RD2Wb a3, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 2, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 4, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 6, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a5, RD2Rb(a2): a2 = a2 + 1
            a3 = a3 + &HA0&
            a5 = a5 + &H28&
        Next r
        d3 = d3 Xor 1
        If (d3 And 1) = 0 Then d3 = SetW(d3, d3 + 8)
        a4 = a4 + 1
    Next d1
    d3 = SetW(d3, d3 + &H480&)
    a4 = a4 + &H120&
LastRows:
    d2 = d2 - 1
    If d2 <> -1 Then GoTo FullRows
    d4 = RD2Rw(&H16462&) And 7
    If d4 = 0 Then Exit Sub
    For d1 = &H1F& To 0 Step -1
        a2 = &H57D00& + 40 * RD2Rb(a0)
        a0 = a0 + 1
        a3 = d3
        a5 = a4
        For d6 = 0 To S16(d4)
            RD2Wb a3, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 2, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 4, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a3 + 6, RD2Rb(a2): a2 = a2 + 1
            RD2Wb a5, RD2Rb(a2): a2 = a2 + 1
            a3 = a3 + &HA0&
            a5 = a5 + &H28&
        Next d6
        d3 = d3 Xor 1
        If (d3 And 1) = 0 Then d3 = SetW(d3, d3 + 8)
        a4 = a4 + 1
    Next d1
End Sub

' $18b5c left-exit slide step.
Private Sub RD2Render18b5c(ByVal a0 As Long)
    Dim a1 As Long, a2 As Long
    Dim d7 As Long

    a1 = RD2Rl(&H18EDA&) + &H510&
    a2 = RD2Rl(&H18EDE&) + &H510&
    For d7 = &HBF& To 0 Step -1
        Call RD2RenderCopyBytes(a2, a0, 8)
        Call RD2RenderCopyBytes(a2 + 8, a1, 120)
        a1 = a1 + 160
        a0 = a0 + 160
        a2 = a2 + 160
    Next d7
End Sub

' $18c50 right-exit slide step.
Private Sub RD2Render18c50(ByVal a0 As Long)
    Dim a1 As Long, a2 As Long
    Dim d7 As Long

    a1 = RD2Rl(&H18EDA&) + &H518&
    a2 = RD2Rl(&H18EDE&) + &H510&
    For d7 = &HBF& To 0 Step -1
        Call RD2RenderCopyBytes(a2, a1, 120)
        Call RD2RenderCopyBytes(a2 + 120, a0, 8)
        a1 = a1 + 160
        a0 = a0 + 160
        a2 = a2 + 160
    Next d7
End Sub

' $1884c / $1888e render one window row into the bitmap.
Private Sub RD2Render1884c()
    Dim d0 As Long
    d0 = ((RD2Rw(&H1662E&) And &HF8&) - 8) And &HFF&
    Call RD2Render185a6(&H65400&, &H68000& + 128 * d0, &H65800& + 40 * d0)
End Sub

Private Sub RD2Render1888e()
    Dim d0 As Long
    d0 = ((RD2Rw(&H1662E&) And &HF8&) + &HD0&) And &HFF&
    Call RD2Render185a6(&H65720&, &H68000& + 128 * d0, &H65800& + 40 * d0)
End Sub

' $164de window down one row.
Private Sub RD2Render164de()
    Dim a0 As Long, a1 As Long
    Dim i As Long

    For i = 0 To 39 * 32 - 1
        RD2Wb &H65300& + i, RD2Rb(&H65320& + i)
    Next i
    a0 = RD2Rl(&H1646E&) + &H50&
    a1 = &H657E0&
    Call RD2Render165a6(a0, a1, RD2Rw(&H16472&), 1)
    RD2Ww &H16472&, (RD2Rw(&H16472&) + 1) And 3
    If RD2Rw(&H16472&) = 0 Then RD2Wl &H1646E&, RD2Rl(&H1646E&) + 8
End Sub

' $1653e window up one row.
Private Sub RD2Render1653e()
    Dim a0 As Long, a1 As Long
    Dim i As Long

    For i = 38 * 32 + 31 To 0 Step -1
        RD2Wb &H65320& + i, RD2Rb(&H65300& + i)
    Next i
    a0 = RD2Rl(&H1646E&)
    RD2Ww &H16472&, (RD2Rw(&H16472&) - 1) And 3
    If RD2Rw(&H16472&) = 3 Then
        a0 = a0 - 8
        RD2Wl &H1646E&, a0
    End If
    a1 = &H65300&
    Call RD2Render165a6(a0, a1, RD2Rw(&H16472&), 1)
End Sub

' $19234: swap the two screen pointers ([$18edc]/[$18ee0] bit 7) and set
' the host video base. $19216 flips once; $191e6 only waits for the VBL.
Public Sub RD2Render19234()
    RD2Wb &H18EDC&, RD2Rb(&H18EDC&) Xor &H80&
    RD2Wb &H18EE0&, RD2Rb(&H18EE0&) Xor &H80&
End Sub

Public Sub RD2Render19216()
    Call RD2Render19234
End Sub

Public Sub RD2Render191e6()
    ' VBL wait only: no traced RAM state.
End Sub

' $19272: glyph string a0 at column d0, row d1, into both screens.
Public Sub RD2Render19272(ByVal d0 As Long, ByVal d1 As Long, ByVal a0 As Long)
    Dim a1 As Long, a2 As Long, a3 As Long
    Dim g As Long, r As Long, dv As Long
    Dim low As Long, high As Long
    Dim u As Double

    a1 = &H70000& + RD2RenderTextOffset(d0, d1)
    a2 = a1 + &H8000&
    Do
        g = RD2Rb(a0)
        a0 = a0 + 1
        If g = &HFF Then Exit Sub
        a3 = &H3CE54& + g * 32
        For r = 0 To 7
            dv = RD2Rl(a3 + 4 * r)
            u = U32(dv)
            RD2Wb a1 + &HA0& * r, Int(u / 16777216#) And &HFF
            RD2Wb a1 + &HA0& * r + 2, Int(u / 65536#) And &HFF
            RD2Wb a1 + &HA0& * r + 4, Int(u / 256#) And &HFF
            RD2Wb a1 + &HA0& * r + 6, CLng(u - Int(u / 256#) * 256#)
            RD2Wb a2 + &HA0& * r, Int(u / 16777216#) And &HFF
            RD2Wb a2 + &HA0& * r + 2, Int(u / 65536#) And &HFF
            RD2Wb a2 + &HA0& * r + 4, Int(u / 256#) And &HFF
            RD2Wb a2 + &HA0& * r + 6, CLng(u - Int(u / 256#) * 256#)
        Next r
        a1 = a1 Xor 1
        a2 = a2 Xor 1
        If (a2 And 1) = 0 Then
            low = a1 And &HFFFF&
            high = (a1 \ 65536) * 65536
            a1 = high + ((low + 8) And &HFFFF&)
            low = a2 And &HFFFF&
            high = (a2 \ 65536) * 65536
            a2 = high + ((low + 8) And &HFFFF&)
        End If
    Loop
End Sub

' $19388: clear both screens (32000 bytes each).
Public Sub RD2Render19388()
    Dim base As Long
    base = RD2Rl(&H18EDA&)
    Call RD2Fill(base, 0, 32000)
    base = RD2Rl(&H18EDE&)
    Call RD2Fill(base, 0, 32000)
End Sub

' $19116/$19106 palette pointer + 16 colour words.
Public Sub RD2Render19116(ByVal a0 As Long)
    RD2Wl &H18EE2&, a0
    Call RD2PlayPalette
End Sub

Public Sub RD2Render19106()
    Call RD2Render19116(&H18EE6&)
End Sub

' $1919e restore palette; $19134 fade in over eight host frames.
Public Sub RD2Render1919e()
    Call RD2PlayPalette
End Sub

Public Sub RD2Render19134()
    If gRd2NoWait Then Exit Sub
    Do While Not RKVideoFadeIn()
        Call RD2FlowVBL
    Loop
End Sub

' $1925a: (word col, word row, long string) records until a negative col.
Public Sub RD2Render1925a(ByVal a0 As Long)
    Do
        Dim d0 As Long
        d0 = RD2Rws(a0)
        If d0 < 0 Then Exit Sub
        Call RD2Render19272(d0, RD2Rw(a0 + 2), RD2Rl(a0 + 4))
        a0 = a0 + 8
    Loop
End Sub

' $194ce banner d0 (planes 0-1) into both screens.
Public Sub RD2Render194ce(ByVal d0 As Long)
    Dim a0 As Long, a1 As Long, a2 As Long
    Dim l As Long, g As Long

    a1 = RD2Rl(&H18EDA&)
    a2 = RD2Rl(&H18EDE&)
    If d0 = 3 Then
        a1 = a1 + &H3200&
        a2 = a2 + &H3200&
    End If
    a0 = &H35A74& + S16(W16(d0 * &H600&))
    For l = &H17& To 0 Step -1
        a1 = a1 + &H10&
        a2 = a2 + &H10&
        For g = &HF& To 0 Step -1
            RD2Wl a1, RD2Rl(a0)
            RD2Wl a2, RD2Rl(a0)
            a0 = a0 + 4
            a1 = a1 + 8
            a2 = a2 + 8
        Next g
        a1 = a1 + &H10&
        a2 = a2 + &H10&
    Next l
End Sub

' $17086 scene sprites into the draw screen.
Public Sub RD2Render17086()
    Call RD2Render170ce(&H16D7C&, RD2Rl(&H18EDE&))
End Sub

' $18caa copy the off-screen picture to the draw screen at (32, 8).
Public Sub RD2Render18caa()
    Dim a0 As Long, a1 As Long
    Dim d7 As Long
    a0 = &H68010&
    a1 = RD2Rl(&H18EDE&) + &H510&
    For d7 = &HBF& To 0 Step -1
        Call RD2Copy(a1, a0, 128)
        a0 = a0 + 160
        a1 = a1 + 160
    Next d7
End Sub

' $18d00 op 5 scene image: draw the image record a1 at column/row from a0.
Public Sub RD2Render18d00(ByVal a0 As Long, ByVal a1 As Long)
    Dim c As Long, r As Long, d7 As Long
    Dim a2 As Long, a3 As Long, a4 As Long, a5 As Long
    Dim d0 As Long, d1 As Long, k As Long, dv As Long
    Dim u As Double, low As Long, high As Long

    c = RD2Rw(a0 + 4)
    r = RD2Rw(a0 + 6)
    d7 = c And 1
    c = c And &HFFFE&
    d7 = (d7 + ((c * 4) And &HFFFF&)) And &HFFFF&
    r = (r * 256) And &HFFFF&
    d7 = (d7 + r) And &HFFFF&
    r = (r * 4) And &HFFFF&
    d7 = (d7 + r) And &HFFFF&
    a2 = &H68000& + S16(d7)
    a1 = a1 + 8
    a1 = a1 + RD2Rws(a0 + 8)
    a1 = a1 + S16(W16(RD2Rw(a0 + &HA&) * 32))
    For d1 = 0 To RD2Rw(a0 + &HE&) - 1
        a3 = a1
        a5 = a2
        For d0 = 0 To RD2Rw(a0 + &HC&) - 1
            a4 = &H3CE54& + S16(W16(RD2Rb(a3) * 32))
            a3 = a3 + 1
            For k = 0 To 7
                dv = RD2Rl(a4 + 4 * k)
                u = U32(dv)
                RD2Wb a5 + &HA0& * k, Int(u / 16777216#) And &HFF
                RD2Wb a5 + &HA0& * k + 2, Int(u / 65536#) And &HFF
                RD2Wb a5 + &HA0& * k + 4, Int(u / 256#) And &HFF
                RD2Wb a5 + &HA0& * k + 6, CLng(u - Int(u / 256#) * 256#)
            Next k
            a5 = a5 Xor 1
            If (a5 And 1) = 0 Then
                low = a5 And &HFFFF&
                high = (a5 \ 65536) * 65536
                a5 = high + ((low + 8) And &HFFFF&)
            End If
        Next d0
        a1 = a1 + &H20&
        a2 = a2 + &H500&
    Next d1
End Sub
