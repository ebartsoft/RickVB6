Attribute VB_Name = "RD2Level"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 level start (rd2_level.c): 142a0, 14300, 12f08, 14458, 1300e, 18516,
' plus the actor-table and spawn-pointer setup used at load time.
' ---------------------------------------------------------------------------

Public Sub RD2LevelStart()
    Dim a0 As Long
    Dim d0 As Long, d1 As Long, d2 As Long, d3 As Long
    Dim d4 As Long, d5 As Long, d6 As Long, d7 As Long

    RD2Ww &H144C2&, 0
    If RD2Rw(&H3EFB6&) = 0 Then Call RD2Snd(RD2Rw(&H1239C&) + 3, 0)
    Call RD2Flow18186(0)
    a0 = &H14250& + RD2Extw((RD2Rw(&H1239C&) - 1) * 4)
    a0 = RD2Rl(a0)
    d0 = RD2Rw(a0)
    d1 = RD2Rw(a0 + 2)
    d2 = RD2Rw(a0 + 4)
    d3 = RD2Rw(a0 + 6)
    d4 = RD2Rw(a0 + 8)
    d5 = 0
    d6 = 0
    d7 = RD2Rw(a0 + 10)
    Call RD2Level14300(d0, d1, d2, d3, d4, d5, d6, d7)
    Call RD2Level14222
End Sub

Private Sub RD2Level14222()
    If RD2Rw(&H3EFB6&) = 0 Then Exit Sub
    RD2Ww &H3EFB8&, 0
    RD2Wl &H3EFBA&, &H3EFC0&
    RD2Wb &H3EFBE&, 0
    RD2Wb &H3EFBF&, 0
End Sub

Public Sub RD2Level14300(ByVal d0 As Long, ByVal d1 As Long, ByVal d2 As Long, ByVal d3 As Long, _
                          ByVal d4 As Long, ByVal d5 As Long, ByVal d6 As Long, ByVal d7 As Long)
    Call RD2Level1704c(&H167A2&)
    Call RD2Level12f08
    RD2Ww &H1695C&, d2
    RD2Ww &H16960&, d3
    RD2Ww &H1697E&, d4
    RD2Ww &H12E18&, d5
    RD2Ww &H12E1A&, d6
    RD2Ww &H12E14&, d7
    Call RD2Level14458(d0, d1)
    Call RD2Level16474
    Call RD2Level16630
    ' 157b4: stop the bonus timer.
    RD2Ww &H157AC&, 0
    Call RD2Level14542
    RD2Ww &H14592&, &HFFFF&
    Call RD2Spawn14594
    RD2Ww &H14592&, 0
End Sub

Public Sub RD2Level1704c(ByVal a6 As Long)
    Do While RD2Rws(a6) >= 0
        RD2Ww a6 + &H0, 0
        RD2Wl a6 + &H16, 0
        RD2Ww a6 + &H1A, 0
        RD2Ww a6 + &H1C, 0
        RD2Wl a6 + &H1E, 0
        RD2Ww a6 + &H22, 0
        RD2Ww a6 + &H10, 0
        a6 = a6 + &H58
    Loop
End Sub

Private Sub RD2Level12f08()
    Dim a As Long
    Dim d7 As Long

    a = &H12E14&
    Do While a <= &H12E2E&
        RD2Ww a, 0
        a = a + 2
    Loop
    RD2Ww &H14360&, 0
    RD2Ww &H1695A&, 1
    RD2Ww &H1696C&, 1
    RD2Ww &H1696A&, 0
    RD2Ww &H1696E&, 0
    RD2Ww &H16962&, 0
    RD2Ww &H1697C&, 0
    RD2Ww &H1697E&, 0
    RD2Ww &H12EF4&, 0
    RD2Wb &H12EF2&, 0
    RD2Ww &H16B12&, 0
    RD2Ww &H16B5E&, 0
    RD2Ww &H16902&, 0
    RD2Ww &H12E30&, 0
    RD2Ww &H16966&, &H100
    a = &H169B2&
    d7 = 3
    Do
        RD2Ww a, 0
        If d7 = 0 Then Exit Do
        d7 = d7 - 1
        a = a + &H58
    Loop
End Sub

' $142fc respawn: ammo/bombs := 6 then 14300 from the checkpoint.
Public Sub RD2Level142fc()
    Call RD2Score17760
    Call RD2Level14300(RD2Rw(&H12E3E&), RD2Rw(&H12E40&), RD2Rw(&H12E3A&), RD2Rw(&H12E3C&), _
                       RD2Rw(&H12E32&), RD2Rw(&H12E34&), RD2Rw(&H12E36&), RD2Rw(&H12E38&))
End Sub

Public Sub RD2Level1300e()
    RD2Ww &H12E32&, RD2Rw(&H1697E&)
    RD2Ww &H12E34&, RD2Rw(&H12E18&)
    RD2Ww &H12E36&, RD2Rw(&H12E1A&)
    RD2Ww &H12E38&, RD2Rw(&H12E14&)
    RD2Ww &H12E3A&, RD2Rw(&H1695C&)
    RD2Ww &H12E3C&, RD2Rw(&H16960&)
    RD2Ww &H12E3E&, RD2Rw(&H16464&)
    RD2Ww &H12E40&, RD2Rw(&H16462&)
End Sub

Public Sub RD2Level14458(ByVal d0 As Long, ByVal d1 As Long)
    Dim a0 As Long
    Dim v As Long

    RD2Ww &H16464&, d0
    a0 = &H54C00& + RD2Extw(d0 * 8)
    RD2Wl &H1646A&, RD2Rw(a0) + &H56400&
    RD2Ww &H16466&, 0
    RD2Ww &H16468&, (RD2Rw(a0 + 2) * 8) And &HFFFF&
    RD2Wl &H1435C&, RD2Rw(a0 + 4) + &H54C00&
    RD2Wl &H144C4&, RD2Rw(a0 + 6) + &H54C00&
    RD2Ww &H16462&, d1
    Call RD2Level1300e
    Call RD2Level18516
End Sub

Private Sub RD2Level18516()
    ' Fixed reseed $121901F9 / $160566F9, written byte for byte.
    RD2Wb &H18562&, &H12
    RD2Wb &H18563&, &H19
    RD2Wb &H18564&, &H1
    RD2Wb &H18565&, &HF9
    RD2Wb &H18566&, &H16
    RD2Wb &H18567&, &H5
    RD2Wb &H18568&, &H66
    RD2Wb &H18569&, &HF9
End Sub

Private Sub RD2Level14542()
    Dim a0 As Long
    a0 = RD2Rl(&H144C4&)
    If a0 <> 0 Then
        Do While RD2Rb(a0) <> 0
            If RD2Rws(&H16462&) <= (RD2Rb(a0 + 1) * 8) Then Exit Do
            a0 = a0 + ((RD2Rb(a0 + 3) And 3) * 4) + 4
        Loop
    End If
    RD2Wl &H144C8&, a0
End Sub

' $14362 exit-trigger scan (called at the end of the frame).
Public Sub RD2Level14362()
    Dim a0 As Long
    Dim d0 As Long, d1 As Long, d2 As Long
    Dim b0 As Long

    If RD2Rw(&H14360&) = 0 Then Exit Sub
    a0 = RD2Rl(&H1435C&)
    Do
        b0 = RD2Rb(a0)
        If b0 = 0 Then Exit Sub
        If (b0 And 3) = RD2Rw(&H14360&) Then
            d2 = ((RD2Rw(&H16462&) And &HFFF8&) + RD2Rw(&H16960&) + &H14&) And &HFFFF&
            d2 = (d2 \ 8) And &HFFFF&
            If (d2 And &HFF&) = RD2Rb(a0 + 1) Then Exit Do
        End If
        a0 = a0 + 4
    Loop

    RD2Ww &H144C2&, 0
    If (b0 And &H40&) <> 0 Then RD2Ww &H144C2&, 1
    If RD2Rw(&H17990&) <> 0 Then
        If (b0 And &H80&) <> 0 Then
            RD2Ww &H115E0&, &HFFFF&
            Exit Sub
        End If
    ElseIf (b0 And &H90&) = &H90& Then
        RD2Ww &H115E0&, &HFFFF&
        Exit Sub
    End If
    RD2Ww &H12E14&, 0
    If (b0 And &H20&) <> 0 Then RD2Ww &H12E14&, &HFFFF&
    d0 = RD2Rb(a0 + 2)
    d1 = (RD2Rb(a0 + 3) * 8) And &HFFFF&
    d2 = (RD2Rw(&H16960&) + &H14&) And &HFFF8&
    d1 = (d1 - d2) And &HFFFF&
    d2 = RD2Rw(&H16462&) And 7
    d1 = ((d1 And &HFFF8&) Or d2) And &HFFFF&
    Call RD2Level14434(d0, d1)
End Sub

' $14434 transition to submap d0 at scroll d1.
Private Sub RD2Level14434(ByVal d0 As Long, ByVal d1 As Long)
    If RD2Rw(&H1695C&) = 0 Then
        RD2Ww &H1695C&, &HE8&
        Call RD2Render18abe(d0, d1)
    Else
        RD2Ww &H1695C&, 0
        Call RD2Render18bb2(d0, d1)
    End If
End Sub

Public Function RD2Extw(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then RD2Extw = v - &H10000& Else RD2Extw = v
End Function
