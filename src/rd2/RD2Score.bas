Attribute VB_Name = "RD2Score"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 score, lives, ammo, bombs, HUD counters and the bonus timer
' (rd2_score.c, $1771c-$178da and $157b4-$15868).
'
' Score and bonus bytes are packed BCD; every add/subtract goes through a
' decimal-adjust step that carries the 68000 X flag, exactly like abcd/sbcd.
' Word counters wrap to 16 bits (W16) and the words the 68000 compares as
' signed are read with RD2Rws.
'
' Skipped: all sound calls ($1a6aa).
' (no host renderer yet; the RAM side of $177a8 is kept).
' ---------------------------------------------------------------------------

Private Const SCORE_B0 As Long = &H176E4&           ' packed BCD, high byte
Private Const SCORE_B1 As Long = &H176E5&
Private Const SCORE_B2 As Long = &H176E6&
Private Const SCORE_DIGITS As Long = &H176E8&       ' 6 unpacked digit bytes
Private Const SCORE_TMP As Long = &H17896&          ' abcd scratch long
Private Const SCORE_DIRTY As Long = &H176F0&
Private Const COUNTER_BASE As Long = &H176F2&       ' 3 slots, $0e apart
Private Const LIVES As Long = &H17710&
Private Const BONUS_ON As Long = &H157AC&
Private Const BONUS_VAL As Long = &H157B0&
Private Const BONUS_TICK As Long = &H157AE&
Private Const BONUS_STEP As Long = &H1586C&         ' BCD word $0010

Private Const DEMO_FLAG As Long = &H3EFB6&          ' RD2_DEMO from rd2_game.h

' 16-bit wrap with sign, like the W() macro of the reference.
Private Function W16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then W16 = v - &H10000& Else W16 = v
End Function

' Packed-BCD add of one byte with the X flag (abcd).
Private Function ScoreAbcd(ByVal dst As Long, ByVal src As Long, ByRef x As Long) As Long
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
    ScoreAbcd = ((hi * 16) + lo) And &HFF&
End Function

' Packed-BCD subtract of one byte with the X flag (sbcd).
Private Function ScoreSbcd(ByVal dst As Long, ByVal src As Long, ByRef x As Long) As Long
    Dim lo As Long
    Dim hi As Long

    lo = (dst And &HF&) - (src And &HF&) - x
    hi = (dst \ 16) - (src \ 16)
    If lo < 0 Then
        lo = lo + 10
        hi = hi - 1
    End If
    x = 0
    If hi < 0 Then
        x = 1
        hi = hi + 10
    End If
    ScoreSbcd = ((hi * 16) + lo) And &HFF&
End Function

' $1771c new game: score := 0, lives := 6.
Public Sub RD2Score1771c()
    RD2Wb SCORE_B0, 0
    RD2Wb SCORE_B1, 0
    RD2Wb SCORE_B2, 0
    RD2Wl SCORE_DIGITS, 0
    RD2Ww SCORE_DIGITS + 4, 0
    RD2Ww SCORE_DIRTY, &HFFFF&
    RD2Ww LIVES, 6
    RD2Ww &H1770E&, &HFFFF&
End Sub

' $17760 ammo := 6, bombs := 6.
Public Sub RD2Score17760()
    RD2Ww COUNTER_BASE + 2, 6                     ' ammo count
    RD2Ww COUNTER_BASE, &HFFFF&                   ' ammo dirty
    RD2Ww &H17702&, 6                             ' bomb count
    RD2Ww &H17700&, &HFFFF&                       ' bomb dirty
End Sub

' $17782 extra life, at most 6.
Public Sub RD2Score17782()
    Dim d0 As Long

    d0 = W16(RD2Rws(LIVES) + 1)
    If d0 > 6 Then d0 = 6
    RD2Ww LIVES, d0
    RD2Ww &H1770E&, &HFFFF&
End Sub

' $177a8 HUD: score digits, then the 3 counter slots at $176f2/$17700/$1770e
' (14 bytes each: +0 dirty, +2 count, +4 column, +5 icon glyph, +6 six-byte
' string). The rd2_19272 text draw is skipped, the RAM side is kept.
Public Sub RD2Score177a8()
    Dim a6 As Long, a0 As Long
    Dim d7 As Long, d0 As Long

    If RD2Rw(SCORE_DIRTY) <> 0 Then
        Call RD2Render19272(4, 0, &H176E8&)
    End If
    a6 = COUNTER_BASE
    For d7 = 0 To 2
        If RD2Rw(a6) <> 0 Then
            a0 = a6 + 6
            RD2Wl a0, &H20202020&
            RD2Ww a0 + 4, &H2020&
            d0 = RD2Rws(a6 + 2)
            Do While d0 <> 0
                RD2Wb a0, RD2Rb(a6 + 5)
                a0 = a0 + 1
                d0 = d0 - 1
            Loop
            ' rd2_19272(rd2_rb(a6 + 4), 0, a6 + 6): slot text
            Call RD2Render19272(RD2Rb(a6 + &H4&), 0, a6 + &H6&)
            RD2Ww a6, 0
        End If
        a6 = a6 + &HE&
    Next d7
End Sub

' $17810 add score, d0 = BCD long (low 3 bytes added).
Public Sub RD2Score17810(ByVal d0 As Long)
    Dim x As Long
    Dim b As Long

    If RD2Rw(DEMO_FLAG) = 0 Then
        RD2Wl SCORE_TMP, d0
        x = 0
        ' andi #$ee,ccr ; abcd x3
        RD2Wb SCORE_B2, ScoreAbcd(RD2Rb(SCORE_B2), RD2Rb(SCORE_TMP + 3), x)
        RD2Wb SCORE_B1, ScoreAbcd(RD2Rb(SCORE_B1), RD2Rb(SCORE_TMP + 2), x)
        RD2Wb SCORE_B0, ScoreAbcd(RD2Rb(SCORE_B0), RD2Rb(SCORE_TMP + 1), x)
        b = RD2Rb(SCORE_B2)
        RD2Wb SCORE_DIGITS + 5, b And &HF&
        RD2Wb SCORE_DIGITS + 4, b \ 16
        b = RD2Rb(SCORE_B1)
        RD2Wb SCORE_DIGITS + 3, b And &HF&
        RD2Wb SCORE_DIGITS + 2, b \ 16
        b = RD2Rb(SCORE_B0)
        RD2Wb SCORE_DIGITS + 1, b And &HF&
        RD2Wb SCORE_DIGITS, b \ 16
    End If
    RD2Ww SCORE_DIRTY, &HFFFF&
End Sub

' $1789a end-of-game tally: lives + 1 times $100000, ammo times $5000,
' bombs times $10000.
Public Sub RD2Score1789a()
    Dim d1 As Long

    d1 = RD2Rws(LIVES)
    Do
        Call RD2Score17810(&H100000&)
        d1 = W16(d1 - 1)
    Loop While d1 <> -1

    d1 = RD2Rws(&H176F4&)
    Do
        d1 = W16(d1 - 1)
        If d1 = -1 Then Exit Do
        Call RD2Score17810(&H5000&)
    Loop

    d1 = RD2Rws(&H17702&)
    Do
        d1 = W16(d1 - 1)
        If d1 = -1 Then Exit Do
        Call RD2Score17810(&H10000&)
    Loop
End Sub

' ---- bonus timer ---- ($157b4-$15868)

' $157b4 stop (silent).
Public Sub RD2Score157b4()
    RD2Ww BONUS_ON, 0
End Sub

' $157be start. a0 is unused (C: (void)a0); sound $1a6aa(0x11, 0) skipped.
Public Sub RD2Score157be(ByVal a0 As Long)
    If RD2Rw(BONUS_ON) <> 0 Then Exit Sub
    RD2Ww BONUS_ON, &HFFFF&
    RD2Wl BONUS_VAL, &H2000&
    RD2Ww BONUS_TICK, &H19&
    Call RD2Snd(&H11&, 0)
End Sub

' $157f4 stop with award; latches the spawn record at a0.
' Sound $1a6aa(1, 0) skipped.
Public Sub RD2Score157f4(ByVal a0 As Long)
    If RD2Rw(BONUS_ON) = 0 Then Exit Sub
    RD2Ww BONUS_ON, 0
    Call RD2Score17810(RD2Rl(BONUS_VAL))
    Call RD2Snd(1, 0)
    RD2Wb a0, RD2Rb(a0) Or &H80&
End Sub

' $15826 per frame: -10 every 25 frames (two low BCD bytes only).
Public Sub RD2Score15826()
    Dim x As Long

    If RD2Rw(BONUS_ON) = 0 Then Exit Sub
    RD2Ww BONUS_TICK, RD2Rw(BONUS_TICK) - 1
    If RD2Rw(BONUS_TICK) <> 0 Then Exit Sub
    RD2Ww BONUS_TICK, &H19&
    x = 0
    ' andi #$ee,ccr ; sbcd x2
    RD2Wb &H157B3&, ScoreSbcd(RD2Rb(&H157B3&), RD2Rb(&H1586D&), x)
    RD2Wb &H157B2&, ScoreSbcd(RD2Rb(&H157B2&), RD2Rb(BONUS_STEP), x)
    If RD2Rl(BONUS_VAL) = 0 Then RD2Ww BONUS_ON, 0
End Sub
