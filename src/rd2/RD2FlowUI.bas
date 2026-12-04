Attribute VB_Name = "RD2FlowUI"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 title / attract, level picker, game over, hall of fame and name entry
' (rd2_flow.c $178dc-$1798c, $17a46-$17bb4, $17bda-$17d0c, $17e40-$17e9c,
' $17f22-$1817e).
'
' Every frame wait of the reference ($191e6) is one host frame through the
' RD2FlowHost glue: pump, input poll, joystick cell $1a4fb, 20 ms. The
' blocking screens therefore stay live while they run.
'
' Skipped, with a comment at each call site:
'   - everything in rd2_snd.c: play_sound ($1a6aa) and stop all sound
'     ($1a5d0);
'   - rd2_sys_info / the sound-engine cells are read straight from the RAM
'     model, which leaves them at 0, i.e. "idle".
' ---------------------------------------------------------------------------

Private Const JOY As Long = &H1A4FB&          ' RD2_JOY, bit7 fire
Private Const KEY As Long = &H1A4FC&          ' RD2_KEY, last raw IKBD byte
Private Const DEMO_FLAG As Long = &H3EFB6&    ' RD2_DEMO
Private Const MAP_LOADED As Long = &H1239E&   ' RD2_MAP_LOADED
Private Const PICKER_ROWS As Long = &H17992&  ' RD2_PICKER_ROWS
Private Const PICKER_CHOICE As Long = &H17994&
Private Const FIRE_LATCH As Long = &H17938&   ' fire already down on entry
Private Const PICKER_LATCH As Long = &H17B84& ' same, for the picker
Private Const CHEAT_ON As Long = &H1798E&
Private Const CHEAT_COLOR As Long = &H17990&
Private Const SND_BUSY As Long = &H1AA08&     ' sound engine busy word
Private Const SCORE_DIGITS As Long = &H176E8&
Private Const FAME_SCORE As Long = &H176EA&
Private Const FAME_BASE As Long = &H17D0E&    ' 8 records, $1e apart
Private Const FAME_LAST As Long = &H17DE0&
Private Const NAME_BUF As Long = &H17F16&     ' 10 glyph bytes

' 16-bit wrap with sign, like the W()/S16() macros of the reference.
Private Function FlowW16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then FlowW16 = v - &H10000& Else FlowW16 = v
End Function

' ---------------------------------------------------------------------------
' $1795c tree-coded depacker: a0 = packed data (long count, $3fc-byte tree,
' bit stream), a1 = dest. Bit stream is read MSB first, one 16-bit word every
' 16 nodes; a2 walks the tree, a negative node is a leaf holding the byte.
' ---------------------------------------------------------------------------
Private Sub RD2FlowUI1795c(ByVal a0 As Long, ByVal a1 As Long)
    Dim d0 As Long, d1 As Long, d2 As Long, d3 As Long
    Dim a2 As Long, a3 As Long

    d0 = RD2Rl(a0)
    d1 = 0
    d2 = 0
    a0 = a0 + 4
    a2 = a0 + &H3FC&
    Do
        a3 = a0
        Do
            d1 = d1 - 1
            If d1 < 0 Then
                d1 = &HF&
                d2 = RD2Rw(a2)
                a2 = a2 + 2
            End If
            If (d2 And &H8000&) <> 0 Then a3 = a3 + 2
            d2 = (d2 * 2) And &HFFFF&
            d3 = RD2Rws(a3)
            If d3 < 0 Then
                RD2Wb a1, (d3 And &HFF&)
                a1 = a1 + 1
                Exit Do
            End If
            a3 = a3 + d3
        Loop
        d0 = d0 - 1
    Loop While d0 <> 0
End Sub

' $1793a title picture.
Public Sub RD2FlowUI1793a()
    Call RD2Render1919e
    Call RD2FlowUI1795c(&H31EB0&, RD2Rl(&H18EDA&))
    Call RD2Render19134
End Sub

' $17cd8 space bar: toggle the grey palette.
Private Sub Flow17cd8()
    If RD2Rb(KEY) <> &H39& Then Exit Sub
    Call RD2Render1919e
    If RD2Rl(&H18EE2&) = &H18F06& Then
        RD2Wl &H18EE2&, &H18EE6&
    Else
        RD2Wl &H18EE2&, &H18F06&
    End If
    Call RD2Render19134
End Sub

' $17c86 wait up to 176 frames or a new fire press (carry).
Private Function Flow17c86() As Boolean
    Dim d7 As Long

    Flow17c86 = False
    For d7 = &HAF& To 0 Step -1
        Call Flow17cd8
        Call RD2FlowVBL                           ' $191e6 frame wait
        If RD2SndBusy() = 0 Then Call RD2Snd(0, 1)
        If RD2FlowFire() Then
            If RD2Rw(FIRE_LATCH) = 0 Then
                Flow17c86 = True
                Exit Function
            End If
        Else
            RD2Ww FIRE_LATCH, 0
        End If
    Next d7
End Function

' $17e40 hall of fame view: dim the 8 records, show the banner, bring them back.
Public Sub RD2FlowUI17e40()
    Dim a0 As Long, a1 As Long
    Dim d0 As Long, d1 As Long

    Call RD2Render1919e
    Call RD2Render19388
    Call RD2Render194ce(1)
    a0 = &H17D20&
    For d0 = 7 To 0 Step -1
        a1 = a0
        For d1 = 9 To 0 Step -1
            RD2Wb a1, (RD2Rb(a1) - 1) And &HFF&
            a1 = a1 + 1
        Next d1
        a0 = a0 + &H1E&
    Next d0
    Call RD2Render1925a(&H17DFE&)
    Call RD2Render19134
    a0 = &H17D20&
    For d0 = 7 To 0 Step -1
        a1 = a0
        For d1 = 9 To 0 Step -1
            RD2Wb a1, (RD2Rb(a1) + 1) And &HFF&
            a1 = a1 + 1
        Next d1
        a0 = a0 + &H1E&
    Next d0
End Sub

' $178dc title / attract.
Public Sub RD2FlowUI178dc()
    RD2Ww FIRE_LATCH, 0
    If RD2FlowFire() Then RD2Ww FIRE_LATCH, &HFFFF&
    Call RD2Snd(3, 0)
    Call RD2FlowUI1793a
    If Flow17c86() Then Exit Sub
    Call RD2FlowUI17e40
    If Flow17c86() Then Exit Sub
    Call RD2FlowUI1793a
    If Flow17c86() Then Exit Sub
    Call RD2FlowUI17e40
    If Flow17c86() Then Exit Sub
    RD2Ww DEMO_FLAG, &HFFFF&
End Sub

' $17b86 cheat text.
Private Sub Flow17b86()
    If RD2Rw(CHEAT_ON) = 0 Then Exit Sub
    If RD2Rw(CHEAT_COLOR) <> 0 Then
        Call RD2Render19272(&HC&, &H15&, &H17BC8&)
    Else
        Call RD2Render19272(&HC&, &H15&, &H17BB6&)
    End If
End Sub

' $17a46 level picker.
Public Sub RD2FlowUI17a46()
    Dim d1 As Long, d2 As Long
    Dim a0 As Long

    RD2Ww PICKER_CHOICE, 1
    RD2Ww CHEAT_COLOR, 0
    If RD2Rw(DEMO_FLAG) <> 0 Then
        RD2Ww PICKER_CHOICE, RD2Rw(MAP_LOADED)
        Exit Sub
    End If
    If RD2Rw(PICKER_ROWS) = 0 Then Exit Sub
    Call RD2SndStop
    RD2Ww PICKER_LATCH, 0
    If RD2FlowFire() Then RD2Ww PICKER_LATCH, &HFFFF&
    Call RD2Render1919e
    Call RD2Render19388
    Call RD2Render194ce(2)
    a0 = &H17996& + FlowW16(((5 - RD2Rw(PICKER_ROWS)) * 8) And &HFFFF&)
    Call RD2Render1925a(a0)
    Call Flow17b86
    Call RD2Render19134
    d2 = 1
    d1 = 7
    Do
        Call RD2Render19272(5, d1, &H17E9E&)
        Call RD2FlowVBL
        Call RD2FlowVBL
        Call RD2FlowVBL
        Call RD2FlowVBL
        If RD2FlowFire() Then
            ' a fire press that started before the picker showed is ignored
            If RD2Rw(PICKER_LATCH) = 0 Then
                RD2Ww PICKER_CHOICE, d2
                Exit Sub
            End If
        Else
            If RD2Rw(CHEAT_ON) <> 0 Then
                If (RD2Rb(JOY) And &H4&) <> 0 Then
                    RD2Ww CHEAT_COLOR, 0
                ElseIf (RD2Rb(JOY) And &H8&) <> 0 Then
                    RD2Ww CHEAT_COLOR, &HFFFF&
                End If
                Call Flow17b86
            End If
            RD2Ww PICKER_LATCH, 0
            Call RD2Render19272(5, d1, &H17EA0&)
            If RD2FlowUp() Then
                d2 = d2 - 1
                d1 = FlowW16(d1 - 3)
                If Not (d2 >= 1) Then
                    d2 = 1
                    d1 = 7
                End If
            ElseIf RD2FlowDown() Then
                d2 = d2 + 1
                d1 = FlowW16(d1 + 3)
                If Not (d2 <= RD2Rws(PICKER_ROWS)) Then
                    d2 = d2 - 1
                    d1 = FlowW16(d1 - 3)
                End If
            End If
        End If
    Loop
End Sub

' $17bda ending: sound 9 and scene 2, unless demo.
Public Sub RD2FlowUI17bda()
    If RD2Rw(DEMO_FLAG) <> 0 Then Exit Sub
    Call RD2Snd(9, 0)
    Call RD2Flow18186(2)
End Sub

' $17bf4 scene 1, unless demo.
Public Sub RD2FlowUI17bf4()
    If RD2Rw(DEMO_FLAG) <> 0 Then Exit Sub
    Call RD2Flow18186(1)
End Sub

' $17c06 game over: wait for the tune, then 61 frames or a fire press.
Public Sub RD2FlowUI17c06()
    Dim d0 As Long

    Call RD2Render1919e
    Call RD2Render19388
    Call RD2Snd(2, 0)
    RD2Ww &H176F0&, &HFFFF&
    RD2Ww &H176F2&, &HFFFF&
    RD2Ww &H17700&, &HFFFF&
    RD2Ww &H1770E&, &HFFFF&
    Call RD2Score177a8
    Call RD2Render19272(&HF&, &HC&, &H17C7C&)
    Call RD2Render19134
    Do
        Call RD2FlowVBL
    Loop While RD2SndBusy() <> 0
    For d0 = &H3C& To 0 Step -1
        Call RD2FlowVBL
        If RD2FlowFire() Then Exit For
    Next d0
    Call RD2SndStop
End Sub

' $1813e name entry redraw: grid cursor, name, name cursor.
Private Sub Flow1813e(ByVal d2 As Long, ByVal d3 As Long, ByVal d7 As Long)
    Call RD2Render19272(((d2 * 2) + &HE&) And &HFFFF&, ((d3 * 2) + 9) And &HFFFF&, &H17E9E&)
    Call RD2Render19272(&HE&, &H14&, NAME_BUF)
    Call RD2Render19272((d7 + &HE&) And &HFFFF&, &H15&, &H17E9E&)
End Sub

' $17f22 hall-of-fame entry: insert the score, then the name-entry grid.
Public Sub RD2FlowUI17f22()
    Dim d0 As Long, d1 As Long
    Dim d2 As Long, d3 As Long, d7 As Long
    Dim d4 As Long, d5 As Long, d6 As Long
    Dim a0 As Long, a1 As Long, a2 As Long
    Dim e As Long, n As Long, row As Long
    Dim g As Long

    d0 = RD2Rw(SCORE_DIGITS)
    d1 = RD2Rl(FAME_SCORE)
    a1 = FAME_BASE
    For d2 = 7 To 0 Step -1
        e = RD2Rws(a1 + 2)
        If FlowW16(d0) > e Then Exit For
        If FlowW16(d0) = e Then
            ' rd2_rl is already signed, like rd2_rls
            If Not (d1 < RD2Rl(a1 + 4)) Then Exit For
        End If
        a1 = a1 + &H1E&
        If d2 = 0 Then Exit Sub
    Next d2
    If d2 <> 0 Then
        a2 = FAME_LAST
        For d3 = d2 - 1 To 0 Step -1
            RD2Wl a2, RD2Rl(a2 - &H1E&)
            RD2Wl a2 + 4, RD2Rl(a2 - &H1A&)
            RD2Wl a2 + &H12&, RD2Rl(a2 - &HC&)
            RD2Wl a2 + &H16&, RD2Rl(a2 - 8)
            RD2Ww a2 + &H1A&, RD2Rw(a2 - 4)
            a2 = a2 - &H1E&
        Next d3
    End If
    RD2Ww a1 + 2, d0
    RD2Wl a1 + 4, d1

    Call RD2Render1919e
    Call RD2Render19388
    Call RD2Render194ce(0)
    Call RD2Render19272(9, 5, &H17EA2&)
    a0 = &H17EBA&
    row = 8
    For n = 4 To 1 Step -1
        Call RD2Render19272(&HE&, row, a0)
        row = row + 2
        a0 = a0 + &HC&
    Next n
    RD2Wl NAME_BUF, &HE0E0E0E&
    RD2Wl &H17F1A&, &HE0E0E0E&
    RD2Ww &H17F1E&, &HE0E&

    d2 = 5
    d3 = 4
    d7 = 0
    Call RD2Render19134
    Do
        Call Flow1813e(d2, d3, d7)
        Call RD2FlowVBL
        Call RD2FlowVBL
        Call RD2FlowVBL
        Call RD2FlowVBL
        d4 = RD2Rb(JOY)
        If (d4 And &H80&) <> 0 Then
            d5 = RD2Rb(&H17EF7& + (d3 * 6 + d2))
            If d5 = &H11& Then Exit Do                ' END
            Call RD2Render19272((d7 + &HE&) And &HFFFF&, &H15&, &H17EA0&)
            a2 = NAME_BUF + d7
            If d5 = &H10& Then                        ' delete
                RD2Wb a2, &HE&
                If d7 <> 0 Then d7 = d7 - 1
            Else
                RD2Wb a2, d5
                If d7 <> 9 Then d7 = d7 + 1
            End If
            ' $18080: spin on the fire bit until it is released; the host
            ' pump refreshes the joystick cell, as rd2_sys_pump does
            Do
                Call Flow1813e(d2, d3, d7)
                Call RD2FlowPump
                Call RKInputPoll
                Call RD2FlowInput
            Loop While RD2FlowFire()
        Else
            d5 = d2
            d6 = d3
            If (d4 And &H4&) <> 0 Then
                If d2 <> 0 Then d2 = d2 - 1
            ElseIf (d4 And &H8&) <> 0 Then
                If d2 <> 5 Then d2 = d2 + 1
            End If
            If (d4 And &H1&) <> 0 Then
                If d3 <> 0 Then d3 = d3 - 1
            ElseIf (d4 And &H2&) <> 0 Then
                If d3 <> 4 Then d3 = d3 + 1
            End If
            Call RD2Render19272(((d5 * 2) + &HE&) And &HFFFF&, ((d6 * 2) + 9) And &HFFFF&, &H17EA0&)
        End If
    Loop

    ' $180f8: store the name (glyph + 1, blanks as $21)
    a1 = a1 + &H12&
    a2 = NAME_BUF
    If RD2Rl(NAME_BUF) = &H504F4F4B& And RD2Rl(&H17F1A&) = &H590E0E0E& Then
        RD2Ww CHEAT_ON, &HFF&                          ' "POOKY"
    End If
    For d2 = 9 To 0 Step -1
        g = RD2Rb(a2)
        a2 = a2 + 1
        If g = &HE& Then g = &H20&
        RD2Wb a1, (g + 1) And &HFF&
        a1 = a1 + 1
    Next d2
End Sub
