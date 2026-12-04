Attribute VB_Name = "RD2Flow"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 scene runner (rd2_flow.c $18186), scene VM ($183ac) and the
' level-window pointer part of $16474.
' ---------------------------------------------------------------------------

Private Const SCENE_BASE As Long = &H16D7C&
Private Const SCENE_SZ As Long = &H58&
Private Const LEVEL_BASE As Long = &H55400&
Private Const IMG_BASE As Long = &H68000&

Public Sub RD2Flow18186(ByVal d0 As Long)
    Dim a0 As Long, a2 As Long, a3 As Long
    Dim p As Long
    Dim op As Long
    Dim idx As Long

    If RD2Rw(&H3EFB6&) <> 0 Then Exit Sub

    RD2Ww &H18180&, d0
    RD2Ww &H18184&, 0
    RD2Ww &H18182&, 0
    RD2Ww &H16462&, 0
    RD2Ww &H176F0&, &HFFFF
    RD2Ww &H176F2&, &HFFFF
    RD2Ww &H17700&, &HFFFF
    RD2Ww &H1770E&, &HFFFF
    Call RD2Score177a8
    Call RD2Level1704c(&H16D7C&)

    a0 = LEVEL_BASE + RD2Extw(RD2Rw(&H55402& + d0 * 2))
    Do
        op = RD2Rw(a0)
        If op = 0 Then Exit Sub
        Select Case op
        Case 1
            a2 = SceneRec(RD2Rw(a0 + 2))
            RD2Ww a2, 1
            RD2Ww a2 + 2, RD2Rw(a0 + 4)
            RD2Ww a2 + 6, RD2Rw(a0 + 6)
            RD2Wl a2 + &H16&, 0
            RD2Ww a2 + &H1A&, 0
            RD2Ww a2 + &HA&, 0
            RD2Ww a2 + &HC&, 0
            RD2Ww a2 + &HE&, 0
            RD2Wl a2 + &H1E&, 0
            RD2Ww a2 + &H22&, 0
            a0 = a0 + 8
        Case 2
            RD2Ww SceneRec(RD2Rw(a0 + 2)), 0
            a0 = a0 + 4
        Case 3
            a2 = SceneRec(RD2Rw(a0 + 2))
            RD2Wl a2 + &H16&, 0
            RD2Ww a2 + &HA&, RD2Rw(a0 + 4)
            RD2Ww a2 + &HC&, RD2Rw(a0 + 6)
            a0 = a0 + 8
        Case 4
            a2 = SceneRec(RD2Rw(a0 + 2))
            RD2Wl a2 + &H1E&, LEVEL_BASE + RD2Extw(RD2Rw(a0 + 4))
            RD2Ww a2 + &H22&, 0
            a0 = a0 + 6
        Case 5
            If RD2Rw(a0 + 2) = 0 Then
                Call RD2Fill(IMG_BASE, 0, 32000)
                a0 = a0 + 4
            Else
                a3 = LEVEL_BASE
                a3 = a3 + RD2Extw(RD2Rw(a3))
                a3 = a3 + 2 * S16(W16(RD2Rw(a0 + 2) - 1))
                Call RD2Render18d00(a0, LEVEL_BASE + RD2Extw(RD2Rw(a3)))
                a0 = a0 + &H10&
            End If
        Case 6
            Call RD2Render19316(RD2Rw(a0 + 2), RD2Rw(a0 + 4), a0 + 6)
            p = a0 + 6
            Do While RD2Rb(p) <> &HFF
                p = p + 1
            Loop
            p = p + 1
            If (p And 1) <> 0 Then p = p + 1
            a0 = p
        Case 7, 12
            a0 = a0 + 4
        Case 8
            a0 = a0 + 4
        Case 9
            Call RD2Flow183ac(a0)
            a0 = a0 + 4
        Case 10
            a2 = SceneRec(RD2Rw(a0 + 2))
            RD2Wl a2 + &H16&, LEVEL_BASE + RD2Extw(RD2Rw(a0 + 4))
            RD2Ww a2 + &H1A&, 0
            RD2Ww a2 + &H1C&, 0
            a0 = a0 + 6
        Case 11
            a0 = a0 + &H10&
        Case 13
            RD2Wl &H184D8&, a0 + 4
            a0 = LEVEL_BASE + RD2Extw(RD2Rw(a0 + 2))
        Case 14
            a0 = RD2Rl(&H184D8&)
        Case Else
            Exit Sub
        End Select
        If RD2Rw(&H18184&) <> 0 Then Exit Sub
    Loop
End Sub

Private Function SceneRec(ByVal idx As Long) As Long
    If idx >= &H8000& Then idx = idx - &H10000&
    SceneRec = SCENE_BASE + idx * SCENE_SZ
End Function

' $177a8 lives in RD2Score (HUD counters + text draw).

' $171bc animation frame advance (state only; sound skipped).
Private Function RD2Flow171bc(ByVal a6 As Long) As Long
    Dim a0 As Long
    Dim d0 As Long
    Dim jumped As Long

    RD2Flow171bc = 0
    If RD2Rl(a6 + &H1E&) = 0 Then Exit Function
    If RD2Rw(a6 + &H22&) <> 0 Then
        RD2Ww a6 + &H22&, (RD2Rw(a6 + &H22&) - 1) And &HFFFF&
        Exit Function
    End If
    a0 = RD2Rl(a6 + &H1E&)
    jumped = 0
    Do
        d0 = RD2Rws(a0)
        If d0 >= 0 Then
            RD2Ww a6 + &HE&, d0
            a0 = a0 + 2
            RD2Wl a6 + &H1E&, a0
            Exit Do
        End If
        If d0 = -1 Then
            a0 = a0 + RD2Extw(RD2Rw(a0 + 2))
            RD2Wl a6 + &H1E&, a0
            jumped = -1
        ElseIf d0 = -3 Then
            a0 = a0 + 4
        Else
            RD2Ww a6 + &H22&, (RD2Rw(a0 + 2) - 1) And &HFFFF&
            RD2Ww a6 + &HE&, RD2Rw(a0 + 4)
            a0 = a0 + 6
            RD2Wl a6 + &H1E&, a0
            Exit Do
        End If
    Loop
    If jumped <> 0 Then RD2Flow171bc = -1
End Function

' $1726e movement step (RAM only; sound skipped).
Private Sub RD2Flow1726e(ByVal a6 As Long, ByRef dx As Long, ByRef dy As Long)
    Dim a0 As Long
    Dim cnt As Long

    dx = 0
    dy = 0
    If RD2Rl(a6 + &H16&) = 0 Then Exit Sub
    a0 = RD2Rl(a6 + &H16&)
    Do
        If RD2Rw(a6 + &H1A&) <> 0 Then Exit Do
        If RD2Rws(a0) >= 0 Then
            RD2Ww a6 + &H1A&, RD2Rw(a0)
            Exit Do
        End If
        a0 = a0 + 4
    Loop
    dx = RD2Extb(RD2Rb(a0 + 2))
    dy = RD2Extb(RD2Rb(a0 + 3))
    cnt = (RD2Rw(a6 + &H1A&) - 1) And &HFFFF&
    RD2Ww a6 + &H1A&, cnt
    If cnt <> 0 Then
        RD2Wl a6 + &H16&, a0
        Exit Sub
    End If
    a0 = a0 + 4
    If RD2Rw(a0) <> 0 Then
        RD2Wl a6 + &H16&, a0
        Exit Sub
    End If
    a0 = a0 + RD2Extw(RD2Rw(a0 + 2))
    RD2Wl a6 + &H16&, a0
End Sub

' $183ac scene frame/animation loop (draw, flip and host frame waits).
Private Sub RD2Flow183ac(ByVal a0 As Long)
    Dim d2 As Long
    Dim a6 As Long, a2 As Long
    Dim st As Long
    Dim dx As Long, dy As Long

    d2 = (RD2Rw(a0 + 2) - 1) And &HFFFF&
    If d2 >= &H8000& Then d2 = d2 - &H10000&
    Do
        a6 = SCENE_BASE
        Do While RD2Rws(a6) >= 0
            st = RD2Rws(a6)
            If st <> 0 Then
                If RD2Rl(a6 + &H16&) <> 0 Then
                    Call RD2Flow1726e(a6, dx, dy)
                    RD2Ww a6 + 2, (RD2Rw(a6 + 2) + dx) And &HFFFF&
                    RD2Ww a6 + 6, (RD2Rw(a6 + 6) + dy) And &HFFFF&
                Else
                    RD2Ww a6 + 2, (RD2Rw(a6 + 2) + RD2Rw(a6 + &HA&)) And &HFFFF&
                    RD2Ww a6 + 6, (RD2Rw(a6 + 6) + RD2Rw(a6 + &HC&)) And &HFFFF&
                End If
                Call RD2Flow171bc(a6)
            End If
            a6 = a6 + SCENE_SZ
        Loop

        ' $183ac DRAW / NEXT
        If RD2Rw(&H18180&) = 2 Then GoTo NextFrame
        If RD2Rw(&H18180&) = 1 Then
            If Not RD2FlowFire() Then
                RD2Ww &H18182&, 0
                GoTo DrawScene
            End If
            If RD2Rw(&H18182&) <> 0 Then GoTo DrawScene
            RD2Ww &H18184&, &HFFFF&
            Exit Sub
        End If
        RD2Ww &H184A8&, (RD2Rw(&H184A8&) + 1) And &HFFFF&
        If RD2Rw(&H184A8&) = 7 Then
            RD2Ww &H184A8&, 0
            GoTo DrawScene
        End If
        If RD2FlowFire() Then GoTo NextFrame
DrawScene:
        Call RD2Render18caa
        Call RD2Render17086
        Call RD2Render19216
        Call RD2FlowVBL
        If RD2Rw(&H18180&) = 0 And RD2Rb(&H1A4FC&) = &H19& Then
            Do
                Call RD2FlowVBL
            Loop While Not RD2FlowFire()
            Call RD2FlowVBL
        End If
NextFrame:
        d2 = d2 - 1
        If d2 = -1 Then Exit Do
    Loop
End Sub

Public Function RD2Extb(ByVal v As Long) As Long
    v = v And &HFF
    If v >= &H80 Then RD2Extb = v - &H100 Else RD2Extb = v
End Function

' $16474 window pointer setup (full renderer).
Public Sub RD2Level16474()
    Call RD2Render16474
End Sub

Public Sub RD2Level16630()
    Call RD2Render16630
End Sub

Private Function S16(ByVal v As Long) As Long
    v = v And &HFFFF&
    If v >= &H8000& Then S16 = v - &H10000& Else S16 = v
End Function

Private Function W16(ByVal v As Long) As Long
    W16 = v And &HFFFF&
End Function
