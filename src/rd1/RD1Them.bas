Attribute VB_Name = "RD1Them"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 enemies: type 1a/1b, type 2, type 3, zombie, ST PRNG.
' Ported from e_them.c (ST build).
' ---------------------------------------------------------------------------

Private Const TYPE_1A As Long = 0
Private Const TYPE_1B As Long = 255

Private gRndALo As Long, gRndAHi As Long
Private gRndBLo As Long, gRndBHi As Long
Private gPcSeed As Long, gPcNbr As Long

Public Sub RD1ThemRndReset()
    gRndALo = &H1F9: gRndAHi = &H1219
    gRndBLo = &H66F9: gRndBHi = &H1605
    gPcSeed = 0
    gPcNbr = 0
End Sub

Public Function RD1ThemRndStep() As Long
    Dim tLo As Long, tHi As Long
    Dim nLo As Long, nHi As Long

    If gBehaviour = RK_BEHAVIOUR_PC Then
        gPcSeed = (gPcSeed + 1) And &HFFFFFFFF
        RD1ThemRndStep = 0
        Exit Function
    End If

    tLo = gRndALo: tHi = gRndAHi
    gRndALo = gRndBLo: gRndAHi = gRndBHi
    gRndBLo = tLo: gRndBHi = tHi

    nLo = ((gRndBLo * 8) And &HFFFF&) Or (gRndBHi \ 8192)
    nHi = ((gRndBHi * 8) And &HFFFF&) Or (gRndBLo \ 8192)
    gRndBLo = nLo And &HFFFF&
    gRndBHi = nHi And &HFFFF&

    gRndBLo = (gRndBLo - 7) And &HFFFF&
    gRndBLo = gRndBLo Xor gRndALo
    RD1ThemRndStep = gRndBLo And &HFF
End Function

Public Function RD1ThemRndAHex() As String
    If gBehaviour = RK_BEHAVIOUR_PC Then
        RD1ThemRndAHex = LCase$(Right$("0000000" & Hex$(gPcSeed And &HFFFFFFFF), 8))
    Else
        RD1ThemRndAHex = LCase$(Right$("0000" & Hex$(gRndAHi), 4) & Right$("0000" & Hex$(gRndALo), 4))
    End If
End Function

Public Function RD1ThemRndBHex() As String
    If gBehaviour = RK_BEHAVIOUR_PC Then
        RD1ThemRndBHex = LCase$(Right$("0000000" & Hex$(gPcNbr And &HFFFF&), 8))
    Else
        RD1ThemRndBHex = LCase$(Right$("0000" & Hex$(gRndBHi), 4) & Right$("0000" & Hex$(gRndBLo), 4))
    End If
End Function

Public Sub RD1ThemGoZombie(ByVal e As Long)
    gEnts(e).n = &H47
    gEnts(e).front = True
    If gBehaviour = RK_BEHAVIOUR_PC Then gEnts(e).offsy = -&H400 Else gEnts(e).offsy = -&H300
    Call RD1Snd(SND_DIE, 0)
    Call RD1EnvAddScore(50)
    If (gEnts(e).flags And ENT_FLG_ONCE) <> 0 Then
        gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
    End If
    If gEnts(e).x >= &H80 Then
        gEnts(e).c1 = -2
    Else
        gEnts(e).c1 = 2
    End If
End Sub

Public Sub RD1ThemT1Action2(ByVal e As Long, ByVal typ As Long)
    Dim i As Long
    Dim x As Long, y As Long
    Dim env0 As Long, env1 As Long

    i = (gEnts(e).y * 256) + gEnts(e).offsy + gEnts(e).ylow
    y = RD1ASR8(i)

    If RD1YDead(y) Then
        gEnts(e).n = 0
        Exit Sub
    End If

    Call RD1EnvTest(gEnts(e).x, y, False, env0, env1)

    If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Then
        If (env1 And MAP_EFLG_LETHAL) <> 0 Then
            Call RD1ThemGoZombie(e)
            Exit Sub
        End If
        gEnts(e).y = y
        gEnts(e).ylow = i And &HFF
        gEnts(e).offsy = gEnts(e).offsy + &H80
        If gEnts(e).offsy > &H800 Then gEnts(e).offsy = &H800
        Exit Sub
    End If

    gEnts(e).sprite = gEnts(e).sprbase + gEntSprSeq((gEnts(e).x And &H1C) \ 8) + IIf(gEnts(e).c1 < 0, 3, 0)
    gEnts(e).offsy = &H80
    gEnts(e).y = (gEnts(e).y And Not 7) Or 3

    If gEnts(e).latency > 0 Then
        gEnts(e).latency = gEnts(e).latency - 1
        Exit Sub
    End If

    If gEnts(e).c1 = 0 Then Exit Sub

    x = gEnts(e).x + gEnts(e).c1
    If gEnts(e).x < 0 Or gEnts(e).x > &HE8 Then
        gEnts(e).c2 = 0
        gEnts(e).c1 = -gEnts(e).c1
        Exit Sub
    End If

    Call RD1EnvTest(x, gEnts(e).y, False, env0, env1)
    If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) <> 0 Then
        gEnts(e).c2 = 0
        gEnts(e).c1 = -gEnts(e).c1
        Exit Sub
    End If

    If (env1 And MAP_EFLG_LETHAL) <> 0 Then
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    gEnts(e).x = x

    If typ = TYPE_1B Then
        If (gEnts(e).x And &H1E) <> &H10 Then Exit Sub
        If gEnts(e).x < gEnts(E_RICK_NO).x Then
            gEnts(e).c1 = 2
        Else
            gEnts(e).c1 = -2
        End If
        Exit Sub
    End If

    gEnts(e).c2 = gEnts(e).c2 + 1
    If (gEnts(e).trigX \ 2) > gEnts(e).c2 Then Exit Sub
    gEnts(e).c2 = 0
    gEnts(e).c1 = -gEnts(e).c1
End Sub

Public Sub RD1ThemT1Action(ByVal e As Long, ByVal typ As Long)
    Call RD1ThemT1Action2(e, typ)

    If RD1ThemTest(e) Then
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If gEnts(E_BULLET_NO).n <> 0 And RD1FBoxTest(e, gEnts(E_BULLET_NO).x + IIf(eBulletOffsx < 0, 0, &H18), gEnts(E_BULLET_NO).y) Then
        gEnts(E_BULLET_NO).n = 0
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If gBombLethal And RD1BombHit(e) Then
        If gBehaviour = RK_BEHAVIOUR_ST Then Call RD1EnvAddScore(50)
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If (gRickState And E_RICK_STSTOP) <> 0 And RD1FBoxTest(e, gRickStopX, gRickStopY) Then
        gEnts(e).latency = RD1StunFrames()
    End If

    If RD1RickBoxTest(e) Then Call RD1RickGoZombie
End Sub

Public Sub RD1ThemT1AAction(ByVal e As Long)
    Call RD1ThemT1Action(e, TYPE_1A)
End Sub

Public Sub RD1ThemT1BAction(ByVal e As Long)
    Call RD1ThemT1Action(e, TYPE_1B)
End Sub

Public Sub RD1ThemZAction(ByVal e As Long)
    Dim i As Long

    gEnts(e).sprite = gEnts(e).sprbase + IIf((gEnts(e).x And 4) <> 0, 7, 6)

    i = (gEnts(e).y * 256) + gEnts(e).offsy + gEnts(e).ylow
    If RD1YDead(gEnts(e).y) Then
        gEnts(e).n = 0
        Exit Sub
    End If

    gEnts(e).offsy = gEnts(e).offsy + IIf(gBehaviour = RK_BEHAVIOUR_PC, &H80, &HC4)
    gEnts(e).ylow = i And &HFF
    gEnts(e).y = RD1ASR8(i)

    If gBehaviour = RK_BEHAVIOUR_PC Then
        gEnts(e).x = gEnts(e).x + gEnts(e).c1
    Else
        If gEnts(e).c1 < 0 Then
            gEnts(e).y = gEnts(e).y + 1
        Else
            gEnts(e).x = gEnts(e).x - 1
        End If
    End If

    If gEnts(e).x < 0 Then gEnts(e).x = 0
    If gEnts(e).x > &HE8 Then gEnts(e).x = &HE8
End Sub

Public Sub RD1ThemT2Action2(ByVal e As Long)
    Dim i As Long
    Dim x As Long, y As Long
    Dim x2 As Long, y2 As Long
    Dim yd As Long
    Dim env0 As Long, env1 As Long

    If gEnts(e).latency > 0 Then gEnts(e).latency = gEnts(e).latency - 1

    If gEnts(e).c1 <> 1 Then GoTo LClimbingNot

    If gEnts(e).latency > 0 Then Exit Sub

    gEnts(e).sprite = gEnts(e).sprbase + 8 + IIf(((gEnts(e).x Xor gEnts(e).y) And 4) <> 0, 1, 0)

    If (gEnts(e).y And Not 1) <> (gEnts(E_RICK_NO).y And Not 1) Then GoTo LYMove

LXMove:
    If gEnts(e).x < gEnts(E_RICK_NO).x Then gEnts(e).c2 = 2 Else gEnts(e).c2 = -2
    x = gEnts(e).x + gEnts(e).c2
    Call RD1EnvTest(x, gEnts(e).y, False, env0, env1)
    If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) <> 0 Then Exit Sub
    If (env1 And MAP_EFLG_LETHAL) <> 0 Then
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If
    gEnts(e).x = x
    If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_CLIMB)) <> 0 Then Exit Sub
    GoTo LClimbingNot

LYMove:
    If gEnts(e).y < gEnts(E_RICK_NO).y Then yd = 2 Else yd = -2
    y = gEnts(e).y + yd
    If RD1YDead(y) Then
        gEnts(e).n = 0
        Exit Sub
    End If
    Call RD1EnvTest(gEnts(e).x, y, False, env0, env1)
    If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) <> 0 Then
        If yd < 0 Then GoTo LXMove Else GoTo LClimbingNot
    End If
    gEnts(e).y = y
    If gBehaviour = RK_BEHAVIOUR_ST Then
        If yd < 0 Then gEnts(e).offsy = -&H200
    End If
    If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_CLIMB)) <> 0 Then Exit Sub

LClimbingNot:
    gEnts(e).c1 = 0

    i = (gEnts(e).y * 256) + gEnts(e).offsy + gEnts(e).ylow
    y = RD1ASR8(i)
    Call RD1EnvTest(gEnts(e).x, y, False, env0, env1)

    If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Then
        If (env1 And MAP_EFLG_LETHAL) <> 0 Then
            Call RD1ThemGoZombie(e)
            Exit Sub
        End If
        If gBehaviour = RK_BEHAVIOUR_PC Then
            If y >= &H140 Then
                gEnts(e).n = 0
                Exit Sub
            End If
        Else
            If y > ENT_YMAX Then
                gEnts(e).n = 0
                Exit Sub
            End If
        End If
        If (env1 And MAP_EFLG_VERT) = 0 Then
            gEnts(e).y = y
            gEnts(e).ylow = i And &HFF
            gEnts(e).offsy = gEnts(e).offsy + &H80
            If gEnts(e).offsy > &H800 Then gEnts(e).offsy = &H800
            Exit Sub
        End If

        If gBehaviour = RK_BEHAVIOUR_PC Then
            If ((gEnts(e).x And 7) = 4) And (y < gEnts(E_RICK_NO).y) Then
                gEnts(e).c1 = 1
                Exit Sub
            End If
        Else
            If (((gEnts(e).x And 8) = 0) Or ((gEnts(e).x And 7) = 0)) And (y <= gEnts(E_RICK_NO).y) Then
                gEnts(e).x = (gEnts(e).x And Not &HF) Or 4
                gEnts(e).y = (y And Not 7) Or 5
                gEnts(e).ylow = 0
                gEnts(e).c1 = 1
                Exit Sub
            End If
        End If
    End If

    gEnts(e).y = (gEnts(e).y And Not 7) Or 3
    gEnts(e).offsy = &H100
    If gEnts(e).latency <> 0 Then Exit Sub

    If gBehaviour = RK_BEHAVIOUR_ST Then
        If (env1 And MAP_EFLG_CLIMB) <> 0 And _
           (((gEnts(e).x And 8) = 0) Or ((gEnts(e).x And 7) = 0)) And _
           (gEnts(e).y > gEnts(E_RICK_NO).y) Then
            gEnts(e).x = (gEnts(e).x And Not &HF) Or 4
            gEnts(e).ylow = 0
            gEnts(e).c1 = 1
            Exit Sub
        End If
    End If

    gEnts(e).sprite = gEnts(e).sprbase + gEntSprSeq(IIf(gEnts(e).c2 < 0, 4, 0) + ((gEnts(e).x And &HE) \ 8))

    If gEnts(e).c2 = 0 Then gEnts(e).c2 = 2
    x2 = gEnts(e).x + gEnts(e).c2
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If x2 >= 0 And x2 < &HE8 Then
            Call RD1EnvTest(x2, gEnts(e).y, False, env0, env1)
            If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Then
                gEnts(e).x = x2
                If (x2 And &H1E) <> 8 Then Exit Sub
                Call RD1ThemPcTurn(e)
                Exit Sub
            End If
        End If
    ElseIf x2 < &HE8 Then
        Call RD1EnvTest(x2, gEnts(e).y, False, env0, env1)
        If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Then
            gEnts(e).x = x2
            If (x2 And &H1E) <> 8 Then Exit Sub
            If (RD1ThemRndStep() And 3) = 0 Then gEnts(e).c2 = -gEnts(e).c2
            Exit Sub
        End If
    End If

    If gEnts(e).c2 = 0 Then
        gEnts(e).c2 = 2
    Else
        gEnts(e).c2 = -gEnts(e).c2
    End If
End Sub

Private Sub RD1ThemPcTurn(ByVal e As Long)
    Dim bx As Long, cx As Long
    Dim bl As Long, bh As Long, cl As Long, ch As Long

    bx = (gPcNbr + ((gPcSeed \ 65536) And &HFFFF) + (gPcSeed And &HFFFF) + &HD) And &HFFFF
    cx = (gPcSeed \ 65536) And &HFFFF
    bl = bx And &HFF: bh = (bx \ 256) And &HFF
    cl = cx And &HFF: ch = (cx \ 256) And &HFF
    bl = bl Xor ch
    bl = bl Xor cl
    bl = bl Xor bh
    gPcNbr = bx
    gEnts(e).c2 = IIf((bl And 1) <> 0, -2, 2)
End Sub

Public Sub RD1ThemT2Action(ByVal e As Long)
    Call RD1ThemT2Action2(e)

    If RD1RickBoxTest(e) Then Call RD1RickGoZombie

    If RD1ThemTest(e) Then
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If gEnts(E_BULLET_NO).n <> 0 And RD1FBoxTest(e, gEnts(E_BULLET_NO).x + IIf(eBulletOffsx < 0, 0, &H18), gEnts(E_BULLET_NO).y) Then
        gEnts(E_BULLET_NO).n = 0
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If gBombLethal And RD1BombHit(e) Then
        If gBehaviour = RK_BEHAVIOUR_ST Then Call RD1EnvAddScore(50)
        Call RD1ThemGoZombie(e)
        Exit Sub
    End If

    If (gRickState And E_RICK_STSTOP) <> 0 And RD1FBoxTest(e, gRickStopX, gRickStopY) Then
        gEnts(e).latency = RD1StunFrames()
    End If
End Sub

Public Sub RD1ThemT3Action2(ByVal e As Long)
    Dim i As Long
    Dim x As Long, y As Long
    Dim wake As Boolean

    Do
        i = gEntSprSeq(gEnts(e).sprbase + gEnts(e).c1)
        If i = &HFF Then i = gEntSprSeq(gEnts(e).sprbase)
        gEnts(e).sprite = i

        If gEnts(e).c1 <> 0 Then
            If gEntSprSeq(gEnts(e).sprbase + gEnts(e).c1) <> &HFF Then gEnts(e).c1 = gEnts(e).c1 + 1
            If gEntSprSeq(gEnts(e).sprbase + gEnts(e).c1) = &HFF Then gEnts(e).c1 = 1

            If gEnts(e).c2 < gEntMvStep(gEnts(e).stepNo).cnt Then
                gEnts(e).c2 = gEnts(e).c2 + 1
                x = gEnts(e).x + gEntMvStep(gEnts(e).stepNo).dx
                If x > 0 And x < &HE8 Then
                    gEnts(e).x = x
                    y = gEnts(e).y + gEntMvStep(gEnts(e).stepNo).dy
                    If Not RD1YDead(y) Then
                        gEnts(e).y = y
                        Exit Sub
                    End If
                End If
            End If

            gEnts(e).stepNo = gEnts(e).stepNo + 1
            If gEntMvStep(gEnts(e).stepNo).cnt <> &HFF Then
                gEnts(e).c2 = 0
            Else
                If (gRickState And E_RICK_STZOMBIE) = 0 And (gEnts(e).flags And ENT_FLG_ONCE) = 0 Then
                    gEnts(e).c1 = 0
                    gEnts(e).n = gEnts(e).n And Not ENT_LETHAL
                    If (gEnts(e).flags And ENT_FLG_LETHALR) <> 0 Then gEnts(e).n = gEnts(e).n Or ENT_LETHAL
                    gEnts(e).x = gEnts(e).xsave
                    gEnts(e).y = gEnts(e).ysave
                    If RD1YDead(gEnts(e).y) Then
                        gEnts(e).n = 0
                        Exit Sub
                    End If
                Else
                    gEnts(e).n = 0
                    Exit Sub
                End If
            End If
        Else
            wake = False
            If (gEnts(e).flags And ENT_FLG_TRIGRICK) <> 0 Then
                If RD1TrigBox(e, gEnts(E_RICK_NO).x + RICK_PROBE_DX, gEnts(E_RICK_NO).y + &HA) Then wake = True
            End If
            If Not wake And (gEnts(e).flags And ENT_FLG_TRIGSTOP) <> 0 Then
                If (gRickState And E_RICK_STSTOP) <> 0 And RD1TrigBox(e, gRickStopX, gRickStopY) Then wake = True
            End If
            If Not wake And (gEnts(e).flags And ENT_FLG_TRIGBULLET) <> 0 Then
                If gEnts(E_BULLET_NO).n <> 0 And RD1TrigBox(e, eBulletXc, eBulletYc) Then
                    gEnts(E_BULLET_NO).n = 0
                    wake = True
                End If
            End If
            If Not wake And (gEnts(e).flags And ENT_FLG_TRIGBOMB) <> 0 Then
                If gBombLethal And RD1TrigBox(e, eBombXc, eBombYc) Then wake = True
            End If
            If Not wake Then Exit Sub
            Exit Do
        End If
    Loop

    If (gRickState And E_RICK_STZOMBIE) <> 0 Then Exit Sub
    If (gEnts(e).trigsnd And &H7F) <> 0 Then
        Call RD1SndEntity((gEnts(e).trigsnd And &H7F) - &H13)
    End If
    gEnts(e).n = gEnts(e).n And Not ENT_LETHAL
    If (gEnts(e).flags And ENT_FLG_LETHALI) <> 0 Then gEnts(e).n = gEnts(e).n Or ENT_LETHAL
    gEnts(e).c1 = 1
    gEnts(e).c2 = 0
    gEnts(e).stepNo = gEnts(e).stepNoI
End Sub

Public Sub RD1ThemT3Action(ByVal e As Long)
    Call RD1ThemT3Action2(e)

    If (gEnts(e).n And ENT_LETHAL) <> 0 And _
       (gRickState And E_RICK_STZOMBIE) = 0 And RD1RickBoxTest(e) Then
        Call RD1RickGoZombie
    End If
End Sub
