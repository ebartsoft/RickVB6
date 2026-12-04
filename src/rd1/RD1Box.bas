Attribute VB_Name = "RD1Box"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 destructible box / pickup (e_box.c, ST explosion table).
' ---------------------------------------------------------------------------

Private Const SEQ_INIT As Long = &H14
Private Const SEQ_INIT_PC As Long = &H0A

Private Sub RD1BoxExplode(ByVal e As Long)
    If gBehaviour = RK_BEHAVIOUR_PC Then
        gEnts(e).c1 = SEQ_INIT_PC
    Else
        gEnts(e).c1 = SEQ_INIT
    End If
    gEnts(e).n = gEnts(e).n Or ENT_LETHAL
    Call RD1Snd(SND_EXPLODE, 0)
End Sub

Public Sub RD1BoxAction(ByVal e As Long)
    Dim sp(0 To 9) As Long
    Dim spPc(0 To 5) As Long

    sp(0) = &H90: sp(1) = &H24: sp(2) = &H91: sp(3) = &H25: sp(4) = &H92
    sp(5) = &H26: sp(6) = &H93: sp(7) = &H27: sp(8) = &H94: sp(9) = &H28
    spPc(0) = &H24: spPc(1) = &H24: spPc(2) = &H25
    spPc(3) = &H25: spPc(4) = &H26: spPc(5) = &H26

    If (gEnts(e).n And ENT_LETHAL) <> 0 Then
        If gBehaviour = RK_BEHAVIOUR_PC Then
            gEnts(e).sprite = spPc(gEnts(e).c1 \ 2)
        Else
            gEnts(e).sprite = gSprStMap(sp((SEQ_INIT - gEnts(e).c1) \ 2))
            If RD1RickBoxTest(e) Then Call RD1RickGoZombie
        End If
        gEnts(e).c1 = gEnts(e).c1 - 1
        If gEnts(e).c1 = 0 Then
            gEnts(e).n = 0
            gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
        End If
    Else
        If RD1RickBoxTest(e) Then
            Call RD1Snd(SND_BOX, 0)
            If gEnts(e).n = &H10 Then
                gEnvBombs = GAME_BOMBS_INIT
            Else
                gEnvBullets = GAME_BULLETS_INIT
            End If
            gEnts(e).n = 0
            gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
        ElseIf (gRickState And E_RICK_STSTOP) <> 0 And RD1FBoxTest(e, gRickStopX, gRickStopY) Then
            Call RD1BoxExplode(e)
        ElseIf gEnts(E_BULLET_NO).n <> 0 And RD1FBoxTest(e, eBulletXc, eBulletYc) Then
            gEnts(E_BULLET_NO).n = 0
            Call RD1BoxExplode(e)
        ElseIf gBombLethal And RD1BombHit(e) Then
            Call RD1BoxExplode(e)
        End If
    End If
End Sub
