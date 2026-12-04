Attribute VB_Name = "RD1Bomb"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 dynamite / explosion (e_bomb.c, ST fuse and blast tables).
' ---------------------------------------------------------------------------

Public gBombLethal As Boolean
Public eBombXc As Long
Public eBombYc As Long
Public gBombTicker As Long

Public Function RD1BombHit(ByVal e As Long) As Boolean
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If gEnts(e).x > IIf(gEnts(E_BOMB_NO).x >= &HE0, &HFF, gEnts(E_BOMB_NO).x + &H20) Then RD1BombHit = False: Exit Function
        If gEnts(e).x + gEnts(e).w < IIf(gEnts(E_BOMB_NO).x > 4, gEnts(E_BOMB_NO).x - 4, 0) Then RD1BombHit = False: Exit Function
        If gEnts(e).y > gEnts(E_BOMB_NO).y + &H1D Then RD1BombHit = False: Exit Function
        If gEnts(e).y + gEnts(e).h < IIf(gEnts(E_BOMB_NO).y > 4, gEnts(E_BOMB_NO).y - 4, 0) Then RD1BombHit = False: Exit Function
        RD1BombHit = True
    Else
        If gEnts(e).x > gEnts(E_BOMB_NO).x + &H1B Then RD1BombHit = False: Exit Function
        If gEnts(e).x + gEnts(e).w <= gEnts(E_BOMB_NO).x - &H4 Then RD1BombHit = False: Exit Function
        If gEnts(e).y > gEnts(E_BOMB_NO).y + &H18 Then RD1BombHit = False: Exit Function
        If gEnts(e).y + gEnts(e).h <= gEnts(E_BOMB_NO).y - &H4 Then RD1BombHit = False: Exit Function
        RD1BombHit = True
    End If
End Function

Public Sub RD1BombInit(ByVal x As Long, ByVal y As Long)
    gEnts(E_BOMB_NO).n = &H3
    gEnts(E_BOMB_NO).x = x
    gEnts(E_BOMB_NO).y = y
    gBombTicker = E_BOMB_TICKER
    gBombLethal = False

    If gArt = RK_ART_ST Then
        gEnts(E_BOMB_NO).x = gEnts(E_BOMB_NO).x + 4
        gEnts(E_BOMB_NO).y = gEnts(E_BOMB_NO).y + 5
    End If
End Sub

Private Sub RD1BombSetExplosionSprite()
    Dim idx As Long
    Dim expl(0 To 9) As Long

    idx = E_BOMB_BOOM - gBombTicker
    If gBehaviour = RK_BEHAVIOUR_ST Then
        expl(0) = &H90: expl(1) = &H24: expl(2) = &H91: expl(3) = &H25: expl(4) = &H92
        expl(5) = &H26: expl(6) = &H93: expl(7) = &H27: expl(8) = &H94: expl(9) = &H28
        gEnts(E_BOMB_NO).sprite = gSprStMap(expl(idx \ 2))
        gBombLethal = (idx < 7)
    Else
        gEnts(E_BOMB_NO).sprite = &H24 + 4 - (gBombTicker \ 2)
        gBombLethal = True
    End If
End Sub

Public Sub RD1BombAction(ByVal e As Long)
    Dim fuse(0 To 16) As Long
    Dim elapsed As Long

    fuse(0) = &H22: fuse(1) = &H23: fuse(2) = &H81: fuse(3) = &H82: fuse(4) = &H83
    fuse(5) = &H84: fuse(6) = &H85: fuse(7) = &H86: fuse(8) = &H87: fuse(9) = &H88
    fuse(10) = &H89: fuse(11) = &H8A: fuse(12) = &H8B: fuse(13) = &H8C: fuse(14) = &H8D
    fuse(15) = &H8E: fuse(16) = &H8F

    gBombTicker = gBombTicker - 1

    If gBombTicker = 0 Then
        gEnts(E_BOMB_NO).n = 0
        gBombLethal = False
    ElseIf gBombTicker > E_BOMB_BOOM Then
        If (gBombTicker And 3) = 2 Then Call RD1Snd(SND_BOMBSHHT, 1)
        elapsed = E_BOMB_TICKER - 1 - gBombTicker
        If gBehaviour = RK_BEHAVIOUR_ST Then
            gEnts(E_BOMB_NO).sprite = gSprStMap(fuse(elapsed \ 2))
        ElseIf gArt = RK_ART_ST Then
            If gBombTicker < 40 Then
                gEnts(E_BOMB_NO).sprite = &H99 + 19 - (gBombTicker \ 2)
            Else
                gEnts(E_BOMB_NO).sprite = IIf((gBombTicker And 1) <> 0, &H23, &H22)
            End If
        Else
            gEnts(E_BOMB_NO).sprite = IIf((gBombTicker And 1) <> 0, &H23, &H22)
        End If
    ElseIf gBombTicker = E_BOMB_BOOM Then
        Call RD1Snd(SND_EXPLODE, 0)
        gEnts(E_BOMB_NO).x = gEnts(E_BOMB_NO).x - 4
        gEnts(E_BOMB_NO).y = gEnts(E_BOMB_NO).y - 5
        Call RD1BombSetExplosionSprite
        eBombXc = gEnts(E_BOMB_NO).x + &HC
        eBombYc = gEnts(E_BOMB_NO).y + &HA
        gBombLethal = True
        If RD1BombHit(E_RICK_NO) Then Call RD1RickGoZombie
    Else
        Call RD1BombSetExplosionSprite
        If RD1BombHit(E_RICK_NO) Then Call RD1RickGoZombie
    End If
End Sub
