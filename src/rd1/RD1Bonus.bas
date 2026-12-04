Attribute VB_Name = "RD1Bonus"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 treasure pickup (e_bonus.c, ST rise animation).
' ---------------------------------------------------------------------------

Public Sub RD1BonusAction(ByVal e As Long)
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If RD1RickBoxTest(e) Then
            gEnts(e).n = 0
            Call RD1EnvAddScore(500)
            Call RD1Snd(SND_BONUS, 0)
            gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
        End If
        Exit Sub
    End If

    If gEnts(e).c1 = 0 Then
        If RD1RickBoxTest(e) Then
            Call RD1EnvAddScore(500)
            Call RD1Snd(SND_BONUS, 0)
            gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
            gEnts(e).c1 = 12
            gEnts(e).sprite = &HAD
            gEnts(e).front = True
        End If
    Else
        gEnts(e).c1 = gEnts(e).c1 - 1
        If gEnts(e).c1 = 0 Then
            gEnts(e).n = 0
        Else
            gEnts(e).y = gEnts(e).y - 2
        End If
    End If
End Sub
