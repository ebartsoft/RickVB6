Attribute VB_Name = "RD1SBonus"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 super-bonus timer (e_sbonus.c, ST tick divider).
' ---------------------------------------------------------------------------

Public gSBonusCounting As Boolean
Public gSBonusCounter As Long
Public gSBonusBonus As Long

Public Sub RD1SBonusStart(ByVal e As Long)
    gEnts(e).sprite = 0
    If RD1TrigBox(e, gEnts(E_RICK_NO).x + RICK_PROBE_DX, gEnts(E_RICK_NO).y + &HA) Then
        gEnts(e).n = 0
        gSBonusCounting = True
        If gBehaviour = RK_BEHAVIOUR_PC Then gSBonusCounter = &H1E Else gSBonusCounter = &H19
        gSBonusBonus = 2000
        Call RD1Snd(SND_SBONUS1, 0)
    End If
End Sub

Public Sub RD1SBonusStop(ByVal e As Long)
    gEnts(e).sprite = 0
    If Not gSBonusCounting Then Exit Sub

    If RD1TrigBox(e, gEnts(E_RICK_NO).x + RICK_PROBE_DX, gEnts(E_RICK_NO).y + &HA) Then
        gSBonusCounting = False
        gEnts(e).n = 0
        Call RD1EnvAddScore(gSBonusBonus)
        Call RD1Snd(SND_SBONUS2, 0)
        gMapMarks(gEnts(e).mark).ent = gMapMarks(gEnts(e).mark).ent Or MAP_MARK_NACT
    Else
        gSBonusCounter = gSBonusCounter - 1
        If gSBonusCounter = 0 Then
            gSBonusCounter = &H1E
            If gSBonusBonus > 0 Then gSBonusBonus = gSBonusBonus - 1
        End If
    End If
End Sub
