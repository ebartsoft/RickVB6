Attribute VB_Name = "RD1Bullet"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 bullet (e_bullet.c).
' ---------------------------------------------------------------------------

Public eBulletOffsx As Long
Public eBulletXc As Long
Public eBulletYc As Long

Public Sub RD1BulletInit(ByVal x As Long, ByVal y As Long)
    gEnts(E_BULLET_NO).n = &H2
    gEnts(E_BULLET_NO).x = x
    gEnts(E_BULLET_NO).y = y + &H6
    If gGameDir = DIR_LEFT Then
        eBulletOffsx = -&H8
        gEnts(E_BULLET_NO).sprite = &H21
    Else
        eBulletOffsx = &H8
        gEnts(E_BULLET_NO).sprite = &H20
    End If
    Call RD1Snd(SND_BULLET, 0)
End Sub

Public Sub RD1BulletAction(ByVal e As Long)
    gEnts(E_BULLET_NO).x = gEnts(E_BULLET_NO).x + eBulletOffsx

    If gEnts(E_BULLET_NO).x < 0 Or gEnts(E_BULLET_NO).x >= &HE8 Then
        gEnts(E_BULLET_NO).n = 0
        Exit Sub
    End If

    eBulletXc = gEnts(E_BULLET_NO).x + &HC
    eBulletYc = gEnts(E_BULLET_NO).y + &H5

    If (gMapEflg(gMapMap((eBulletYc \ 8) * 32 + (eBulletXc \ 8))) And MAP_EFLG_SOLID) <> 0 Then
        gEnts(E_BULLET_NO).n = 0
    ElseIf gBehaviour = RK_BEHAVIOUR_ST And gEnts(0).n <> 0 And _
           eBulletXc >= gEnts(0).x And eBulletXc < gEnts(0).x + gEnts(0).w And _
           eBulletYc >= gEnts(0).y And eBulletYc < gEnts(0).y + gEnts(0).h Then
        gEnts(E_BULLET_NO).n = 0
    End If
End Sub
