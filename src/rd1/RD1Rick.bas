Attribute VB_Name = "RD1Rick"
Option Explicit

' ---------------------------------------------------------------------------
' Rick: movement, jump, crawl, climb, fire/stick, death tumble.
' Ported from e_rick.c (ST build).
' ---------------------------------------------------------------------------

Public gRickState As Long
Public gRickAtExit As Boolean
Public gRickExitDir As Long
Public gRickStopX As Long
Public gRickStopY As Long

Private gScrawl As Boolean
Private gTrigger As Boolean
Private gOffsx As Long
Private gYlow As Long
Private gOffsy As Long
Private gSeq As Long
Private gTumbleSeq As Long
Private gStopped As Boolean

Private gSaveCrawl As Boolean
Private gSaveX As Long
Private gSaveY As Long

Public Function RD1RickBoxTest(ByVal e As Long) As Boolean
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If gEnts(E_RICK_NO).x + &H11 < gEnts(e).x Or _
           gEnts(E_RICK_NO).x + &H5 > gEnts(e).x + gEnts(e).w Or _
           gEnts(E_RICK_NO).y + &H14 < gEnts(e).y Or _
           gEnts(E_RICK_NO).y + IIf((gRickState And E_RICK_STCRAWL) <> 0, 8, 0) > gEnts(e).y + gEnts(e).h - 1 Then
            RD1RickBoxTest = False
        Else
            RD1RickBoxTest = True
        End If
    Else
        If gEnts(E_RICK_NO).x + &H12 < gEnts(e).x Or _
           gEnts(E_RICK_NO).x + &H5 >= gEnts(e).x + gEnts(e).w Or _
           gEnts(E_RICK_NO).y + &H14 < gEnts(e).y Or _
           gEnts(E_RICK_NO).y + IIf((gRickState And E_RICK_STCRAWL) <> 0, 8, 0) > gEnts(e).y + gEnts(e).h - 1 Then
            RD1RickBoxTest = False
        Else
            RD1RickBoxTest = True
        End If
    End If
End Function

Public Sub RD1RickGoZombie()
    If gEnvInvicible Then Exit Sub
    If (gRickState And E_RICK_STZOMBIE) <> 0 Then Exit Sub

    Call RD1Snd(SND_DIE, 0)
    gRickState = gRickState Or E_RICK_STZOMBIE
    gTumbleSeq = 0
    If gBehaviour = RK_BEHAVIOUR_PC Then gOffsy = -&H400 Else gOffsy = -&H300
    If gEnts(E_RICK_NO).x >= &H80 Then gOffsx = -3 Else gOffsx = 3
    gYlow = 0
    gEnts(E_RICK_NO).front = True
End Sub

Private Sub RD1RickZAction()
    Dim i As Long
    Dim nx As Long

    gTumbleSeq = gTumbleSeq + 1
    If gTumbleSeq >= 4 Then gTumbleSeq = 0
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If (gEnts(E_RICK_NO).x And 4) <> 0 Then
            gEnts(E_RICK_NO).sprite = &H1A
        Else
            gEnts(E_RICK_NO).sprite = &H19
        End If
        gEnts(E_RICK_NO).x = gEnts(E_RICK_NO).x + gOffsx
    Else
        If (gTumbleSeq And 2) <> 0 Then
            gEnts(E_RICK_NO).sprite = &H1A
        Else
            gEnts(E_RICK_NO).sprite = &H19
        End If

        nx = gEnts(E_RICK_NO).x + gOffsx
        If (gOffsx > 0 And nx >= &HE8) Or (gOffsx < 0 And nx <= 0) Then
            gOffsx = -gOffsx
        Else
            gEnts(E_RICK_NO).x = nx
        End If
    End If

    i = (gEnts(E_RICK_NO).y * 256) + gOffsy + gYlow
    gEnts(E_RICK_NO).y = RD1ASR8(i)
    gOffsy = gOffsy + &H80
    gYlow = i And &HFF

    If gBehaviour = RK_BEHAVIOUR_PC Then
        If (gEnts(E_RICK_NO).y \ 256) = 1 Then gRickState = gRickState Or E_RICK_STDEAD
    Else
        If gEnts(E_RICK_NO).y < 0 Or gEnts(E_RICK_NO).y > ENT_YMAX Then
            gRickState = gRickState Or E_RICK_STDEAD
        End If
    End If
End Sub

Public Sub RD1RickAction2()
    Dim x As Long, y As Long
    Dim i As Long
    Dim env0 As Long, env1 As Long
    Dim denv0 As Long, denv1 As Long
    Dim stdiag As Boolean
    Dim vmask As Long

    gRickState = gRickState And Not (E_RICK_STSTOP Or E_RICK_STSHOOT)

    If (gRickState And E_RICK_STZOMBIE) <> 0 Then
        Call RD1RickZAction
        Exit Sub
    End If

    If gBehaviour = RK_BEHAVIOUR_ST Then
        If (gControl And (CONTROL_UP Or CONTROL_FIRE)) <> (CONTROL_UP Or CONTROL_FIRE) Then gTrigger = False
    End If
    If (gRickState And E_RICK_STCLIMB) <> 0 Then GoTo LClimb

    gRickState = gRickState And Not E_RICK_STJUMP
    i = (gEnts(E_RICK_NO).y * 256) + gOffsy + gYlow
    y = RD1ASR8(i)
    Call RD1EnvTest(gEnts(E_RICK_NO).x, y, (gRickState And E_RICK_STCRAWL) <> 0, env0, env1)

    If (gRickState And E_RICK_STCRAWL) <> 0 And env0 = 0 Then
        gRickState = gRickState And Not E_RICK_STCRAWL
    End If

    If gOffsy < 0 Then
        vmask = MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD
    Else
        vmask = MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP
    End If
    If (env1 And vmask) <> 0 Then GoTo LVertNot

    gRickState = gRickState Or E_RICK_STJUMP

    stdiag = False
    If gBehaviour = RK_BEHAVIOUR_ST Then
        If (gControl And (CONTROL_LEFT Or CONTROL_RIGHT)) <> 0 Then
            If (gControl And CONTROL_LEFT) <> 0 Then
                x = gEnts(E_RICK_NO).x - 2
            Else
                x = gEnts(E_RICK_NO).x + 2
            End If
            If x >= 0 And x < &HE8 Then
                Call RD1EnvTest(x, y, (gRickState And E_RICK_STCRAWL) <> 0, denv0, denv1)
                If (denv1 And vmask) = 0 Then
                    gEnts(E_RICK_NO).x = x
                    If (gControl And CONTROL_LEFT) <> 0 Then gGameDir = DIR_LEFT Else gGameDir = DIR_RIGHT
                    env1 = denv1
                    stdiag = True
                End If
            End If
        End If
    End If

    If (env1 And MAP_EFLG_LETHAL) <> 0 Then
        Call RD1RickGoZombie
        Exit Sub
    End If

    gEnts(E_RICK_NO).y = y
    gYlow = i And &HFF

    If (env1 And MAP_EFLG_CLIMB) <> 0 And (gControl And (CONTROL_UP Or CONTROL_DOWN)) <> 0 Then
        gOffsy = &H100
        gRickState = gRickState Or E_RICK_STCLIMB
        Exit Sub
    End If

    gOffsy = gOffsy + &H80
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If gOffsy >= &H800 Then
            gYlow = 0
            gOffsy = &H800
        End If
    Else
        If gOffsy > &H800 Then gOffsy = &H800
    End If
    GoTo LHoriz

LVertNot:
    If gOffsy < 0 Then
        gRickState = gRickState Or E_RICK_STJUMP
        gEnts(E_RICK_NO).y = gEnts(E_RICK_NO).y And Not 7
        If gBehaviour = RK_BEHAVIOUR_PC Then gOffsy = 0 Else gOffsy = &H80
        gYlow = 0
        GoTo LHoriz
    End If

    gEnts(E_RICK_NO).y = (gEnts(E_RICK_NO).y And Not 7) Or 3
    gYlow = 0

    If (env1 And MAP_EFLG_SPAD) <> 0 And gOffsy >= &H200 Then
        If (gControl And CONTROL_UP) <> 0 Then
            gOffsy = -&H800
        Else
            gOffsy = &HFE - gOffsy
        End If
        Call RD1Snd(SND_PAD, 1)
        GoTo LHoriz
    End If

    gOffsy = &H100

    If gScrawl Or (gControl And CONTROL_FIRE) = 0 Then GoTo LFiringNot

    If (gControl And (CONTROL_LEFT Or CONTROL_RIGHT)) <> 0 Then
        If (gControl And CONTROL_RIGHT) <> 0 Then
            gGameDir = DIR_RIGHT
            gRickStopX = gEnts(E_RICK_NO).x + &H17
        Else
            gGameDir = DIR_LEFT
            gRickStopX = gEnts(E_RICK_NO).x
        End If
        gRickStopY = gEnts(E_RICK_NO).y + &HE
        gRickState = gRickState Or E_RICK_STSTOP
        Exit Sub
    End If

    If (gControl And (CONTROL_UP Or CONTROL_DOWN)) = CONTROL_UP Then
        gRickState = gRickState Or E_RICK_STSHOOT
        If gTrigger Then Exit Sub
        gTrigger = True
        If gEnts(E_BULLET_NO).n <> 0 Then Exit Sub
        If gEnvBullets = 0 Then
            Call RD1Snd(SND_BOMBSHHT, 1)
            Exit Sub
        End If
        If Not gEnvTrainer Then gEnvBullets = gEnvBullets - 1
        Call RD1BulletInit(gEnts(E_RICK_NO).x, gEnts(E_RICK_NO).y)
        Exit Sub
    End If

    gTrigger = False
    gSeq = 0
    If (gControl And CONTROL_DOWN) <> 0 Then
        If gEnts(E_BOMB_NO).n <> 0 Then Exit Sub
        If gEnvBombs = 0 Then Exit Sub
        If Not gEnvTrainer Then gEnvBombs = gEnvBombs - 1
        Call RD1BombInit(gEnts(E_RICK_NO).x, gEnts(E_RICK_NO).y)
        Exit Sub
    End If
    Exit Sub

LFiringNot:
    If (gControl And CONTROL_UP) <> 0 Then
        If (env1 And MAP_EFLG_CLIMB) <> 0 And (gBehaviour = RK_BEHAVIOUR_PC Or Not gScrawl) Then
            gRickState = gRickState Or E_RICK_STCLIMB
            Exit Sub
        End If
        gOffsy = -&H580
        gYlow = 0
        Call RD1Snd(SND_JUMP, 1)
        GoTo LHoriz
    End If

    If (gControl And CONTROL_DOWN) <> 0 Then
        If (env1 And MAP_EFLG_VERT) <> 0 And (gControl And (CONTROL_LEFT Or CONTROL_RIGHT)) = 0 And (gEnts(E_RICK_NO).x And &H1F) < &HA Then
            gEnts(E_RICK_NO).x = (gEnts(E_RICK_NO).x And &HF0) Or 4
            gRickState = gRickState Or E_RICK_STCLIMB
        Else
            gRickState = gRickState Or E_RICK_STCRAWL
            GoTo LHoriz
        End If
    End If
    GoTo LHoriz

LHoriz:
    If stdiag Then Exit Sub
    If (gControl And (CONTROL_LEFT Or CONTROL_RIGHT)) = 0 Then
        gSeq = 2
        Exit Sub
    End If

    If (gControl And CONTROL_LEFT) <> 0 Then
        x = gEnts(E_RICK_NO).x - 2
        gGameDir = DIR_LEFT
        If x < 0 Then
            gRickAtExit = True
            gRickExitDir = DIR_LEFT
            gEnts(E_RICK_NO).x = RD1ReentryRight()
            Exit Sub
        End If
    Else
        x = gEnts(E_RICK_NO).x + 2
        gGameDir = DIR_RIGHT
        If x >= &HE8 Then
            gRickAtExit = True
            gRickExitDir = DIR_RIGHT
            gEnts(E_RICK_NO).x = RD1ReentryLeft()
            Exit Sub
        End If
    End If

    Call RD1EnvTest(x, gEnts(E_RICK_NO).y, (gRickState And E_RICK_STCRAWL) <> 0, env0, env1)
    If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Then
        gEnts(E_RICK_NO).x = x
        If (env1 And MAP_EFLG_LETHAL) <> 0 Then Call RD1RickGoZombie
    End If
    Exit Sub

LClimb:
    If (gControl And (CONTROL_UP Or CONTROL_DOWN Or CONTROL_LEFT Or CONTROL_RIGHT)) = 0 Then
        gSeq = 0
        Exit Sub
    End If

    If (gControl And (CONTROL_UP Or CONTROL_DOWN)) <> 0 Then
        If (gControl And CONTROL_UP) <> 0 Then
            y = gEnts(E_RICK_NO).y - 2
        Else
            y = gEnts(E_RICK_NO).y + 2
        End If
        Call RD1EnvTest(gEnts(E_RICK_NO).x, y, False, env0, env1)

        If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) <> 0 And (gControl And CONTROL_UP) = 0 Then
            gRickState = gRickState And Not E_RICK_STCLIMB
            Exit Sub
        End If

        If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP)) = 0 Or (env1 And MAP_EFLG_WAYUP) <> 0 Then
            gEnts(E_RICK_NO).y = y
            If (env1 And MAP_EFLG_LETHAL) <> 0 Then
                Call RD1RickGoZombie
                Exit Sub
            End If
            If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_CLIMB)) = 0 Then
                If (gControl And CONTROL_UP) <> 0 Then
                    gOffsy = -&H300
                    Call RD1Snd(SND_JUMP, 1)
                Else
                    gOffsy = &H100
                End If
                gRickState = gRickState And Not E_RICK_STCLIMB
                Exit Sub
            End If
        End If
    End If

    If (gControl And (CONTROL_LEFT Or CONTROL_RIGHT)) <> 0 Then
        If (gControl And CONTROL_LEFT) <> 0 Then
            x = gEnts(E_RICK_NO).x - 2
            If x < 0 Then
                gRickAtExit = True
                gRickExitDir = DIR_LEFT
                gEnts(E_RICK_NO).x = RD1ReentryRight()
                Exit Sub
            End If
        Else
            x = gEnts(E_RICK_NO).x + 2
            If x >= &HE8 Then
                gRickAtExit = True
                gRickExitDir = DIR_RIGHT
                gEnts(E_RICK_NO).x = RD1ReentryLeft()
                Exit Sub
            End If
        End If

        Call RD1EnvTest(x, gEnts(E_RICK_NO).y, False, env0, env1)
        If (env1 And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD)) <> 0 Then Exit Sub
        gEnts(E_RICK_NO).x = x
        If (env1 And MAP_EFLG_LETHAL) <> 0 Then
            Call RD1RickGoZombie
            Exit Sub
        End If
        If (env1 And (MAP_EFLG_VERT Or MAP_EFLG_CLIMB)) <> 0 Then Exit Sub
        gRickState = gRickState And Not E_RICK_STCLIMB
        If (gControl And CONTROL_UP) <> 0 Then
            If gBehaviour = RK_BEHAVIOUR_PC Then gOffsy = -&H300 Else gOffsy = -&H200
        End If
    End If
End Sub

Public Sub RD1RickAction(ByVal e As Long)
    Call RD1RickAction2

    gScrawl = ((gRickState And E_RICK_STCRAWL) <> 0)
    If (gRickState And E_RICK_STZOMBIE) <> 0 Then Exit Sub

    If (gRickState And E_RICK_STSTOP) <> 0 Then
        gEnts(E_RICK_NO).sprite = IIf(gGameDir <> 0, &H17, &HB)
        If Not gStopped Then
            Call RD1Snd(SND_STICK, 1)
            gStopped = True
        End If
        Exit Sub
    End If
    gStopped = False

    If (gRickState And E_RICK_STSHOOT) <> 0 Then
        gEnts(E_RICK_NO).sprite = IIf(gGameDir <> 0, &H16, &HA)
        Exit Sub
    End If

    If (gRickState And E_RICK_STCLIMB) <> 0 Then
        If ((gEnts(E_RICK_NO).x Xor gEnts(E_RICK_NO).y) And 4) <> 0 Then
            gEnts(E_RICK_NO).sprite = &H18
        Else
            gEnts(E_RICK_NO).sprite = &HC
        End If
        gSeq = (gSeq + 1) And 3
        If gSeq = 0 Then Call RD1Snd(SND_WALK, 1)
        Exit Sub
    End If

    If (gRickState And E_RICK_STCRAWL) <> 0 Then
        gEnts(E_RICK_NO).sprite = IIf(gGameDir <> 0, &H13, &H7)
        If (gEnts(E_RICK_NO).x And 4) <> 0 Then gEnts(E_RICK_NO).sprite = gEnts(E_RICK_NO).sprite + 1
        gSeq = (gSeq + 1) And 3
        If gSeq = 0 Then Call RD1Snd(SND_CRAWL, 1)
        Exit Sub
    End If

    If (gRickState And E_RICK_STJUMP) <> 0 Then
        gEnts(E_RICK_NO).sprite = IIf(gGameDir <> 0, &H15, &H6)
        Exit Sub
    End If

    gSeq = gSeq + 1
    If gSeq >= &H14 Then
        Call RD1Snd(SND_WALK, 1)
        gSeq = 4
    ElseIf gSeq = &HC Then
        Call RD1Snd(SND_WALK, 1)
    End If

    gEnts(E_RICK_NO).sprite = (gSeq \ 4) + 1 + IIf(gGameDir <> 0, &HC, 0)
End Sub

Public Sub RD1RickSave()
    gSaveX = gEnts(E_RICK_NO).x
    gSaveY = gEnts(E_RICK_NO).y
    gSaveCrawl = ((gRickState And E_RICK_STCRAWL) <> 0)
End Sub

Public Sub RD1RickRestore()
    gEnts(E_RICK_NO).x = gSaveX
    gEnts(E_RICK_NO).y = gSaveY
    gEnts(E_RICK_NO).front = False
    If gSaveCrawl Then
        gRickState = gRickState Or E_RICK_STCRAWL
    Else
        gRickState = gRickState And Not E_RICK_STCRAWL
    End If
End Sub
