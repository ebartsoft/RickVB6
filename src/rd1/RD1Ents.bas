Attribute VB_Name = "RD1Ents"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 entity slots, spawn, action dispatch and sprite painting.
' Ported from ents.c (ST build).
' ---------------------------------------------------------------------------

Public Type RD1Ent
    n As Long
    x As Long
    y As Long
    sprite As Long
    w As Long
    h As Long
    mark As Long
    flags As Long
    trigX As Long
    trigY As Long
    xsave As Long
    ysave As Long
    sprbase As Long
    stepNoI As Long
    stepNo As Long
    c1 As Long
    c2 As Long
    ylow As Long
    offsy As Long
    latency As Long
    prevN As Long
    prevX As Long
    prevY As Long
    prevS As Long
    front As Boolean
    trigsnd As Long
End Type

Public gEnts(0 To 12) As RD1Ent
Public gScrollMode As Long
Public gScrollN As Long
Public gRD1PlayOK As Boolean

Public Sub RD1PlayInit(ByVal mapIndex As Long)
    Dim i As Long

    On Error GoTo fail
    gRD1PlayOK = False
    If mapIndex < 0 Then mapIndex = 0
    If mapIndex > 3 Then mapIndex = 3

    Call RD1UtilInit
    Erase gEnts
    gEnts(12).n = &HFF

    gEnvMap = mapIndex
    gEnvSubmap = gMapMaps(mapIndex).submap
    gMapFrow = gMapMaps(mapIndex).row

    If gStartLives > 0 Then gEnvLives = gStartLives Else gEnvLives = 6
    gEnvBombs = 6
    gEnvBullets = 6
    gEnvScore = gStartScore
    gEnvTrainer = False
    gEnvInvicible = False
    gEnvHighlight = False
    gEnvDepth = True

    gGameDir = DIR_RIGHT
    gRickState = 0
    gRickAtExit = False
    gRickExitDir = DIR_RIGHT
    gBombLethal = False
    gGameOver = False
    gGameComplete = False
    gSaveMapRow = 0
    Call RD1ThemRndReset

    For i = 0 To 522
        gMapMarks(i).ent = gMapMarks(i).ent And Not MAP_MARK_NACT
    Next i

    gEnts(E_RICK_NO).x = gMapMaps(mapIndex).x
    gEnts(E_RICK_NO).y = gMapMaps(mapIndex).y
    gEnts(E_RICK_NO).w = &H18
    gEnts(E_RICK_NO).h = &H15
    gEnts(E_RICK_NO).n = &H1
    gEnts(E_RICK_NO).sprite = &H1
    gEnts(E_RICK_NO).front = False

    Call RD1InitMapSub

    gRD1PlayOK = True
    ' scr_imap.c: the level theme starts when the map is entered.
    Call RKAudioPlayTrack(gMapMaps(mapIndex).tune, 0)
    Call RKLogLine("rd1: play map=" & CStr(mapIndex + 1) & " submap=" & CStr(gEnvSubmap) & _
                   " frow=" & CStr(gMapFrow) & " rick=" & CStr(gEnts(1).x) & "," & CStr(gEnts(1).y))
    Exit Sub

fail:
    Call RKLogLine("rd1: play init failed " & CStr(Err.Number) & ": " & Err.Description)
End Sub

Public Sub RD1EntReset()
    Dim i As Long

    gRickState = gRickState And Not E_RICK_STSTOP
    gBombLethal = False
    gEnts(0).n = 0
    For i = 2 To ENT_ENTSNUM
        If gEnts(i).n = &HFF Then Exit For
        gEnts(i).n = 0
    Next i
End Sub

Private Function RD1EntCreat1(ByRef e As Long) As Boolean
    For e = 4 To 8
        If gEnts(e).n = 0 Then
            gEnts(e).c1 = 0
            RD1EntCreat1 = True
            Exit Function
        End If
    Next e
    RD1EntCreat1 = False
End Function

Private Function RD1EntCreat2(ByRef e As Long, ByVal m As Long) As Boolean
    For e = 9 To 11
        If gEnts(e).n <> 0 And gEnts(e).mark = m Then
            RD1EntCreat2 = False
            Exit Function
        End If
    Next e
    For e = 9 To 11
        If gEnts(e).n = 0 Then
            gEnts(e).c1 = 2
            RD1EntCreat2 = True
            Exit Function
        End If
    Next e
    RD1EntCreat2 = False
End Function

Public Sub RD1EntActvis(ByVal frow As Long, ByVal lrow As Long)
    Dim m As Long
    Dim e As Long
    Dim y As Long
    Dim ent As Long
    Dim flg As Long
    Dim mk As RD1Mark

    m = gMapSubmaps(gEnvSubmap).mark
    Do While gMapMarks(m).row <> &HFF And gMapMarks(m).row < frow
        m = m + 1
    Loop
    If gMapMarks(m).row = &HFF Then Exit Sub

    Do While gMapMarks(m).row <> &HFF And gMapMarks(m).row < lrow
        mk = gMapMarks(m)
        ent = mk.ent
        If (ent And MAP_MARK_NACT) = 0 Then
            flg = mk.flags

            If (flg And ENT_FLG_STOPRICK) = 0 Then
                If ent >= &H10 Then
                    If Not RD1EntCreat1(e) Then
                        m = m + 1
                        GoTo NextMark
                    End If
                Else
                    If Not RD1EntCreat2(e, m) Then
                        m = m + 1
                        GoTo NextMark
                    End If
                End If
            Else
                If gEnts(0).n <> 0 Then
                    m = m + 1
                    GoTo NextMark
                End If
                e = 0
                gEnts(0).c1 = 0
            End If

            gEnts(e).mark = m
            gEnts(e).flags = flg
            gEnts(e).n = ent

            If (flg And ENT_FLG_LETHALR) <> 0 Then gEnts(e).n = gEnts(e).n Or ENT_LETHAL

            gEnts(e).x = mk.xy And &HF8
            y = ((mk.xy And &H7) + (mk.row And &HF8) - gMapFrow) * 8
            If gBehaviour = RK_BEHAVIOUR_PC Then
                If (flg And ENT_FLG_STOPRICK) = 0 Then y = y + 3
            Else
                If (flg And ENT_FLG_LETHALR) = 0 Then y = y + 3
            End If
            gEnts(e).y = y
            gEnts(e).xsave = gEnts(e).x
            gEnts(e).ysave = gEnts(e).y

            gEnts(e).w = gEntData(ent).w
            gEnts(e).h = gEntData(ent).h
            gEnts(e).sprbase = gEntData(ent).spr
            gEnts(e).sprite = gEntData(ent).spr
            gEnts(e).stepNoI = gEntData(ent).sni
            gEnts(e).trigsnd = gEntData(ent).snd

            If (flg And ENT_FLG_TRIGGERS) = ENT_FLG_TRIGGERS And e >= 9 Then
                gEnts(e).sprbase = gEntData(ent).sni And &HFF
            End If

            gEnts(e).trigX = mk.lt And &HF8
            If gBehaviour = RK_BEHAVIOUR_PC Then
                gEnts(e).latency = (mk.lt And &H7) * 32
            Else
                gEnts(e).latency = (mk.lt And &H7) * 25
            End If
            gEnts(e).trigY = 3 + 8 * ((mk.row And &HF8) - gMapFrow + (mk.lt And &H7))

            gEnts(e).c2 = 0
            gEnts(e).offsy = 0
            gEnts(e).ylow = 0
            gEnts(e).front = False
        End If

        m = m + 1
NextMark:
    Loop
End Sub

Public Sub RD1PlayStep()
    If gGameOver Then Exit Sub

    If gPaused Then
        If (gControl And CONTROL_PAUSE) = 0 Then
            gPauseLatch = False
        ElseIf Not gPauseLatch Then
            gPaused = False
            gPauseLatch = True
            Call RKAudioPause(False, False)
            Call RKLogLine("screen: resume")
        End If
        Exit Sub
    End If
    If (gControl And CONTROL_PAUSE) <> 0 Then
        If Not gPauseLatch Then
            gPaused = True
            gPauseLatch = True
            Call RKAudioPause(True, False)
            Call RKLogLine("screen: pause")
        End If
        Exit Sub
    Else
        gPauseLatch = False
    End If

    If gScrollMode <> 0 Then
        Call RD1ScrollStep
        Exit Sub
    End If

    If gUseCtrlTrace Then
        gControl = RD1CtrlAt(gPlayStep)
    Else
        Call RD1DemoCycle
    End If
    Call RD1EntAction
    Call RD1ThemRndStep
    Call RD1TraceTick
    gPlayStep = gPlayStep + 1

    If RD1Transition() Then Exit Sub

    If (gRickState And E_RICK_STZOMBIE) = 0 And Not gRickAtExit Then
        If gEnts(E_RICK_NO).y >= &HCC Then
            gScrollMode = 1
            gScrollN = 0
        ElseIf gEnts(E_RICK_NO).y <= &H5F Then
            gScrollMode = 2
            gScrollN = 0
        End If
    End If
End Sub

Private Sub RD1ScrollStep()
    Dim i As Long, j As Long

    If gScrollMode = 1 Then
        For i = MAPS_TOPHEIGHT_TL To &H27 - 1
            For j = 0 To &H1F
                gMapMap(i * 32 + j) = gMapMap((i + 1) * 32 + j)
            Next j
        Next i
        For i = 0 To ENT_ENTSNUM
            If gEnts(i).n = &HFF Then Exit For
            If gEnts(i).n <> 0 Then
                gEnts(i).ysave = gEnts(i).ysave - 8
                gEnts(i).trigY = gEnts(i).trigY - 8
                gEnts(i).y = gEnts(i).y - 8
                If RD1YDead(gEnts(i).y) Then gEnts(i).n = 0
            End If
        Next i
        gMapFrow = (gMapFrow + 1) And &HFF
        gScrollN = gScrollN + 1
        If gScrollN >= 8 Then
            Call RD1EntActvis(gMapFrow + &H20, gMapFrow + &H27)
            Call RD1MapExpand
            gScrollMode = 0
            gScrollN = 0
        End If
    ElseIf gScrollMode = 2 Then
        For i = &H1F To 1 Step -1
            For j = 0 To &H1F
                gMapMap(i * 32 + j) = gMapMap((i - 1) * 32 + j)
            Next j
        Next i
        For i = 0 To ENT_ENTSNUM
            If gEnts(i).n = &HFF Then Exit For
            If gEnts(i).n <> 0 Then
                gEnts(i).ysave = gEnts(i).ysave + 8
                gEnts(i).trigY = gEnts(i).trigY + 8
                gEnts(i).y = gEnts(i).y + 8
                If RD1YDead(gEnts(i).y) Then gEnts(i).n = 0
            End If
        Next i
        gMapFrow = (gMapFrow - 1) And &HFF
        gScrollN = gScrollN + 1
        If gScrollN >= 8 Then
            Call RD1EntActvis(gMapFrow, gMapFrow + &H7)
            Call RD1MapExpand
            gScrollMode = 0
            gScrollN = 0
        End If
    End If
End Sub

Public Sub RD1EntAction()
    Dim i As Long
    Dim k As Long

    On Error GoTo fail
    For i = 0 To ENT_ENTSNUM
        If gEnts(i).n = &HFF Then Exit For
        If gEnts(i).n <> 0 Then
            k = gEnts(i).n And &H7F
            Select Case k
            Case 0
                ' free
            Case 1
                Call RD1RickAction(i)
            Case 2
                Call RD1BulletAction(i)
            Case 3
                Call RD1BombAction(i)
            Case 4, 7, 10, 13
                Call RD1ThemT1AAction(i)
            Case 5, 8, 11, 14
                Call RD1ThemT1BAction(i)
            Case 6, 9, 12, 15
                Call RD1ThemT2Action(i)
            Case &H10, &H11
                Call RD1BoxAction(i)
            Case &H12 To &H15
                Call RD1BonusAction(i)
            Case &H16
                Call RD1SBonusStart(i)
            Case &H17
                Call RD1SBonusStop(i)
            Case &H47
                Call RD1ThemZAction(i)
            Case Is >= &H18
                Call RD1ThemT3Action(i)
            End Select

            If gBehaviour = RK_BEHAVIOUR_ST Then
                If (k = 6 Or k = 9 Or k = 12 Or k = 15) And gEnts(i).n <> 0 And gEnts(i).x < -8 Then
                    gEnts(i).n = 0
                End If
            End If
        End If
    Next i
    Exit Sub

fail:
    Call RKLogLine("rd1: entity action failed slot=" & CStr(i) & " n=" & Hex$(gEnts(i).n) & _
                   " (" & CStr(Err.Number) & ": " & Err.Description & ")")
    gQuit = True
End Sub

Public Sub RD1EntsPaint()
    Dim i As Long

    For i = 0 To ENT_ENTSNUM
        If gEnts(i).n = &HFF Then Exit For
        If gEnts(i).n <> 0 And (gEnvHighlight Or gEnts(i).sprite <> 0) Then
            Call RD1SpritePaint2(gEnts(i).sprite, gEnts(i).x, gEnts(i).y, gEnts(i).front)
        End If
    Next i
End Sub

' ST/PC sprites_paint2 semantics, pixel-equivalent, with foreground depth.
Public Sub RD1SpritePaint2(ByVal sprite As Long, ByVal x As Long, ByVal y As Long, ByVal front As Boolean)
    Dim r As Long, c As Long
    Dim mapX As Long, mapY As Long
    Dim fx As Long, fy As Long
    Dim pix As Long, base As Long, idx As Long
    Dim cell As Long, k As Long, off As Long, m As Long, p As Long, v As Long

    If sprite < 0 Or sprite >= gSpriteCount Then Exit Sub
    If Not gEnvDepth Then front = True

    If gArt = RK_ART_PC Then
        base = sprite * 336
        For r = 0 To 20
            mapY = y + r
            If mapY >= MAPS_TOPHEIGHT_PX And mapY < MAPS_TOPHEIGHT_PX + MAPS_VISHEIGHT_PX Then
                fy = mapY - &H38
                For c = 0 To 31
                    mapX = x + c
                    If mapX >= 0 And mapX < &H100 Then
                        If front Or gEnvHighlight Or _
                           (gMapEflg(gMapMap((mapY \ 8) * 32 + (mapX \ 8))) And MAP_EFLG_FGND) = 0 Then
                            cell = c \ 8
                            k = c And 7
                            off = base + (cell * 21 + r) * 4
                            m = (RD1PCWord(off) \ gPixDiv(k)) And 3
                            p = (RD1PCWord(off + 2) \ gPixDiv(k)) And 3
                            fx = mapX + &H20
                            idx = fy * RK_FB_W + fx
                            v = (gFb(idx) And m) Or p
                            If gEnvHighlight Then v = v Or 4
                            gFb(idx) = v
                        End If
                    End If
                Next c
            End If
        Next r
        Exit Sub
    End If

    base = sprite * 672
    For r = 0 To 20
        mapY = y + r
        If mapY >= MAPS_TOPHEIGHT_PX And mapY < MAPS_TOPHEIGHT_PX + MAPS_VISHEIGHT_PX Then
            fy = mapY - &H38
            For c = 0 To 31
                mapX = x + c
                If mapX >= 0 And mapX < &H100 Then
                    If front Or gEnvHighlight Or _
                       (gMapEflg(gMapMap((mapY \ 8) * 32 + (mapX \ 8))) And MAP_EFLG_FGND) = 0 Then
                        pix = gSprPix(base + r * 32 + c)
                        If pix <> 0 Then
                            fx = mapX + &H20
                            idx = fy * RK_FB_W + fx
                            gFb(idx) = (gFb(idx) And &HF0) Or pix
                            If gEnvHighlight Then gFb(idx) = gFb(idx) Or &H10
                        End If
                    End If
                End If
            Next c
        End If
    Next r
End Sub
