Attribute VB_Name = "RD1Screens"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 screens: title/splash/hall of fame, map intro, pause overlay, game over.
' Blocking screens run their own 25 ms loop and pump the form's messages.
' ---------------------------------------------------------------------------

Public gFlowMode As Boolean
Public gMapIntroPending As Boolean
Public gPaused As Boolean
Public gPauseLatch As Boolean
Private gFireLatch As Boolean

Private Sub RD1Pump()
    Dim msg As RK_MSG
    Do While PeekMessageA(msg, 0&, 0&, 0&, PM_REMOVE) <> 0
        If msg.message = WM_QUIT Then
            gQuit = True
            Exit Do
        End If
        Call TranslateMessage(msg)
        Call DispatchMessageA(msg)
    Loop
End Sub

Private Sub RD1Frame()
    Call RD1Pump
    Call RKAudioTick
    Call RKInputPoll
    Call RKVideoPresent
End Sub

Private Sub RD1FrameWait()
    Call RD1Frame
    Call RKPaceWaitUntil(RKPaceNow() + 0.025)
End Sub

Private Sub RD1FadeIn()
    Do
        If RKVideoFadeIn() Then Exit Do
        Call RD1Frame
        Call RKPaceWaitUntil(RKPaceNow() + 0.025)
    Loop
End Sub

Private Sub RD1FadeOut()
    Do
        If RKVideoFadeOut() Then Exit Do
        Call RD1Frame
        Call RKPaceWaitUntil(RKPaceNow() + 0.025)
    Loop
End Sub

Public Function RD1ScreenTitle() As Boolean
    Dim t0 As Double
    Dim i As Long
    Dim s(0 To 27) As Byte
    Dim sv As Long
    Dim nm As Long

    RD1ScreenTitle = False
    gFireLatch = False
    Call RKLogLine("screen: title")
    Call RKAudioPlayTrack(5, 1)     ' SND_TRACK_ATTRACT, D1=1 (scr_imain.c)

    Do
        ' --- splash -------------------------------------------------------
        If gArt = RK_ART_PC Then
            Call RKVideoSetPCPalette
        Else
            Call RKVideoSetSTPalette
        End If
        Call RKVideoApplyGamma(0)
        Call RKVideoClear(0)
        If gArt = RK_ART_PC Then
            gTileFilter = &HAAAA
            Call RD1TilesPaintData(gScrImainRdt, 0, UBound(gScrImainRdt) + 1, 32, 16)
            gTileFilter = &H5555
            Call RD1TilesPaintData(gScrImainCdc, 0, UBound(gScrImainCdc) + 1, 64, 80)
            gTileFilter = &HFFFF
        Else
            Call RD1PicPaint(gPicSplash, 320, 200, 0, 0)
        End If
        Call RD1FadeIn

        t0 = RKPaceNow()
        Do
            Call RD1FrameWait
            If gQuit Then Exit Function
            If (gControl And CONTROL_FIRE) <> 0 And Not gFireLatch Then
                gFireLatch = True
                Exit Do
            End If
            If (gControl And CONTROL_FIRE) = 0 Then gFireLatch = False
            If RKPaceNow() - t0 > 4# Then Exit Do
        Loop

        Call RD1FadeOut
        If gQuit Then Exit Function

        ' --- hall of fame -------------------------------------------------
        Call RKVideoApplyGamma(0)
        Call RKVideoClear(0)
        If gArt = RK_ART_PC Then
            gTileFilter = &HAAAA
            Call RD1TilesPaintData(gScrImainHof, 0, UBound(gScrImainHof) + 1, 32, 0)
            gTileFilter = &H5555
        Else
            Call RD1PicPaint(gPicHaf, 320, 32, 0, 0)
        End If

        For i = 0 To 7
            sv = gHScores(i).score
            For nm = 0 To 5
                s(5 - nm) = &H30 + (sv Mod 10)
                sv = sv \ 10
            Next nm
            s(6) = &H40: s(7) = &H40: s(8) = &H40
            s(9) = &H2E: s(10) = &H2E: s(11) = &H2E: s(12) = &H2E
            s(13) = &H40: s(14) = &H40: s(15) = &H40
            For nm = 0 To 9
                s(16 + nm) = gHScores(i).nm(nm)
            Next nm
            s(26) = TILES_NULL
            Call RD1TilesPaintData(s, 0, 27, 56, 40 + i * 16)
        Next i
        gTileFilter = &HFFFF

        Call RD1FadeIn
        gFireLatch = False

        t0 = RKPaceNow()
        Do
            Call RD1FrameWait
            If gQuit Then Exit Function
            If (gControl And CONTROL_FIRE) <> 0 And Not gFireLatch Then
                gFireLatch = True
                Call RD1FadeOut
                Call RKVideoApplyGamma(255)
                RD1ScreenTitle = True
                Exit Function
            End If
            If (gControl And CONTROL_FIRE) = 0 Then gFireLatch = False
            If RKPaceNow() - t0 > 4# Then
                ' in demo mode a timeout starts the game after one pass
                If gDemoActive Then
                    Call RD1FadeOut
                    Call RKVideoApplyGamma(255)
                    RD1ScreenTitle = True
                    Exit Function
                End If
                Exit Do
            End If
        Loop

        Call RD1FadeOut
        If gQuit Then Exit Function
    Loop
End Function

Public Sub RD1ScreenMapIntro(ByVal mapIndex As Long)
    Dim t0 As Double
    Dim i As Long

    If mapIndex < 0 Then mapIndex = 0
    If mapIndex > 3 Then mapIndex = 3
    If gIntroCount <= mapIndex Then Exit Sub
    Call RKLogLine("screen: map intro " & CStr(mapIndex + 1))

    If gArt = RK_ART_PC Then
        Call RKVideoSetPCPalette
    Else
        Call RKVideoSetSTPalette
    End If
    Call RKVideoApplyGamma(0)
    Call RKVideoClear(0)

    If gArt = RK_ART_PC Then
        gTileFilter = &HAAAA
        Call RD1TilesPaintData(gIntroData, gIntroTitleOff(mapIndex), gIntroTitleLen(mapIndex), 32, 0)
        gTileFilter = &H5555
        Call RD1TilesPaintData(gIntroData, gIntroBodyOff(mapIndex), gIntroBodyLen(mapIndex), 32, 96)
        gTileFilter = &HFFFF
    Else
        Call RD1TilesPaintData(gIntroData, gIntroTitleOff(mapIndex), gIntroTitleLen(mapIndex), 32, 0)
        Call RD1TilesPaintData(gIntroData, gIntroBodyOff(mapIndex), gIntroBodyLen(mapIndex), 32, 96)
    End If
    ' simple centred frame, standing in for the animated 64x64 panel
    For i = 0 To 5
        Call RD1TilePaintBank(&H40, 128 + i * 8, 16, 0)
        Call RD1TilePaintBank(&H40, 128 + i * 8, 64, 0)
        Call RD1TilePaintBank(&H40, 120, 16 + i * 8, 0)
        Call RD1TilePaintBank(&H40, 176, 16 + i * 8, 0)
    Next i

    Call RD1FadeIn
    gFireLatch = False

    t0 = RKPaceNow()
    Do
        Call RD1FrameWait
        If gQuit Then Exit Sub
        If (gControl And CONTROL_FIRE) <> 0 And Not gFireLatch Then
            gFireLatch = True
            Exit Do
        End If
        If (gControl And CONTROL_FIRE) = 0 Then gFireLatch = False
        If RKPaceNow() - t0 > IIf(gDemoActive, 5#, 3#) Then Exit Do
    Loop

    Call RD1FadeOut
    Call RKVideoApplyGamma(255)
End Sub

Public Sub RD1ScreenPauseOverlay()
    If gArt = RK_ART_PC Then gTileFilter = &HAAAA
    Call RD1TilesPaintData(gScrPaused, 0, UBound(gScrPaused) + 1, 120, 80)
    If gArt = RK_ART_PC Then gTileFilter = &HFFFF
End Sub

' Fade whatever is currently on the framebuffer to black (map transitions).
Public Sub RD1ScreenFadeOutFrame()
    Call RD1FadeOut
End Sub

Public Sub RD1ScreenGameOver()
    Dim t0 As Double

    Call RKAudioPlayTrack(SND_GAMEOVER, 0)   ' scr_gameover.c
    If gArt = RK_ART_PC Then
        Call RKVideoSetPCPalette
    Else
        Call RKVideoSetSTPalette
    End If
    Call RKVideoApplyGamma(0)
    Call RKVideoClear(0)
    If gArt = RK_ART_PC Then gTileFilter = &HAAAA
    Call RD1TilesPaintData(gScrGameover, 0, UBound(gScrGameover) + 1, 120, 80)
    If gArt = RK_ART_PC Then gTileFilter = &HFFFF
    Call RD1FadeIn

    gFireLatch = False
    t0 = RKPaceNow()
    Do
        Call RD1FrameWait
        If gQuit Then Exit Sub
        If (gControl And CONTROL_FIRE) <> 0 And Not gFireLatch Then
            gFireLatch = True
            Exit Do
        End If
        If (gControl And CONTROL_FIRE) = 0 Then gFireLatch = False
        If RKPaceNow() - t0 > 4# Then Exit Do
    Loop

    Call RD1FadeOut
    Call RKVideoApplyGamma(255)
End Sub

Public Function RD1ScreenGetName() As Boolean
    Dim nm(0 To 9) As Byte
    Dim x As Long, y As Long, p As Long
    Dim i As Long, j As Long
    Dim hu As Boolean, hd As Boolean, hl As Boolean, hr As Boolean
    Dim hf As Boolean
    Dim s(0 To 24) As Byte
    Dim row4(0 To 12) As Byte

    RD1ScreenGetName = False
    If gEnvScore < gHScores(7).score Then Exit Function

    For i = 0 To 9: nm(i) = &H40: Next i
    x = 0: y = 0: p = 0
    hu = False: hd = False: hl = False: hr = False: hf = False

    If gArt = RK_ART_PC Then
        Call RKVideoSetPCPalette
    Else
        Call RKVideoSetSTPalette
    End If
    Call RKVideoApplyGamma(0)
    Call RKVideoClear(0)

    If gArt = RK_ART_PC Then
        gTileFilter = &HAAAA
        Call RD1TilesPaintData(gScrCongrats, 0, UBound(gScrCongrats) + 1, 32, 8)
        gTileFilter = &HFFFF
    End If

    s(0) = Asc("P"): s(1) = Asc("L"): s(2) = Asc("E"): s(3) = Asc("A"): s(4) = Asc("S")
    s(5) = Asc("E"): s(6) = &H40: s(7) = Asc("E"): s(8) = Asc("N"): s(9) = Asc("T")
    s(10) = Asc("E"): s(11) = Asc("R"): s(12) = &H40: s(13) = Asc("Y"): s(14) = Asc("O")
    s(15) = Asc("U"): s(16) = Asc("R"): s(17) = &H40: s(18) = Asc("N"): s(19) = Asc("A")
    s(20) = Asc("M"): s(21) = Asc("E"): s(22) = TILES_NULL: s(23) = 0: s(24) = 0
    Call RD1TilesPaintData(s, 0, 23, 76, 40)

    If gArt = RK_ART_PC Then gTileFilter = &H5555
    For i = 0 To 5
        For j = 0 To 3
            Call RD1TilePaintBank(Asc("A") + i + j * 6, 116 + i * 16, 64 + j * 16, 0)
        Next j
    Next i

    If gArt = RK_ART_PC Then
        row4(0) = Asc("Y"): row4(1) = &H40: row4(2) = Asc("Z"): row4(3) = &H40
        row4(4) = Asc("."): row4(5) = &H40: row4(6) = &H40: row4(7) = &H40
        row4(8) = &H3C: row4(9) = &H40: row4(10) = &H3D: row4(11) = &H40: row4(12) = TILES_NULL
    Else
        row4(0) = Asc("Y"): row4(1) = &H40: row4(2) = Asc("Z"): row4(3) = &H40
        row4(4) = Asc("."): row4(5) = &H40: row4(6) = &H40: row4(7) = &H40
        row4(8) = &H3C: row4(9) = &HFB: row4(10) = &HFC: row4(11) = &HFD: row4(12) = TILES_NULL
    End If
    Call RD1TilesPaintData(row4, 0, 12, 116, 128)

    Call NameDraw(nm, p)
    Call NamePointer(x, y, True)

    Call RD1FadeIn

    If gGetNameTest Then
        For i = 0 To 9: nm(i) = Asc("V"): Next i
        nm(0) = Asc("V"): nm(1) = Asc("B"): nm(2) = Asc("6")
        For i = 3 To 9: nm(i) = &H40: Next i
        p = 10
        Call HScoreInsert(nm)
        Call RKLogLine("screen: getname test hold")
        Call RKPaceWaitUntil(RKPaceNow() + 1.5)
        Exit Function
    End If

    Do
        Call RD1FrameWait
        If gQuit Then Exit Function

        If (gControl And CONTROL_UP) <> 0 And Not hu Then
            hu = True
            If y > 0 Then
                Call NamePointer(x, y, False)
                y = y - 1
                Call NamePointer(x, y, True)
            End If
        End If
        If (gControl And CONTROL_UP) = 0 Then hu = False

        If (gControl And CONTROL_DOWN) <> 0 And Not hd Then
            hd = True
            If y < 4 Then
                Call NamePointer(x, y, False)
                y = y + 1
                Call NamePointer(x, y, True)
            End If
        End If
        If (gControl And CONTROL_DOWN) = 0 Then hd = False

        If (gControl And CONTROL_LEFT) <> 0 And Not hl Then
            hl = True
            If x > 0 Then
                Call NamePointer(x, y, False)
                x = x - 1
                Call NamePointer(x, y, True)
            End If
        End If
        If (gControl And CONTROL_LEFT) = 0 Then hl = False

        If (gControl And CONTROL_RIGHT) <> 0 And Not hr Then
            hr = True
            If x < 5 Then
                Call NamePointer(x, y, False)
                x = x + 1
                Call NamePointer(x, y, True)
            End If
        End If
        If (gControl And CONTROL_RIGHT) = 0 Then hr = False

        If (gControl And CONTROL_FIRE) <> 0 And Not hf Then
            hf = True
            If x = 5 And y = 4 Then
                Exit Do
            Else
                i = x + y * 6
                If i < 26 And p < 10 Then
                    nm(p) = Asc("A") + i
                    p = p + 1
                ElseIf i = 26 And p < 10 Then
                    nm(p) = Asc(".")
                    p = p + 1
                ElseIf i = 27 And p < 10 Then
                    nm(p) = &H40
                    p = p + 1
                ElseIf i = 28 And p > 0 Then
                    p = p - 1
                End If
                Call NameDraw(nm, p)
            End If
        End If
        If (gControl And CONTROL_FIRE) = 0 Then hf = False
    Loop

    ' insert into the high-score table
    Call HScoreInsert(nm)

    Call RD1FadeOut
    Call RKVideoApplyGamma(255)
    Call RKLogLine("screen: high score " & CStr(gEnvScore))
    RD1ScreenGetName = True
End Function

Private Sub HScoreInsert(ByRef nm() As Byte)
    Dim i As Long
    Dim j As Long
    Dim k As Long

    i = 0
    Do While i < 7 And gEnvScore < gHScores(i).score
        i = i + 1
    Loop
    For j = 7 To i + 1 Step -1
        gHScores(j).score = gHScores(j - 1).score
        For k = 0 To 9
            gHScores(j).nm(k) = gHScores(j - 1).nm(k)
        Next k
    Next j
    gHScores(i).score = gEnvScore
    For k = 0 To 9
        gHScores(i).nm(k) = nm(k)
    Next k
    Call RKLogLine("screen: high score " & CStr(gEnvScore) & " at " & CStr(i + 1))
End Sub

Private Sub NameDraw(ByRef nm() As Byte, ByVal p As Long)
    Dim i As Long
    If gArt = RK_ART_PC Then gTileFilter = &HAAAA
    For i = 0 To 9
        If i < p Then
            Call RD1TilePaintBank(nm(i), 120 + i * 8, 160, 0)
        Else
            Call RD1TilePaintBank(&H3B, 120 + i * 8, 160, 0)
        End If
    Next i
    For i = 0 To 9
        Call RD1TilePaintBank(&H40, 120 + i * 8, 168, 0)
    Next i
    Call RD1TilePaintBank(&H3A, 120 + 8 * IIf(p < 9, p, 9), 168, 0)
End Sub

Private Sub NamePointer(ByVal x As Long, ByVal y As Long, ByVal showIt As Boolean)
    If gArt = RK_ART_PC Then gTileFilter = &HAAAA
    If showIt Then
        Call RD1TilePaintBank(&H3A, 116 + x * 16, 64 + y * 16 + 8, 0)
    Else
        Call RD1TilePaintBank(&H40, 116 + x * 16, 64 + y * 16 + 8, 0)
    End If
End Sub