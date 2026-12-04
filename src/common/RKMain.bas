Attribute VB_Name = "RKMain"
Option Explicit

' ---------------------------------------------------------------------------
' M0 shell: boot, launcher hand-off, 25 Hz loop, synthetic test frame.
' No Rick Dangerous game logic yet.
' ---------------------------------------------------------------------------

Public gBoxX As Long
Public gBoxY As Long

Public Sub Main()
    Dim f As frmMain
    Dim nextDue As Double
    Dim nowS As Double
    Dim frames As Long
    Dim lastLog As Double
    Dim fpsFrames As Long

    On Error GoTo eh

    Call SetProcessDPIAware
    Call RKLogInit
    Call RKLogLine("RickVB6 M3 boot")
    Call RKConfigInit
    If gQuit Then GoTo done

    If gRd2AudioTest Then
        If AudEngineRunRD2(RKAppDir() & "data\rd2\program.bin", gRd2AudioId, gRd2AudioParam, _
                           gRd2AudioDemo, gRd2AudioIdRemap, gRd2AudioSeconds, gRd2AudioOut) Then
            Call RKLogLine("rd2audiotest: OK id=" & CStr(gRd2AudioId))
        Else
            Call RKLogLine("rd2audiotest: FAILED id=" & CStr(gRd2AudioId))
        End If
        gQuit = True
        GoTo done
    End If

    If gRkAudioTest Then
        gGame = RK_GAME_RD1
        gSoundEnabled = False
        gAudioDumpPath = gRkAudioOut
        Call RKAudioInit
        Call RKAudioPlayTrack(gRkAudioTrack, gRkAudioD1)
        Call RKAudioPump(CLng(gRkAudioSeconds * 44100#))
        Call RKAudioShutdown
        Call RKLogLine("rkaudiotest: done")
        gQuit = True
        GoTo done
    End If

    If gEngineTest Then
        If AudEngineRun(RKAppDir() & "data\rd1\st\sndh_engine.bin", gEngineTrack, gEngineD1, _
                        gEngineSeconds, gEngineOut, gCpuTracePath) Then
            Call RKLogLine("enginetest: OK track=" & CStr(gEngineTrack) & " d1=" & CStr(gEngineD1))
        Else
            Call RKLogLine("enginetest: FAILED")
        End If
        gQuit = True
        GoTo done
    End If

    If Len(gYmTestScript) > 0 Then
        If AudYmRunScript(gYmTestScript, gYmTestOut) Then
            Call RKLogLine("ymtest: OK")
        Else
            Call RKLogLine("ymtest: FAILED")
        End If
        gQuit = True
        GoTo done
    End If

    Call RKLogLine("config: " & RKAppCaption() & " fullscreen=" & CStr(gFullscreen) & _
                   " zoom=" & CStr(gZoom) & " frames=" & CStr(gFramesToRun) & _
                   " launcher=" & CStr(gShowLauncher))

    Call RKVideoInit

    If gFadeTest Then
        Call RKFadeTest
        gQuit = True
        GoTo done
    End If

    Call RKInputInit
    Call RKPaceInit

    ' The launcher must choose the game/art before any data or audio init.
    ' Otherwise the previous INI selection boots behind the launcher and the
    ' new selection is ignored (RD2 showing RD1, missing title, etc.).
    If gShowLauncher Then
        gLauncherDone = False
        frmLauncher.Show vbModal
        If gQuit Or Not gLauncherDone Then GoTo done
        Call RKLogLine("launcher: game=" & CStr(gGame) & " art=" & RKArtName() & _
                       " fullscreen=" & CStr(gFullscreen))
    End If

    Call RKAudioInit

    If gGame = RK_GAME_RD1 Then
        If RD1LoadData() Then
            If gCustomSelfTest Then
                If RD1EditorSelfTest(gCustomSelfTestPath) Then
                    Call RKLogLine("customselftest: OK " & gCustomSelfTestPath)
                Else
                    Call RKLogLine("customselftest: FAILED " & gCustomSelfTestPath)
                End If
                gQuit = True
                GoTo done
            End If
            If gEditorMode Then
                Call RKVideoSetSTPalette
                Call RD1EditorInit(gEditorPath)
            Else
                If Len(gCustomLevelPath) > 0 Then
                    If RD1CustomLoad(gCustomLevelPath) Then
                        gRD1MapIndex = 0
                        Call RKLogLine("custom: loaded " & gCustomLevelPath)
                    Else
                        Call RKLogLine("custom: load failed; using original map 1")
                    End If
                End If
                If gSpriteTest Then
                    If gArt = RK_ART_PC Then Call RKVideoSetPCPalette Else Call RKVideoSetSTPalette
                    gMode = RK_MODE_TEST
                    Call RKLogLine("m1: sprite test mode")
                ElseIf gMode = RK_MODE_TEST Then
                    Call RKVideoTestPalette
                ElseIf gMode = RK_MODE_RD1PLAY Then
                    If gArt = RK_ART_PC Then Call RKVideoSetPCPalette Else Call RKVideoSetSTPalette
                    If Len(gCtrlTracePath) > 0 Then Call RD1CtrlLoad(gCtrlTracePath)
                    Call RD1DemoInit
                    Call RD1PlayInit(gRD1MapIndex)
                    If Not gRD1PlayOK Then
                        Call RKLogLine("m2: play init failed; falling back to test frame")
                        gMode = RK_MODE_TEST
                        Call RKVideoTestPalette
                    Else
                        Call RD1TraceOpen
                    End If
                Else
                    If gArt = RK_ART_PC Then Call RKVideoSetPCPalette Else Call RKVideoSetSTPalette
                    Call RD1FrameMap(gRD1MapIndex)
                End If
            End If
        Else
            Call RKLogLine("m1: RD1 data missing; falling back to test frame")
            gMode = RK_MODE_TEST
            Call RKVideoTestPalette
        End If
    Else
        If gRd2SelfTest Then
            If RD2SelfTest() Then
                If Len(gRd2DumpPath) > 0 Then
                    If RD2DumpTrace(gRd2DumpPath) Then
                        Call RKLogLine("rd2: wrote trace dump " & gRd2DumpPath)
                    End If
                End If
            End If
            gQuit = True
        ElseIf gMode <> RK_MODE_RD2PLAY Then
            Call RKVideoTestPalette
        End If
    End If
    Call RKLogLine("m2: mode=" & IIf(gMode = RK_MODE_RD1PLAY, "rd1play", _
                   IIf(gMode = RK_MODE_RD2PLAY, "rd2play", _
                   IIf(gMode = RK_MODE_RD1MAP, "rd1map", _
                   IIf(gMode = RK_MODE_EDITOR, "editor", "test")))))

    If gQuit Then GoTo done

    Set f = New frmMain
    f.Show
    Call RKHostAttach(f)

    ' RD2's interactive title/picker run on the host window, so boot it only
    ' after frmMain is attached.
    If gGame = RK_GAME_RD2 And gMode = RK_MODE_RD2PLAY And Not gQuit Then
        Call RD2PlayInit
        If Not gRd2PlayOK Then
            Call RKLogLine("rd2: play init failed; falling back to test frame")
            gMode = RK_MODE_TEST
            Call RKVideoTestPalette
        End If
    End If

    If gMode = RK_MODE_RD1PLAY And Not gQuit Then
        If gFlowMode Then
            If Not RD1ScreenTitle() Then gQuit = True
            If Not gQuit Then
                ' the reference starts a fresh game after the title screens
                Call RD1DemoResetVisit
                Call RD1DemoInit
                Call RD1PlayInit(gRD1MapIndex)
                Call RD1ScreenMapIntro(gEnvMap)
            End If
        End If
        If gPauseStart Then gPaused = True
    End If

    gBoxX = 148
    gBoxY = 88

    nextDue = RKPaceNow()
    lastLog = nextDue
    fpsFrames = 0

    Do While Not gQuit
        Call PumpMessages
        If gQuit Then Exit Do
        If Not gUseCtrlTrace Then Call RKInputPoll

        nowS = RKPaceNow()
        If nowS >= nextDue Then
            frames = frames + 1
            fpsFrames = fpsFrames + 1
            Call RKAudioTick
            If gSpriteTest Then
                Call RKVideoClear(0)
                Call RD1SpritesPaint(1, 160, 100)
            ElseIf gMode = RK_MODE_RD1PLAY Then
                Call RD1PlayStep
                If gMapIntroPending Then
                    gMapIntroPending = False
                    If gFlowMode Or gDemo Then Call RD1ScreenFadeOutFrame
                    Call RD1ScreenMapIntro(gEnvMap)
                End If
                If gGameOver Then
                    If gGameComplete And gDemo Then
                        ' a demo that plays the whole game loops back to the title
                        Call RD1TraceClose
                        Call RD1ScreenFadeOutFrame
                        If RD1ScreenTitle() Then
                            Call RD1DemoResetVisit
                            Call RD1DemoInit
                            Call RD1PlayInit(0)
                            gGameOver = False
                            gGameComplete = False
                            gPaused = False
                            Call RD1ScreenMapIntro(gEnvMap)
                        Else
                            gQuit = True
                        End If
                    Else
                        If gDemoActive Then Call RD1DemoEnd
                        Call RD1ScreenFadeOutFrame
                        Call RD1ScreenGameOver
                        Call RD1ScreenGetName
                        If gFlowMode And Not gQuit Then
                            Call RD1TraceClose
                            Call RD1ScreenFadeOutFrame
                            If RD1ScreenTitle() Then
                                Call RD1DemoResetVisit
                                Call RD1DemoInit
                                Call RD1PlayInit(0)
                                gGameOver = False
                                gGameComplete = False
                                gPaused = False
                                Call RD1ScreenMapIntro(gEnvMap)
                            Else
                                gQuit = True
                            End If
                        Else
                            gQuit = True
                        End If
                    End If
                Else
                    If Not gFastMode Then
                        Call RKVideoClear(0)
                        Call RD1MapsPaint
                        Call RD1EntsPaint
                        Call RD1EnvPaintGame
                        Call RD1EnvPaintXtra
                        If gPaused Then Call RD1ScreenPauseOverlay
                    End If
                End If
            ElseIf gMode = RK_MODE_EDITOR Then
                Call RD1EditorStep
            ElseIf gMode = RK_MODE_RD1MAP Then
                Call RKVideoClear(0)
                Call RD1MapsPaint
            ElseIf gMode = RK_MODE_RD2PLAY Then
                Call RD2PlayStep
            Else
                Call RKFrameTest(frames)
            End If
            If Not gFastMode Then
                Call RKVideoPresent
            End If

            If gFastMode Then
                nextDue = nowS
            Else
                If gScrollMode <> 0 Then
                    nextDue = nextDue + 0.012
                ElseIf gMode = RK_MODE_RD2PLAY Then
                    nextDue = nextDue + 0.02
                Else
                    nextDue = nextDue + 0.04
                End If
                If nextDue < nowS Then nextDue = nowS + 0.04
            End If
            If gFramesToRun > 0 And frames >= gFramesToRun Then gQuit = True

            If nowS - lastLog >= 2# Then
                Call RKLogLine("frame=" & CStr(frames) & _
                       " fps=" & Format$(fpsFrames / (nowS - lastLog), "0.0") & _
                       " client=" & CStr(gClientW) & "x" & CStr(gClientH) & _
                       " dest=" & CStr(gDestRect.Left) & "," & CStr(gDestRect.Top) & _
                       "," & CStr(gDestRect.Right - gDestRect.Left) & "x" & _
                       CStr(gDestRect.Bottom - gDestRect.Top))
                lastLog = nowS
                fpsFrames = 0
            End If
        Else
            Call RKPaceWaitUntil(nextDue)
        End If
    Loop

done:
    If gMode = RK_MODE_RD2PLAY And Len(gRd2DumpPath) > 0 Then
        If RD2DumpTrace(gRd2DumpPath) Then
            Call RKLogLine("rd2: wrote play trace dump " & gRd2DumpPath)
        End If
    End If
    If Len(gShotPath) > 0 Then Call RKVideoSaveBMP(gShotPath)
    Call RKDumpDebug
    On Error Resume Next
    If Not f Is Nothing Then Unload f
    Set f = Nothing
    Call RD1TraceClose
    Call RKAudioShutdown
    Call RKPaceShutdown
    Call RKLogLine("exit after " & CStr(frames) & " frames")
    Call RKLogClose
    End
    Exit Sub

eh:
    Call RKLogLine("FATAL " & CStr(Err.Number) & ": " & Err.Description)
    On Error Resume Next
    If Len(gShotPath) > 0 Then Call RKVideoSaveBMP(gShotPath)
    Call RKPaceShutdown
    Call RKLogClose
    End
End Sub

Private Sub PumpMessages()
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

Private Sub RKFadeTest()
    Dim i As Long
    Dim ok As Boolean

    Call RKVideoSetSTPalette
    For i = 1 To 9
        ok = RKVideoFadeIn()
        Call RKLogLine("fade: in step=" & CStr(i) & " gamma=" & CStr(RKVideoGamma()) & _
                       " pal1=" & Hex$(gPal(1)) & " done=" & CStr(ok))
    Next i
    For i = 1 To 9
        ok = RKVideoFadeOut()
        Call RKLogLine("fade: out step=" & CStr(i) & " gamma=" & CStr(RKVideoGamma()) & _
                       " pal1=" & Hex$(gPal(1)) & " done=" & CStr(ok))
    Next i
End Sub

Private Sub RKDumpDebug()
    Dim st() As Byte
    Dim i As Long

    If Len(gDumpFbPath) > 0 Then
        Call WriteBin(gDumpFbPath, gFb)
        Call RKLogLine("m1: wrote framebuffer " & gDumpFbPath)
    End If
    If Len(gDumpMapPath) > 0 Then
        If gMode <> RK_MODE_RD1MAP Then Exit Sub
        ReDim st(0 To &H2C * &H20 + 255)
        For i = 0 To &H2C * &H20 - 1
            st(i) = gMapMap(i)
        Next i
        For i = 0 To 255
            st(&H2C * &H20 + i) = gMapEflg(i)
        Next i
        Call WriteBin(gDumpMapPath, st)
        Call RKLogLine("m1: wrote map state " & gDumpMapPath)
    End If
End Sub

Private Sub WriteBin(ByVal path As String, ByRef b() As Byte)
    Dim f As Integer
    On Error GoTo fail
    f = FreeFile
    Open path For Binary As #f
    Put #f, , b
    Close #f
    Exit Sub

fail:
    On Error Resume Next
    Close #f
    Call RKLogLine("m1: cannot write " & path & " (" & CStr(Err.Number) & ")")
End Sub

Private Sub RKFrameTest(ByVal t As Long)
    Dim i As Long
    Dim x As Long, y As Long
    Dim bx As Long, by As Long

    ' 32 palette bars, 10 px each
    For i = 0 To 31
        Call RKVideoFillRect(i * 10, 0, 10, RK_FB_H, i)
    Next i

    ' grid
    For y = 0 To RK_FB_H - 1 Step 10
        Call RKVideoHLine(0, y, RK_FB_W, 0)
    Next y
    For x = 0 To RK_FB_W - 1 Step 10
        Call RKVideoVLine(x, 0, RK_FB_H, 0)
    Next x

    ' checkerboard panel
    For y = 50 To 149
        For x = 110 To 209
            If (((x \ 10) + (y \ 10)) And 1) = 0 Then
                gFb(y * RK_FB_W + x) = 2
            Else
                gFb(y * RK_FB_W + x) = 13
            End If
        Next x
    Next y
    Call RKVideoFrameRect(110, 50, 100, 100, 31)

    ' input-driven box
    If (gControl And CONTROL_LEFT) <> 0 Then gBoxX = gBoxX - 3
    If (gControl And CONTROL_RIGHT) <> 0 Then gBoxX = gBoxX + 3
    If (gControl And CONTROL_UP) <> 0 Then gBoxY = gBoxY - 3
    If (gControl And CONTROL_DOWN) <> 0 Then gBoxY = gBoxY + 3
    If gBoxX < 0 Then gBoxX = 0
    If gBoxY < 0 Then gBoxY = 0
    If gBoxX > RK_FB_W - 20 Then gBoxX = RK_FB_W - 20
    If gBoxY > RK_FB_H - 20 Then gBoxY = RK_FB_H - 20
    Call RKVideoFrameRect(gBoxX, gBoxY, 20, 20, 31)
    Call RKVideoFrameRect(gBoxX + 2, gBoxY + 2, 16, 16, 30)

    ' key indicators
    If (gControl And CONTROL_LEFT) <> 0 Then Call RKVideoFillRect(4, 4, 8, 8, 10)
    If (gControl And CONTROL_RIGHT) <> 0 Then Call RKVideoFillRect(16, 4, 8, 8, 10)
    If (gControl And CONTROL_UP) <> 0 Then Call RKVideoFillRect(28, 4, 8, 8, 10)
    If (gControl And CONTROL_DOWN) <> 0 Then Call RKVideoFillRect(40, 4, 8, 8, 10)
    If (gControl And CONTROL_FIRE) <> 0 Then Call RKVideoFillRect(52, 4, 8, 8, 10)

    ' progress bar
    Call RKVideoFillRect(0, RK_FB_H - 4, (t * 2) Mod RK_FB_W, 4, 31)

    ' outer border
    Call RKVideoFrameRect(0, 0, RK_FB_W, RK_FB_H, 31)
End Sub
