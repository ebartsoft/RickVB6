Attribute VB_Name = "RD2Game"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 game run flow (rd2_game.c): per-frame tails, death/respawn, map
' progression and the ending. The title/attract/picker screens are driven by
' RD2Flow; this module owns the game_main loop state.
' ---------------------------------------------------------------------------

Public Const RD2_STEP_FRAME As Long = 0
Public Const RD2_STEP_MAPDONE As Long = 1
Public Const RD2_STEP_END As Long = 2

Public gRd2RunEnded As Boolean

' $10a54..$10bf0 minus the host-only input/trace tails.
Public Function RD2GameStep() As Long
    Call RD2FrameStep

    If RD2Rw(&H115E0&) <> 0 Then                  ' MAPDONE
        Call RD2GameMapDone
        RD2GameStep = RD2_STEP_MAPDONE
        Exit Function
    End If

    ' $10bc6: Rick fell out of the level
    If RD2Rw(&H12E2A&) <> 0 And RD2Rw(&H16960&) >= &H100& Then
        If RD2Rw(&H17710&) = 0 Then
            gRd2RunEnded = True
            RD2GameStep = RD2_STEP_END
            Exit Function
        End If
        Call RD2Spawn149c2
        Call RD2Level142fc
    End If

    RD2GameStep = RD2_STEP_FRAME
End Function

' $10ad4 MAPDONE
Public Sub RD2GameMapDone()
    Dim mp As Long

    mp = RD2Rw(&H1239C&)

    If mp = 4 Then
        If RD2Rw(&H17992&) = 5 Then GoTo NextMap
        If RD2Rw(&H17994&) = 1 Then
            RD2Ww &H17992&, 5
            GoTo NextMap
        End If
        Call RD2GameScene1
        Call RD2GameEnd
        Exit Sub
    End If
    If mp = 5 Then
        If RD2Rw(&H17994&) = 1 Then
            Call RD2Score1789a
            Call RD2GameEnding
            Call RD2GameEnd
            Exit Sub
        End If
        Call RD2GameScene1
        Call RD2GameEnd
        Exit Sub
    End If

NextMap:
    mp = mp + 1
    RD2Ww &H1239C&, mp
    Call RD2Score17782
    Call RD2GameLoad(mp)
End Sub

' LOAD: copy the next map, re-arm score/HUD and start the level.
Public Sub RD2GameLoad(ByVal mapNo As Long)
    Call RD2SndStop
    If mapNo < 1 Or mapNo > 4 Then
        gRd2RunEnded = True
        Exit Sub
    End If
    If Not RD2LoadMap(mapNo - 1) Then
        gRd2RunEnded = True
        Exit Sub
    End If
    RD2Ww &H1239E&, mapNo
    Call RD2Score17760
    RD2Ww &H115E0&, 0
    Call RD2Render19388
    Call RD2LevelStart
    Call RD2DemoInit(mapNo - 1)
End Sub

' $17bf4 scene 1, unless demo.
Private Sub RD2GameScene1()
    If RD2Rw(&H3EFB6&) <> 0 Then Exit Sub
    Call RD2Flow18186(1)
End Sub

' $17bda ending scene, unless demo.
Private Sub RD2GameEnding()
    If RD2Rw(&H3EFB6&) <> 0 Then Exit Sub
    Call RD2Flow18186(2)
End Sub

Private Sub RD2GameEnd()
    gRd2RunEnded = True
End Sub
