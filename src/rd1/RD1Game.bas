Attribute VB_Name = "RD1Game"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 submap/map chaining, restart/lives and the transition state.
' Ported from game.c / maps.c (ST build).
' ---------------------------------------------------------------------------

Public gSaveMapRow As Long
Public gGameOver As Boolean
Public gGameComplete As Boolean

Public Sub RD1InitMapSub()
    Call RD1MapInit
    Call RD1DemoEnterSegment
    Call RD1EntReset

    Call RD1EntActvis(gMapFrow + MAPS_TOPHEIGHT_TL, gMapFrow + MAPS_TOPHEIGHT_TL + MAPS_VISHEIGHT_TL - 1)
    Call RD1EntActvis(gMapFrow, gMapFrow + MAPS_TOPHEIGHT_TL - 1)
    Call RD1EntActvis(gMapFrow + &H20, gMapFrow + &H20 + MAPS_BOTHEIGHT_TL - 1)

    Call RD1GameSave
End Sub

Public Sub RD1GameSave()
    Call RD1RickSave
    gSaveMapRow = gMapFrow
End Sub

Public Sub RD1Restart()
    gRickState = gRickState And Not (E_RICK_STDEAD Or E_RICK_STZOMBIE)
    gEnvBullets = 6
    gEnvBombs = 6
    gEnts(E_RICK_NO).n = 1
    gRickAtExit = False

    Call RD1RickRestore

    gMapFrow = gSaveMapRow
    If gUseCtrlTrace Then
        Call RD1ThemRndReset
        Call RD1TraceE
    End If
    Call RD1InitMapSub
    gScrollMode = 0
End Sub

Public Function RD1MapChain() As Boolean
    Dim c As Long
    Dim t As Long
    Dim src As Long

    ' maps.c: the super-bonus count is cancelled on every submap chain
    gSBonusCounting = False

    src = gEnvSubmap
    c = gMapSubmaps(gEnvSubmap).connect
    Do
        If gMapConnect(c).dir = &HFF Then
            ' ST: the sentinel re-enters the same room
            If gCustomActive Then Call RKLogLine("custom: chain room " & CStr(gEnvSubmap) & " (no link)")
            RD1MapChain = True
            Exit Function
        End If
        If gMapConnect(c).dir = gRickExitDir Then
            t = RD1ASR3(gEnts(E_RICK_NO).y) + gMapFrow - gMapConnect(c).rowout
            If t < 3 Then Exit Do
        End If
        c = c + 1
    Loop

    If gMapConnect(c).submap = &HFF Then
        RD1MapChain = False
        Exit Function
    End If

    gMapFrow = gMapFrow - gMapConnect(c).rowout + gMapConnect(c).rowin
    gEnvSubmap = gMapConnect(c).submap
    If gCustomActive Then Call RKLogLine("custom: chain room " & CStr(src) & _
        " -> room " & CStr(gEnvSubmap) & " frow=" & CStr(gMapFrow))
    RD1MapChain = True
End Function

' Returns True when the frame was consumed by a transition/restart.
Public Function RD1Transition() As Boolean
    Dim d As Long

    RD1Transition = False
    If gGameOver Then
        RD1Transition = True
        Exit Function
    End If

    If gRickAtExit Then
        gRickAtExit = False

        If RD1MapChain() Then
            If gUseCtrlTrace Then
                Call RD1ThemRndReset
                Call RD1TraceE
            End If
            Call RD1InitMapSub
        Else
            gEnvBullets = 6
            gEnvBombs = 6
            gEnvMap = gEnvMap + 1

            If gEnvMap >= 4 Then
                If gBehaviour = RK_BEHAVIOUR_PC Then
                    Call RD1EnvAddScore((gEnvLives + 1) * 10000)
                Else
                    Call RD1EnvAddScore((gEnvLives + 1) * 100000)
                End If
                gGameOver = True
                gGameComplete = True
                Call RKLogLine("rd1: game complete")
            Else
                gEnts(E_RICK_NO).x = gMapMaps(gEnvMap).x
                gEnts(E_RICK_NO).y = gMapMaps(gEnvMap).y
                gMapFrow = gMapMaps(gEnvMap).row
                gEnvSubmap = gMapMaps(gEnvMap).submap
                If gUseCtrlTrace Then
                    Call RD1ThemRndReset
                    Call RD1TraceE
                End If
                Call RD1InitMapSub
            End If
        End If

        gScrollMode = 0
        RD1Transition = True
        Exit Function
    End If

    If (gRickState And E_RICK_STDEAD) <> 0 Then
        If Not gEnvTrainer Then gEnvLives = gEnvLives - 1
        If gEnvTrainer Or gEnvLives > 0 Then
            Call RD1Restart
        Else
            gGameOver = True
            Call RKLogLine("rd1: game over")
        End If
        gScrollMode = 0
        RD1Transition = True
    End If
End Function
