Attribute VB_Name = "RD1Env"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 environment counters, score and HUD (ST layout from env.c).
' ---------------------------------------------------------------------------

Public gEnvTrainer As Boolean
Public gEnvInvicible As Boolean
Public gEnvHighlight As Boolean
Public gEnvDepth As Boolean

Public gEnvLives As Long
Public gEnvBombs As Long
Public gEnvBullets As Long
Public gEnvScore As Long

Public Sub RD1EnvAddScore(ByVal delta As Long)
    gEnvScore = (gEnvScore + delta) Mod 1000000
    If gEnvScore < 0 Then gEnvScore = gEnvScore + 1000000
End Sub

Public Sub RD1EnvClearGame()
    Dim i As Long
    For i = 0 To 31
        Call RD1TilePaintBank(&H40, &H20 + i * 8, 0, 0)
    Next i
End Sub

Public Sub RD1EnvPaintGame()
    Dim i As Long
    Dim sv As Long
    Dim s(0 To 6) As Byte

    If gArt = RK_ART_PC Then gTileFilter = &HFFFF

    sv = gEnvScore
    For i = 5 To 0 Step -1
        s(i) = &H30 + (sv Mod 10)
        sv = sv \ 10
    Next i
    s(6) = TILES_NULL
    Call RD1TilePaintListAt(s, &H20, 0)

    For i = 0 To gEnvBullets - 1
        Call RD1TilePaintBank(TILES_BULLET, &H68 + i * 8, 0, 0)
    Next i
    For i = 0 To gEnvBombs - 1
        Call RD1TilePaintBank(TILES_BOMB, &HA8 + i * 8, 0, 0)
    Next i
    For i = 0 To gEnvLives - 1
        Call RD1TilePaintBank(TILES_RICK, &HF0 + i * 8, 0, 0)
    Next i
End Sub

Public Sub RD1EnvPaintXtra()
    Dim s(0 To 7) As Byte
    Dim c(0 To 7) As Byte
    Dim i As Long

    If gArt = RK_ART_PC Then gTileFilter = &HFFFF

    Call RD1TilePaintBank(IIf(gEnvTrainer, &H54, &H40), 0, 0, 0)
    Call RD1TilePaintBank(IIf(gEnvInvicible, &H49, &H40), 8, 0, 0)
    Call RD1TilePaintBank(IIf(gEnvHighlight, &H48, &H40), 16, 0, 0)

    s(0) = Asc("M")
    s(1) = &H30 + ((gEnvMap \ 10) Mod 10)
    s(2) = &H30 + (gEnvMap Mod 10)
    s(3) = TILES_CRLF
    s(4) = Asc("S")
    s(5) = &H30 + ((gEnvSubmap \ 10) Mod 10)
    s(6) = &H30 + (gEnvSubmap Mod 10)
    s(7) = TILES_NULL

    For i = 0 To 7
        c(i) = s(i)
    Next i
    Call RD1TilePaintListAt(s, 0, 16)
End Sub
