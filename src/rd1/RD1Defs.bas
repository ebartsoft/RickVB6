Attribute VB_Name = "RD1Defs"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 constants and small shared helpers (ST build).
' ---------------------------------------------------------------------------

Public Const DIR_LEFT As Long = 1
Public Const DIR_RIGHT As Long = 0

Public Const E_RICK_NO As Long = 1
Public Const E_BULLET_NO As Long = 2
Public Const E_BOMB_NO As Long = 3
Public Const ENT_ENTSNUM As Long = 12
Public Const ENT_NBR_ENTDATA As Long = &H4A
Public Const ENT_NBR_SPRSEQ As Long = &H88
Public Const ENT_NBR_MVSTEP As Long = &H310

Public Const E_RICK_STSTOP As Long = &H1
Public Const E_RICK_STSHOOT As Long = &H2
Public Const E_RICK_STCLIMB As Long = &H4
Public Const E_RICK_STJUMP As Long = &H8
Public Const E_RICK_STZOMBIE As Long = &H10
Public Const E_RICK_STDEAD As Long = &H20
Public Const E_RICK_STCRAWL As Long = &H40

Public Const ENT_LETHAL As Long = &H80
Public Const ENT_FLG_ONCE As Long = &H1
Public Const ENT_FLG_STOPRICK As Long = &H2
Public Const ENT_FLG_LETHALR As Long = &H4
Public Const ENT_FLG_LETHALI As Long = &H8
Public Const ENT_FLG_TRIGBOMB As Long = &H10
Public Const ENT_FLG_TRIGBULLET As Long = &H20
Public Const ENT_FLG_TRIGSTOP As Long = &H40
Public Const ENT_FLG_TRIGRICK As Long = &H80
Public Const ENT_FLG_TRIGGERS As Long = &HF0

Public Const MAP_EFLG_VERT As Long = &H80
Public Const MAP_EFLG_SOLID As Long = &H40
Public Const MAP_EFLG_SPAD As Long = &H20
Public Const MAP_EFLG_WAYUP As Long = &H10
Public Const MAP_EFLG_FGND As Long = &H8
Public Const MAP_EFLG_LETHAL As Long = &H4
Public Const MAP_EFLG_CLIMB As Long = &H2
Public Const MAP_EFLG_01 As Long = &H1
Public Const MAP_MARK_NACT As Long = &H80

Public Const TILES_BULLET As Long = &H1
Public Const TILES_BOMB As Long = &H2
Public Const TILES_RICK As Long = &H3
Public Const TILES_NULL As Long = &HFE
Public Const TILES_CRLF As Long = &HFF

Public Const ENT_STUN As Long = &H19
Public Const RICK_PROBE_DX As Long = &HB
Public Const SUBMAP_REENTRY_RIGHT As Long = &HE6
Public Const SUBMAP_REENTRY_LEFT As Long = &H2
Public Const ENT_YMAX As Long = &H142

' 2-bit pixel divisors for the PC sprite words: pixel 0 is bits 15..14.
Public gPixDiv(0 To 7) As Long

Public Const MAPS_TOPHEIGHT_PX As Long = &H40
Public Const MAPS_VISHEIGHT_PX As Long = &HC0
Public Const MAPS_TOPHEIGHT_TL As Long = &H8
Public Const MAPS_VISHEIGHT_TL As Long = &H18
Public Const MAPS_BOTHEIGHT_TL As Long = &H8

Public Const GAME_BOMBS_INIT As Long = 6
Public Const GAME_BULLETS_INIT As Long = 6

Public Const E_BOMB_TICKER As Long = &H37
Public Const E_BOMB_BOOM As Long = &H14

' ST track ids / play_music D1 (sounds.c)
Public Const SND_GAMEOVER As Long = 6
Public Const SND_SBONUS2 As Long = 7
Public Const SND_BULLET As Long = 8
Public Const SND_BOMBSHHT As Long = 9
Public Const SND_EXPLODE As Long = 10
Public Const SND_STICK As Long = 11
Public Const SND_WALK As Long = 12
Public Const SND_CRAWL As Long = 13
Public Const SND_JUMP As Long = 14
Public Const SND_PAD As Long = 15
Public Const SND_BOX As Long = 16
Public Const SND_BONUS As Long = 17
Public Const SND_SBONUS1 As Long = 18
Public Const SND_DIE As Long = 19
Public Const SND_ENTITY_BASE As Long = 19

Public gGameDir As Long

Public Function RD1YDead(ByVal y As Long) As Boolean
    If gBehaviour = RK_BEHAVIOUR_PC Then
        RD1YDead = (y < 0 Or y >= &H140)
    Else
        RD1YDead = (y < 0 Or y > ENT_YMAX)
    End If
End Function

Public Function RD1ASR3(ByVal v As Long) As Long
    If v >= 0 Then
        RD1ASR3 = v \ 8
    Else
        RD1ASR3 = -(((-v) + 7) \ 8)
    End If
End Function

Public Function RD1ASR8(ByVal v As Long) As Long
    ' arithmetic shift right by 8, as C's (S16) >> 8
    If v >= 0 Then
        RD1ASR8 = v \ 256
    Else
        RD1ASR8 = -(((-v) + 255) \ 256)
    End If
End Function

Public Sub RD1Snd(ByVal track As Long, ByVal d1 As Long)
    Call RKAudioPlayTrack(track, d1)
End Sub

Public Sub RD1SndEntity(ByVal track As Long)
    Call RKAudioPlayTrack(SND_ENTITY_BASE + track, 0)
End Sub

Public Function RD1StunFrames() As Long
    If gBehaviour = RK_BEHAVIOUR_PC Then RD1StunFrames = &H14 Else RD1StunFrames = &H19
End Function

Public Function RD1ReentryRight() As Long
    If gBehaviour = RK_BEHAVIOUR_PC Then RD1ReentryRight = &HE2 Else RD1ReentryRight = &HE6
End Function

Public Function RD1ReentryLeft() As Long
    If gBehaviour = RK_BEHAVIOUR_PC Then RD1ReentryLeft = &H4 Else RD1ReentryLeft = &H2
End Function