Attribute VB_Name = "RD2Sound"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 sound-call glue (src/rd2/rd2_snd.c).
'
' The engine lives in the emulated machine's RAM; the game's DEMO and ID_REMAP
' cells are copied across on every play. The game reads engine cell $1aa08
' through RD2SndBusy instead of its own RAM.
' ---------------------------------------------------------------------------

Public Const RD2_SND_BUSY_CELL As Long = &H1AA08&

Public Sub RD2Snd(ByVal id As Long, ByVal param As Long)
    If Not gSoundEnabled Then Exit Sub
    Call RKAudioPlayRD2(id, param, RD2Rw(&H3EFB6&), RD2Rw(&H1A5CE&))
End Sub

Public Sub RD2SndStop()
    If gSoundEnabled Then Call RKAudioStopRD2
End Sub

Public Function RD2SndBusy() As Long
    If gSoundEnabled Then
        RD2SndBusy = RKAudioReadRD2Cell(RD2_SND_BUSY_CELL)
    Else
        RD2SndBusy = RD2Rw(RD2_SND_BUSY_CELL)
    End If
End Function
