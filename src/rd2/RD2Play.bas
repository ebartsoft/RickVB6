Attribute VB_Name = "RD2Play"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 playable window: boot, per-frame step, ST palette and planar -> indexed
' framebuffer presentation. Input maps gControl to the RD2 joystick byte at
' $1A4FB (bit0 up, bit1 down, bit2 left, bit3 right, bit7 fire).
' ---------------------------------------------------------------------------

Public gRd2PlayOK As Boolean
Public gRd2EscToTitle As Boolean

Private gMasks(0 To 15) As Long
Private gPauseLatch As Boolean
Private gTablesReady As Boolean
Private gB(0 To 255, 0 To 7) As Byte

' Build the byte -> 8 one-bit lanes table (fast, 2k entries).
Private Sub EnsureTables()
    Dim a As Long, i As Long
    Dim v As Long, bit As Long

    If gTablesReady Then Exit Sub
    For a = 0 To 255
        For i = 0 To 7
            bit = &H80& \ (2 ^ i)
            v = 0
            If (a And bit) <> 0 Then v = 1
            gB(a, i) = v
        Next i
    Next a
    gTablesReady = True
End Sub

Private Sub EnsureMasks()
    Dim i As Long
    If gMasks(0) <> 0 Then Exit Sub
    gMasks(0) = &H8000&
    For i = 1 To 15
        gMasks(i) = gMasks(i - 1) \ 2
    Next i
End Sub

Public Sub RD2PlayInit()
    Dim interactive As Boolean

    gRd2PlayOK = False
    gRd2RunEnded = False
    ' -play / -frames / -fast mean "start the game now": run the level-intro
    ' scene logic without spending 20 ms per animation frame.
    gRd2NoWait = gFastMode Or (gFramesToRun > 0) Or gPlayExplicit
    interactive = (Not gDemo) And (Not gPlayExplicit) And (gFramesToRun = 0)
    If Not RD2Boot(Not interactive) Then Exit Sub
    Call RD2DemoInit(gRD1MapIndex)
    Call RD2PlayPalette
    Call EnsureMasks
    Call EnsureTables

    If interactive Then
        ' Reference order: title/attract -> picker -> LOAD (scene 0 -> game).
        Call RD2PlayTitleAndLoad
        If gQuit Or gRd2RunEnded Then Exit Sub
    Else
        Call RD2PlayPresent
    End If

    gRd2PlayOK = True
End Sub

' TITLE -> 178dc -> PICK -> 1771c/123a0 -> LOAD (used at boot and after a run).
Private Sub RD2PlayTitleAndLoad()
    Call RD2FlowUI178dc
    If gQuit Then Exit Sub
    If RD2Rw(&H3EFB6&) <> 0 Then gDemo = True Else gDemo = False
    Call RD2FlowUI17a46
    If gQuit Then Exit Sub
    Call RD2Score1771c
    RD2Ww &H1239C&, RD2Rw(&H17994&)
    Call RD2Score17760
    Call RD2GameLoad(RD2Rw(&H1239C&))
End Sub

' 16 ST colour words at $18EE6 -> 3-bit RGB -> host palette.
Public Sub RD2PlayPalette()
    Dim r(0 To 15) As Long
    Dim g(0 To 15) As Long
    Dim b(0 To 15) As Long
    Dim i As Long, v As Long
    Dim p As Long

    p = RD2Rl(&H18EE2&)
    If p = 0 Then p = &H18EE6&
    For i = 0 To 15
        v = RD2Rw(p + 2 * i)
        r(i) = (((v \ 256) And 7) * 255) \ 7
        g(i) = (((v \ 16) And 7) * 255) \ 7
        b(i) = ((v And 7) * 255) \ 7
    Next i
    Call RKVideoSetBasePalette(r, g, b, 16)
End Sub

Public Sub RD2PlayStep()
    If gRd2EscToTitle Then
        gRd2EscToTitle = False
        If Not gDemo Then
            ' reference $10b90: ESC stops the game and returns to the title
            RD2Ww &H3EFB6&, 0
            gDemo = False
            Call RD2SndStop
            Call RD2PlayTitleAndLoad
            If gRd2RunEnded Then gQuit = True
        End If
        If Not gFastMode Then Call RD2PlayPresent
        Exit Sub
    End If

    If (gControl And CONTROL_PAUSE) <> 0 Then
        If Not gPauseLatch Then
            gPauseLatch = True
            gPaused = Not gPaused
            Call RKAudioPause(gPaused, False)
        End If
    Else
        gPauseLatch = False
    End If
    If gPaused Then Exit Sub

    If gDemo Then
        Call RD2DemoFrame
    Else
        Call RD2PlayInput
    End If
    If RD2GameStep() = RD2_STEP_END Then
        ' END_OF_RUN: demo -> title; otherwise game over + name entry -> title.
        If Not gDemo Then
            Call RD2FlowUI17c06
            If Not gQuit Then Call RD2FlowUI17f22
        End If
        If gQuit Then
            ' stopped by input
        ElseIf gFastMode Or gFramesToRun > 0 Then
            gQuit = True
        Else
            RD2Ww &H3EFB6&, 0
            gDemo = False
            gRd2RunEnded = False
            Call RD2PlayTitleAndLoad
            If gRd2RunEnded Then gQuit = True
        End If
    End If
    If Not gFastMode Then Call RD2PlayPresent
End Sub

' Host controls -> RD2 joystick byte.
Public Sub RD2PlayInput()
    Dim j As Long

    j = 0
    If (gControl And CONTROL_UP) <> 0 Then j = j Or &H1&
    If (gControl And CONTROL_DOWN) <> 0 Then j = j Or &H2&
    If (gControl And CONTROL_LEFT) <> 0 Then j = j Or &H4&
    If (gControl And CONTROL_RIGHT) <> 0 Then j = j Or &H8&
    If (gControl And CONTROL_FIRE) <> 0 Then j = j Or &H80&
    RD2Wb &H1A4FB&, j
End Sub

' Planar ST screen ([$18EDA], 4 planes, 160 bytes/row) -> 320x200 indexed.
Public Sub RD2PlayPresent()
    Dim scr As Long, y As Long, x As Long, i As Long
    Dim a As Long, p0 As Long, p1 As Long, p2 As Long, p3 As Long
    Dim bit As Long, idx As Long, q01 As Long, q23 As Long
    Dim b0h As Long, b1h As Long, b2h As Long, b3h As Long
    Dim b0l As Long, b1l As Long, b2l As Long, b3l As Long
    Dim dst As Long

    On Error GoTo fail
    Call EnsureMasks
    Call EnsureTables
    scr = RD2Rl(&H18EDA&)
    dst = 0
    For y = 0 To 199
        For x = 0 To 319 Step 16
            a = scr + y * 160 + (x \ 16) * 8
            p0 = gRd2Ram(a And &HFFFFF&) * 256& + gRd2Ram((a + 1) And &HFFFFF&)
            p1 = gRd2Ram((a + 2) And &HFFFFF&) * 256& + gRd2Ram((a + 3) And &HFFFFF&)
            p2 = gRd2Ram((a + 4) And &HFFFFF&) * 256& + gRd2Ram((a + 5) And &HFFFFF&)
            p3 = gRd2Ram((a + 6) And &HFFFFF&) * 256& + gRd2Ram((a + 7) And &HFFFFF&)
            b0h = p0 \ 256
            b1h = p1 \ 256
            b2h = p2 \ 256
            b3h = p3 \ 256
            b0l = p0 And &HFF&
            b1l = p1 And &HFF&
            b2l = p2 And &HFF&
            b3l = p3 And &HFF&
            For i = 0 To 7
                gFb(dst + i) = gB(b0h, i) Or (gB(b1h, i) * 2) Or (gB(b2h, i) * 4) Or (gB(b3h, i) * 8)
                gFb(dst + 8 + i) = gB(b0l, i) Or (gB(b1l, i) * 2) Or (gB(b2l, i) * 4) Or (gB(b3l, i) * 8)
            Next i
            dst = dst + 16
        Next x
    Next y
    Exit Sub

fail:
    Call RKLogLine("rd2: present failed " & CStr(Err.Number) & " " & Err.Description & _
                   " scr=" & Hex$(scr) & " y=" & CStr(y) & " x=" & CStr(x) & _
                   " a=" & Hex$(a) & " dst=" & CStr(dst))
End Sub
