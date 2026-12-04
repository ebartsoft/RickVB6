Attribute VB_Name = "RKInput"
Option Explicit

' ---------------------------------------------------------------------------
' Input: reference CONTROL_* bitmask, form key events + held-key polling.
' ---------------------------------------------------------------------------

Public Const CONTROL_RIGHT As Long = &H1
Public Const CONTROL_LEFT As Long = &H2
Public Const CONTROL_DOWN As Long = &H4
Public Const CONTROL_UP As Long = &H8
Public Const CONTROL_FIRE As Long = &H10
Public Const CONTROL_EXIT As Long = &H20
Public Const CONTROL_END As Long = &H40
Public Const CONTROL_PAUSE As Long = &H80

Public gControl As Long
Public gControlActive As Boolean

Private gHeld(0 To 255) As Boolean

Public Sub RKInputInit()
    gControl = 0
    gControlActive = True
End Sub

Public Sub RKInputActivate(ByVal b As Boolean)
    gControlActive = b
    If Not b Then Call RKInputClear
End Sub

Public Sub RKInputClear()
    Dim i As Long
    gControl = 0
    For i = 0 To 255
        gHeld(i) = False
    Next i
End Sub

Public Sub RKInputKeyDown(ByVal KeyCode As Integer, ByVal Shift As Integer)
    Dim k As Long
    k = KeyCode
    If k < 0 Or k > 255 Then Exit Sub
    If gHeld(k) Then Exit Sub
    gHeld(k) = True

    If gMode = RK_MODE_EDITOR Then
        Call RD1EditorKeyDown(k)
        Exit Sub
    End If

    Select Case k
    Case VK_LEFT
        gControl = gControl Or CONTROL_LEFT
    Case VK_RIGHT
        gControl = gControl Or CONTROL_RIGHT
    Case VK_UP
        gControl = gControl Or CONTROL_UP
    Case VK_DOWN
        gControl = gControl Or CONTROL_DOWN
    Case VK_CONTROL, VK_SPACE
        gControl = gControl Or CONTROL_FIRE
    Case VK_ESCAPE
        If gMode = RK_MODE_RD2PLAY Then
            gRd2EscToTitle = True
        Else
            gQuit = True
        End If
    Case VK_F1
        Call RKHostToggleFullscreen
    Case VK_F2
        Call RKHostZoom(gZoom - 1)
    Case VK_F3
        Call RKHostZoom(gZoom + 1)
    Case VK_F4
        Call RKAudioToggleMute
    Case VK_F5
        Call RKAudioVolume(-1)
    Case VK_F6
        Call RKAudioVolume(1)
    Case VK_F12
        Call RKVideoSaveBMP(RKAppDir() & "screenshot.bmp")
    Case VK_P
        gControl = gControl Or CONTROL_PAUSE
    End Select
End Sub

Public Sub RKInputKeyUp(ByVal KeyCode As Integer)
    Dim k As Long
    k = KeyCode
    If k < 0 Or k > 255 Then Exit Sub
    gHeld(k) = False

    Select Case k
    Case VK_LEFT
        gControl = gControl And Not CONTROL_LEFT
    Case VK_RIGHT
        gControl = gControl And Not CONTROL_RIGHT
    Case VK_UP
        gControl = gControl And Not CONTROL_UP
    Case VK_DOWN
        gControl = gControl And Not CONTROL_DOWN
    Case VK_CONTROL, VK_SPACE
        gControl = gControl And Not CONTROL_FIRE
    Case VK_P
        gControl = gControl And Not CONTROL_PAUSE
    End Select
End Sub

Public Sub RKInputPoll()
    If Not gControlActive Then Exit Sub
    Call SyncBit(CONTROL_LEFT, VK_LEFT)
    Call SyncBit(CONTROL_RIGHT, VK_RIGHT)
    Call SyncBit(CONTROL_UP, VK_UP)
    Call SyncBit(CONTROL_DOWN, VK_DOWN)
    Call SyncBit(CONTROL_FIRE, VK_CONTROL)
    Call SyncBit(CONTROL_FIRE, VK_SPACE)
End Sub

Private Sub SyncBit(ByVal bit As Long, ByVal vk As Long)
    If (GetAsyncKeyState(vk) And &H8000) <> 0 Then
        gControl = gControl Or bit
    Else
        gControl = gControl And Not bit
    End If
End Sub
