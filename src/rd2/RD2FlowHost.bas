Attribute VB_Name = "RD2FlowHost"
Option Explicit

' ---------------------------------------------------------------------------
' Host glue for the blocking RD2 title/picker/ending screens: message pump,
' 20 ms frame wait, joystick cell update and FIRE()/direction helpers.
' ---------------------------------------------------------------------------

Public gRd2NoWait As Boolean

Public Sub RD2FlowPump()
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

' Feed the RD2 joystick cell from the demo script or host controls.
Public Sub RD2FlowInput()
    Dim j As Long

    If gDemo Then
        Call RD2DemoFrame
        Exit Sub
    End If
    j = 0
    If (gControl And CONTROL_UP) <> 0 Then j = j Or &H1&
    If (gControl And CONTROL_DOWN) <> 0 Then j = j Or &H2&
    If (gControl And CONTROL_LEFT) <> 0 Then j = j Or &H4&
    If (gControl And CONTROL_RIGHT) <> 0 Then j = j Or &H8&
    If (gControl And CONTROL_FIRE) <> 0 Then j = j Or &H80&
    RD2Wb &H1A4FB, j
End Sub

' One host frame: pump, poll input, update the joystick byte, wait 20 ms.
Public Sub RD2FlowVBL()
    If gRd2NoWait Then Exit Sub
    Call RD2FlowPump
    Call RKInputPoll
    Call RD2FlowInput
    Call RD2PlayPresent
    Call RKVideoPresent
    Call RKPaceWaitUntil(RKPaceNow() + 0.02)
End Sub

Public Function RD2FlowFire() As Boolean
    RD2FlowFire = (RD2Rb(&H1A4FB) And &H80&) <> 0
End Function

Public Function RD2FlowUp() As Boolean
    RD2FlowUp = (RD2Rb(&H1A4FB) And &H1&) <> 0
End Function

Public Function RD2FlowDown() As Boolean
    RD2FlowDown = (RD2Rb(&H1A4FB) And &H2&) <> 0
End Function

Public Function RD2FlowLeft() As Boolean
    RD2FlowLeft = (RD2Rb(&H1A4FB) And &H4&) <> 0
End Function

Public Function RD2FlowRight() As Boolean
    RD2FlowRight = (RD2Rb(&H1A4FB) And &H8&) <> 0
End Function
