Attribute VB_Name = "RD1Trace"
Option Explicit

' ---------------------------------------------------------------------------
' Reference-compatible RD1 trace (game.c trace_tick format).
' ---------------------------------------------------------------------------

Public gTraceStep As Long
Private gTraceF As Long

Public Sub RD1TraceOpen()
    gTraceStep = 0
    gTraceF = 0
    If Len(gTracePath) = 0 Then Exit Sub

    On Error Resume Next
    gTraceF = FreeFile
    Open gTracePath For Output As #gTraceF
    If Err.Number <> 0 Then
        gTraceF = 0
        Call RKLogLine("trace: cannot write " & gTracePath)
        Exit Sub
    End If
    On Error GoTo 0
    Call RD1TraceE
End Sub

Public Sub RD1TraceE()
    If gTraceF = 0 Then Exit Sub
    Print #gTraceF, "E " & CStr(gTraceStep) & " " & H2(gEnvSubmap) & " " & _
                    RD1ThemRndAHex() & " " & RD1ThemRndBHex()
End Sub

Public Sub RD1TraceTick()
    Dim s As String
    Dim i As Long

    If gTraceF = 0 Then Exit Sub

    s = "T " & CStr(gTraceStep) & " " & H2(gEnvSubmap) & " " & H2(gControl And &H1F) & " " & _
        RD1ThemRndAHex() & " " & RD1ThemRndBHex() & " " & _
        CStr(gEnvLives) & " " & CStr(gEnvBombs) & " " & CStr(gEnvBullets) & " " & _
        CStr(gEnvScore) & " " & H2(gRickState)
    For i = 0 To ENT_ENTSNUM - 1
        s = s & " " & H2(gEnts(i).n) & ":" & CStr(gEnts(i).x) & "," & _
                CStr(gEnts(i).y) & "," & H2(gEnts(i).sprite)
    Next i
    Print #gTraceF, s
    gTraceStep = gTraceStep + 1
End Sub

Public Sub RD1TraceClose()
    If gTraceF <> 0 Then
        On Error Resume Next
        Close #gTraceF
        gTraceF = 0
    End If
End Sub

Private Function H2(ByVal v As Long) As String
    H2 = LCase$(Right$("0" & Hex$(v And &HFF), 2))
End Function
