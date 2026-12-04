Attribute VB_Name = "AudYmTest"
Option Explicit

' P2 differential harness: replay the same text script as tools/audio/ymptest
' and write S16 LE samples for byte comparison.

Private mOut() As Byte

Public Function AudYmRunScript(ByVal scriptPath As String, ByVal outPath As String) As Boolean
    Dim f As Long
    Dim g As Long
    Dim line As String
    Dim tok() As String
    Dim cmd As String
    Dim a As Long
    Dim b As Long
    Dim i As Long
    Dim count As Long
    Dim total As Long
    Dim n As Long

    On Error GoTo eh

    f = FreeFile
    Open scriptPath For Input As #f
    g = FreeFile
    On Error Resume Next
    Kill outPath
    On Error GoTo eh
    Open outPath For Binary Access Write As #g

    Do While Not EOF(f)
        Line Input #f, line
        line = Trim$(line)
        If Len(line) > 0 Then
            If Left$(line, 1) <> "#" Then
                tok = Split(line, " ")
                If UBound(tok) >= 1 Then
                    cmd = UCase$(tok(0))
                    Select Case cmd
                    Case "R"
                        If UBound(tok) >= 2 Then
                            Call AudYmReset(CLng(Val(tok(1))), CLng(Val(tok(2))))
                        End If
                    Case "W"
                        If UBound(tok) >= 2 Then
                            Call AudYmWritePort(CLng(Val(tok(1))), CLng(Val(tok(2))))
                        End If
                    Case "T"
                        Call AudYmInsideTimerIrq(Val(tok(1)) <> 0)
                    Case "M"
                        Call AudYmMuteVoices(CLng(Val(tok(1))))
                    Case "S"
                        count = CLng(Val(tok(1)))
                        ReDim mOut(0 To count * 2 - 1)
                        n = 0
                        For i = 1 To count
                            a = AudYmNextSample()
                            If a < -32768 Then a = -32768
                            If a > 32767 Then a = 32767
                            mOut(n) = a And &HFF
                            mOut(n + 1) = ((a And &H7FFF&) \ 256) Or IIf(a < 0, &H80&, 0&)
                            n = n + 2
                        Next i
                        Put #g, , mOut
                        total = total + count
                    Case Else
                        ' ignore
                    End Select
                End If
            End If
        End If
    Loop

    Close #f
    Close #g
    Call RKLogLine("ymtest: " & CStr(total) & " samples -> " & outPath)
    AudYmRunScript = True
    Exit Function

eh:
    On Error Resume Next
    Close #f
    Close #g
    Call RKLogLine("ymtest: FAILED " & CStr(Err.Number) & " " & Err.Description)
    AudYmRunScript = False
End Function
