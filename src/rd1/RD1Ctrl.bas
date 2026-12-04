Attribute VB_Name = "RD1Ctrl"
Option Explicit

' ---------------------------------------------------------------------------
' Replay control bits from a reference trace ("T <step> <submap> <ctrl> ...")
' for deterministic trace parity tests.
' ---------------------------------------------------------------------------

Public gUseCtrlTrace As Boolean
Public gPlayStep As Long
Private gCtrlVal() As Long
Private gCtrlN As Long

Public Sub RD1CtrlLoad(ByVal path As String)
    Dim f As Integer
    Dim ln As String
    Dim t() As String
    Dim step As Long
    Dim ctrl As Long
    Dim mx As Long

    gCtrlN = 0
    gUseCtrlTrace = False
    On Error GoTo fail

    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If Len(ln) >= 2 Then
            If Left$(ln, 2) = "T " Then
                t = Split(ln, " ")
                If UBound(t) >= 3 Then
                    step = CLng(Val(t(1)))
                    ctrl = CLng("&H" & t(3))
                    If step >= gCtrlN Then
                        mx = step
                        ReDim Preserve gCtrlVal(0 To mx)
                        gCtrlN = mx + 1
                    End If
                    gCtrlVal(step) = ctrl
                End If
            End If
        End If
    Loop
    Close #f

    gUseCtrlTrace = True
    Call RKLogLine("ctrl: loaded " & CStr(gCtrlN) & " steps from " & path)
    Exit Sub

fail:
    On Error Resume Next
    Close #f
    gCtrlN = 0
    gUseCtrlTrace = False
    Call RKLogLine("ctrl: cannot load " & path & " (" & CStr(Err.Number) & ")")
End Sub

Public Function RD1CtrlAt(ByVal step As Long) As Long
    If step < 0 Or step >= gCtrlN Then
        RD1CtrlAt = 0
    Else
        RD1CtrlAt = gCtrlVal(step)
    End If
End Function
