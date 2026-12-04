Attribute VB_Name = "RKPace"
Option Explicit

' ---------------------------------------------------------------------------
' Frame pacing: QueryPerformanceCounter clock, 1 ms system timer resolution.
' ---------------------------------------------------------------------------

Private gFreq As Double
Private gInited As Boolean

Public Sub RKPaceInit()
    Dim li As RK_LARGE_INTEGER
    If QueryPerformanceFrequency(li) = 0 Then
        gFreq = 1000#
    Else
        gFreq = LI2D(li)
    End If
    If gFreq <= 0# Then gFreq = 1000#
    Call timeBeginPeriod(1)
    gInited = True
End Sub

Public Function RKPaceNow() As Double
    Dim li As RK_LARGE_INTEGER
    If QueryPerformanceCounter(li) = 0 Then
        RKPaceNow = timeGetTime() / 1000#
    Else
        RKPaceNow = LI2D(li) / gFreq
    End If
End Function

Public Sub RKPaceWaitUntil(ByVal targetTime As Double)
    Dim msLeft As Long
    Dim tNow As Double

    tNow = RKPaceNow()
    If tNow >= targetTime Then Exit Sub
    msLeft = Int((targetTime - tNow) * 1000#)
    If msLeft > 2 Then
        Call RKAudioTick
        Call Sleep(msLeft - 1)
    End If
    Do While RKPaceNow() < targetTime
        Call RKAudioTick
        Call Sleep(0)
    Loop
End Sub

Public Sub RKPaceShutdown()
    If gInited Then
        Call timeEndPeriod(1)
        gInited = False
    End If
End Sub

Private Function LI2D(ByRef li As RK_LARGE_INTEGER) As Double
    Dim lo As Double
    lo = li.LowPart
    If li.LowPart < 0 Then lo = lo + 4294967296#
    LI2D = CDbl(li.HighPart) * 4294967296# + lo
End Function
