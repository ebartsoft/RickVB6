Attribute VB_Name = "RD1Demo"
Option Explicit

' ---------------------------------------------------------------------------
' Embedded demo / attract playback (demo.c, dat_demo.c).
'
' demo_scripts.bin: U16BE segment count, then per segment U16BE event count
' followed by events of (U16BE tick, U8 ctrl, U8 down). Segments are indexed by
' submap VISIT order, not by submap id.
' ---------------------------------------------------------------------------

Public gDemoActive As Boolean
Public gDemoPlaying As Boolean

Private gDemoSegCount As Long
Private gDemoSegNbr() As Long
Private gDemoEvtOff() As Long
Private gDemoCursor As Long
Private gDemoMask As Long
Private gDemoTick As Long
Private gDemoScript As Long
Private gDemoLast As Long
Private gDemoVisit As Long
Private gDemoVisitSubmap As Long
Private gDemoLoaded As Boolean

Public Sub RD1DemoInit()
    Dim o As Long
    Dim n As Long
    Dim s As Long

    gDemoActive = False
    gDemoPlaying = False
    gDemoScript = -1
    gDemoCursor = 0
    gDemoMask = 0
    gDemoTick = 0
    gDemoLast = 0
    gDemoVisit = 0
    gDemoVisitSubmap = -1
    gDemoLoaded = False

    If UBound(gDemoData) < 1 Then
        Call RKLogLine("demo: no script data")
        Exit Sub
    End If

    n = DemoU16(0)
    If n > 64 Then n = 64
    gDemoSegCount = n
    If gDemoSegCount <= 0 Then Exit Sub

    ReDim gDemoSegNbr(0 To gDemoSegCount - 1)
    ReDim gDemoEvtOff(0 To gDemoSegCount - 1)

    o = 2
    For s = 0 To gDemoSegCount - 1
        If o + 1 > UBound(gDemoData) Then Exit For
        gDemoSegNbr(s) = DemoU16(o)
        o = o + 2
        gDemoEvtOff(s) = o
        o = o + gDemoSegNbr(s) * 4
    Next s

    gDemoLoaded = True
    If gDemo Then
        gDemoActive = True
        Call RKLogLine("demo: " & CStr(gDemoSegCount) & " segments, playback enabled")
    End If
End Sub

' Called wherever the game (re)enters a submap: next to every map_init.
Public Sub RD1DemoEnterSegment()
    Dim sm As Long

    If gDemoVisitSubmap <> gEnvSubmap Then
        If gDemoVisitSubmap <> -1 Then gDemoVisit = gDemoVisit + 1
        gDemoVisitSubmap = gEnvSubmap
    End If

    gDemoTick = 0
    gDemoCursor = 0
    gDemoMask = 0
    gDemoLast = 0
    gDemoScript = -1
    gDemoPlaying = False

    If Not gDemoActive Or Not gDemoLoaded Then Exit Sub

    sm = gDemoVisit
    If sm < 0 Or sm >= gDemoSegCount Then
        Call RD1DemoEnd
        Exit Sub
    End If
    If gDemoSegNbr(sm) = 0 Then
        Call RD1DemoEnd
        Exit Sub
    End If

    gDemoScript = sm
    gDemoPlaying = True
    ' demoset enter hook: every segment is self-contained
    Call RD1ThemRndReset
    Call RKLogLine("demo: visit=" & CStr(sm) & " submap=" & CStr(gEnvSubmap) & _
                   " events=" & CStr(gDemoSegNbr(sm)))
End Sub

' Stop driving the controls and hand them back to the keyboard.
Public Sub RD1DemoEnd()
    If Not gDemoActive Then Exit Sub
    gDemoActive = False
    gDemoPlaying = False
    gDemoScript = -1
    gDemoMask = 0
    Call RKLogLine("demo: end of demo at visit " & CStr(gDemoVisit))
End Sub

Public Sub RD1DemoResetVisit()
    gDemoVisit = 0
    gDemoVisitSubmap = -1
End Sub

' One entity logic step's worth of input, called at the top of RD1PlayStep.
Public Sub RD1DemoCycle()
    Dim off As Long
    Dim c As Long
    Dim dn As Long

    If Not gDemoActive Or Not gDemoPlaying Then Exit Sub
    If gUseCtrlTrace Then Exit Sub

    gDemoLast = 0
    Do While gDemoScript >= 0 And gDemoCursor < gDemoSegNbr(gDemoScript)
        off = gDemoEvtOff(gDemoScript) + gDemoCursor * 4
        If DemoU16(off) > gDemoTick Then Exit Do
        c = gDemoData(off + 2)
        dn = gDemoData(off + 3)
        If dn <> 0 Then
            gDemoMask = gDemoMask Or c
        Else
            gDemoMask = gDemoMask And Not c
        End If
        gDemoLast = c
        gDemoCursor = gDemoCursor + 1
    Loop
    gDemoTick = gDemoTick + 1

    ' running out of events holds the mask; the meta keys stay with the human
    gControl = gDemoMask Or (gControl And (CONTROL_EXIT Or CONTROL_END Or CONTROL_PAUSE))
End Sub

Private Function DemoU16(ByVal o As Long) As Long
    If o + 1 > UBound(gDemoData) Then
        DemoU16 = 0
    Else
        DemoU16 = (gDemoData(o) * 256&) + gDemoData(o + 1)
    End If
End Function
