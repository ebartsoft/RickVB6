Attribute VB_Name = "RD2Demo"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 demo script playback: one segment per map (1..4), same event layout as
' RD1. Feeds the joystick byte at $1A4FB, the point the reference's host demo
' adapter writes before each frame.
' ---------------------------------------------------------------------------

Public gRd2DemoActive As Boolean

Private gSegLoaded As Boolean
Private gRd2DemoData() As Byte
Private gSegCount As Long
Private gSegNbr() As Long
Private gSegOff() As Long
Private gTick As Long
Private gCursor As Long
Private gMask As Long
Private gScript As Long

Public Sub RD2DemoInit(ByVal mapIndex As Long)
    Dim b() As Byte
    Dim n As Long, o As Long, s As Long

    If Not gSegLoaded Then Call RD2DemoParse
    gTick = 0
    gCursor = 0
    gMask = 0
    gScript = mapIndex
    gRd2DemoActive = gSegLoaded And mapIndex >= 0 And mapIndex < gSegCount
    If gRd2DemoActive Then
        If gSegNbr(mapIndex) = 0 Then gRd2DemoActive = False
    End If
End Sub

Public Sub RD2DemoFrame()
    Dim off As Long
    Dim c As Long
    Dim dn As Long
    Dim joy As Long

    If Not gRd2DemoActive Then Exit Sub
    Do While gCursor < gSegNbr(gScript)
        off = gSegOff(gScript) + gCursor * 4
        If ((gRd2DemoData(off) * 256) + gRd2DemoData(off + 1)) > gTick Then Exit Do
        c = gRd2DemoData(off + 2)
        dn = gRd2DemoData(off + 3)
        If dn <> 0 Then gMask = gMask Or c Else gMask = gMask And Not c
        gCursor = gCursor + 1
    Loop
    gTick = gTick + 1

    If (gMask And CONTROL_UP) <> 0 Then joy = joy Or &H1
    If (gMask And CONTROL_DOWN) <> 0 Then joy = joy Or &H2
    If (gMask And CONTROL_LEFT) <> 0 Then joy = joy Or &H4
    If (gMask And CONTROL_RIGHT) <> 0 Then joy = joy Or &H8
    If (gMask And CONTROL_FIRE) <> 0 Then joy = joy Or &H80
    RD2Wb &H1A4FB&, joy
End Sub

Private Sub RD2DemoParse()
    Dim b() As Byte
    Dim n As Long, o As Long, s As Long

    gSegLoaded = False
    If Not RD2ReadData("demo_scripts.bin", b) Then Exit Sub
    If UBound(b) < 1 Then Exit Sub
    ReDim gRd2DemoData(0 To UBound(b))
    For s = 0 To UBound(b): gRd2DemoData(s) = b(s): Next s
    n = (b(0) * 256) + b(1)
    If n > 8 Then n = 8
    gSegCount = n
    ReDim gSegNbr(0 To n - 1)
    ReDim gSegOff(0 To n - 1)
    o = 2
    For s = 0 To n - 1
        If o + 1 > UBound(b) Then Exit For
        gSegNbr(s) = (b(o) * 256) + b(o + 1)
        o = o + 2
        gSegOff(s) = o
        o = o + gSegNbr(s) * 4
    Next s
    gSegLoaded = True
End Sub
