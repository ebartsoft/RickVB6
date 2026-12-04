Attribute VB_Name = "RD1Custom"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 custom levels (RCL1/RCL2).
'
' Original data under data\rd1\st|pc is read-only. Custom levels are separate
' files written by the editor. v1 = one submap with one connection; v2 = up to
' 16 rooms, each with a connection list and a sentinel.
'
' Loading fills the live tables:
'   gMapMaps(0) start x/y/row/submap/tune
'   gMapSubmaps() page/connect/mark
'   gMapConnect() exits + dir=&HFF sentinel
'   gMapMarks() contiguous marks, row=&HFF terminator
'   gCustomTiles() 32*44 expanded tiles per room
' ---------------------------------------------------------------------------

Public Const RCL_MAGIC As String = "RCL1"
Public Const RCL_VERSION As Long = 2
Public Const RCL_SUBMAP_TILES As Long = 32 * 44
Public Const RCL_MAX_SUBMAPS As Long = 47
Public Const RCL_MAX_MARKS As Long = 255
Public Const RCL_MAX_ROOMS As Long = 16
Public Const RCL_MAX_CONNECTS As Long = 15
Public Const RCL_MAX_TOTAL_CONNECTS As Long = 152

Public Type RCLConnectInfo
    dir As Long
    rowout As Long
    submap As Long
    rowin As Long
End Type

Public Type RCLRoom
    page As Long
    startRow As Long
    tiles(0 To RCL_SUBMAP_TILES - 1) As Byte
    marks(0 To RCL_MAX_MARKS - 1) As RD1Mark
    markCount As Long
    connects(0 To RCL_MAX_CONNECTS - 1) As RCLConnectInfo
    connectCount As Long
End Type

Public Type RCLSubmapInfo
    page As Long
    startRow As Long
    connectDir As Long
    rowout As Long
    nextSubmap As Long
    rowin As Long
End Type

Public gCustomActive As Boolean
Public gCustomPath As String
Public gCustomSubmapCount As Long
Public gCustomStartSubmap As Long
Public gCustomTiles() As Byte
Public gCustomSubmaps(0 To RCL_MAX_SUBMAPS - 1) As RCLSubmapInfo
' Canonical room view used by the editor and by save (v2).
Public gCustomRooms(0 To RCL_MAX_ROOMS - 1) As RCLRoom
Public gCustomRoomCount As Long
Public gCustomTune As Long

' ---------------------------------------------------------------------------
' save v2
' ---------------------------------------------------------------------------

Public Function RD1CustomSaveRooms(ByVal path As String, ByRef rooms() As RCLRoom, _
                                   ByVal roomCount As Long, ByVal startSub As Long, _
                                   ByVal startX As Long, ByVal startY As Long, _
                                   ByVal startRow As Long, ByVal tune As Long) As Boolean
    Dim out() As Byte
    Dim n As Long, o As Long, i As Long, j As Long, s As Long
    Dim totalConnect As Long
    Dim totalMarks As Long

    On Error GoTo fail
    If roomCount < 1 Or roomCount > RCL_MAX_ROOMS Then Exit Function
    If startSub < 0 Or startSub >= roomCount Then startSub = 0
    totalConnect = 0
    totalMarks = 0
    n = 24
    For s = 0 To roomCount - 1
        If rooms(s).markCount < 0 Then rooms(s).markCount = 0
        If rooms(s).markCount > RCL_MAX_MARKS Then rooms(s).markCount = RCL_MAX_MARKS
        If rooms(s).connectCount < 0 Then rooms(s).connectCount = 0
        If rooms(s).connectCount > RCL_MAX_CONNECTS Then rooms(s).connectCount = RCL_MAX_CONNECTS
        totalConnect = totalConnect + rooms(s).connectCount + 1
        totalMarks = totalMarks + rooms(s).markCount + 1
        n = n + 4 + RCL_SUBMAP_TILES + 2 + rooms(s).markCount * 5 + 2 + rooms(s).connectCount * 4
    Next s
    If totalConnect > RCL_MAX_TOTAL_CONNECTS Then
        Call RKLogLine("custom: too many connections (" & CStr(totalConnect) & ")")
        Exit Function
    End If
    If totalMarks > 522 Then
        Call RKLogLine("custom: too many marks (" & CStr(totalMarks) & ")")
        Exit Function
    End If

    ReDim out(0 To n - 1)
    out(0) = Asc("R"): out(1) = Asc("C"): out(2) = Asc("L"): out(3) = Asc("1")
    Call Put16(out, 4, RCL_VERSION)
    Call Put16(out, 6, roomCount)
    Call Put16(out, 8, startX)
    Call Put16(out, 10, startY)
    Call Put16(out, 12, startRow)
    Call Put16(out, 14, startSub)
    out(16) = tune And &HFF

    o = 24
    For s = 0 To roomCount - 1
        out(o) = rooms(s).page And 1
        out(o + 1) = rooms(s).startRow And &HFF
        out(o + 2) = 0: out(o + 3) = 0
        o = o + 4
        For i = 0 To RCL_SUBMAP_TILES - 1
            out(o + i) = rooms(s).tiles(i) And &HFF
        Next i
        o = o + RCL_SUBMAP_TILES
        Call Put16(out, o, rooms(s).markCount)
        o = o + 2
        For j = 0 To rooms(s).markCount - 1
            out(o) = rooms(s).marks(j).row And &HFF
            out(o + 1) = rooms(s).marks(j).ent And &HFF
            out(o + 2) = rooms(s).marks(j).flags And &HFF
            out(o + 3) = rooms(s).marks(j).xy And &HFF
            out(o + 4) = rooms(s).marks(j).lt And &HFF
            o = o + 5
        Next j
        Call Put16(out, o, rooms(s).connectCount)
        o = o + 2
        For j = 0 To rooms(s).connectCount - 1
            out(o) = rooms(s).connects(j).dir And &HFF
            out(o + 1) = rooms(s).connects(j).rowout And &HFF
            out(o + 2) = rooms(s).connects(j).submap And &HFF
            out(o + 3) = rooms(s).connects(j).rowin And &HFF
            o = o + 4
        Next j
    Next s

    Call EnsureCustomDir(path)
    On Error Resume Next
    Kill path
    On Error GoTo fail
    Open path For Binary Access Write As #1
    Put #1, , out
    Close #1
    gCustomPath = path
    RD1CustomSaveRooms = True
    Exit Function

fail:
    On Error Resume Next
    Close #1
    Call RKLogLine("custom: save failed " & CStr(Err.Number) & " " & Err.Description)
End Function

' ---------------------------------------------------------------------------
' load v1/v2 into live tables
' ---------------------------------------------------------------------------

Public Function RD1CustomLoad(ByVal path As String) As Boolean
    Dim b() As Byte
    Dim n As Long, o As Long, i As Long, j As Long
    Dim version As Long, count As Long, s As Long
    Dim mc As Long, cc As Long
    Dim markOffset As Long, connOffset As Long
    Dim startX As Long, startY As Long, startRow As Long, startSub As Long, tune As Long
    Dim page As Long, srow As Long, cdir As Long, rout As Long, nsub As Long, rin As Long

    On Error GoTo fail
    gCustomActive = False
    n = FileLen(path)
    If n < 26 Then Exit Function
    ReDim b(0 To n - 1)
    Open path For Binary Access Read As #1
    Get #1, , b
    Close #1

    If Chr$(b(0)) & Chr$(b(1)) & Chr$(b(2)) & Chr$(b(3)) <> RCL_MAGIC Then Exit Function
    version = Get16(b, 4)
    If version <> 1 And version <> 2 Then Exit Function
    count = Get16(b, 6)
    If count < 1 Or count > RCL_MAX_ROOMS Then Exit Function
    startX = Get16(b, 8)
    startY = Get16(b, 10)
    startRow = Get16(b, 12)
    startSub = Get16(b, 14)
    If startSub >= count Then startSub = 0
    tune = b(16)

    ReDim gCustomTiles(0 To count * RCL_SUBMAP_TILES - 1)
    For i = 0 To 522
        gMapMarks(i).row = &HFF
        gMapMarks(i).ent = 0
        gMapMarks(i).flags = 0
        gMapMarks(i).xy = 0
        gMapMarks(i).lt = 0
    Next i
    For i = 0 To RCL_MAX_SUBMAPS - 1
        gCustomSubmaps(i).page = 0
        gCustomSubmaps(i).startRow = 0
        gCustomSubmaps(i).connectDir = &HFF
        gCustomSubmaps(i).rowout = 0
        gCustomSubmaps(i).nextSubmap = 0
        gCustomSubmaps(i).rowin = 0
    Next i

    o = 24
    markOffset = 0
    connOffset = 0
    For s = 0 To count - 1
        If version = 1 Then
            If o + 8 + RCL_SUBMAP_TILES + 2 > n Then Exit Function
            page = b(o) And 1
            srow = b(o + 1)
            cdir = b(o + 2)
            rout = b(o + 3)
            nsub = b(o + 4)
            rin = b(o + 5)
            o = o + 8
            mc = Get16(b, o + RCL_SUBMAP_TILES)
            cc = 0
        Else
            If o + 4 + RCL_SUBMAP_TILES + 2 > n Then Exit Function
            page = b(o) And 1
            srow = b(o + 1)
            o = o + 4
            mc = 0
            cc = 0
        End If

        For i = 0 To RCL_SUBMAP_TILES - 1
            gCustomTiles(s * RCL_SUBMAP_TILES + i) = b(o + i)
        Next i
        o = o + RCL_SUBMAP_TILES

        mc = Get16(b, o)
        o = o + 2
        If mc > RCL_MAX_MARKS Then Exit Function
        If o + mc * 5 > n Then Exit Function
        If markOffset + mc + 1 > 522 Then Exit Function

        gCustomSubmaps(s).page = page
        gCustomSubmaps(s).startRow = srow
        gMapSubmaps(s).page = page
        gMapSubmaps(s).bnum = 0
        gMapSubmaps(s).mark = markOffset
        gMapSubmaps(s).connect = connOffset

        For j = 0 To mc - 1
            gMapMarks(markOffset + j).row = b(o)
            gMapMarks(markOffset + j).ent = b(o + 1)
            gMapMarks(markOffset + j).flags = b(o + 2)
            gMapMarks(markOffset + j).xy = b(o + 3)
            gMapMarks(markOffset + j).lt = b(o + 4)
            o = o + 5
        Next j
        gMapMarks(markOffset + mc).row = &HFF
        gMapMarks(markOffset + mc).ent = 0
        gMapMarks(markOffset + mc).flags = 0
        gMapMarks(markOffset + mc).xy = 0
        gMapMarks(markOffset + mc).lt = 0
        markOffset = markOffset + mc + 1

        If version = 1 Then
            gMapConnect(connOffset).dir = cdir
            gMapConnect(connOffset).rowout = rout
            gMapConnect(connOffset).submap = nsub
            gMapConnect(connOffset).rowin = rin
            connOffset = connOffset + 1
        Else
            If o + 2 > n Then Exit Function
            cc = Get16(b, o)
            o = o + 2
            If cc > RCL_MAX_CONNECTS Then Exit Function
            If o + cc * 4 > n Then Exit Function
            If connOffset + cc + 1 > RCL_MAX_TOTAL_CONNECTS + 1 Then Exit Function
            For j = 0 To cc - 1
                gMapConnect(connOffset + j).dir = b(o)
                gMapConnect(connOffset + j).rowout = b(o + 1)
                gMapConnect(connOffset + j).submap = b(o + 2)
                gMapConnect(connOffset + j).rowin = b(o + 3)
                o = o + 4
            Next j
            connOffset = connOffset + cc
        End If

        ' Sentinel: re-enter the same room if no exit matched.
        gMapConnect(connOffset).dir = &HFF
        gMapConnect(connOffset).rowout = 0
        gMapConnect(connOffset).submap = 0
        gMapConnect(connOffset).rowin = 0
        connOffset = connOffset + 1
    Next s

    gMapMaps(0).x = startX
    gMapMaps(0).y = startY
    gMapMaps(0).row = startRow
    gMapMaps(0).submap = startSub
    gMapMaps(0).tune = tune
    gCustomSubmapCount = count
    gCustomStartSubmap = startSub
    gCustomPath = path
    gCustomTune = tune
    Call RD1CustomCaptureRooms(count)
    gCustomActive = True
    RD1CustomLoad = True
    Exit Function

fail:
    On Error Resume Next
    Close #1
    gCustomActive = False
    Call RKLogLine("custom: load failed " & CStr(Err.Number) & " " & Err.Description)
End Function

' Rebuild the canonical room list from the live tables (v1/v2 alike).
Private Sub RD1CustomCaptureRooms(ByVal count As Long)
    Dim s As Long, i As Long, m As Long, c As Long

    For s = 0 To RCL_MAX_ROOMS - 1
        gCustomRooms(s).page = 0
        gCustomRooms(s).startRow = 0
        gCustomRooms(s).markCount = 0
        gCustomRooms(s).connectCount = 0
        For i = 0 To RCL_SUBMAP_TILES - 1
            gCustomRooms(s).tiles(i) = 0
        Next i
    Next s

    If count > RCL_MAX_ROOMS Then count = RCL_MAX_ROOMS
    For s = 0 To count - 1
        gCustomRooms(s).page = gCustomSubmaps(s).page And 1
        gCustomRooms(s).startRow = gCustomSubmaps(s).startRow
        For i = 0 To RCL_SUBMAP_TILES - 1
            gCustomRooms(s).tiles(i) = gCustomTiles(s * RCL_SUBMAP_TILES + i)
        Next i

        m = gMapSubmaps(s).mark
        Do While m >= 0 And m <= 521 And gCustomRooms(s).markCount < RCL_MAX_MARKS
            If gMapMarks(m).row = &HFF Then Exit Do
            gCustomRooms(s).marks(gCustomRooms(s).markCount) = gMapMarks(m)
            gCustomRooms(s).markCount = gCustomRooms(s).markCount + 1
            m = m + 1
        Loop

        c = gMapSubmaps(s).connect
        Do While c >= 0 And c <= 151 And gCustomRooms(s).connectCount < RCL_MAX_CONNECTS
            If gMapConnect(c).dir = &HFF Then Exit Do
            gCustomRooms(s).connects(gCustomRooms(s).connectCount).dir = gMapConnect(c).dir
            gCustomRooms(s).connects(gCustomRooms(s).connectCount).rowout = gMapConnect(c).rowout
            gCustomRooms(s).connects(gCustomRooms(s).connectCount).submap = gMapConnect(c).submap
            gCustomRooms(s).connects(gCustomRooms(s).connectCount).rowin = gMapConnect(c).rowin
            gCustomRooms(s).connectCount = gCustomRooms(s).connectCount + 1
            c = c + 1
        Loop
    Next s
    gCustomRoomCount = count
End Sub

' Called from RD1MapInit when gCustomActive.
Public Sub RD1CustomExpand()
    Dim s As Long, i As Long

    If Not gCustomActive Then Exit Sub
    s = gEnvSubmap
    If s < 0 Or s >= gCustomSubmapCount Then s = 0
    For i = 0 To RCL_SUBMAP_TILES - 1
        gMapMap(i) = gCustomTiles(s * RCL_SUBMAP_TILES + i)
    Next i
End Sub

Public Function RD1CustomStartRow(ByVal s As Long) As Long
    If s < 0 Or s >= gCustomSubmapCount Then s = 0
    RD1CustomStartRow = gCustomSubmaps(s).startRow
End Function

Private Sub EnsureCustomDir(ByVal path As String)
    Dim d As String
    Dim p As Long

    p = InStrRev(path, "\")
    If p <= 0 Then Exit Sub
    d = Left$(path, p - 1)
    If Len(d) = 0 Then Exit Sub
    On Error Resume Next
    If Dir$(d, vbDirectory) = "" Then MkDir d
    On Error GoTo 0
End Sub

Private Sub Put16(ByRef b() As Byte, ByVal o As Long, ByVal v As Long)
    b(o) = v And &HFF
    b(o + 1) = (v \ 256) And &HFF
End Sub

Private Function Get16(ByRef b() As Byte, ByVal o As Long) As Long
    Get16 = (b(o + 1) * 256) + b(o)
End Function
