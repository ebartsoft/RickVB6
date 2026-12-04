Attribute VB_Name = "RD1Render"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 map expander, tile/sprite blitters and the map frame.
' ST 4bpp and PC CGA 2bpp semantics; both art sets are supported.
' ---------------------------------------------------------------------------

Public gMapMap() As Byte              ' 0x2C * 0x20 expanded tiles
Public gMapEflg(0 To 255) As Byte
Public gMapFrow As Long
Public gMapTilesBank As Long
Public gTileFilter As Long
Public gEnvMap As Long
Public gEnvSubmap As Long

Public Sub RD1MapEflgExpand(ByVal offs As Long)
    Dim i As Long, k As Long, j As Long, v As Long

    i = 0
    k = 0
    Do While i < 16
        j = gMapEflgC(offs + i)
        i = i + 1
        v = gMapEflgC(offs + i)
        Do While j > 0
            gMapEflg(k) = v
            k = k + 1
            j = j - 1
        Loop
        i = i + 1
    Loop
    If k <> 256 Then Call RKLogLine("rd1: eflg expand produced " & CStr(k) & " bytes")
End Sub

Public Sub RD1MapExpand()
    Dim i As Long, j As Long, k As Long, l As Long
    Dim row As Long, col As Long, pbnum As Long
    Dim block As Long

    pbnum = gMapSubmaps(gEnvSubmap).bnum + ((2 * gMapFrow) And &HFFF8)
    row = 0
    col = 0
    For i = 0 To &HA
        For j = 0 To 7
            l = 0
            block = gMapBnums(pbnum) * 16
            For k = 0 To 3
                gMapMap(row * 32 + col) = gMapBlocks(block + l)
                l = l + 1
                col = col + 1
                gMapMap(row * 32 + col) = gMapBlocks(block + l)
                l = l + 1
                col = col + 1
                gMapMap(row * 32 + col) = gMapBlocks(block + l)
                l = l + 1
                col = col + 1
                gMapMap(row * 32 + col) = gMapBlocks(block + l)
                l = l + 1
                row = row + 1
                col = col - 3
            Next k
            row = row - 4
            col = col + 4
            pbnum = pbnum + 1
        Next j
        row = row + 4
        col = 0
    Next i
End Sub

Public Sub RD1MapInit()
    Dim page As Long

    On Error GoTo fail
    ReDim gMapMap(0 To &H2C * &H20 - 1)
    page = gMapSubmaps(gEnvSubmap).page

    If gArt = RK_ART_PC Then
        If page = 1 Then gMapTilesBank = 3 Else gMapTilesBank = 2
    Else
        If page = 1 Then gMapTilesBank = 2 Else gMapTilesBank = 1
    End If

    Call RD1MapEflgExpand(IIf(page = 1, 16, 0))
    If gCustomActive Then
        Call RD1CustomExpand
    Else
        Call RD1MapExpand
    End If
    Exit Sub

fail:
    Call RKLogLine("rd1: map init failed " & CStr(Err.Number) & ": " & Err.Description)
End Sub

Public Sub RD1TilePaint(ByVal tile As Long, ByVal fx As Long, ByVal fy As Long)
    Call RD1TilePaintBank(tile, fx, fy, gMapTilesBank)
End Sub

Public Sub RD1TilePaintBank(ByVal tile As Long, ByVal fx As Long, ByVal fy As Long, ByVal bank As Long)
    Dim r As Long, k As Long, di As Long, pi As Long, pix As Long
    Dim bankBase As Long

    If fx < 0 Or fx > RK_FB_W - 8 Then Exit Sub
    If fy < 0 Or fy > RK_FB_H - 8 Then Exit Sub
    bankBase = (bank * 256 + tile) * 64

    If gArt = RK_ART_PC Then
        For r = 0 To 7
            di = (fy + r) * RK_FB_W + fx
            pi = bankBase + r * 8
            For k = 0 To 7
                pix = gTilePix(pi + k) And (gTileFilter And 3)
                gFb(di + k) = (gFb(di + k) And &HFC) Or pix
            Next k
        Next r
    Else
        For r = 0 To 7
            di = (fy + r) * RK_FB_W + fx
            pi = bankBase + r * 8
            For k = 0 To 7
                pix = gTilePix(pi + k)
                gFb(di + k) = (gFb(di + k) And &HF0) Or pix
            Next k
        Next r
    End If
End Sub

Public Sub RD1TilesPaintData(ByRef data() As Byte, ByVal off As Long, ByVal n As Long, ByVal x As Long, ByVal y As Long)
    Dim i As Long
    Dim t As Long
    Dim x0 As Long

    x0 = x
    For i = 0 To n - 1
        t = data(off + i)
        If t = TILES_NULL Then Exit Sub
        If t = TILES_CRLF Then
            y = y + 8
            x = x0
        Else
            Call RD1TilePaintBank(t, x, y, 0)
            x = x + 8
        End If
    Next i
End Sub

Public Sub RD1TilePaintListAt(ByRef lst() As Byte, ByVal x As Long, ByVal y As Long)
    Call RD1TilesPaintData(lst, 0, UBound(lst) + 1, x, y)
End Sub

Public Sub RD1PicPaint(ByRef pic() As Byte, ByVal w As Long, ByVal h As Long, ByVal x As Long, ByVal y As Long)
    Dim row As Long, col As Long, k As Long
    Dim wprow As Long, idx As Long, off As Long
    Dim b0 As Long, b1 As Long, b2 As Long, b3 As Long
    Dim v As Long, di As Long

    If w <= 0 Or h <= 0 Then Exit Sub
    wprow = w \ 8
    For row = 0 To h - 1
        If y + row >= 0 And y + row < RK_FB_H Then
            For col = 0 To w - 1 Step 8
                idx = row * wprow + col \ 8
                off = idx * 4
                b0 = pic(off): b1 = pic(off + 1): b2 = pic(off + 2): b3 = pic(off + 3)
                For k = 0 To 7
                    Select Case k
                    Case 0: v = b0 \ 16
                    Case 1: v = b0 And 15
                    Case 2: v = b1 \ 16
                    Case 3: v = b1 And 15
                    Case 4: v = b2 \ 16
                    Case 5: v = b2 And 15
                    Case 6: v = b3 \ 16
                    Case Else: v = b3 And 15
                    End Select
                    If x + col + k >= 0 And x + col + k < RK_FB_W Then
                        di = (y + row) * RK_FB_W + x + col + k
                        gFb(di) = v
                    End If
                Next k
            Next col
        End If
    Next row
End Sub

Public Sub RD1MapsPaint()
    Dim i As Long, j As Long
    Dim fy As Long, tile As Long

    If gArt = RK_ART_PC Then gTileFilter = &HFFFF
    For i = 0 To &H17
        fy = (i + 1) * 8
        For j = 0 To &H1F
            tile = gMapMap((i + 8) * 32 + j)
            Call RD1TilePaint(tile, &H20 + j * 8, fy)
        Next j
    Next i
End Sub

' ST sprites_paint: 4 columns x 0x15 rows, 0 = transparent, high nibble preserved.
Public Sub RD1SpritesPaint(ByVal sprite As Long, ByVal x As Long, ByVal y As Long)
    Dim r As Long, c As Long, x2 As Long, y2 As Long
    Dim base As Long, pix As Long, di As Long
    Dim cell As Long, k As Long, off As Long, m As Long, p As Long

    If sprite < 0 Or sprite >= gSpriteCount Then Exit Sub

    If gArt = RK_ART_PC Then
        base = sprite * 336
        For r = 0 To 20
            y2 = y + r
            If y2 >= 0 And y2 < RK_FB_H Then
                di = y2 * RK_FB_W
                For c = 0 To 31
                    x2 = x + c
                    If x2 >= 0 And x2 < RK_FB_W Then
                        cell = c \ 8
                        k = c And 7
                        off = base + (cell * 21 + r) * 4
                        m = (RD1PCWord(off) \ gPixDiv(k)) And 3
                        p = (RD1PCWord(off + 2) \ gPixDiv(k)) And 3
                        gFb(di + x2) = (gFb(di + x2) And m) Or p
                    End If
                Next c
            End If
        Next r
        Exit Sub
    End If

    For r = 0 To 20
        y2 = y + r
        If y2 >= 0 And y2 < RK_FB_H Then
            base = sprite * 672 + r * 32
            di = y2 * RK_FB_W
            For c = 0 To 31
                x2 = x + c
                If x2 >= 0 And x2 < RK_FB_W Then
                    pix = gSprPix(base + c)
                    If pix <> 0 Then
                        gFb(di + x2) = (gFb(di + x2) And &HF0) Or pix
                    End If
                End If
            Next c
        End If
    Next r
End Sub

Public Function RD1PCWord(ByVal o As Long) As Long
    On Error Resume Next
    RD1PCWord = (gSprRaw(o) * 256&) + gSprRaw(o + 1)
End Function

Public Sub RD1FrameMap(ByVal mapIndex As Long)
    If mapIndex < 0 Then mapIndex = 0
    If mapIndex > 3 Then mapIndex = 3

    ReDim gMapMap(0 To &H2C * &H20 - 1)
    gEnvMap = mapIndex
    gEnvSubmap = gMapMaps(mapIndex).submap
    gMapFrow = gMapMaps(mapIndex).row
    Call RD1MapInit
    Call RKLogLine("rd1: map=" & CStr(mapIndex + 1) & " submap=" & CStr(gEnvSubmap) & _
                   " frow=" & CStr(gMapFrow) & " page=" & CStr(gMapSubmaps(gEnvSubmap).page) & _
                   " bank=" & CStr(gMapTilesBank))
End Sub
