Attribute VB_Name = "RD1Editor"
Option Explicit

' ---------------------------------------------------------------------------
' In-game RD1 level editor (320x200, mouse + keyboard), RCL2 multi-room.
'
' Left 256 px: 32x44 tile map, 25 visible rows.
' Right 64 px: tile palette (8x25, two pages) or entity palette (8x10).
'
' Keys: TAB tile/entity palette, M entity mode, G start mode, T tile mode,
'       C connection mode, N/B next/previous room, I insert room (copy),
'       K delete room, [ ] link target room, F7/F8 tune, F9/F10 mark flags/lt,
'       F flood fill, U undo, F2 save, F3 load, F4 new blank, F5 playtest,
'       F6 copy the original template into this room,
'       W/X palette page, P map tile page, arrows/PageUp/PageDown scroll,
'       Space paint at cursor, Del erase tile, ESC exit.
'
' Connection mode: click the left/right edge band to (re)link that side to the
' current target room; right-click removes the link. Links match any height
' and preserve the scroll row, so rooms line up vertically.
'
' Saves an RCL2 file under data\rd1\custom\; original data is never written.
' ---------------------------------------------------------------------------

Public gEdActive As Boolean
Public gEdPath As String
Public gEdRooms(0 To 15) As RCLRoom
Public gEdRoomCount As Long
Public gEdRoom As Long
Public gEdTiles(0 To 1407) As Byte
Public gEdMarks(0 To 254) As RD1Mark
Public gEdMarkCount As Long
Public gEdConnects(0 To 14) As RCLConnectInfo
Public gEdConnectCount As Long
Public gEdStartX As Long
Public gEdStartY As Long
Public gEdStartRow As Long
Public gEdStartRoom As Long
Public gEdTune As Long
Public gEdPage As Long
Public gEdScroll As Long
Public gEdMode As Long            ' 0 tile, 1 entity/mark, 2 start, 3 link
Public gEdTile As Long
Public gEdEntity As Long
Public gEdPalPage As Long
Public gEdCurX As Long
Public gEdCurY As Long
Public gEdLinkTarget As Long
Public gEdDrag As Boolean
Private gEdStatus As String
Private gEdUndoValid As Boolean
Private gEdUndoTiles(0 To 1407) As Byte
Private gEdUndoMarks(0 To 254) As RD1Mark
Private gEdUndoMarkCount As Long
Private gEdUndoConnects(0 To 14) As RCLConnectInfo
Private gEdUndoConnectCount As Long
Private gEdUndoPage As Long
Private gEdUndoStartX As Long
Private gEdUndoStartY As Long
Private gEdUndoStartRow As Long
Private gEdUndoStartRoom As Long
Private gEdUndoTune As Long
Private gEdTplTiles(0 To 1407) As Byte
Private gEdTplMarks(0 To 254) As RD1Mark
Private gEdTplMarkCount As Long
Private gEdTplPage As Long

Public Sub RD1EditorInit(ByVal path As String)
    If Len(path) = 0 Then path = RKAppDir() & "data\rd1\custom\custom.rcl"
    gEdPath = path
    gEdActive = False
    gEdMode = 0
    gEdTile = 0
    gEdEntity = 0
    gEdPalPage = 0
    gEdDrag = False
    gEdLinkTarget = 0
    gEdRoom = 0
    gEdRoomCount = 1
    gEdStatus = ""

    If Dir$(gEdPath) <> "" Then
        If RD1CustomLoad(gEdPath) Then
            Call EditorFromCustom
            Call RKLogLine("editor: loaded " & gEdPath)
        Else
            Call EditorTemplate
            Call RKLogLine("editor: load failed; original template")
        End If
    Else
        Call EditorTemplate
        Call RKLogLine("editor: new from original template")
    End If

    Call EditorLoadRoom(gEdRoom)
    gEdActive = True
    gEdScroll = gEdStartRow - 8
    If gEdScroll < 0 Then gEdScroll = 0
    If gEdScroll > 19 Then gEdScroll = 19
    gEdCurX = gEdStartX \ 8
    gEdCurY = gEdStartY \ 8
    If gEdCurX < 0 Then gEdCurX = 0
    If gEdCurX > 31 Then gEdCurX = 31
    If gEdCurY < 0 Then gEdCurY = 0
    If gEdCurY > 43 Then gEdCurY = 43
    If gEdLinkTarget < 0 Then gEdLinkTarget = 0
    If gEdLinkTarget > gEdRoomCount - 1 Then gEdLinkTarget = gEdRoomCount - 1
    Call RD1EditorStatus
End Sub

Private Sub EditorFromCustom()
    Dim s As Long

    gEdRoomCount = gCustomRoomCount
    If gEdRoomCount < 1 Then gEdRoomCount = 1
    If gEdRoomCount > 16 Then gEdRoomCount = 16
    For s = 0 To 15
        gEdRooms(s) = gCustomRooms(s)
        If s >= gEdRoomCount Then
            gEdRooms(s).markCount = 0
            gEdRooms(s).connectCount = 0
        End If
    Next s

    gEdStartX = gMapMaps(0).x
    gEdStartY = gMapMaps(0).y
    gEdStartRow = gMapMaps(0).row
    gEdTune = gCustomTune
    gEdStartRoom = gCustomStartSubmap
    If gEdStartRoom < 0 Or gEdStartRoom >= gEdRoomCount Then gEdStartRoom = 0
    gEdRoom = gEdStartRoom
    gEdLinkTarget = gEdRoom
End Sub

' Read-only copy of the original map 1 / its starting submap into room 0.
' Connections are cleared so the level cannot point at original submaps.
Public Sub EditorTemplate()
    Dim i As Long, s As Long

    Call EditorLoadOriginalTemplate
    For i = 0 To 15
        gEdRooms(i).page = 0
        gEdRooms(i).startRow = 0
        gEdRooms(i).markCount = 0
        gEdRooms(i).connectCount = 0
        For s = 0 To 1407
            gEdRooms(i).tiles(s) = 0
        Next s
    Next i
    For i = 0 To 1407
        gEdRooms(0).tiles(i) = gEdTplTiles(i)
    Next i
    For i = 0 To gEdTplMarkCount - 1
        gEdRooms(0).marks(i) = gEdTplMarks(i)
    Next i
    gEdRooms(0).markCount = gEdTplMarkCount
    gEdRooms(0).page = gEdTplPage
    gEdRooms(0).startRow = gMapMaps(0).row

    gEdRoomCount = 1
    gEdRoom = 0
    gEdStartRoom = 0
    gEdLinkTarget = 0
    gEdStartX = gMapMaps(0).x
    gEdStartY = gMapMaps(0).y
    gEdStartRow = gMapMaps(0).row
    gEdTune = gMapMaps(0).tune
    gEdUndoValid = False
    Call EditorLoadRoom(0)
    gEdScroll = 0
    gEdCurX = gEdStartX \ 8
    gEdCurY = gEdStartY \ 8
End Sub

' Copy the original map-1 template into the current room, keeping the room
' count and the room's own links. This is the per-room "copy original" action.
Public Sub EditorTemplateIntoRoom()
    Dim i As Long

    If gEdRoom < 0 Or gEdRoom > gEdRoomCount - 1 Then Exit Sub
    Call EditorSnapshot
    Call EditorLoadOriginalTemplate
    For i = 0 To 1407
        gEdTiles(i) = gEdTplTiles(i)
    Next i
    gEdMarkCount = gEdTplMarkCount
    For i = 0 To gEdMarkCount - 1
        gEdMarks(i) = gEdTplMarks(i)
    Next i
    gEdPage = gEdTplPage
    Call RKLogLine("editor: copied original template into room " & CStr(gEdRoom + 1))
    Call RD1EditorStatus
End Sub

' Load the original map-1 submap into the private template buffers without
' touching the rooms being edited.
Private Sub EditorLoadOriginalTemplate()
    Dim i As Long, m As Long
    Dim wasCustom As Boolean

    wasCustom = gCustomActive
    gCustomActive = False
    If Not RD1LoadData() Then
        gCustomActive = wasCustom
        Exit Sub
    End If
    gEnvMap = 0
    gEnvSubmap = gMapMaps(0).submap
    If gEnvSubmap < 0 Or gEnvSubmap > 46 Then gEnvSubmap = 0
    gMapFrow = gMapMaps(0).row
    Call RD1MapInit

    For i = 0 To 1407
        gEdTplTiles(i) = gMapMap(i)
    Next i
    gEdTplMarkCount = 0
    m = gMapSubmaps(gEnvSubmap).mark
    Do While m >= 0 And m <= 522 And gEdTplMarkCount < 255
        If gMapMarks(m).row = &HFF Then Exit Do
        gEdTplMarks(gEdTplMarkCount) = gMapMarks(m)
        gEdTplMarkCount = gEdTplMarkCount + 1
        m = m + 1
    Loop
    gEdTplPage = gMapSubmaps(gEnvSubmap).page And 1
    gCustomActive = wasCustom
End Sub

' ---------------------------------------------------------------------------
' room buffers
' ---------------------------------------------------------------------------

Private Sub EditorFlushRoom()
    Dim i As Long

    If gEdRoom < 0 Or gEdRoom > 15 Then Exit Sub
    gEdRooms(gEdRoom).page = gEdPage And 1
    For i = 0 To 1407
        gEdRooms(gEdRoom).tiles(i) = gEdTiles(i)
    Next i
    For i = 0 To gEdMarkCount - 1
        gEdRooms(gEdRoom).marks(i) = gEdMarks(i)
    Next i
    For i = gEdMarkCount To 254
        gEdRooms(gEdRoom).marks(i).row = &HFF
        gEdRooms(gEdRoom).marks(i).ent = 0
        gEdRooms(gEdRoom).marks(i).flags = 0
        gEdRooms(gEdRoom).marks(i).xy = 0
        gEdRooms(gEdRoom).marks(i).lt = 0
    Next i
    gEdRooms(gEdRoom).markCount = gEdMarkCount
    For i = 0 To gEdConnectCount - 1
        gEdRooms(gEdRoom).connects(i) = gEdConnects(i)
    Next i
    For i = gEdConnectCount To 14
        gEdRooms(gEdRoom).connects(i).dir = &HFF
        gEdRooms(gEdRoom).connects(i).rowout = 0
        gEdRooms(gEdRoom).connects(i).submap = 0
        gEdRooms(gEdRoom).connects(i).rowin = 0
    Next i
    gEdRooms(gEdRoom).connectCount = gEdConnectCount
End Sub

Private Sub EditorLoadRoom(ByVal s As Long)
    Dim i As Long

    If s < 0 Then s = 0
    If s > gEdRoomCount - 1 Then s = gEdRoomCount - 1
    gEdRoom = s
    gEdPage = gEdRooms(s).page And 1
    For i = 0 To 1407
        gEdTiles(i) = gEdRooms(s).tiles(i)
    Next i
    gEdMarkCount = gEdRooms(s).markCount
    If gEdMarkCount < 0 Then gEdMarkCount = 0
    If gEdMarkCount > 255 Then gEdMarkCount = 255
    For i = 0 To gEdMarkCount - 1
        gEdMarks(i) = gEdRooms(s).marks(i)
    Next i
    gEdConnectCount = gEdRooms(s).connectCount
    If gEdConnectCount < 0 Then gEdConnectCount = 0
    If gEdConnectCount > 15 Then gEdConnectCount = 15
    For i = 0 To gEdConnectCount - 1
        gEdConnects(i) = gEdRooms(s).connects(i)
    Next i
    If gEdLinkTarget > gEdRoomCount - 1 Then gEdLinkTarget = gEdRoomCount - 1
    If gEdLinkTarget < 0 Then gEdLinkTarget = 0
End Sub

Private Sub EditorSwitchRoom(ByVal delta As Long)
    Dim s As Long

    Call EditorFlushRoom
    gEdUndoValid = False
    s = gEdRoom + delta
    If s < 0 Then s = 0
    If s > gEdRoomCount - 1 Then s = gEdRoomCount - 1
    If s = gEdRoom Then
        Call RD1EditorStatus
        Exit Sub
    End If
    Call EditorLoadRoom(s)
    gEdScroll = gEdRooms(s).startRow - 8
    If gEdScroll < 0 Then gEdScroll = 0
    If gEdScroll > 19 Then gEdScroll = 19
    Call RKLogLine("editor: room " & CStr(gEdRoom + 1) & "/" & CStr(gEdRoomCount))
    Call RD1EditorStatus
End Sub

' ---------------------------------------------------------------------------
' undo / fill / mark inspector
' ---------------------------------------------------------------------------

Private Sub EditorSnapshot()
    Dim i As Long

    For i = 0 To 1407
        gEdUndoTiles(i) = gEdTiles(i)
    Next i
    For i = 0 To gEdMarkCount - 1
        gEdUndoMarks(i) = gEdMarks(i)
    Next i
    gEdUndoMarkCount = gEdMarkCount
    For i = 0 To gEdConnectCount - 1
        gEdUndoConnects(i) = gEdConnects(i)
    Next i
    gEdUndoConnectCount = gEdConnectCount
    gEdUndoPage = gEdPage
    gEdUndoStartX = gEdStartX
    gEdUndoStartY = gEdStartY
    gEdUndoStartRow = gEdStartRow
    gEdUndoStartRoom = gEdStartRoom
    gEdUndoTune = gEdTune
    gEdUndoValid = True
End Sub

Public Sub RD1EditorUndo()
    Dim i As Long

    If Not gEdUndoValid Then
        Call RKLogLine("editor: nothing to undo")
        Exit Sub
    End If
    For i = 0 To 1407
        gEdTiles(i) = gEdUndoTiles(i)
    Next i
    gEdMarkCount = gEdUndoMarkCount
    For i = 0 To gEdMarkCount - 1
        gEdMarks(i) = gEdUndoMarks(i)
    Next i
    gEdConnectCount = gEdUndoConnectCount
    For i = 0 To gEdConnectCount - 1
        gEdConnects(i) = gEdUndoConnects(i)
    Next i
    gEdPage = gEdUndoPage
    gEdStartX = gEdUndoStartX
    gEdStartY = gEdUndoStartY
    gEdStartRow = gEdUndoStartRow
    gEdStartRoom = gEdUndoStartRoom
    gEdTune = gEdUndoTune
    gEdUndoValid = False
    Call RKLogLine("editor: undo")
    Call RD1EditorStatus
End Sub

' Flood fill the connected region of the tile under the cursor.
Public Sub RD1EditorFill()
    Dim stack(0 To 1407) As Long
    Dim seen(0 To 1407) As Byte
    Dim sp As Long, p As Long, x As Long, y As Long
    Dim target As Long

    If gEdMode <> 0 Then
        Call RKLogLine("editor: fill is tile-mode only")
        Exit Sub
    End If
    If gEdCurX < 0 Or gEdCurX > 31 Or gEdCurY < 0 Or gEdCurY > 43 Then Exit Sub
    p = gEdCurY * 32 + gEdCurX
    target = gEdTiles(p)
    If target = gEdTile Then Exit Sub

    Call EditorSnapshot
    sp = 0
    stack(0) = p
    seen(p) = 1
    sp = 1
    Do While sp > 0
        sp = sp - 1
        p = stack(sp)
        gEdTiles(p) = gEdTile
        x = p Mod 32
        y = p \ 32
        If x > 0 Then
            If seen(p - 1) = 0 And gEdTiles(p - 1) = target Then
                seen(p - 1) = 1
                stack(sp) = p - 1
                sp = sp + 1
            End If
        End If
        If x < 31 Then
            If seen(p + 1) = 0 And gEdTiles(p + 1) = target Then
                seen(p + 1) = 1
                stack(sp) = p + 1
                sp = sp + 1
            End If
        End If
        If y > 0 Then
            If seen(p - 32) = 0 And gEdTiles(p - 32) = target Then
                seen(p - 32) = 1
                stack(sp) = p - 32
                sp = sp + 1
            End If
        End If
        If y < 43 Then
            If seen(p + 32) = 0 And gEdTiles(p + 32) = target Then
                seen(p + 32) = 1
                stack(sp) = p + 32
                sp = sp + 1
            End If
        End If
    Loop
    Call RKLogLine("editor: filled with tile " & CStr(gEdTile))
    Call RD1EditorStatus
End Sub

Private Function EditorFindMark(ByVal tx As Long, ByVal ty As Long) As Long
    Dim i As Long, mx As Long, my As Long

    EditorFindMark = -1
    For i = 0 To gEdMarkCount - 1
        Call EditorMarkXY(gEdMarks(i), mx, my)
        If mx = tx And my = ty Then
            EditorFindMark = i
            Exit Function
        End If
    Next i
End Function

' F9: cycle one entity flag bit through 0/1/2/4/8/10/20/40/80.
Public Sub RD1EditorCycleFlags()
    Dim i As Long, f As Long

    i = EditorFindMark(gEdCurX, gEdCurY)
    If i < 0 Then
        Call RKLogLine("editor: no mark under the cursor")
        Exit Sub
    End If
    Call EditorSnapshot
    f = gEdMarks(i).flags And &HFF
    Select Case f
    Case &H1&: f = &H2&
    Case &H2&: f = &H4&
    Case &H4&: f = &H8&
    Case &H8&: f = &H10&
    Case &H10&: f = &H20&
    Case &H20&: f = &H40&
    Case &H40&: f = &H80&
    Case &H80&: f = 0
    Case Else: f = &H1&
    End Select
    gEdMarks(i).flags = f
    Call RKLogLine("editor: mark flags=" & Hex$(f) & " lt=" & CStr(gEdMarks(i).lt And 7))
    Call RD1EditorStatus
End Sub

' F10: cycle the mark's latency 0..7.
Public Sub RD1EditorCycleLatency()
    Dim i As Long

    i = EditorFindMark(gEdCurX, gEdCurY)
    If i < 0 Then
        Call RKLogLine("editor: no mark under the cursor")
        Exit Sub
    End If
    Call EditorSnapshot
    gEdMarks(i).lt = (gEdMarks(i).lt + 1) And 7
    Call RKLogLine("editor: mark flags=" & Hex$(gEdMarks(i).flags And &HFF) & " lt=" & CStr(gEdMarks(i).lt))
    Call RD1EditorStatus
End Sub

Public Sub RD1EditorInsertRoom()
    Dim i As Long

    Call EditorFlushRoom
    If gEdRoomCount >= 16 Then
        Call RKLogLine("editor: room limit reached")
        Exit Sub
    End If
    For i = gEdRoomCount To gEdRoom + 2 Step -1
        gEdRooms(i) = gEdRooms(i - 1)
    Next i
    gEdRooms(gEdRoom + 1) = gEdRooms(gEdRoom)
    gEdRoomCount = gEdRoomCount + 1
    gEdUndoValid = False
    Call EditorLoadRoom(gEdRoom + 1)
    If gEdLinkTarget >= gEdRoom Then gEdLinkTarget = gEdLinkTarget + 1
    If gEdLinkTarget > gEdRoomCount - 1 Then gEdLinkTarget = gEdRoomCount - 1
    Call RKLogLine("editor: inserted room " & CStr(gEdRoom + 1))
    Call RD1EditorStatus
End Sub

Public Sub RD1EditorDeleteRoom()
    Dim i As Long, j As Long, del As Long

    Call EditorFlushRoom
    If gEdRoomCount <= 1 Then
        Call RKLogLine("editor: cannot delete the last room")
        Exit Sub
    End If
    del = gEdRoom
    For i = del To gEdRoomCount - 2
        gEdRooms(i) = gEdRooms(i + 1)
    Next i
    gEdRoomCount = gEdRoomCount - 1
    gEdUndoValid = False

    ' Retarget or drop every link that pointed at the removed room.
    For i = 0 To gEdRoomCount - 1
        j = 0
        Do While j < gEdRooms(i).connectCount
            If gEdRooms(i).connects(j).submap = del Then
                Call EditorDropConnect(i, j)
            Else
                If gEdRooms(i).connects(j).submap > del Then
                    gEdRooms(i).connects(j).submap = gEdRooms(i).connects(j).submap - 1
                End If
                j = j + 1
            End If
        Loop
    Next i

    If gEdStartRoom = del Then
        gEdStartRoom = 0
    ElseIf gEdStartRoom > del Then
        gEdStartRoom = gEdStartRoom - 1
    End If
    If gEdRoom > gEdRoomCount - 1 Then gEdRoom = gEdRoomCount - 1
    If gEdLinkTarget > gEdRoomCount - 1 Then gEdLinkTarget = gEdRoomCount - 1
    Call EditorLoadRoom(gEdRoom)
    Call RKLogLine("editor: deleted room " & CStr(del + 1))
    Call RD1EditorStatus
End Sub

Private Sub EditorDropConnect(ByVal room As Long, ByVal idx As Long)
    Dim k As Long

    For k = idx To gEdRooms(room).connectCount - 2
        gEdRooms(room).connects(k) = gEdRooms(room).connects(k + 1)
    Next k
    gEdRooms(room).connectCount = gEdRooms(room).connectCount - 1
    If room = gEdRoom Then gEdConnectCount = gEdRooms(room).connectCount
End Sub

' ---------------------------------------------------------------------------
' draw
' ---------------------------------------------------------------------------

Public Sub RD1EditorStep()
    Dim x As Long, y As Long, ty As Long, tx As Long
    Dim tile As Long, idx As Long, bank As Long, col As Long
    Dim mx As Long, my As Long

    If Not gEdActive Then Exit Sub
    bank = EditorBank()
    gTileFilter = &HFFFF
    Call RKVideoClear(0)

    ' Left: map.
    For y = 0 To 24
        ty = gEdScroll + y
        If ty >= 0 And ty <= 43 Then
            For x = 0 To 31
                tile = gEdTiles(ty * 32 + x)
                Call RD1TilePaintBank(tile, x * 8, y * 8, bank)
            Next x
        End If
    Next y

    ' Marks: 4x4 dots (yellow = entity, green = start).
    For idx = 0 To gEdMarkCount - 1
        Call EditorMarkXY(gEdMarks(idx), mx, my)
        If my >= gEdScroll And my < gEdScroll + 25 Then
            Call RKVideoFillRect(mx * 8 + 2, (my - gEdScroll) * 8 + 2, 4, 4, 10)
        End If
    Next idx
    mx = gEdStartX \ 8
    my = gEdStartY \ 8
    If gEdStartRoom = gEdRoom Then
        If my >= gEdScroll And my < gEdScroll + 25 Then
            Call RKVideoFillRect(mx * 8 + 2, (my - gEdScroll) * 8 + 2, 4, 4, 14)
        End If
    End If

    ' Room links: colour bars on the two edge bands.
    Call EditorDrawLinks

    ' Right: palette.
    If gEdMode = 1 Then
        For y = 0 To 9
            For x = 0 To 7
                idx = y * 8 + x
                If idx < 74 Then
                    Call RKVideoFillRect(256 + x * 8, y * 8, 8, 8, 1 + (idx Mod 14))
                    If idx = gEdEntity Then Call RKVideoFrameRect(256 + x * 8, y * 8, 8, 8, 15)
                End If
            Next x
        Next y
    ElseIf gEdMode = 3 Then
        ' Target-room strip: one colour block per room.
        For idx = 0 To gEdRoomCount - 1
            Call RKVideoFillRect(256, idx * 8, 24, 7, 1 + (idx Mod 14))
            If idx = gEdLinkTarget Then Call RKVideoFrameRect(256, idx * 8, 24, 7, 15)
        Next idx
        Call RKVideoFillRect(256, 168, 64, 2, 8)
        For idx = 0 To gEdConnectCount - 1
            Call RKVideoFillRect(288, idx * 8, 8, 4, 1 + (gEdConnects(idx).submap Mod 14))
        Next idx
    Else
        For y = 0 To 24
            For x = 0 To 7
                idx = gEdPalPage * 200 + y * 8 + x
                If idx < 256 Then
                    Call RD1TilePaintBank(idx, 256 + x * 8, y * 8, bank)
                    If idx = gEdTile Then Call RKVideoFrameRect(256 + x * 8, y * 8, 8, 8, 15)
                End If
            Next x
        Next y
    End If
    Call RKVideoVLine(255, 0, 200, 8)

    ' Cursor.
    If gEdCurY >= gEdScroll And gEdCurY < gEdScroll + 25 Then
        If gEdMode = 1 Then
            col = 12
        ElseIf gEdMode = 3 Then
            col = 11
        Else
            col = 15
        End If
        Call RKVideoFrameRect(gEdCurX * 8, (gEdCurY - gEdScroll) * 8, 8, 8, col)
    End If

    Call RD1EditorStatus
End Sub

Private Sub EditorDrawLinks()
    Dim i As Long, x0 As Long

    For i = 0 To gEdConnectCount - 1
        If gEdConnects(i).dir = DIR_LEFT Then
            x0 = i * 3
            If x0 > 2 Then x0 = 2
            Call RKVideoFillRect(x0, 0, 3, 200, 1 + (gEdConnects(i).submap Mod 14))
        ElseIf gEdConnects(i).dir = DIR_RIGHT Then
            x0 = 252 + i * 3
            If x0 > 253 Then x0 = 253
            Call RKVideoFillRect(x0, 0, 3, 200, 1 + (gEdConnects(i).submap Mod 14))
        End If
    Next i
End Sub

Private Function EditorBank() As Long
    If gArt = RK_ART_PC Then
        If gEdPage = 1 Then EditorBank = 3 Else EditorBank = 2
    Else
        If gEdPage = 1 Then EditorBank = 2 Else EditorBank = 1
    End If
End Function

Private Sub EditorMarkXY(ByRef m As RD1Mark, ByRef tx As Long, ByRef ty As Long)
    tx = ((m.xy And &HF8&) \ 8) And 31
    ty = ((m.row And &HF8&) + (m.xy And 7)) And 63
End Sub

' ---------------------------------------------------------------------------
' input
' ---------------------------------------------------------------------------

Public Sub RD1EditorKeyDown(ByVal k As Long)
    Dim i As Long

    Select Case k
    Case &H1B& ' ESC
        gQuit = True
    Case &H9& ' TAB
        If gEdMode = 1 Then gEdMode = 0 Else gEdMode = 1
    Case Asc("T")
        gEdMode = 0
    Case Asc("M")
        gEdMode = 1
    Case Asc("G")
        gEdMode = 2
    Case Asc("C")
        gEdMode = 3
        gEdLinkTarget = gEdRoom
    Case Asc("N")
        Call EditorSwitchRoom(1)
    Case Asc("B")
        Call EditorSwitchRoom(-1)
    Case Asc("I")
        Call RD1EditorInsertRoom
    Case Asc("K")
        Call RD1EditorDeleteRoom
    Case Asc("F")
        Call RD1EditorFill
    Case Asc("U")
        Call RD1EditorUndo
    Case 219, 221 ' [ ]
        If gEdMode = 3 Then
            If k = 219 Then
                gEdLinkTarget = gEdLinkTarget - 1
                If gEdLinkTarget < 0 Then gEdLinkTarget = gEdRoomCount - 1
            Else
                gEdLinkTarget = gEdLinkTarget + 1
                If gEdLinkTarget > gEdRoomCount - 1 Then gEdLinkTarget = 0
            End If
        End If
    Case &H76& ' F7
        gEdTune = gEdTune - 1
        If gEdTune < 0 Then gEdTune = 28
    Case &H77& ' F8
        gEdTune = gEdTune + 1
        If gEdTune > 28 Then gEdTune = 0
    Case &H78& ' F9
        Call RD1EditorCycleFlags
    Case &H79& ' F10
        Call RD1EditorCycleLatency
    Case &H71& ' F2
        Call RD1EditorSave
    Case &H72& ' F3
        Call RD1EditorLoad
    Case &H73& ' F4
        Call RD1EditorNew
    Case &H74& ' F5
        Call RD1EditorPlaytest
    Case &H75& ' F6
        Call EditorTemplateIntoRoom
    Case 188, 189 ' , -'
        If gEdMode = 1 Then
            gEdEntity = gEdEntity - 1
            If gEdEntity < 0 Then gEdEntity = 73
        Else
            gEdTile = gEdTile - 1
            If gEdTile < 0 Then gEdTile = 255
        End If
    Case 187, 190, 107, 110 ' = . numpad +/-'
        If gEdMode = 1 Then
            gEdEntity = gEdEntity + 1
            If gEdEntity > 73 Then gEdEntity = 0
        Else
            gEdTile = gEdTile + 1
            If gEdTile > 255 Then gEdTile = 0
        End If
    Case Asc("W")
        gEdPalPage = 0
    Case Asc("X")
        gEdPalPage = 1
    Case Asc("P")
        gEdPage = 1 - gEdPage
    Case &H25& ' left
        gEdCurX = gEdCurX - 1
        If gEdCurX < 0 Then gEdCurX = 0
    Case &H27& ' right
        gEdCurX = gEdCurX + 1
        If gEdCurX > 31 Then gEdCurX = 31
    Case &H26& ' up
        gEdCurY = gEdCurY - 1
        If gEdCurY < 0 Then gEdCurY = 0
        If gEdCurY < gEdScroll Then gEdScroll = gEdCurY
    Case &H28& ' down
        gEdCurY = gEdCurY + 1
        If gEdCurY > 43 Then gEdCurY = 43
        If gEdCurY >= gEdScroll + 25 Then gEdScroll = gEdCurY - 24
    Case &H21& ' page up
        gEdScroll = gEdScroll - 10
        If gEdScroll < 0 Then gEdScroll = 0
    Case &H22& ' page down
        gEdScroll = gEdScroll + 10
        If gEdScroll > 19 Then gEdScroll = 19
    Case &H20& ' space
        Call EditorSnapshot
        Call EditorPaintAt(gEdCurX, gEdCurY, 1)
    Case &H2E& ' delete
        Call EditorSnapshot
        Call EditorPaintAt(gEdCurX, gEdCurY, 2)
    End Select
    Call RD1EditorStatus
End Sub

Public Sub RD1EditorMouseDown(ByVal cx As Long, ByVal cy As Long, ByVal button As Long)
    Dim fx As Long, fy As Long, tx As Long, ty As Long, idx As Long

    If Not gEdActive Then Exit Sub
    If Not EditorPoint(cx, cy, fx, fy) Then Exit Sub

    If fx < 256 Then
        tx = fx \ 8
        ty = fy \ 8 + gEdScroll
        If ty < 0 Or ty > 43 Then Exit Sub
        gEdCurX = tx: gEdCurY = ty
        If gEdMode <> 3 Then Call EditorSnapshot
        Select Case gEdMode
        Case 3
            If tx <= 4 Then
                Call EditorSetLink(DIR_LEFT, button)
            ElseIf tx >= 27 Then
                Call EditorSetLink(DIR_RIGHT, button)
            Else
                Call RKLogLine("editor: click the left or right edge to link")
            End If
        Case Else
            Call EditorPaintAt(tx, ty, button)
            If button = 1 And gEdMode = 0 Then gEdDrag = True
        End Select
    Else
        If gEdMode = 1 Then
            idx = (fy \ 8) * 8 + ((fx - 256) \ 8)
            If idx >= 0 And idx < 74 Then gEdEntity = idx
        ElseIf gEdMode = 3 Then
            idx = (fy \ 8)
            If idx >= 0 And idx < gEdRoomCount Then gEdLinkTarget = idx
        ElseIf gEdMode = 0 Then
            idx = gEdPalPage * 200 + (fy \ 8) * 8 + ((fx - 256) \ 8)
            If idx >= 0 And idx < 256 Then gEdTile = idx
        End If
    End If
    Call RD1EditorStatus
End Sub

Public Sub RD1EditorMouseMove(ByVal cx As Long, ByVal cy As Long, ByVal button As Long)
    Dim fx As Long, fy As Long

    If Not gEdActive Then Exit Sub
    If Not EditorPoint(cx, cy, fx, fy) Then Exit Sub
    If fx >= 256 Then Exit Sub
    gEdCurX = fx \ 8
    gEdCurY = fy \ 8 + gEdScroll
    If gEdCurY < 0 Then gEdCurY = 0
    If gEdCurY > 43 Then gEdCurY = 43
    If gEdDrag And button = 1 And gEdMode = 0 Then
        Call EditorPaintAt(gEdCurX, gEdCurY, 1)
    End If
End Sub

Public Sub RD1EditorMouseUp()
    gEdDrag = False
End Sub

Private Sub EditorSetLink(ByVal dir As Long, ByVal button As Long)
    Dim i As Long, idx As Long

    idx = -1
    For i = 0 To gEdConnectCount - 1
        If gEdConnects(i).dir = dir Then
            idx = i
            Exit For
        End If
    Next i

    If button = 2 Then
        If idx >= 0 Then
            Call EditorSnapshot
            For i = idx To gEdConnectCount - 2
                gEdConnects(i) = gEdConnects(i + 1)
            Next i
            gEdConnectCount = gEdConnectCount - 1
            Call RKLogLine("editor: removed " & IIf(dir = DIR_LEFT, "left", "right") & " link")
        End If
        Exit Sub
    End If

    If gEdLinkTarget < 0 Or gEdLinkTarget > gEdRoomCount - 1 Then Exit Sub
    If idx < 0 Then
        If gEdConnectCount >= 15 Then
            Call RKLogLine("editor: link limit reached")
            Exit Sub
        End If
        idx = gEdConnectCount
        gEdConnectCount = gEdConnectCount + 1
    End If
    Call EditorSnapshot
    gEdConnects(idx).dir = dir
    ' 63 matches any exit height and keeps the scroll row unchanged.
    gEdConnects(idx).rowout = 63
    gEdConnects(idx).submap = gEdLinkTarget
    gEdConnects(idx).rowin = 63
    Call RKLogLine("editor: room " & CStr(gEdRoom + 1) & " " & _
                   IIf(dir = DIR_LEFT, "left", "right") & " -> room " & CStr(gEdLinkTarget + 1))
End Sub

Private Sub EditorPaintAt(ByVal tx As Long, ByVal ty As Long, ByVal button As Long)
    Dim tile As Long
    Dim row As Long, xy As Long

    If tx < 0 Or tx > 31 Or ty < 0 Or ty > 43 Then Exit Sub

    Select Case gEdMode
    Case 0
        If button = 2 Then tile = 0 Else tile = gEdTile
        gEdTiles(ty * 32 + tx) = tile And &HFF
    Case 1
        If button = 2 Then
            Call EditorRemoveMark(tx, ty)
        Else
            If gEdMarkCount >= 255 Then
                Call RKLogLine("editor: mark limit reached")
                Exit Sub
            End If
            row = ty And &HF8
            xy = ((tx * 8) And &HF8&) Or (ty And 7)
            gEdMarks(gEdMarkCount).row = row
            gEdMarks(gEdMarkCount).ent = gEdEntity And &HFF
            gEdMarks(gEdMarkCount).flags = 0
            gEdMarks(gEdMarkCount).xy = xy
            gEdMarks(gEdMarkCount).lt = 0
            gEdMarkCount = gEdMarkCount + 1
        End If
    Case 2
        gEdStartX = tx * 8
        gEdStartY = ty * 8
        gEdStartRow = ty - 8
        If gEdStartRow < 0 Then gEdStartRow = 0
        If gEdStartRow > 19 Then gEdStartRow = 19
        gEdStartRoom = gEdRoom
        gEdCurX = tx: gEdCurY = ty
    End Select
End Sub

Private Sub EditorRemoveMark(ByVal tx As Long, ByVal ty As Long)
    Dim i As Long, j As Long, mx As Long, my As Long

    For i = gEdMarkCount - 1 To 0 Step -1
        Call EditorMarkXY(gEdMarks(i), mx, my)
        If mx = tx And my = ty Then
            If i < gEdMarkCount - 1 Then
                For j = i To gEdMarkCount - 2
                    gEdMarks(j) = gEdMarks(j + 1)
                Next j
            End If
            gEdMarkCount = gEdMarkCount - 1
        End If
    Next i
End Sub

Private Sub EditorSortMarks()
    Dim i As Long, j As Long
    Dim key As RD1Mark

    For i = 1 To gEdMarkCount - 1
        key = gEdMarks(i)
        j = i - 1
        Do While j >= 0
            If gEdMarks(j).row <= key.row Then Exit Do
            gEdMarks(j + 1) = gEdMarks(j)
            j = j - 1
        Loop
        gEdMarks(j + 1) = key
    Next i
End Sub

' ---------------------------------------------------------------------------
' file / play
' ---------------------------------------------------------------------------

' Headless round-trip used by -customselftest: build a two-room level from the
' original template, link it both ways, save, reload and run both chains.
Public Function RD1EditorSelfTest(ByVal path As String) As Boolean
    Dim ok As Boolean
    Dim editOk As Boolean
    Dim c As Long
    Dim mi As Long
    Dim t0 As Long

    On Error GoTo fail
    gEdPath = path
    gEdActive = True
    gEdMode = 0
    gEdDrag = False
    Call EditorTemplate
    If gEdRoomCount <> 1 Then Exit Function
    Call EditorLoadRoom(0)

    gEdStartRoom = 0
    gEdStartX = 32
    gEdStartY = 139
    gEdStartRow = 8
    gEdTune = 0

    Call RD1EditorInsertRoom          ' room 1 = copy of room 0
    If gEdRoomCount <> 2 Then Exit Function
    gEdLinkTarget = 0
    Call EditorSetLink(DIR_LEFT, 1)   ' room 1 -> room 0

    Call EditorSwitchRoom(-1)         ' back to room 0
    gEdLinkTarget = 1
    Call EditorSetLink(DIR_RIGHT, 1)  ' room 0 -> room 1

    ' fill + undo on the room-0 tile grid
    t0 = gEdTiles(2 * 32 + 2)
    gEdTile = &HBE&
    If t0 = &HBE& Then gEdTile = &HBF&
    gEdCurX = 2: gEdCurY = 2
    Call RD1EditorFill
    editOk = (gEdTiles(2 * 32 + 2) = gEdTile)
    Call RD1EditorUndo
    editOk = editOk And (gEdTiles(2 * 32 + 2) = t0)

    ' entity flags/latency cycle + undo
    If gEdMarkCount > 0 Then
        gEdMarks(0).flags = 0
        gEdMarks(0).lt = 0
        mi = 0
        gEdCurX = ((gEdMarks(mi).xy And &HF8&) \ 8) And 31
        gEdCurY = (((gEdMarks(mi).row And &HF8&) + (gEdMarks(mi).xy And 7)) And 63)
        Call RD1EditorCycleFlags
        editOk = editOk And (gEdMarks(mi).flags = 1)
        Call RD1EditorUndo
        editOk = editOk And (gEdMarks(mi).flags = 0)
        Call RD1EditorCycleLatency
        editOk = editOk And (gEdMarks(mi).lt = 1)
        Call RD1EditorUndo
        editOk = editOk And (gEdMarks(mi).lt = 0)
    End If

    ' per-room original template copy keeps this room's links
    Call EditorSwitchRoom(1)
    Call EditorTemplateIntoRoom
    editOk = editOk And (gEdConnectCount = 1) And (gEdTiles(0) = gEdTplTiles(0))
    Call EditorSwitchRoom(-1)

    Call RD1EditorSave
    If Not RD1CustomLoad(path) Then Exit Function

    ok = editOk And (gCustomRoomCount = 2)
    ok = ok And (gMapMaps(0).submap = 0)

    c = gMapSubmaps(0).connect
    ok = ok And (gMapConnect(c).dir = DIR_RIGHT) And (gMapConnect(c).submap = 1)
    c = gMapSubmaps(1).connect
    ok = ok And (gMapConnect(c).dir = DIR_LEFT) And (gMapConnect(c).submap = 0)

    gEnvSubmap = 0
    gMapFrow = 8
    gEnts(E_RICK_NO).y = 139
    gRickExitDir = DIR_RIGHT
    ok = ok And RD1MapChain()
    ok = ok And (gEnvSubmap = 1) And (gMapFrow = 8)

    gRickExitDir = DIR_LEFT
    ok = ok And RD1MapChain()
    ok = ok And (gEnvSubmap = 0) And (gMapFrow = 8)

    If Not ok Then
        Call RKLogLine("customselftest: edit=" & CStr(editOk) & " rooms=" & CStr(gCustomRoomCount) & _
                       " sub=" & CStr(gEnvSubmap) & " frow=" & CStr(gMapFrow))
    End If
    RD1EditorSelfTest = ok
    Exit Function

fail:
    RD1EditorSelfTest = False
End Function

Public Sub RD1EditorSave()
    If Not gEdActive Then Exit Sub
    Call EditorSortMarks
    Call EditorFlushRoom
    If gEdStartRoom > gEdRoomCount - 1 Then gEdStartRoom = 0
    If RD1CustomSaveRooms(gEdPath, gEdRooms, gEdRoomCount, gEdStartRoom, _
                          gEdStartX, gEdStartY, gEdStartRow, gEdTune) Then
        Call RKLogLine("editor: saved " & gEdPath & " rooms=" & CStr(gEdRoomCount))
        gEdStatus = ""
        Call RD1EditorStatus
    Else
        Call RKLogLine("editor: save failed")
    End If
End Sub

Public Sub RD1EditorLoad()
    If Dir$(gEdPath) = "" Then
        Call RKLogLine("editor: no file " & gEdPath)
        Exit Sub
    End If
    If RD1CustomLoad(gEdPath) Then
        Call EditorFromCustom
        gEdUndoValid = False
        Call EditorLoadRoom(gEdRoom)
        gEdScroll = gEdStartRow - 8
        If gEdScroll < 0 Then gEdScroll = 0
        If gEdScroll > 19 Then gEdScroll = 19
        gEdStatus = ""
        Call RD1EditorStatus
        Call RKLogLine("editor: loaded " & gEdPath)
    Else
        Call RKLogLine("editor: load failed")
    End If
End Sub

Public Sub RD1EditorNew()
    Dim i As Long, s As Long

    For s = 0 To 15
        gEdRooms(s).page = 0
        gEdRooms(s).startRow = 0
        gEdRooms(s).markCount = 0
        gEdRooms(s).connectCount = 0
        For i = 0 To 1407
            gEdRooms(s).tiles(i) = 0
        Next i
    Next s
    gEdRoomCount = 1
    gEdRoom = 0
    gEdStartRoom = 0
    gEdLinkTarget = 0
    gEdMarkCount = 0
    gEdConnectCount = 0
    gEdStartX = 16 * 8
    gEdStartY = 4 * 8
    gEdStartRow = 0
    gEdTune = 0
    gEdPage = 0
    gEdScroll = 0
    gEdCurX = 16
    gEdCurY = 4
    gEdUndoValid = False
    Call EditorLoadRoom(0)
    gCustomActive = False
    gEdStatus = ""
    Call RD1EditorStatus
    Call RKLogLine("editor: new blank level")
End Sub

Public Sub RD1EditorPlaytest()
    Dim exe As String

    Call RD1EditorSave
    If Dir$(gEdPath) = "" Then Exit Sub
    exe = App.Path & "\RickVB6.exe"
    If Len(App.Path) = 0 Then exe = "RickVB6.exe"
    On Error Resume Next
    Call Shell("""" & exe & """ -customlevel """ & gEdPath & """", vbNormalFocus)
    On Error GoTo 0
    Call RKLogLine("editor: playtest " & gEdPath)
End Sub

Private Function EditorPoint(ByVal cx As Long, ByVal cy As Long, ByRef fx As Long, ByRef fy As Long) As Boolean
    Dim w As Long, h As Long

    w = gDestRect.Right - gDestRect.Left
    h = gDestRect.Bottom - gDestRect.Top
    If w <= 0 Or h <= 0 Then Exit Function
    fx = (cx - gDestRect.Left) * RK_FB_W \ w
    fy = (cy - gDestRect.Top) * RK_FB_H \ h
    If fx < 0 Or fy < 0 Or fx >= RK_FB_W Or fy >= RK_FB_H Then Exit Function
    EditorPoint = True
End Function

Private Sub RD1EditorStatus()
    Dim s As String
    Dim mi As Long

    If gHwnd = 0 Then Exit Sub
    s = "RickVB6 Editor  room " & CStr(gEdRoom + 1) & "/" & CStr(gEdRoomCount)
    Select Case gEdMode
    Case 0: s = s & " TILE " & CStr(gEdTile) & " page=" & CStr(gEdPalPage)
    Case 1
        s = s & " ENTITY " & CStr(gEdEntity)
        mi = EditorFindMark(gEdCurX, gEdCurY)
        If mi >= 0 Then
            s = s & " flags=" & Hex$(gEdMarks(mi).flags And &HFF) & " lt=" & CStr(gEdMarks(mi).lt And 7)
        End If
    Case 2: s = s & " SET START"
    Case 3: s = s & " LINK -> room " & CStr(gEdLinkTarget + 1) & " [" & CStr(gEdConnectCount) & "]"
    End Select
    s = s & "  mapPage=" & CStr(gEdPage) & " start=" & CStr(gEdStartX \ 8) & "," & CStr(gEdStartY \ 8) & " r" & CStr(gEdStartRoom + 1)
    s = s & " row=" & CStr(gEdStartRow) & " tune=" & CStr(gEdTune) & " marks=" & CStr(gEdMarkCount)
    If gEdUndoValid Then s = s & " *"
    s = s & "  [N/B]room [I/K]add/del [C]link [F]fill [U]undo [F6]tpl [F9/F10]flags/lt [F2]save [F5]test"
    If s <> gEdStatus Then
        gEdStatus = s
        Call SetWindowTextA(gHwnd, s)
    End If
End Sub
