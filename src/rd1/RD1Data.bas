Attribute VB_Name = "RD1Data"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 data loaders for the extracted blobs (big-endian on disk).
' Only verified data is loaded; sizes are checked.
' ---------------------------------------------------------------------------

Public Type RD1MapInfo
    x As Long
    y As Long
    row As Long
    submap As Long
    tune As Long
End Type

Public Type RD1Submap
    page As Long
    bnum As Long
    connect As Long
    mark As Long
End Type

Public Type RD1Connect
    dir As Long
    rowout As Long
    submap As Long
    rowin As Long
End Type

Public Type RD1Mark
    row As Long
    ent As Long
    flags As Long
    xy As Long
    lt As Long
End Type

Public Type RD1EntData
    w As Long
    h As Long
    spr As Long
    sni As Long
    trigW As Long
    trigH As Long
    snd As Long
End Type

Public Type RD1MvStep
    cnt As Long
    dx As Long
    dy As Long
End Type

Public Type RD1HScore
    score As Long
    nm(0 To 9) As Byte
End Type

Public gTilePix() As Byte          ' (bank*256+tile)*64 + row*8 + x
Public gTileBankCount As Long
Public gSprPix() As Byte           ' sprite*672 + row*32 + x (ST), 0 = transparent
Public gSprRaw() As Byte           ' PC raw sprite cells (M5)
Public gSprStMap() As Byte         ' ST sprite-slot -> array index

Public gHScores(0 To 7) As RD1HScore
Public gScrPaused() As Byte
Public gScrGameover() As Byte
Public gScrCongrats() As Byte
Public gScrImainHof() As Byte
Public gScrImainRdt() As Byte
Public gScrImainCdc() As Byte
Public gScrImapsl() As Byte
Public gScrImapsofs() As Byte
Public gScrImapsteps() As Byte
Public gPicSplash() As Byte
Public gPicHaf() As Byte
Public gPicCongrats() As Byte
Public gIntroData() As Byte
Public gIntroTitleOff(0 To 4) As Long
Public gIntroTitleLen(0 To 4) As Long
Public gIntroBodyOff(0 To 4) As Long
Public gIntroBodyLen(0 To 4) As Long
Public gIntroCount As Long
Public gDemoData() As Byte
Public gSpriteCount As Long

Public gMapMaps(0 To 4) As RD1MapInfo
Public gMapSubmaps(0 To 46) As RD1Submap
Public gMapConnect(0 To 152) As RD1Connect
Public gMapMarks(0 To 522) As RD1Mark
Public gMapBlocks() As Byte
Public gMapBnums() As Byte
Public gMapEflgC() As Byte
Public gEntData(0 To 73) As RD1EntData
Public gEntSprSeq() As Byte
Public gEntMvStep(0 To 783) As RD1MvStep

Public gRD1Loaded As Boolean
Private gLoadStage As String

Public Function RD1DataDir() As String
    If gArt = RK_ART_PC Then
        RD1DataDir = RKAppDir() & "data\rd1\pc\"
    Else
        RD1DataDir = RKAppDir() & "data\rd1\st\"
    End If
End Function

' Behaviour tables can be selected independently from the artwork for testing
' (the reference's -Art st -Behaviour pc build).
Public Function RD1BehaviourDir() As String
    If gBehaviour = RK_BEHAVIOUR_PC Then
        RD1BehaviourDir = RKAppDir() & "data\rd1\pc\"
    Else
        RD1BehaviourDir = RKAppDir() & "data\rd1\st\"
    End If
End Function

Public Function RD1LoadData() As Boolean
    Dim dir As String
    Dim bdir As String
    Dim b() As Byte
    Dim i As Long, o As Long

    gRD1Loaded = False
    On Error GoTo fail
    gLoadStage = "tables"
    gTileFilter = &HFFFF
    gPixDiv(0) = 16384
    For i = 1 To 7
        gPixDiv(i) = gPixDiv(i - 1) \ 4
    Next i
    dir = RD1DataDir()
    bdir = RD1BehaviourDir()
    Call RKLogLine("rd1: loading " & dir)
    If bdir <> dir Then Call RKLogLine("rd1: behaviour tables " & bdir)

    If Not LoadFile(dir & "map_blocks.bin", b) Then Exit Function
    If UBound(b) + 1 <> 4096 Then Call RD1SizeFail("map_blocks", UBound(b) + 1, 4096): Exit Function
    ReDim gMapBlocks(0 To 4095)
    For i = 0 To 4095: gMapBlocks(i) = b(i): Next i

    If Not LoadFile(dir & "map_bnums.bin", b) Then Exit Function
    If UBound(b) + 1 <> 8152 Then Call RD1SizeFail("map_bnums", UBound(b) + 1, 8152): Exit Function
    ReDim gMapBnums(0 To 8151)
    For i = 0 To 8151: gMapBnums(i) = b(i): Next i

    If Not LoadFile(bdir & "map_eflg_c.bin", b) Then Exit Function
    If UBound(b) + 1 <> 32 Then Call RD1SizeFail("map_eflg_c", UBound(b) + 1, 32): Exit Function
    ReDim gMapEflgC(0 To 31)
    For i = 0 To 31: gMapEflgC(i) = b(i): Next i

    If Not LoadFile(bdir & "map_maps.bin", b) Then Exit Function
    If UBound(b) + 1 <> 45 Then Call RD1SizeFail("map_maps", UBound(b) + 1, 45): Exit Function
    For i = 0 To 4
        o = i * 9
        gMapMaps(i).x = BE16(b, o)
        gMapMaps(i).y = BE16(b, o + 2)
        gMapMaps(i).row = BE16(b, o + 4)
        gMapMaps(i).submap = BE16(b, o + 6)
        gMapMaps(i).tune = b(o + 8)
    Next i

    If Not LoadFile(dir & "map_submaps.bin", b) Then Exit Function
    If UBound(b) + 1 <> 376 Then Call RD1SizeFail("map_submaps", UBound(b) + 1, 376): Exit Function
    For i = 0 To 46
        o = i * 8
        gMapSubmaps(i).page = BE16(b, o)
        gMapSubmaps(i).bnum = BE16(b, o + 2)
        gMapSubmaps(i).connect = BE16(b, o + 4)
        gMapSubmaps(i).mark = BE16(b, o + 6)
    Next i

    If Not LoadFile(bdir & "map_connect.bin", b) Then Exit Function
    If UBound(b) + 1 <> 612 Then Call RD1SizeFail("map_connect", UBound(b) + 1, 612): Exit Function
    For i = 0 To 152
        o = i * 4
        gMapConnect(i).dir = b(o)
        gMapConnect(i).rowout = b(o + 1)
        gMapConnect(i).submap = b(o + 2)
        gMapConnect(i).rowin = b(o + 3)
    Next i

    If Not LoadFile(dir & "map_marks.bin", b) Then Exit Function
    If UBound(b) + 1 <> 2615 Then Call RD1SizeFail("map_marks", UBound(b) + 1, 2615): Exit Function
    For i = 0 To 522
        o = i * 5
        gMapMarks(i).row = b(o)
        gMapMarks(i).ent = b(o + 1)
        gMapMarks(i).flags = b(o + 2)
        gMapMarks(i).xy = b(o + 3)
        gMapMarks(i).lt = b(o + 4)
    Next i

    If Not LoadFile(bdir & "ent_entdata.bin", b) Then Exit Function
    If UBound(b) + 1 <> 666 Then Call RD1SizeFail("ent_entdata", UBound(b) + 1, 666): Exit Function
    For i = 0 To 73
        o = i * 9
        gEntData(i).w = b(o)
        gEntData(i).h = b(o + 1)
        gEntData(i).spr = BE16(b, o + 2)
        gEntData(i).sni = BE16(b, o + 4)
        gEntData(i).trigW = b(o + 6)
        gEntData(i).trigH = b(o + 7)
        gEntData(i).snd = b(o + 8)
    Next i

    If Not LoadFile(dir & "ent_sprseq.bin", b) Then Exit Function
    If UBound(b) + 1 <> 136 Then Call RD1SizeFail("ent_sprseq", UBound(b) + 1, 136): Exit Function
    ReDim gEntSprSeq(0 To 135)
    For i = 0 To 135: gEntSprSeq(i) = b(i): Next i

    If Not LoadFile(dir & "ent_mvstep.bin", b) Then Exit Function
    If UBound(b) + 1 <> 2352 Then Call RD1SizeFail("ent_mvstep", UBound(b) + 1, 2352): Exit Function
    For i = 0 To 783
        o = i * 3
        gEntMvStep(i).cnt = b(o)
        gEntMvStep(i).dx = S8(b(o + 1))
        gEntMvStep(i).dy = S8(b(o + 2))
    Next i

    gLoadStage = "tiles"
    If Not RD1LoadTiles() Then Exit Function
    gLoadStage = "sprites"
    If Not RD1LoadSprites() Then Exit Function

    gLoadStage = "screens"
    If Not RD1LoadScreens() Then Exit Function

    gLoadStage = "finish"
    gRD1Loaded = True
    Call RKLogLine("rd1: data loaded, tiles banks=" & CStr(gTileBankCount) & _
                   " sprites=" & CStr(gSpriteCount))
    RD1LoadData = True
    Exit Function

fail:
    Call RKLogLine("rd1: load failed at " & gLoadStage & " (" & CStr(Err.Number) & ": " & Err.Description & ")")
    RD1LoadData = False
End Function

Private Function RD1LoadTiles() As Boolean
    Dim b() As Byte
    Dim i As Long, bank As Long, tile As Long, r As Long, c As Long
    Dim Off As Long, dst As Long, v As Long, w As Long, pix As Long
    Dim expected As Long

    If Not LoadFile(RD1DataDir() & "tiles.bin", b) Then Exit Function

    If gArt = RK_ART_PC Then
        gTileBankCount = 4
        expected = 16384
        If UBound(b) + 1 <> expected Then Call RD1SizeFail("tiles(PC)", UBound(b) + 1, expected): Exit Function
        ReDim gTilePix(0 To gTileBankCount * 256 * 64 - 1)
        For bank = 0 To 3
            For tile = 0 To 255
                Off = (bank * 256 + tile) * 16
                dst = (bank * 256 + tile) * 64
                For r = 0 To 7
                    w = BE16(b, Off + r * 2)
                    v = 16384
                    For c = 0 To 7
                        pix = (w \ v) And 3
                        gTilePix(dst + r * 8 + c) = pix
                        v = v \ 4
                    Next c
                Next r
            Next tile
        Next bank
    Else
        gTileBankCount = 3
        expected = 24576
        If UBound(b) + 1 <> expected Then Call RD1SizeFail("tiles(ST)", UBound(b) + 1, expected): Exit Function
        ReDim gTilePix(0 To gTileBankCount * 256 * 64 - 1)
        For bank = 0 To 2
            For tile = 0 To 255
                Off = (bank * 256 + tile) * 32
                dst = (bank * 256 + tile) * 64
                For r = 0 To 7
                    For c = 0 To 3
                        v = b(Off + r * 4 + c)
                        gTilePix(dst + r * 8 + c * 2) = v \ 16
                        gTilePix(dst + r * 8 + c * 2 + 1) = v And 15
                    Next c
                Next r
            Next tile
        Next bank
    End If

    RD1LoadTiles = True
End Function

Private Function RD1LoadSprites() As Boolean
    Dim b() As Byte
    Dim s As Long, r As Long, c As Long, k As Long, i As Long
    Dim Off As Long, dst As Long, v As Long

    If Not LoadFile(RD1DataDir() & "sprites.bin", b) Then Exit Function

    If gArt = RK_ART_PC Then
        gSpriteCount = &H9B
        If UBound(b) + 1 <> 52080 Then Call RD1SizeFail("sprites(PC)", UBound(b) + 1, 52080): Exit Function
        ReDim gSprRaw(0 To UBound(b))
        For i = 0 To UBound(b): gSprRaw(i) = b(i): Next i
        Call RKLogLine("rd1: PC sprite cells loaded (mask/pict words)")
    Else
        gSpriteCount = &HD5
        If UBound(b) + 1 <> 71568 Then Call RD1SizeFail("sprites(ST)", UBound(b) + 1, 71568): Exit Function
        ReDim gSprPix(0 To gSpriteCount * 672 - 1)
        For s = 0 To gSpriteCount - 1
            dst = s * 672
            For r = 0 To 20
                For c = 0 To 3
                    Off = (s * &H54 + r * 4 + c) * 4
                    For k = 0 To 3
                        v = b(Off + k)
                        gSprPix(dst + r * 32 + c * 8 + k * 2) = v \ 16
                        gSprPix(dst + r * 32 + c * 8 + k * 2 + 1) = v And 15
                    Next k
                Next c
            Next r
        Next s

        If Not LoadFile(RD1DataDir() & "sprite_stnum_to_index.bin", b) Then Exit Function
        If UBound(b) + 1 <> gSpriteCount Then
            Call RD1SizeFail("sprite_stnum_to_index", UBound(b) + 1, gSpriteCount)
            Exit Function
        End If
        ReDim gSprStMap(0 To gSpriteCount - 1)
        For i = 0 To gSpriteCount - 1
            gSprStMap(i) = b(i)
        Next i
    End If

    RD1LoadSprites = True
End Function

Private Function RD1LoadScreens() As Boolean
    Dim b() As Byte
    Dim o As Long, m As Long, n As Long

    If Not LoadScreen("screen_pausedtxt.bin", gScrPaused) Then Exit Function
    If Not LoadScreen("screen_gameovertxt.bin", gScrGameover) Then Exit Function
    If Not LoadScreen("screen_congrats.bin", gScrCongrats) Then Exit Function
    If Not LoadScreen("screen_imainhoft.bin", gScrImainHof) Then Exit Function
    If Not LoadScreen("screen_imainrdt.bin", gScrImainRdt) Then Exit Function
    If Not LoadScreen("screen_imaincdc.bin", gScrImainCdc) Then Exit Function
    If Not LoadScreen("screen_imapsl.bin", gScrImapsl) Then Exit Function
    If Not LoadScreen("screen_imapsofs.bin", gScrImapsofs) Then Exit Function
    If Not LoadScreen("screen_imapsteps.bin", gScrImapsteps) Then Exit Function
    If Not LoadScreen("maps_intros.bin", gIntroData) Then Exit Function
    If Not LoadScreen("demo_scripts.bin", gDemoData) Then Exit Function

    If gArt = RK_ART_ST Then
        If Not LoadScreen("pic_splash.bin", gPicSplash) Then Exit Function
        If Not LoadScreen("pic_haf.bin", gPicHaf) Then Exit Function
        If Not LoadScreen("pic_congrats.bin", gPicCongrats) Then Exit Function
    End If

    ' maps_intros: per map U16 title length + bytes, U16 body length + bytes
    For m = 0 To 4
        gIntroTitleOff(m) = 0
        gIntroTitleLen(m) = 0
        gIntroBodyOff(m) = 0
        gIntroBodyLen(m) = 0
    Next m
    gIntroCount = 0
    o = 0
    m = 0
    Do While o + 1 <= UBound(gIntroData) And m < 5
        n = BE16(gIntroData, o)
        o = o + 2
        gIntroTitleOff(m) = o
        gIntroTitleLen(m) = n
        o = o + n
        If o + 1 > UBound(gIntroData) Then Exit Do
        n = BE16(gIntroData, o)
        o = o + 2
        gIntroBodyOff(m) = o
        gIntroBodyLen(m) = n
        o = o + n
        m = m + 1
    Loop
    gIntroCount = m

    ' ST hall-of-fame defaults from game.c
    Call SetHScore(0, 8000, "SIMES@@@@@")
    Call SetHScore(1, 7000, "JAYNE@@@@@")
    Call SetHScore(2, 6000, "DANGERSTU@")
    Call SetHScore(3, 5000, "KEN@@@@@@@")
    Call SetHScore(4, 4000, "ROB@N@BOB@")
    Call SetHScore(5, 3000, "TELLY@@@@@")
    Call SetHScore(6, 2000, "NOBBY@@@@@")
    Call SetHScore(7, 1000, "JEZEBEL@@@")

    RD1LoadScreens = True
End Function

Private Function LoadScreen(ByVal name As String, ByRef arr() As Byte) As Boolean
    Dim b() As Byte
    If Not LoadFile(RD1DataDir() & name, b) Then Exit Function
    ReDim arr(0 To UBound(b))
    Dim i As Long
    For i = 0 To UBound(b): arr(i) = b(i): Next i
    LoadScreen = True
End Function

Private Sub SetHScore(ByVal i As Long, ByVal score As Long, ByVal nm As String)
    Dim j As Long
    gHScores(i).score = score
    For j = 0 To 9
        gHScores(i).nm(j) = Asc(Mid$(nm, j + 1, 1))
    Next j
End Sub

Private Function LoadFile(ByVal path As String, ByRef buf() As Byte) As Boolean
    Dim f As Integer
    Dim n As Long
    
    If LoadPakFile(path, buf) Then
        LoadFile = True
        Exit Function
    End If

    On Error GoTo fail
    f = FreeFile
    Open path For Binary As #f
    n = LOF(f)
    If n <= 0 Then
        ReDim buf(0 To 0)
        Close #f
        LoadFile = True
        Exit Function
    End If
    ReDim buf(0 To n - 1)
    Get #f, , buf
    Close #f
    LoadFile = True
    Exit Function

fail:
    On Error Resume Next
    Close #f
    Call RKLogLine("rd1: cannot load " & path & " (" & CStr(Err.Number) & ")")
    LoadFile = False
End Function

Private Sub RD1SizeFail(ByVal name As String, ByVal got As Long, ByVal expected As Long)
    Call RKLogLine("rd1: bad size " & name & ": " & CStr(got) & " != " & CStr(expected))
End Sub

Private Function BE16(ByRef b() As Byte, ByVal o As Long) As Long
    BE16 = (b(o) * 256&) + b(o + 1)
End Function

Private Function S8(ByVal v As Long) As Long
    If v >= 128 Then S8 = v - 256 Else S8 = v
End Function
