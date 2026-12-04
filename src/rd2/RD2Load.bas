Attribute VB_Name = "RD2Load"
Option Explicit

' ---------------------------------------------------------------------------
' RD2 data loading (rd2_mem.c / rd2_load.c).
' program.bin at $F8B8, level image at $53400, stage1 at $65300,
' demo stream at $3EFC0.
' ---------------------------------------------------------------------------

Public Const RD2_PROG_BASE As Long = &HF8B8&
Public Const RD2_PROG_SIZE As Long = 194332
Public Const RD2_LEVEL_BASE As Long = &H53400
Public Const RD2_STAGE_BASE As Long = &H65300
Public Const RD2_DEMO_BASE As Long = &H3EFC0
Public Const RD2_LEVEL_SIZE As Long = 73472
Public Const RD2_DEMO_SIZE As Long = 1024

Public gRd2MapLoaded As Long

Public Function RD2DataDir() As String
    RD2DataDir = RKAppDir() & "data\rd2\"
End Function

' One reference frame step ($10a54..$10bec minus the host-only tail).
' Input is set by the caller: RD2DemoFrame for demo playback or the host joystick.
Public Sub RD2FrameStep()
    RD2Ww &H115DC, 0
    Call RD2Spawn14594
    Call RD2Group15bc0
    Call RD2Actors14d48
    Call RD2Objects150a2
    Call RD2Score15826
    Call RD2PlayerFrame
    Call RD2Shots13e14
    Call RD2Shots13e98
    Call RD2Render16658
    Call RD2Render18dac
    Call RD2Render18782
    Call RD2Render170b6
    Call RD2Score177a8
    Call RD2Render19216
    Call RD2Render191e6
    Call RD2Level14362
End Sub

Public Function RD2ReadData(ByVal name As String, ByRef b() As Byte) As Boolean
    RD2ReadData = RD2ReadFile(RD2DataDir() & name, b)
End Function

Public Function RD2Boot(Optional ByVal withLevel As Boolean = True) As Boolean
    Dim ok As Boolean
    Dim mi As Long

    On Error GoTo fail
    mi = gRD1MapIndex
    If mi < 0 Then mi = 0
    If mi > 3 Then mi = 3
    RD2MemInit
    Call RKLogLine("rd2: mem init")
    If Not RD2LoadProgram() Then Exit Function
    Call RKLogLine("rd2: program loaded")
    If Not RD2LoadMap(mi) Then Exit Function
    Call RKLogLine("rd2: map " & CStr(mi + 1) & " loaded")
    Call RD2BootWrites(mi)
    If withLevel Then Call RD2LevelStart
    gRd2MapLoaded = mi + 1
    Call RKLogLine("rd2: boot map=" & CStr(mi + 1) & " program=" & CStr(RD2_PROG_SIZE) & _
                   " level=" & CStr(RD2_LEVEL_SIZE))
    RD2Boot = True
    Exit Function

fail:
    Call RKLogLine("rd2: boot failed " & CStr(Err.Number) & ": " & Err.Description)
End Function

' Boot/autostart RAM effects: rd2_boot, 1771c, 123a0/17760, 123b0 and 14222.
Private Sub RD2BootWrites(ByVal mapIndex As Long)
    Dim mapNo As Long

    mapNo = mapIndex + 1
    RD2Ww &H18ED8, 2                  ' $1901a
    Call RD2Render19106
    RD2Ww &H1239C, mapNo              ' MAP_PLAYING
    RD2Ww &H17994, mapNo              ' PICKER_CHOICE (demo autostart)
    RD2Ww &H3EFB6, 0                  ' DEMO off for the autostart game

    ' 1771c
    RD2Wb &H176E4, 0
    RD2Wb &H176E5, 0
    RD2Wb &H176E6, 0
    RD2Wl &H176E8, 0
    RD2Ww &H176EC, 0
    RD2Ww &H176F0, &HFFFF
    RD2Ww &H17710, 6
    RD2Ww &H1770E, &HFFFF

    ' 123a0 / 17760
    RD2Ww &H1239C, RD2Rw(&H17994)
    RD2Ww &H176F4, 6
    RD2Ww &H176F2, &HFFFF
    RD2Ww &H17702, 6
    RD2Ww &H17700, &HFFFF

    ' 123ca/123b0
    RD2Ww &H1239E, RD2Rw(&H1239C)
    RD2Ww &H115E0, 0                  ' MAPDONE

    ' 14222 demo reader re-arm
    RD2Ww &H3EFB8, 0
    RD2Wl &H3EFBA, &H3EFC0
    RD2Wb &H3EFBE, 0
    RD2Wb &H3EFBF, 0
End Sub

Public Function RD2LoadProgram() As Boolean
    Dim b() As Byte
    Dim i As Long

    On Error GoTo fail
    If Not RD2ReadFile(RD2DataDir() & "program.bin", b) Then Exit Function
    Call RKLogLine("rd2: program bytes=" & CStr(UBound(b) + 1) & " ram=" & CStr(UBound(gRd2Ram)))
    If UBound(b) + 1 <> RD2_PROG_SIZE Then
        Call RKLogLine("rd2: program.bin size " & CStr(UBound(b) + 1) & " != " & CStr(RD2_PROG_SIZE))
        Exit Function
    End If
    For i = 0 To RD2_PROG_SIZE - 1
        gRd2Ram(RD2_PROG_BASE + i) = b(i)
    Next i
    RD2LoadProgram = True
    Exit Function

fail:
    Call RKLogLine("rd2: program copy failed i=" & CStr(i) & " addr=" & CStr(RD2_PROG_BASE + i) & _
                   " err=" & CStr(Err.Number) & " " & Err.Description)
End Function

Public Function RD2LoadMap(ByVal mapIndex As Long) As Boolean
    Dim b() As Byte
    Dim i As Long
    Dim n As Long
    Dim base As String

    If mapIndex < 0 Or mapIndex > 3 Then Exit Function
    base = RD2DataDir()
    Call RKLogLine("rd2: load map " & CStr(mapIndex + 1))

    If Not RD2ReadFile(base & "demo_map" & CStr(mapIndex + 1) & ".bin", b) Then Exit Function
    If UBound(b) + 1 <> RD2_DEMO_SIZE Then Exit Function
    For i = 0 To RD2_DEMO_SIZE - 1
        gRd2Ram(RD2_DEMO_BASE + i) = b(i)
    Next i

    If Not RD2ReadFile(base & "levelimg_map" & CStr(mapIndex + 1) & ".bin", b) Then Exit Function
    If UBound(b) + 1 <> RD2_LEVEL_SIZE Then Exit Function
    For i = 0 To RD2_LEVEL_SIZE - 1
        gRd2Ram(RD2_LEVEL_BASE + i) = b(i)
    Next i

    If Not RD2ReadFile(base & "stage1_map" & CStr(mapIndex + 1) & ".bin", b) Then Exit Function
    n = UBound(b) + 1
    For i = 0 To n - 1
        gRd2Ram(RD2_STAGE_BASE + i) = b(i)
    Next i

    RD2Wb &H1A4FB, 0
    RD2LoadMap = True
End Function

Public Function RD2SelfTest() As Boolean
    Dim b() As Byte
    Dim i As Long

    RD2SelfTest = False
    gRd2NoWait = True
    If Not RD2Boot() Then Exit Function
    Call RD2DemoInit(gRD1MapIndex)
    Dim st As Long
    For st = 1 To gRd2Step
        Call RD2DemoFrame
        Call RD2FrameStep
    Next st

    If Not RD2ReadFile(RD2DataDir() & "program.bin", b) Then Exit Function
    For i = 0 To 255
        If gRd2Ram(RD2_PROG_BASE + i) <> b(i) Then
            Call RKLogLine("rd2: selftest program mismatch at +" & CStr(i))
            Exit Function
        End If
    Next i
    Call RKLogLine("rd2: selftest program ok")
    If Not RD2ReadFile(RD2DataDir() & "levelimg_map1.bin", b) Then Exit Function
    For i = 0 To 255
        If gRd2Ram(RD2_LEVEL_BASE + i) <> b(i) Then
            Call RKLogLine("rd2: selftest level mismatch at +" & CStr(i))
            Exit Function
        End If
    Next i
    Call RKLogLine("rd2: selftest level ok")

    RD2Ww &H100, &H1234
    If RD2Rw(&H100) <> &H1234 Then Call RKLogLine("rd2: selftest word failed"): Exit Function
    RD2Wl &H104, &H12345678
    If RD2Rl(&H104) <> &H12345678 Then Call RKLogLine("rd2: selftest long failed " & Hex$(RD2Rl(&H104))): Exit Function
    RD2Ww &H108, &H8001
    If RD2Rws(&H108) <> -32767 Then Call RKLogLine("rd2: selftest signed failed " & CStr(RD2Rws(&H108))): Exit Function

    Call RKLogLine("M6 OK: RD2 RAM, program and map-1 data loaded (big-endian accessors)")
    RD2SelfTest = True
End Function

' Same three ranges as the reference's RD2_TRACE f<k>.bin.
Public Function RD2DumpTrace(ByVal path As String) As Boolean
    Dim a() As Byte
    Dim f As Integer

    On Error GoTo fail
    ReDim a(0 To (&H17800 - &H12E00) - 1)
    Call RD2CopyOut(&H12E00, a, 0, &H17800 - &H12E00)
    ReDim Preserve a(0 To (&H17800 - &H12E00) + (&H56400 - &H54C00) + &H10000 - 1)
    Call RD2CopyOut(&H54C00, a, &H17800 - &H12E00, &H56400 - &H54C00)
    Call RD2CopyOut(&H70000, a, (&H17800 - &H12E00) + (&H56400 - &H54C00), &H10000)

    f = FreeFile
    Open path For Binary As #f
    Put #f, , a
    Close #f

    ' Window + picture buffer (same extra ranges as the patched reference x<k>.bin)
    ReDim a(0 To &H440& + &H8000& - 1)
    Call RD2CopyOut(&H65300, a, 0, &H440&)
    Call RD2CopyOut(&H68000, a, &H440&, &H8000&)
    f = FreeFile
    Open path & ".x" For Binary As #f
    Put #f, , a
    Close #f
    RD2DumpTrace = True
    Exit Function

fail:
    On Error Resume Next
    Close #f
    Call RKLogLine("rd2: cannot write " & path)
End Function

Private Sub RD2CopyOut(ByVal addr As Long, ByRef dst() As Byte, ByVal Off As Long, ByVal n As Long)
    Dim i As Long
    For i = 0 To n - 1
        dst(Off + i) = gRd2Ram((addr + i) And &HFFFFF)
    Next i
End Sub

Private Function RD2ReadFile(ByVal path As String, ByRef b() As Byte) As Boolean
    Dim f As Integer
    Dim n As Long
    
    If LoadPakFile(path, b) Then
        RD2ReadFile = True
        Exit Function
    End If

    On Error GoTo fail
    f = FreeFile
    Open path For Binary As #f
    n = LOF(f)
    If n <= 0 Then GoTo fail
    ReDim b(0 To n - 1)
    Get #f, , b
    Close #f
    RD2ReadFile = True
    Exit Function

fail:
    On Error Resume Next
    Close #f
    Call RKLogLine("rd2: cannot read " & path)
End Function
