Attribute VB_Name = "RKApp"
Option Explicit

' ---------------------------------------------------------------------------
' Application state, command line and INI profile.
' ---------------------------------------------------------------------------

Public Const RK_ART_ST As Long = 0
Public Const RK_ART_PC As Long = 1

Public Const RK_GAME_RD1 As Long = 1
Public Const RK_GAME_RD2 As Long = 2

Public Const RK_BEHAVIOUR_ST As Long = 0
Public Const RK_BEHAVIOUR_PC As Long = 1

Public Const RK_MODE_TEST As Long = 0
Public Const RK_MODE_RD1MAP As Long = 1
Public Const RK_MODE_RD1PLAY As Long = 2
Public Const RK_MODE_RD2PLAY As Long = 3
Public Const RK_MODE_EDITOR As Long = 4

Public gGame As Long
Public gArt As Long
Public gBehaviour As Long
Public gFullscreen As Boolean
Public gIntegerScale As Boolean
Public gZoom As Long
Public gQuit As Boolean
Public gLauncherDone As Boolean
Public gShowLauncher As Boolean
Public gSoundEnabled As Boolean
Public gAudioVolume As Long
Public gAudioDumpPath As String
Public gYmTestScript As String
Public gYmTestOut As String
Public gEngineTest As Boolean
Public gEngineTrack As Long
Public gEngineD1 As Long
Public gEngineSeconds As Double
Public gEngineOut As String
Public gCpuTracePath As String
Public gCpuTraceTick As Long
Public gRd2AudioTest As Boolean
Public gRd2AudioId As Long
Public gRd2AudioParam As Long
Public gRd2AudioDemo As Long
Public gRd2AudioIdRemap As Long
Public gRd2AudioSeconds As Double
Public gRd2AudioOut As String
Public gRkAudioTest As Boolean
Public gRkAudioTrack As Long
Public gRkAudioD1 As Long
Public gRkAudioSeconds As Double
Public gRkAudioOut As String
Public gCustomLevelPath As String
Public gCustomSelfTest As Boolean
Public gCustomSelfTestPath As String
Public gEditorMode As Boolean
Public gEditorPath As String
Public gDumpRamPath As String
Public gDumpYmPath As String
Public gDumpRamTick As Long
Public gFramesToRun As Long
Public gShotPath As String
Public gTracePath As String
Public gCmdMap As Long
Public gCmdSubmap As Long
Public gDemo As Boolean
Public gHelp As Boolean
Public gClientWantedW As Long
Public gClientWantedH As Long
Public gMode As Long
Public gSpriteTest As Boolean
Public gFadeTest As Boolean
Public gRD1MapIndex As Long
Public gStartLives As Long
Public gStartScore As Long
Public gGetNameTest As Boolean
Public gPlayExplicit As Boolean
Public gFastMode As Boolean
Public gRd2SelfTest As Boolean
Public gRd2Step As Long
Public gRd2DumpPath As String
Public gPauseStart As Boolean
Public gCtrlTracePath As String
Public gDumpFbPath As String
Public gDumpMapPath As String
Public gIniPath As String

Public Sub RKConfigInit()
    Dim s As String

    gGame = RK_GAME_RD1
    gArt = RK_ART_ST
    gBehaviour = -1
    gFullscreen = False
    gIntegerScale = False
    gZoom = 2
    gQuit = False
    gLauncherDone = False
    gShowLauncher = True
    gSoundEnabled = True
    gAudioVolume = 10
    gAudioDumpPath = ""
    gYmTestScript = ""
    gYmTestOut = ""
    gEngineTest = False
    gEngineTrack = 0
    gEngineD1 = 0
    gEngineSeconds = 10#
    gEngineOut = ""
    gCpuTracePath = ""
    gCpuTraceTick = 1
    gRd2AudioTest = False
    gRd2AudioId = 0
    gRd2AudioParam = 0
    gRd2AudioDemo = 0
    gRd2AudioIdRemap = 0
    gRd2AudioSeconds = 3#
    gRd2AudioOut = ""
    gRkAudioTest = False
    gRkAudioTrack = 0
    gRkAudioD1 = 0
    gRkAudioSeconds = 10#
    gRkAudioOut = ""
    gCustomLevelPath = ""
    gCustomSelfTest = False
    gCustomSelfTestPath = ""
    gEditorMode = False
    gEditorPath = ""
    gDumpRamPath = ""
    gDumpYmPath = ""
    gDumpRamTick = 0
    gFramesToRun = 0
    gShotPath = ""
    gTracePath = ""
    gCmdMap = 0
    gCmdSubmap = 0
    gDemo = False
    gHelp = False
    gClientWantedW = 0
    gClientWantedH = 0
    gMode = RK_MODE_RD1MAP
    gSpriteTest = False
    gFadeTest = False
    gRD1MapIndex = 0
    gStartLives = 0
    gStartScore = 0
    gGetNameTest = False
    gPlayExplicit = False
    gFastMode = False
    gRd2SelfTest = False
    gRd2Step = 0
    gRd2DumpPath = ""
    gPauseStart = False
    gDumpFbPath = ""
    gDumpMapPath = ""

    gIniPath = RKAppDir() & "RickVB6.ini"

    gGame = CLng(Val(RKIniGet("Game", "1")))
    s = UCase$(RKIniGet("Art", "ST"))
    If s = "PC" Then gArt = RK_ART_PC Else gArt = RK_ART_ST
    gFullscreen = (RKIniGet("Fullscreen", "0") = "1")
    gIntegerScale = (RKIniGet("IntegerScale", "0") = "1")
    gZoom = CLng(Val(RKIniGet("Zoom", "2")))

    Call RKParseArgs

    ' Editor/custom-level selection wins over a later -game argument.
    If gEditorMode Then
        gGame = RK_GAME_RD1
        gMode = RK_MODE_EDITOR
        gSoundEnabled = False
        gArt = RK_ART_ST
        gBehaviour = RK_BEHAVIOUR_ST
    ElseIf Len(gCustomLevelPath) > 0 Then
        gGame = RK_GAME_RD1
        gMode = RK_MODE_RD1PLAY
    End If

    If gGame <> RK_GAME_RD1 And gGame <> RK_GAME_RD2 Then gGame = RK_GAME_RD1
    If gZoom < 1 Then gZoom = 1
    If gZoom > 8 Then gZoom = 8
    If gArt <> RK_ART_PC Then gArt = RK_ART_ST
    If gBehaviour <> RK_BEHAVIOUR_PC Then
        If gBehaviour <> RK_BEHAVIOUR_ST Then gBehaviour = IIf(gArt = RK_ART_PC, RK_BEHAVIOUR_PC, RK_BEHAVIOUR_ST)
    End If
    Call RKLogLine("config: art=" & RKArtName() & " behaviour=" & IIf(gBehaviour = RK_BEHAVIOUR_PC, "PC", "ST"))

    If gGame = RK_GAME_RD2 And gArt = RK_ART_PC Then
        Call RKLogLine("config: PC artwork is not available for Rick Dangerous II; forcing ST")
        gArt = RK_ART_ST
    End If

    If gGame = RK_GAME_RD2 Then
        If gMode <> RK_MODE_TEST Then gMode = RK_MODE_RD2PLAY
    End If
    If gCmdMap > 0 Then gRD1MapIndex = gCmdMap - 1
    If gRD1MapIndex < 0 Then gRD1MapIndex = 0
    If gRD1MapIndex > 3 Then gRD1MapIndex = 3
End Sub

Public Sub RKConfigSave()
    If Len(gIniPath) = 0 Then Exit Sub
    Call WritePrivateProfileStringA("RickVB6", "Game", CStr(gGame), gIniPath)
    If gArt = RK_ART_PC Then
        Call WritePrivateProfileStringA("RickVB6", "Art", "PC", gIniPath)
    Else
        Call WritePrivateProfileStringA("RickVB6", "Art", "ST", gIniPath)
    End If
    Call WritePrivateProfileStringA("RickVB6", "Fullscreen", IIf(gFullscreen, "1", "0"), gIniPath)
    Call WritePrivateProfileStringA("RickVB6", "IntegerScale", IIf(gIntegerScale, "1", "0"), gIniPath)
    Call WritePrivateProfileStringA("RickVB6", "Zoom", CStr(gZoom), gIniPath)
End Sub

Public Function RKAppDir() As String
    Dim sDir As String
    sDir = App.Path
    If Len(sDir) = 0 Then sDir = "."
    If Right$(sDir, 1) <> "\" Then sDir = sDir & "\"
    RKAppDir = sDir
End Function

Public Function RKArtName() As String
    If gArt = RK_ART_PC Then RKArtName = "PC" Else RKArtName = "ST"
End Function

Public Function RKGameName() As String
    If gGame = RK_GAME_RD2 Then RKGameName = "Rick Dangerous II" Else RKGameName = "Rick Dangerous"
End Function

Public Function RKAppCaption() As String
    Dim s As String
    s = "RickVB6 M3 - " & RKGameName()
    If gGame = RK_GAME_RD1 Then s = s & " (" & RKArtName() & ")"
    RKAppCaption = s
End Function

Public Function RKUsage() As String
    RKUsage = "usage: RickVB6 [-game 1|2] [-art st|pc] [-behaviour st|pc] [-fullscreen] [-windowed] " & _
              "[-zoom N] [-client WxH] [-frames N] [-shot FILE] [-dumpfb FILE] " & _
              "[-dumpmap FILE] [-test] [-play] [-title] [-pause] [-lives N] [-score N] [-getname] [-fast] [-spritetest] [-fadetest] [-trace FILE] [-ctrltrace FILE] [-map N] [-submap N] " & _
              "[-demo] [-nosound] [-vol 0-10] [-audiodump FILE] [-ymtest SCRIPT OUT] [-enginetest TRACK D1 SEC OUT] " & _
              "[-customlevel FILE] [-customselftest FILE] [-editor [FILE]] [-rd2audiotest ID D1 DEMO REMAP SEC OUT] [-rd2selftest] [-rd2step N] [-rd2dump FILE]"
End Function

Private Function RKIniGet(ByVal key As String, ByVal dflt As String) As String
    Dim buf As String * 512
    Dim n As Long
    n = GetPrivateProfileStringA("RickVB6", key, dflt, buf, 512, gIniPath)
    If n < 0 Then n = 0
    RKIniGet = Left$(buf, n)
End Function

Private Sub RKParseArgs()
    Dim a() As String
    Dim i As Long
    Dim k As String
    Dim s As String
    Dim pos As Long

    a = RKSplitArgs(Trim$(Command$()))
    i = 0
    Do While i <= UBound(a)
        k = LCase$(a(i))
        Select Case k
        Case "-game"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gGame = CLng(Val(a(i)))
            gShowLauncher = False
        Case "-art"
            i = i + 1
            If i > UBound(a) Then Exit Do
            If LCase$(a(i)) = "pc" Then gArt = RK_ART_PC Else gArt = RK_ART_ST
        Case "-behaviour", "-behavior"
            i = i + 1
            If i > UBound(a) Then Exit Do
            If LCase$(a(i)) = "pc" Then gBehaviour = RK_BEHAVIOUR_PC Else gBehaviour = RK_BEHAVIOUR_ST
        Case "-fullscreen"
            gFullscreen = True
        Case "-windowed"
            gFullscreen = False
        Case "-zoom"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gZoom = CLng(Val(a(i)))
        Case "-client"
            i = i + 1
            If i > UBound(a) Then Exit Do
            s = LCase$(a(i))
            pos = InStr(1, s, "x")
            If pos > 0 Then
                gClientWantedW = CLng(Val(Left$(s, pos - 1)))
                gClientWantedH = CLng(Val(Mid$(s, pos + 1)))
            End If
        Case "-frames"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gFramesToRun = CLng(Val(a(i)))
        Case "-shot"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gShotPath = RKFullPath(a(i))
        Case "-trace"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gTracePath = RKFullPath(a(i))
        Case "-ctrltrace"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCtrlTracePath = RKFullPath(a(i))
        Case "-map"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCmdMap = CLng(Val(a(i)))
        Case "-submap"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCmdSubmap = CLng(Val(a(i)))
        Case "-test"
            gMode = RK_MODE_TEST
        Case "-play"
            If gGame = RK_GAME_RD2 Then
                gMode = RK_MODE_RD2PLAY
            Else
                gMode = RK_MODE_RD1PLAY
            End If
            gFlowMode = False
            gPlayExplicit = True
        Case "-pause"
            gPauseStart = True
        Case "-lives"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gStartLives = CLng(Val(a(i)))
        Case "-score"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gStartScore = CLng(Val(a(i)))
        Case "-getname"
            gGetNameTest = True
        Case "-fast"
            gFastMode = True
        Case "-rd2selftest"
            gRd2SelfTest = True
        Case "-rd2step"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2Step = CLng(Val(a(i)))
        Case "-rd2dump"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2DumpPath = RKFullPath(a(i))
        Case "-customlevel"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCustomLevelPath = RKFullPath(a(i))
            gGame = RK_GAME_RD1
            gShowLauncher = False
            gMode = RK_MODE_RD1PLAY
            gFlowMode = False
            gPlayExplicit = True
            gDemo = False
            gRD1MapIndex = 0
        Case "-customselftest"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCustomSelfTestPath = RKFullPath(a(i))
            gCustomSelfTest = True
            gGame = RK_GAME_RD1
            gShowLauncher = False
            gMode = RK_MODE_EDITOR
            gFlowMode = False
            gDemo = False
        Case "-editor"
            gEditorMode = True
            gGame = RK_GAME_RD1
            gShowLauncher = False
            gMode = RK_MODE_EDITOR
            gSoundEnabled = False
            gFlowMode = False
            gDemo = False
            gEditorPath = RKAppDir() & "data\rd1\custom\custom.rcl"
            If i + 1 <= UBound(a) Then
                If Left$(a(i + 1), 1) <> "-" Then
                    i = i + 1
                    gEditorPath = RKFullPath(a(i))
                End If
            End If
        Case "-title", "-flow"
            gMode = RK_MODE_RD1PLAY
            gFlowMode = True
        Case "-spritetest"
            gSpriteTest = True
        Case "-fadetest"
            gFadeTest = True
        Case "-dumpfb"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gDumpFbPath = RKFullPath(a(i))
        Case "-dumpmap"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gDumpMapPath = RKFullPath(a(i))
        Case "-demo"
            gDemo = True
            gMode = RK_MODE_RD1PLAY
            If Not gPlayExplicit Then gFlowMode = True
        Case "-nosound"
            gSoundEnabled = False
        Case "-vol"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gAudioVolume = CLng(Val(a(i)))
            If gAudioVolume < 0 Then gAudioVolume = 0
            If gAudioVolume > 10 Then gAudioVolume = 10
        Case "-audiodump"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gAudioDumpPath = RKFullPath(a(i))
        Case "-ymtest"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gYmTestScript = RKFullPath(a(i))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gYmTestOut = RKFullPath(a(i))
        Case "-rd2audiotest"
            gRd2AudioTest = True
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioId = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioParam = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioDemo = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioIdRemap = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioSeconds = Val(a(i))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRd2AudioOut = RKFullPath(a(i))
        Case "-rkaudiotest"
            gRkAudioTest = True
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRkAudioTrack = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRkAudioD1 = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRkAudioSeconds = Val(a(i))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gRkAudioOut = RKFullPath(a(i))
        Case "-cputrace"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCpuTracePath = RKFullPath(a(i))
        Case "-cputracetick"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gCpuTraceTick = CLng(Val(a(i)))
        Case "-dumpram"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gDumpRamPath = RKFullPath(a(i))
        Case "-dumpym"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gDumpYmPath = RKFullPath(a(i))
        Case "-dumptick"
            i = i + 1
            If i > UBound(a) Then Exit Do
            gDumpRamTick = CLng(Val(a(i)))
        Case "-enginetest"
            gEngineTest = True
            i = i + 1
            If i > UBound(a) Then Exit Do
            gEngineTrack = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gEngineD1 = CLng(Val(a(i)))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gEngineSeconds = Val(a(i))
            i = i + 1
            If i > UBound(a) Then Exit Do
            gEngineOut = RKFullPath(a(i))
        Case "-help", "-h", "-?"
            gHelp = True
        Case Else
            If Len(a(i)) > 0 Then Call RKLogLine("args: unknown option '" & a(i) & "'")
        End Select
        i = i + 1
    Loop

    If gHelp Then
        Call RKLogLine(RKUsage())
        gQuit = True
    End If
End Sub

Private Function RKFullPath(ByVal p As String) As String
    If Len(p) = 0 Then Exit Function
    If Mid$(p, 2, 1) = ":" Then
        RKFullPath = p
    ElseIf Left$(p, 2) = "\\" Then
        RKFullPath = p
    Else
        RKFullPath = RKAppDir() & p
    End If
End Function

Private Function RKSplitArgs(ByVal s As String) As String()
    Dim out() As String
    Dim n As Long
    Dim i As Long
    Dim c As String
    Dim cur As String
    Dim inQ As Boolean

    ReDim out(0 To 0)
    n = 0
    cur = ""
    inQ = False
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c = """" Then
            inQ = Not inQ
        ElseIf (c = " " Or c = vbTab) And Not inQ Then
            If Len(cur) > 0 Then
                If n > 0 Then ReDim Preserve out(0 To n)
                out(n) = cur
                n = n + 1
                cur = ""
            End If
        Else
            cur = cur & c
        End If
    Next i
    If Len(cur) > 0 Then
        If n > 0 Then ReDim Preserve out(0 To n)
        out(n) = cur
        n = n + 1
    End If
    If n = 0 Then
        out(0) = ""
    Else
        ReDim Preserve out(0 To n - 1)
    End If
    RKSplitArgs = out
End Function
