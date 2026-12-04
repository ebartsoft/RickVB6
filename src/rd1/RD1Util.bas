Attribute VB_Name = "RD1Util"
Option Explicit

' ---------------------------------------------------------------------------
' RD1 collision / environment probes (ST semantics; PC branches where they
' genuinely differ). Ported from util.c.
' ---------------------------------------------------------------------------

Private gOffgrid(0 To 143) As Long
Private gUtilReady As Boolean

Public Sub RD1UtilInit()
    Dim v As Variant
    Dim i As Long

    gPixDiv(0) = 16384
    For i = 1 To 7
        gPixDiv(i) = gPixDiv(i - 1) \ 4
    Next i

    v = Array( _
        &H54, &H48, &H43, &H0, &H1, &H60, &H4, &HD0, &HA, &HE, &H38, &H3C, _
        &HC4, &H0, &H4, &H0, &H0, &H7, &H58, &H33, &HFC, &H7, &H66, &H60, _
        &H4, &HA7, &H52, &HC4, &H0, &H4, &H0, &H5, &HF4, &HFF, &H0, &H4, _
        &H52, &H8, &H39, &H14, &H66, &H50, &H20, &H13, &HFC, &H56, &H13, &HFC, _
        &HB, &H66, &H0, &H2, &H88, &H39, &H4, &HBF, &H14, &HE7, &HC0, &H0, _
        &H39, &H0, &H4, &HF9, &H0, &H4, &H39, &H0, &H4, &H1C, &H60, &H56, _
        &H52, &H42, &H39, &H17, &H33, &HC4, &HB, &H72, &H1, &H39, &H0, &H4, _
        &H4, &HBF, &H14, &H4, &HA7, &H9A, &HDF, &H0, &H3, &HE7, &HC0, &H0, _
        &HB9, &H0, &H0, &H44, &H0, &H7, &H1C, &H6, &H44, &H1, &H33, &HC4, _
        &H0, &H0, &H1, &H4, &HB3, &H2C, &H4, &HA8, &H2, &HC4, &H0, &H4, _
        &H39, &H0, &H4, &H0, &H0, &H2, &H12, &H6, &H42, &H0, &H0, &H4, _
        &H2, &H8, &HF9, &H4, &HD0, &HA, &H39, &H0, &H4, &H0, &H0, &H4)

    For i = 0 To 143
        gOffgrid(i) = CLng(v(i))
    Next i
    gUtilReady = True
End Sub

Public Function RD1EnvTile(ByVal row As Long, ByVal col As Long) As Long
    If col < &H20 Then
        If row < 0 Or row > &H2B Then
            RD1EnvTile = 0
        Else
            RD1EnvTile = gMapMap(row * 32 + col)
        End If
    ElseIf col >= &H1FFF And col <= &H2001 And row >= 0 And row < 48 Then
        RD1EnvTile = gOffgrid(row * 3 + (col - &H1FFF))
    Else
        RD1EnvTile = 0
    End If
End Function

Public Sub RD1EnvTest(ByVal x As Long, ByVal y As Long, ByVal crawl As Boolean, _
                      ByRef env0 As Long, ByRef env1 As Long)
    Dim i As Long, xx As Long

    If Not gUtilReady Then Call RD1UtilInit
    x = x And &HFFFF&
    y = y And &HFFFF&

    gEnts(ENT_ENTSNUM).x = x
    gEnts(ENT_ENTSNUM).y = y

    i = 1
    If Not crawl Then i = i + 1
    If (y And 4) <> 0 Then i = i + 1

    x = (x + 4) And &HFFFF&
    xx = x And &HFF
    x = x \ 8
    y = y \ 8

    env0 = 0
    env1 = 0

    If (xx And 7) <> 0 Then
        If crawl Then
            env0 = env0 Or (gMapEflg(RD1EnvTile(y, x)) And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP))
            env0 = env0 Or (gMapEflg(RD1EnvTile(y, x + 1)) And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP))
            env0 = env0 Or (gMapEflg(RD1EnvTile(y, x + 2)) And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP))
            y = y + 1
        End If
        Do
            env1 = env1 Or (gMapEflg(RD1EnvTile(y, x)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_01))
            env1 = env1 Or (gMapEflg(RD1EnvTile(y, x + 1)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_CLIMB Or MAP_EFLG_01))
            env1 = env1 Or (gMapEflg(RD1EnvTile(y, x + 2)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_01))
            y = y + 1
            i = i - 1
        Loop While i > 0

        env1 = env1 Or (gMapEflg(RD1EnvTile(y, x)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_01))
        env1 = env1 Or gMapEflg(RD1EnvTile(y, x + 1))
        env1 = env1 Or (gMapEflg(RD1EnvTile(y, x + 2)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_01))
    Else
        If crawl Then
            env0 = env0 Or (gMapEflg(RD1EnvTile(y, x)) And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP))
            env0 = env0 Or (gMapEflg(RD1EnvTile(y, x + 1)) And (MAP_EFLG_VERT Or MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_WAYUP))
            y = y + 1
        End If
        Do
            env1 = env1 Or (gMapEflg(RD1EnvTile(y, x)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_CLIMB Or MAP_EFLG_01))
            env1 = env1 Or (gMapEflg(RD1EnvTile(y, x + 1)) And (MAP_EFLG_SOLID Or MAP_EFLG_SPAD Or MAP_EFLG_FGND Or MAP_EFLG_LETHAL Or MAP_EFLG_CLIMB Or MAP_EFLG_01))
            y = y + 1
            i = i - 1
        Loop While i > 0

        env1 = env1 Or gMapEflg(RD1EnvTile(y, x))
        env1 = env1 Or gMapEflg(RD1EnvTile(y, x + 1))
    End If

    If (env1 And MAP_EFLG_LETHAL) = 0 And gEnts(0).n <> 0 And RD1BoxTest(ENT_ENTSNUM, 0) Then
        env1 = env1 Or MAP_EFLG_SOLID
    End If
    If gEnvInvicible Then env1 = env1 And Not MAP_EFLG_LETHAL
End Sub

Public Function RD1FBoxTest(ByVal e As Long, ByVal x As Long, ByVal y As Long) As Boolean
    If gBehaviour = RK_BEHAVIOUR_PC Then
        If gEnts(e).x >= x Or gEnts(e).x + gEnts(e).w < x Or _
           gEnts(e).y > y Or gEnts(e).y + gEnts(e).h < y Then
            RD1FBoxTest = False
        Else
            RD1FBoxTest = True
        End If
    Else
        If gEnts(e).x > x Or gEnts(e).x + gEnts(e).w - 1 < x Or _
           gEnts(e).y > y Or gEnts(e).y + gEnts(e).h - 1 < y Then
            RD1FBoxTest = False
        Else
            RD1FBoxTest = True
        End If
    End If
End Function

Public Function RD1BoxTest(ByVal e1 As Long, ByVal e2 As Long) As Boolean
    If e1 = E_RICK_NO Then
        RD1BoxTest = RD1RickBoxTest(e2)
        Exit Function
    End If

    If gEnts(e1).x + &H11 < gEnts(e2).x Or _
       gEnts(e1).x + &H5 > gEnts(e2).x + gEnts(e2).w Or _
       gEnts(e1).y + &H14 < gEnts(e2).y Or _
       gEnts(e1).y > gEnts(e2).y + gEnts(e2).h - 1 Then
        RD1BoxTest = False
    Else
        RD1BoxTest = True
    End If
End Function

Public Function RD1TrigBox(ByVal e As Long, ByVal x As Long, ByVal y As Long) As Boolean
    Dim xmax As Long, ymax As Long
    Dim ed As Long

    ed = gEnts(e).n And &H7F
    xmax = gEnts(e).trigX + (gEntData(ed).trigW * 8)
    ymax = gEnts(e).trigY + (gEntData(ed).trigH * 8)

    If gBehaviour = RK_BEHAVIOUR_PC Then
        If xmax > &HFF Then xmax = &HFF
        If x <= gEnts(e).trigX Or x > xmax Or y <= gEnts(e).trigY Or y > ymax Then
            RD1TrigBox = False
        Else
            RD1TrigBox = True
        End If
    Else
        If x < gEnts(e).trigX Or x > xmax Or y < gEnts(e).trigY Or y > ymax Then
            RD1TrigBox = False
        Else
            RD1TrigBox = True
        End If
    End If
End Function

Public Function RD1ThemTest(ByVal e As Long) As Boolean
    Dim i As Long
    If (gEnts(0).n And ENT_LETHAL) <> 0 And RD1BoxTest(e, 0) Then
        RD1ThemTest = True
        Exit Function
    End If
    For i = 4 To 8
        If (gEnts(i).n And ENT_LETHAL) <> 0 And RD1BoxTest(e, i) Then
            RD1ThemTest = True
            Exit Function
        End If
    Next i
    RD1ThemTest = False
End Function
