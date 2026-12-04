Attribute VB_Name = "RKVideo"
Option Explicit

' ---------------------------------------------------------------------------
' 320x200 indexed framebuffer, palette expansion, letterboxed GDI presentation.
' ---------------------------------------------------------------------------

Public gFb() As Byte
Public gPal() As Long

Private gBaseR(0 To 31) As Long
Private gBaseG(0 To 31) As Long
Private gBaseB(0 To 31) As Long
Private gPalCount As Long
Private gGamma As Long
Private gFadeStep As Long
Private gFadeInG(0 To 7) As Long
Private gFadeOutG(0 To 7) As Long
Private gBi As RK_BITMAPINFO
Private gReady As Boolean

Public Sub RKVideoInit()
    ReDim gFb(0 To RK_FB_W * RK_FB_H - 1)
    ReDim gPal(0 To 31)

    With gBi.bmiHeader
        .biSize = Len(gBi.bmiHeader)
        .biWidth = RK_FB_W
        .biHeight = -RK_FB_H
        .biPlanes = 1
        .biBitCount = 8
        .biCompression = BI_RGB
        .biSizeImage = RK_FB_W * RK_FB_H
        .biClrUsed = 32
        .biClrImportant = 32
    End With

    ' Exact gamma values from xrick fb.c (C double arithmetic, U8 truncation).
    gFadeInG(0) = 56: gFadeInG(1) = 141: gFadeInG(2) = 183: gFadeInG(3) = 209
    gFadeInG(4) = 226: gFadeInG(5) = 238: gFadeInG(6) = 247: gFadeInG(7) = 254
    gFadeOutG(0) = 255: gFadeOutG(1) = 191: gFadeOutG(2) = 153: gFadeOutG(3) = 127
    gFadeOutG(4) = 109: gFadeOutG(5) = 95: gFadeOutG(6) = 85: gFadeOutG(7) = 76

    gPalCount = 32
    Call RKVideoTestPalette
    Call RKVideoClear(0)
    gReady = True
End Sub

Public Sub RKVideoTestPalette()
    Dim i As Long
    Dim r As Long, g As Long, b As Long

    For i = 0 To 31
        r = 40 + ((i And 3) * 55)
        g = 40 + (((i \ 4) And 3) * 55)
        b = 40 + (((i \ 16) And 1) * 160)

        If r > 255 Then r = 255
        If g > 255 Then g = 255
        If b > 255 Then b = 255
        gBaseR(i) = r
        gBaseG(i) = g
        gBaseB(i) = b
    Next i
    gPalCount = 32
    gFadeStep = 0
    Call RKVideoApplyGamma(255)
End Sub

' Replace the base palette (0..count-1) and re-apply the current gamma.
Public Sub RKVideoSetBasePalette(ByRef r() As Long, ByRef g() As Long, ByRef b() As Long, ByVal count As Long)
    Dim i As Long

    If count > 32 Then count = 32
    For i = 0 To count - 1
        gBaseR(i) = r(i)
        gBaseG(i) = g(i)
        gBaseB(i) = b(i)
    Next i
    gPalCount = count
    gFadeStep = 0
    Call RKVideoApplyGamma(255)
End Sub

' Palette from xrick/src/rd1/fb.c, GFXST (32 entries: 16 base + 16 highlight).
Public Sub RKVideoSetSTPalette()
    Dim rr As Variant, gg As Variant, bb As Variant
    Dim i As Long

    rr = Array(0, 216, 176, 248, 32, 0, 0, 32, 72, 72, 144, 216, 72, 104, 144, 176, _
               80, 224, 200, 248, 104, 80, 80, 104, 128, 128, 176, 224, 128, 152, 176, 200)
    gg = Array(0, 0, 108, 144, 36, 72, 108, 72, 108, 36, 72, 108, 72, 108, 144, 180, _
               84, 84, 156, 180, 108, 132, 156, 132, 156, 108, 132, 156, 132, 156, 180, 204)
    bb = Array(0, 0, 104, 104, 32, 176, 216, 0, 32, 0, 0, 0, 72, 104, 144, 176, _
               80, 80, 152, 152, 104, 200, 224, 80, 104, 80, 80, 80, 128, 152, 176, 200)

    For i = 0 To 31
        gBaseR(i) = CLng(rr(i))
        gBaseG(i) = CLng(gg(i))
        gBaseB(i) = CLng(bb(i))
    Next i
    gPalCount = 32
    gFadeStep = 0
    Call RKVideoApplyGamma(255)
End Sub

' Palette from xrick/src/rd1/fb.c, GFXPC (8 CGA colours: 4 base + 4 highlight).
Public Sub RKVideoSetPCPalette()
    Dim rr As Variant, gg As Variant, bb As Variant
    Dim i As Long

    rr = Array(0, 80, 240, 240, 0, 80, 240, 240)
    gg = Array(0, 248, 80, 248, 0, 248, 80, 248)
    bb = Array(0, 80, 80, 80, 0, 248, 248, 248)

    For i = 0 To 7
        gBaseR(i) = CLng(rr(i))
        gBaseG(i) = CLng(gg(i))
        gBaseB(i) = CLng(bb(i))
    Next i
    gPalCount = 8
    gFadeStep = 0
    Call RKVideoApplyGamma(255)
End Sub

Public Sub RKVideoApplyGamma(ByVal gamma As Long)
    Dim i As Long
    Dim r As Long, g As Long, b As Long

    If gamma < 0 Then gamma = 0
    If gamma > 255 Then gamma = 255
    gGamma = gamma
    For i = 0 To 31
        If i < gPalCount Then
            r = (gBaseR(i) * gamma) \ 255
            g = (gBaseG(i) * gamma) \ 255
            b = (gBaseB(i) * gamma) \ 255
            ' Palette entry / RGBQUAD is B,G,R,0 (little-endian 0x00RRGGBB)
            gPal(i) = b + g * 256& + r * 65536
        Else
            gPal(i) = 0
        End If
        gBi.bmiColors(i) = gPal(i)
    Next i
End Sub

Public Function RKVideoGamma() As Long
    RKVideoGamma = gGamma
End Function

Public Function RKVideoFadeIn() As Boolean
    Dim gamma As Long
    If gFadeStep < 8 Then
        gamma = gFadeInG(gFadeStep)
        gFadeStep = gFadeStep + 1
        Call RKVideoApplyGamma(gamma)
        RKVideoFadeIn = False
    Else
        gFadeStep = 0
        Call RKVideoApplyGamma(255)
        RKVideoFadeIn = True
    End If
End Function

Public Function RKVideoFadeOut() As Boolean
    Dim gamma As Long
    If gFadeStep < 8 Then
        gamma = gFadeOutG(gFadeStep)
        gFadeStep = gFadeStep + 1
        Call RKVideoApplyGamma(gamma)
        RKVideoFadeOut = False
    Else
        gFadeStep = 0
        Call RKVideoApplyGamma(0)
        RKVideoFadeOut = True
    End If
End Function

Public Sub RKVideoSetVisible(ByVal vis As Boolean)
    If vis Then
        Call RKVideoApplyGamma(255)
    Else
        Call RKVideoApplyGamma(0)
    End If
End Sub

Public Sub RKVideoClear(ByVal idx As Long)
    Call RtlFillMemory(ByVal VarPtr(gFb(0)), RK_FB_W * RK_FB_H, idx And &HFF&)
End Sub

Public Sub RKVideoSetPixel(ByVal x As Long, ByVal y As Long, ByVal idx As Long)
    If x < 0 Or y < 0 Or x >= RK_FB_W Or y >= RK_FB_H Then Exit Sub
    gFb(y * RK_FB_W + x) = idx
End Sub

Public Sub RKVideoFillRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal idx As Long)
    Dim x0 As Long, y0 As Long, x1 As Long, y1 As Long
    Dim yy As Long, xx As Long, base As Long

    If w <= 0 Or h <= 0 Then Exit Sub
    x0 = x
    y0 = y
    x1 = x + w - 1
    y1 = y + h - 1
    If x0 < 0 Then x0 = 0
    If y0 < 0 Then y0 = 0
    If x1 > RK_FB_W - 1 Then x1 = RK_FB_W - 1
    If y1 > RK_FB_H - 1 Then y1 = RK_FB_H - 1
    If x0 > x1 Or y0 > y1 Then Exit Sub

    For yy = y0 To y1
        base = yy * RK_FB_W
        For xx = x0 To x1
            gFb(base + xx) = idx
        Next xx
    Next yy
End Sub

Public Sub RKVideoHLine(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal idx As Long)
    Call RKVideoFillRect(x, y, w, 1, idx)
End Sub

Public Sub RKVideoVLine(ByVal x As Long, ByVal y As Long, ByVal h As Long, ByVal idx As Long)
    Call RKVideoFillRect(x, y, 1, h, idx)
End Sub

Public Sub RKVideoFrameRect(ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal idx As Long)
    If w <= 0 Or h <= 0 Then Exit Sub
    Call RKVideoHLine(x, y, w, idx)
    Call RKVideoHLine(x, y + h - 1, w, idx)
    Call RKVideoVLine(x, y, h, idx)
    Call RKVideoVLine(x + w - 1, y, h, idx)
End Sub

Public Sub RKVideoPresent()
    Dim hdc As Long
    Dim w As Long, h As Long

    If Not gReady Then Exit Sub
    If gHwnd = 0 Then Exit Sub
    Call RKHostCalcDest
    w = gDestRect.Right - gDestRect.Left
    h = gDestRect.Bottom - gDestRect.Top
    If w < 1 Or h < 1 Then Exit Sub

    hdc = GetDC(gHwnd)
    If hdc = 0 Then Exit Sub
    If w < RK_FB_W Then
        Call SetStretchBltMode(hdc, HALFTONE)
    Else
        Call SetStretchBltMode(hdc, COLORONCOLOR)
    End If
    Call StretchDIBits(hdc, gDestRect.Left, gDestRect.Top, w, h, 0&, 0&, RK_FB_W, RK_FB_H, gFb(0), gBi, DIB_RGB_COLORS, SRCCOPY)
    If w < RK_FB_W Then Call SetBrushOrgEx(hdc, 0&, 0&, 0&)
    Call ReleaseDC(gHwnd, hdc)
End Sub

Public Sub RKVideoSaveBMP(ByVal path As String)
    Dim f As Integer
    Dim hdr(0 To 53) As Byte
    Dim row() As Byte
    Dim y As Long
    Dim x As Long
    Dim base As Long
    Dim v As Long

    If Not gReady Then Exit Sub
    ReDim row(0 To RK_FB_W * 4 - 1)

    hdr(0) = &H42
    hdr(1) = &H4D
    Call PutLE32(hdr, 2, 54 + RK_FB_W * RK_FB_H * 4)
    Call PutLE32(hdr, 10, 54)
    Call PutLE32(hdr, 14, 40)
    Call PutLE32(hdr, 18, RK_FB_W)
    Call PutLE32(hdr, 22, RK_FB_H)
    hdr(26) = 1
    hdr(27) = 0
    hdr(28) = 32
    hdr(29) = 0
    Call PutLE32(hdr, 34, RK_FB_W * RK_FB_H * 4)

    On Error GoTo fail
    f = FreeFile
    Open path For Binary As #f
    Put #f, , hdr
    For y = RK_FB_H - 1 To 0 Step -1
        base = y * RK_FB_W
        For x = 0 To RK_FB_W - 1
            v = gPal(gFb(base + x))
            row(x * 4) = v And &HFF&
            row(x * 4 + 1) = (v \ &H100&) And &HFF&
            row(x * 4 + 2) = (v \ &H10000) And &HFF&
            row(x * 4 + 3) = 0
        Next x
        Put #f, , row
    Next y
    Close #f
    Call RKLogLine("video: wrote " & path)
    Exit Sub

fail:
    On Error Resume Next
    Close #f
    Call RKLogLine("video: BMP write failed (" & Err.Number & ") " & path)
End Sub

Private Sub PutLE32(ByRef b() As Byte, ByVal Off As Long, ByVal v As Long)
    b(Off) = v And &HFF&
    b(Off + 1) = (v \ &H100&) And &HFF&
    b(Off + 2) = (v \ &H10000) And &HFF&
    b(Off + 3) = (v \ &H1000000) And &HFF&
End Sub
