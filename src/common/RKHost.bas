Attribute VB_Name = "RKHost"
Option Explicit

' ---------------------------------------------------------------------------
' Window geometry: client size, centred letterbox destination, fullscreen.
' No subclassing: everything here runs from form events and Win32 calls.
' ---------------------------------------------------------------------------

Public gHwnd As Long
Public gClientW As Long
Public gClientH As Long
Public gDestRect As RK_RECT

Private gFormRef As Form
Private gSavedRect As RK_RECT
Private gSavedState As Long
Private gSavedStyle As Long
Private gAttached As Boolean

Public Sub RKHostAttach(f As Form)
    Set gFormRef = f
    gHwnd = f.hWnd
    gAttached = True
    f.Caption = RKAppCaption()
    Call SetForegroundWindow(gHwnd)
    Call SetFocus(gHwnd)
    Call RKHostOnResize(f)

    If gFullscreen Then
        gFullscreen = False
        Call RKHostEnterFullscreen
    Else
        Call RKHostApplyWindowed
    End If

    Call RKHostOnResize(f)
    Call RKHostCalcDest
    Call RKLogLine("video: client=" & CStr(gClientW) & "x" & CStr(gClientH) & _
                   " dest=" & CStr(gDestRect.Left) & "," & CStr(gDestRect.Top) & _
                   "," & CStr(gDestRect.Right - gDestRect.Left) & "x" & _
                   CStr(gDestRect.Bottom - gDestRect.Top))
End Sub

Public Sub RKHostApplyWindowed()
    If gClientWantedW > 0 And gClientWantedH > 0 Then
        Call RKHostSetClientSize(gClientWantedW, gClientWantedH)
    Else
        Call RKHostSetClientSize(RK_FB_W * gZoom, RK_FB_H * gZoom)
    End If
    Call RKHostCenter
End Sub

Public Sub RKHostOnResize(f As Form)
    Dim cr As RK_RECT
    If Not gAttached Then Exit Sub
    Call GetClientRect(f.hWnd, cr)
    gClientW = cr.Right - cr.Left
    gClientH = cr.Bottom - cr.Top
    If gClientW < 0 Then gClientW = 0
    If gClientH < 0 Then gClientH = 0
End Sub

Public Sub RKHostCalcDest()
    Dim cw As Long, ch As Long
    Dim w As Long, h As Long
    Dim sc As Double

    gDestRect.Left = 0
    gDestRect.Top = 0
    gDestRect.Right = 0
    gDestRect.Bottom = 0

    If gClientW <= 0 Or gClientH <= 0 Then Exit Sub
    cw = gClientW
    ch = gClientH

    sc = cw / CDbl(RK_FB_W)
    If ch / CDbl(RK_FB_H) < sc Then sc = ch / CDbl(RK_FB_H)
    If gIntegerScale Then
        If sc >= 1# Then sc = Int(sc)
    End If
    If sc <= 0# Then Exit Sub

    w = CLng(RK_FB_W * sc)
    h = CLng(RK_FB_H * sc)
    If w < 1 Or h < 1 Then Exit Sub
    If w > cw Then w = cw
    If h > ch Then h = ch

    gDestRect.Left = (cw - w) \ 2
    gDestRect.Top = (ch - h) \ 2
    gDestRect.Right = gDestRect.Left + w
    gDestRect.Bottom = gDestRect.Top + h
End Sub

Public Sub RKHostSetClientSize(ByVal w As Long, ByVal h As Long)
    Dim wr As RK_RECT
    Dim cr As RK_RECT
    Dim bw As Long, bh As Long

    If gHwnd = 0 Then Exit Sub
    If w < 1 Then w = 1
    If h < 1 Then h = 1
    Call GetWindowRect(gHwnd, wr)
    Call GetClientRect(gHwnd, cr)
    bw = (wr.Right - wr.Left) - (cr.Right - cr.Left)
    bh = (wr.Bottom - wr.Top) - (cr.Bottom - cr.Top)
    Call SetWindowPos(gHwnd, 0&, 0&, 0&, w + bw, h + bh, SWP_NOMOVE Or SWP_NOZORDER)
    gClientW = w
    gClientH = h
End Sub

Public Sub RKHostCenter()
    Dim mi As RK_MONITORINFO
    Dim wr As RK_RECT
    Dim cr As RK_RECT
    Dim ww As Long, wh As Long
    Dim x As Long, y As Long
    Dim hMon As Long

    If gHwnd = 0 Then Exit Sub
    Call GetWindowRect(gHwnd, wr)
    ww = wr.Right - wr.Left
    wh = wr.Bottom - wr.Top

    mi.cbSize = Len(mi)
    hMon = MonitorFromWindow(gHwnd, MONITOR_DEFAULTTONEAREST)
    If hMon <> 0 Then
        Call GetMonitorInfoA(hMon, mi)
    Else
        mi.rcWork.Left = 0
        mi.rcWork.Top = 0
        mi.rcWork.Right = GetSystemMetrics(SM_CXSCREEN)
        mi.rcWork.Bottom = GetSystemMetrics(SM_CYSCREEN)
    End If

    x = mi.rcWork.Left + ((mi.rcWork.Right - mi.rcWork.Left) - ww) \ 2
    y = mi.rcWork.Top + ((mi.rcWork.Bottom - mi.rcWork.Top) - wh) \ 2
    If x < mi.rcWork.Left Then x = mi.rcWork.Left
    If y < mi.rcWork.Top Then y = mi.rcWork.Top
    Call SetWindowPos(gHwnd, 0&, x, y, 0&, 0&, SWP_NOSIZE Or SWP_NOZORDER)
    Call GetClientRect(gHwnd, cr)
    gClientW = cr.Right - cr.Left
    gClientH = cr.Bottom - cr.Top
End Sub

Public Sub RKHostToggleFullscreen()
    If gFullscreen Then
        Call RKHostExitFullscreen
    Else
        Call RKHostEnterFullscreen
    End If
End Sub

Public Sub RKHostEnterFullscreen()
    Dim mi As RK_MONITORINFO
    Dim hMon As Long

    If gHwnd = 0 Or gFormRef Is Nothing Then Exit Sub
    If gFullscreen Then Exit Sub

    Call GetWindowRect(gHwnd, gSavedRect)
    gSavedState = gFormRef.WindowState
    gSavedStyle = GetWindowLongA(gHwnd, GWL_STYLE)

    mi.cbSize = Len(mi)
    hMon = MonitorFromWindow(gHwnd, MONITOR_DEFAULTTONEAREST)
    If hMon <> 0 Then
        Call GetMonitorInfoA(hMon, mi)
    Else
        mi.rcMonitor.Left = 0
        mi.rcMonitor.Top = 0
        mi.rcMonitor.Right = GetSystemMetrics(SM_CXSCREEN)
        mi.rcMonitor.Bottom = GetSystemMetrics(SM_CYSCREEN)
    End If

    gFormRef.WindowState = 0
    Call SetWindowLongA(gHwnd, GWL_STYLE, (gSavedStyle And Not (WS_CAPTION Or WS_THICKFRAME Or WS_MINIMIZEBOX Or WS_MAXIMIZEBOX Or WS_SYSMENU)) Or WS_POPUP)
    Call SetWindowPos(gHwnd, HWND_TOP, mi.rcMonitor.Left, mi.rcMonitor.Top, _
                      mi.rcMonitor.Right - mi.rcMonitor.Left, _
                      mi.rcMonitor.Bottom - mi.rcMonitor.Top, SWP_FRAMECHANGED Or SWP_SHOWWINDOW)
    gFullscreen = True
    Call RKHostOnResize(gFormRef)
    Call InvalidateRect(gHwnd, 0&, 0)
    Call RKLogLine("video: fullscreen " & gClientW & "x" & gClientH & " style=" & CStr(gSavedStyle And &HFFFF&))
End Sub

Public Sub RKHostExitFullscreen()
    If gHwnd = 0 Or gFormRef Is Nothing Then Exit Sub
    If Not gFullscreen Then Exit Sub

    Call SetWindowLongA(gHwnd, GWL_STYLE, gSavedStyle)
    Call SetWindowPos(gHwnd, HWND_TOP, gSavedRect.Left, gSavedRect.Top, _
                      gSavedRect.Right - gSavedRect.Left, _
                      gSavedRect.Bottom - gSavedRect.Top, SWP_FRAMECHANGED Or SWP_SHOWWINDOW)
    If gSavedState = 2 Then gFormRef.WindowState = 2
    gFullscreen = False
    Call RKHostOnResize(gFormRef)
    Call InvalidateRect(gHwnd, 0&, 0)
    Call RKLogLine("video: windowed " & gClientW & "x" & gClientH)
End Sub

Public Sub RKHostZoom(ByVal n As Long)
    If n < 1 Then n = 1
    If n > 8 Then n = 8
    If gFullscreen Then Call RKHostExitFullscreen
    gZoom = n
    Call RKHostSetClientSize(RK_FB_W * n, RK_FB_H * n)
    Call RKHostCenter
    Call InvalidateRect(gHwnd, 0&, 0)
    Call RKLogLine("video: zoom " & CStr(n))
End Sub
