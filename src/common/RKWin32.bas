Attribute VB_Name = "RKWin32"
Option Explicit

' ---------------------------------------------------------------------------
' Win32 API surface used by RickVB6.
' Pure VB6 + system DLLs only (kernel32, user32, gdi32, winmm).
' ---------------------------------------------------------------------------

Public Const RK_FB_W As Long = 320
Public Const RK_FB_H As Long = 200

' --- window messages / flags ---
Public Const WM_PAINT As Long = &HF
Public Const WM_ERASEBKGND As Long = &H14
Public Const WM_CLOSE As Long = &H10
Public Const WM_QUIT As Long = &H12
Public Const WM_KEYDOWN As Long = &H100
Public Const WM_KEYUP As Long = &H101
Public Const WM_SYSKEYDOWN As Long = &H104
Public Const WM_SYSKEYUP As Long = &H105
Public Const WM_ACTIVATEAPP As Long = &H1C
Public Const WM_KILLFOCUS As Long = &H8
Public Const WM_DISPLAYCHANGE As Long = &H7E

Public Const PM_REMOVE As Long = &H1

Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOZORDER As Long = &H4
Public Const SWP_SHOWWINDOW As Long = &H40
Public Const SWP_FRAMECHANGED As Long = &H20
Public Const GWL_STYLE As Long = -16
Public Const GWL_EXSTYLE As Long = -20
Public Const WS_CAPTION As Long = &HC00000
Public Const WS_THICKFRAME As Long = &H40000
Public Const WS_MINIMIZEBOX As Long = &H20000
Public Const WS_MAXIMIZEBOX As Long = &H10000
Public Const WS_SYSMENU As Long = &H80000
Public Const WS_POPUP As Long = &H80000000
Public Const HWND_TOP As Long = 0

Public Const MONITOR_DEFAULTTONEAREST As Long = 2
Public Const SM_CXSCREEN As Long = 0
Public Const SM_CYSCREEN As Long = 1

Public Const DIB_RGB_COLORS As Long = 0
Public Const SRCCOPY As Long = &HCC0020
Public Const BI_RGB As Long = 0
Public Const COLORONCOLOR As Long = 3
Public Const HALFTONE As Long = 4

' --- virtual keys ---
Public Const VK_LEFT As Long = &H25
Public Const VK_UP As Long = &H26
Public Const VK_RIGHT As Long = &H27
Public Const VK_DOWN As Long = &H28
Public Const VK_CONTROL As Long = &H11
Public Const VK_SPACE As Long = &H20
Public Const VK_ESCAPE As Long = &H1B
Public Const VK_P As Long = &H50
Public Const VK_F1 As Long = &H70
Public Const VK_F2 As Long = &H71
Public Const VK_F3 As Long = &H72
Public Const VK_F4 As Long = &H73
Public Const VK_F5 As Long = &H74
Public Const VK_F6 As Long = &H75
Public Const VK_F12 As Long = &H7B

' --- types ---
Public Type RK_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Public Type RK_POINT
    X As Long
    Y As Long
End Type

Public Type RK_MONITORINFO
    cbSize As Long
    rcMonitor As RK_RECT
    rcWork As RK_RECT
    dwFlags As Long
End Type

Public Type RK_BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Public Type RK_BITMAPINFO
    bmiHeader As RK_BITMAPINFOHEADER
    bmiColors(0 To 31) As Long
End Type

Public Type RK_MSG
    hwnd As Long
    message As Long
    wParam As Long
    lParam As Long
    time As Long
    pt As RK_POINT
End Type

Public Type RK_LARGE_INTEGER
    LowPart As Long
    HighPart As Long
End Type

' --- window / message API ---
Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RK_RECT) As Long
Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, ByRef lpRect As RK_RECT) As Long
Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal X As Long, ByVal Y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Public Declare Function GetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
Public Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Public Declare Function SetWindowTextA Lib "user32" (ByVal hWnd As Long, ByVal lpString As String) As Long
Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function SetFocus Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Public Declare Function MonitorFromWindow Lib "user32" (ByVal hWnd As Long, ByVal dwFlags As Long) As Long
Public Declare Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As RK_MONITORINFO) As Long
Public Declare Function InvalidateRect Lib "user32" (ByVal hWnd As Long, ByVal lpRect As Long, ByVal bErase As Long) As Long
Public Declare Function PeekMessageA Lib "user32" (ByRef lpMsg As RK_MSG, ByVal hWnd As Long, ByVal wMsgFilterMin As Long, ByVal wMsgFilterMax As Long, ByVal wRemoveMsg As Long) As Long
Public Declare Function TranslateMessage Lib "user32" (ByRef lpMsg As RK_MSG) As Long
Public Declare Function DispatchMessageA Lib "user32" (ByRef lpMsg As RK_MSG) As Long
Public Declare Function PostQuitMessage Lib "user32" (ByVal nExitCode As Long) As Long
Public Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer

' --- GDI ---
Public Declare Function GetDC Lib "user32" (ByVal hWnd As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hWnd As Long, ByVal hdc As Long) As Long
Public Declare Function SetStretchBltMode Lib "gdi32" (ByVal hdc As Long, ByVal mode As Long) As Long
Public Declare Function SetBrushOrgEx Lib "gdi32" (ByVal hdc As Long, ByVal x As Long, ByVal y As Long, ByVal lppt As Long) As Long
Public Declare Function StretchDIBits Lib "gdi32" (ByVal hdc As Long, ByVal xDest As Long, ByVal yDest As Long, ByVal dxDest As Long, ByVal dyDest As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal dxSrc As Long, ByVal dySrc As Long, ByRef lpBits As Any, ByRef lpBitsInfo As RK_BITMAPINFO, ByVal wUsage As Long, ByVal dwRop As Long) As Long

' --- system / timing ---
Public Declare Function SetProcessDPIAware Lib "user32" () As Long
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Public Declare Function timeGetTime Lib "winmm" () As Long
Public Declare Function timeBeginPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Public Declare Function timeEndPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Public Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpPerformanceCount As RK_LARGE_INTEGER) As Long
Public Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As RK_LARGE_INTEGER) As Long
Public Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
Public Declare Sub RtlFillMemory Lib "ntdll" (ByVal Destination As Long, ByVal Length As Long, ByVal Fill As Long)
Public Declare Function GetModuleHandleA Lib "kernel32" (ByVal lpModuleName As String) As Long

' --- profile / config ---
Public Declare Function GetPrivateProfileStringA Lib "kernel32" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long, ByVal lpFileName As String) As Long
Public Declare Function WritePrivateProfileStringA Lib "kernel32" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpString As String, ByVal lpFileName As String) As Long
