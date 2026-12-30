Attribute VB_Name = "modAPIDeclarations"
'---------------------------------------------------------------------------------------
' Module    : modAPIDeclarations
' Author    : beededea
' Date      : 29/03/2026
' Purpose   : Module containing all the API declarations specific to this program not already declared elsewhere.
'---------------------------------------------------------------------------------------

Option Explicit

' VB6 uses its original 32-bit API declarations.
' TwinBASIC uses WinDevLib; do not activate these declarations there.
#If TWINBASIC = 0 Then
Public Const HORZRES = 8
Public Const VERTRES = 10
Public Declare Function GetWindowLong Lib "user32.dll" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Public Declare Function ShowWindow Lib "user32" (ByVal hwnd As Long, ByVal nCmdShow As Long) As Long
Public Declare Function SetLayeredWindowAttributes Lib "user32" ( _
                ByVal hwnd As Long, _
                ByVal crKey As Long, _
                ByVal bAlpha As Byte, _
                ByVal dwFlags As Long) As Long
Public Declare Function UpdateLayeredWindow Lib "user32.dll" (ByVal hwnd As Long, ByVal hdcDst As Long, pptDst As Any, psize As Any, ByVal hdcSrc As Long, pptSrc As Any, crKey As Long, ByVal pblend As Long, ByVal dwFlags As Long) As Long
Public Const ULW_ALPHA = &H2
Public Const WS_EX_LAYERED = &H80000
Public Const WS_EX_TRANSPARENT As Integer = &H20
Public Const GWL_EXSTYLE As Long = -20
Public Const WS_EX_APPWINDOW As Long = &H40000
Public Const SW_HIDE As Long = 0
Public Const SW_SHOW As Long = 5
Public Const LWA_COLORKEY = &H1
Public Const DIB_RGB_COLORS As Long = 0
Public Const HWND_TOP As Long = 0
Public Const HWND_TOPMOST As Long = -1
Public Const HWND_NOTOPMOST As Long = -2
Public Const HWND_BOTTOM As Long = 1
Public Const SWP_NOSIZE As Long = &H1
Public Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Public Type POINTAPI
    x As Long
    y As Long
End Type
Public Declare Function ReleaseCapture Lib "user32" () As Long
Public Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Public Const WM_NCLBUTTONDOWN = &HA1
Public Const HTCAPTION = 2
Public Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC As Long, ByVal nIndex As Long) As Long
Public Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Public Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC As Long, ByVal nWidth As Long, ByVal nHeight As Long) As Long
Public Declare Function SetDIBits Lib "gdi32" (ByVal hDC As Long, ByVal hBitmap As Long, ByVal uStartScan As Long, ByVal cScanLines As Long, lpvBits As Any, lpbi As BITMAPINFO, ByVal fuColorUse As Long) As Long
Public Declare Function GetDC Lib "user32" (ByVal hwnd As Long) As Long
Public Declare Function CreateDIBSection Lib "gdi32.dll" (ByVal hDC As Long, pBitmapInfo As BITMAPINFO, ByVal un As Long, ByRef lplpVoid As Any, ByVal Handle As Long, ByVal dw As Long) As Long
Public Type BITMAPINFOHEADER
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
Public Type BITMAPINFO
    bmpHeader As BITMAPINFOHEADER
    bmiColors As Long
End Type
Public Type BLENDFUNCTION
    BlendOp As Byte
    BlendFlags As Byte
    SourceConstantAlpha As Byte
    AlphaFormat As Byte
End Type
Public Const BI_RGB = 0&
Public Const AC_SRC_OVER = 0
Public Const AC_SRC_ALPHA = 1
Public Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Public Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Public Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Public Declare Function ReleaseDC Lib "user32" (ByVal hwnd As Long, ByVal hDC As Long) As Long
Public Declare Function GdipGraphicsClear Lib "gdiplus" (ByVal gpGraphics As Long, ByVal argb As Long) As Long
Public Declare Function GdipFlush Lib "gdiplus" (ByVal gpGraphics As Long, ByVal intention As Long) As Long
Public Declare Function GdipCreateFromHDC Lib "GdiPlus.dll" (ByVal hDC As Long, gpGraphics As Long) As Long
Public Declare Function GdipDrawImageRectI Lib "gdiplus" _
    (ByVal graphics As Long, _
     ByVal image As Long, _
     ByVal x As Long, _
     ByVal y As Long, _
     ByVal width As Long, _
     ByVal height As Long) As Long
Public Declare Function GdipDeleteGraphics Lib "GdiPlus.dll" (ByVal graphics As Long) As Long
Public Declare Function GdipReleaseDC Lib "GdiPlus.dll" (ByVal graphics As Long, ByVal hDC As Long) As Long
'Public Declare Function GdiplusShutdown Lib "gdiplus" (ByVal Token As Long) As Long
Public Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)
Public Declare Function SetWindowPos Lib "user32.dll" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal CX As Long, ByVal CY As Long, ByVal wFlags As Long) As Long
Public Type BitmapData
    width As Long
    height As Long
    Stride As Long
    PixelFormat As Long
    Scan0 As Long
    Reserved As Long
End Type
Public Declare Function GdipBitmapLockBits Lib "gdiplus" ( _
    ByVal bitmap As Long, _
    ByRef RECT As RECT, _
    ByVal flags As Long, _
    ByVal format As Long, _
    ByRef lockedBitmapData As BitmapData) As Long
Public Declare Function GdipBitmapUnlockBits Lib "gdiplus" ( _
    ByVal bitmap As Long, _
    ByRef lockedBitmapData As BitmapData) As Long
Public Const ImageLockModeRead = &H1
Public Declare Function SetCapture Lib "user32" (ByVal hwnd As Long) As Long
#End If

' Native handles / window API return values must follow the compiler ABI.
#If TWINBASIC Then
Public thisHDC As LongPtr
Public windowLngReturn As LongPtr
#Else
Public thisHDC As Long
Public windowLngReturn As Long
#End If

' Shared application state (including retained experimental Cairo globals).
Public screenTwipsPerPixelX As Long
Public screenTwipsPerPixelY As Long
Public screenWidthTwips As Long
Public screenHeightTwips As Long
Public screenWidthPixels As Long
Public screenHeightPixels As Long
Public gSngOpacity As Single
Public dataPtrPixelBuffer As Long
Public cr As Long
Public surfImg As Long
Public surfPng As Long
Public Enum cairo_format_t
    CAIRO_FORMAT_ARGB32 = 0
    CAIRO_FORMAT_RGB24 = 1
    CAIRO_FORMAT_A8 = 2
    CAIRO_FORMAT_A1 = 3
End Enum
Public CanvasName As String
