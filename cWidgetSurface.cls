VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cWidgetSurface"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stage 8E3: native drawing surface, independent of any VB6 form.
' The supplied reference DC is borrowed during allocation only.
Private mImageList As cGdipImageList
#If TWINBASIC Then
Private mDC As LongPtr
Private mBitmap As LongPtr
Private mOldBitmap As LongPtr
Private mGraphics As LongPtr
Private mSize As Size
#Else
Private mDC As Long
Private mBitmap As Long
Private mOldBitmap As Long
Private mGraphics As Long
Private mSize As POINTAPI
#End If
Private mReady As Boolean


'---------------------------------------------------------------------------------------
' Procedure : Initialise
' Author    : chatGPT
' Date      : 30/12/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Sub Initialise(ByVal imageList As cGdipImageList, _
                      ByVal referenceDC As LongPtr, _
                      ByVal width As Long, ByVal height As Long)
#Else
Public Sub Initialise(ByVal imageList As cGdipImageList, _
                      ByVal referenceDC As Long, _
                      ByVal width As Long, ByVal height As Long)
#End If
    Dim info As BITMAPINFO
#If TWINBASIC Then
    Dim bits As LongPtr, status As Long
#Else
    Dim bits As Long, status As Long
#End If
    Dim errNumber As Long, errDescription As String
    If mDC <> 0 Or mBitmap <> 0 Or mGraphics <> 0 Then Err.Raise 5, "cWidgetSurface.Initialise", "Surface already allocated"
    If Not mImageList Is Nothing Then _
        Err.Raise 5, "cWidgetSurface.Initialise", "Image list still retained"
    If imageList Is Nothing Then Err.Raise 5, "cWidgetSurface.Initialise", "Image list required"
    If lngGDI = 0 Then Err.Raise 5, "cWidgetSurface.Initialise", "GDI+ not started"
    If width <= 0 Or height <= 0 Then Err.Raise 5, "cWidgetSurface.Initialise", "Invalid surface dimensions"
    If CDbl(width) * CDbl(height) * 4# > 2147483647# Then Err.Raise 5, "cWidgetSurface.Initialise", "Surface too large"

    On Error GoTo Allocate_Error
    Call imageList.AcquireUse
    Set mImageList = imageList
#If TWINBASIC Then
    mSize.CX = width
    mSize.CY = height
    With info.bmiHeader
        .biSize = Len(info.bmiHeader)
#Else
    mSize.x = width
    mSize.y = height
    With info.bmpHeader
        .biSize = Len(info.bmpHeader)
#End If
        .biBitCount = 32
        .biHeight = height
        .biWidth = width
        .biPlanes = 1
        .biSizeImage = CLng(CDbl(width) * CDbl(height) * 4#)
    End With
    mDC = CreateCompatibleDC(referenceDC)
    If mDC = 0 Then Err.Raise vbObjectError + 2031, , "CreateCompatibleDC failed"
    mBitmap = CreateDIBSection(mDC, info, DIB_RGB_COLORS, bits, 0, 0)
    If mBitmap = 0 Then Err.Raise vbObjectError + 2033, , "CreateDIBSection failed"
    mOldBitmap = SelectObject(mDC, mBitmap)
    If mOldBitmap = 0 Or mOldBitmap = -1 Then
        mOldBitmap = 0
        Err.Raise vbObjectError + 2034, , "SelectObject failed"
    End If
    status = GdipCreateFromHDC(mDC, mGraphics)
    If status <> 0 Then Err.Raise vbObjectError + 2035, , "GdipCreateFromHDC: " & status
    status = GdipSetPageUnit(mGraphics, 2&) ' UnitPixel
    If status <> 0 Then Err.Raise vbObjectError + 2035, , "GdipSetPageUnit: " & status
    mReady = True
    Exit Sub
Allocate_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    Call CleanupAfterError
    Err.Raise errNumber, "cWidgetSurface.Initialise", errDescription
End Sub

Public Property Get Ready() As Boolean
    Ready = mReady
End Property

' Render only. No HWND is required and the tree is borrowed for this call.
Public Sub Render(ByVal root As IVisual)
    Dim status As Long
    If Not mReady Then Err.Raise 5, "cWidgetSurface.Render", "Surface not ready"
    If root Is Nothing Then Err.Raise 5, "cWidgetSurface.Render", "Visual required"
    status = GdipGraphicsClear(mGraphics, 0&)
    If status <> 0 Then Err.Raise vbObjectError + 2020, , "GdipGraphicsClear: " & status
    Call root.Render(mGraphics)
    status = GdipFlush(mGraphics, 1&)
    If status <> 0 Then Err.Raise vbObjectError + 2021, , "GdipFlush: " & status
End Sub

' Present the completed DIB. The HWND and destination DC are borrowed.
' The host is responsible for WS_EX_LAYERED and window positioning.
#If TWINBASIC Then
Public Sub Present(ByVal hwnd As LongPtr, ByVal destinationDC As LongPtr, _
                   Optional ByVal opacity As Long = 100)
    Dim origin As Point, blend As BLENDFUNCTION
#Else
Public Sub Present(ByVal hwnd As Long, ByVal destinationDC As Long, _
                   Optional ByVal opacity As Long = 100)
    Dim origin As POINTAPI, blend As BLENDFUNCTION
#End If
    Dim lastError As Long
    If Not mReady Then Err.Raise 5, "cWidgetSurface.Present", "Surface not ready"
    If hwnd = 0 Then Err.Raise 5, "cWidgetSurface.Present", "Window required"
    blend.AlphaFormat = AC_SRC_ALPHA
    blend.BlendOp = AC_SRC_OVER
    If opacity < 0 Or opacity > 100 Then Err.Raise 5, "cWidgetSurface.Present", "Opacity must be 0 to 100"
    blend.SourceConstantAlpha = CByte(CDbl(opacity) * 255# / 100#)
#If TWINBASIC Then
    If UpdateLayeredWindow(hwnd, destinationDC, ByVal vbNullPtr, mSize, mDC, origin, 0&, blend, ULW_ALPHA) = 0 Then
#Else
    If UpdateLayeredWindow(hwnd, destinationDC, ByVal 0&, mSize, mDC, origin, 0, VarPtr(blend), ULW_ALPHA) = 0 Then
#End If
        lastError = Err.LastDllError
        Err.Raise vbObjectError + 2063, "cWidgetSurface.Present", "UpdateLayeredWindow failed: " & lastError
    End If
End Sub

' Reverse dependency order; never release a borrowed DC.
Public Sub Shutdown()
    Dim status As Long
#If TWINBASIC Then
    Dim selectedObject As LongPtr
#End If
    mReady = False
    If mGraphics <> 0 Then
        status = GdipDeleteGraphics(mGraphics)
        If status <> 0 Then Err.Raise vbObjectError + 2036, , "GdipDeleteGraphics: " & status
        mGraphics = 0
    End If
    If mDC <> 0 And mOldBitmap <> 0 Then
#If TWINBASIC Then
        selectedObject = SelectObject(mDC, mOldBitmap)
        If selectedObject = 0 Or selectedObject = -1 Then Err.Raise vbObjectError + 2037, , "Restore original bitmap failed"
#Else
        status = SelectObject(mDC, mOldBitmap)
        If status = 0 Or status = -1 Then Err.Raise vbObjectError + 2037, , "Restore original bitmap failed"
#End If
        mOldBitmap = 0
    End If
    If mBitmap <> 0 Then
        If DeleteObject(mBitmap) = 0 Then Err.Raise vbObjectError + 2038, , "DeleteObject failed"
        mBitmap = 0
    End If
    If mDC <> 0 Then
        If DeleteDC(mDC) = 0 Then Err.Raise vbObjectError + 2039, , "DeleteDC failed"
        mDC = 0
    End If
#If TWINBASIC Then
    mSize.CX = 0
    mSize.CY = 0
#Else
    mSize.x = 0
    mSize.y = 0
#End If
    If Not mImageList Is Nothing Then
        Call mImageList.ReleaseUse
        Set mImageList = Nothing
    End If
End Sub

Private Sub CleanupAfterError()
    On Error GoTo Cleanup_Error
    Call Shutdown
    Exit Sub
Cleanup_Error:
    Debug.Print "cWidgetSurface cleanup: "; Err.Number; Err.Description
End Sub

Private Sub Class_Terminate()
    Call CleanupAfterError
End Sub
