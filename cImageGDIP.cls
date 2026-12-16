VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cImageGDIP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : cImageGDIP
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : A class that encapsulates the properties of an image.
'
' Usage     : An image is is written to an cGdipImageListimagelist (dictionary)
'             The image is extracted from the imageList when required
'             The resulting GDIP bitmap is passed to this class with other characteristics defined and that image is rendered upon the screen.
'---------------------------------------------------------------------------------------

Option Explicit

Implements IVisual

Private m_Base As clsVisualBase

' local member property holders for this class

Private mIndex As Integer
Private mName As String
Private mHasPressAction As Boolean

Private mTooltip As String
#If TWINBASIC Then
Private mBitmap As LongPtr
#Else
Private mBitmap As Long
#End If

Private mBmpData As BitmapData
#If TWINBASIC Then
Private mScan0 As LongPtr
#Else
Private mScan0 As Long
#End If
Private mStride As Long
Private mLocked As Boolean ' True only during a native bitmap lock.
Private mAlphaReady As Boolean
Private mAlphaWidth As Long
Private mAlphaHeight As Long
Private mAlpha() As Byte

'Private mRefresh As Boolean ' function

' public mouseDown events for an object of this class
Public Event MouseDown(button As Integer, shift As Integer, x As Single, y As Single)
Public Event MouseMove(button As Integer, shift As Integer, x As Single, y As Single)
Public Event MouseUp(button As Integer, shift As Integer, x As Single, y As Single)
Public Event DblClick()

' False (default): a decorative image may initiate a drag of its Canvas.
' True: reserve the left-button gesture for the image's own MouseDown,
' MouseUp or click action. Set this when wiring application event handlers.
Public Property Get HasPressAction() As Boolean
    HasPressAction = mHasPressAction
End Property

Public Property Let HasPressAction(ByVal Value As Boolean)
    mHasPressAction = Value
End Property

'---------------------------------------------------------------------------------------
' Procedure : Class_Initialize
' Author    : beededea
' Date      : 13/12/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Class_Initialize()

    On Error GoTo Class_Initialize_Error

     Set m_Base = New clsVisualBase
     mIndex = 0
     mName = vbNullString
     mTooltip = vbNullString
     mBitmap = 0

    On Error GoTo 0
    Exit Sub

Class_Initialize_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Initialize of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : Class_Terminate
' Author    : beededea
' Date      : 04/01/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Class_Terminate()
    On Error GoTo Class_Terminate_Error
    
    Call UnlockBitmap
      
    ' The image list owns the underlying GDI+ bitmap.
    ' This object merely borrows its handle.
    mBitmap = 0
    
    On Error GoTo 0
    Exit Sub

Class_Terminate_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Class_Terminate of Class Module cImageGDIP"
End Sub
'---------------------------------------------------------------------------------------
' Property  : Index
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : property to store an index that may be useful (not a control array)
'---------------------------------------------------------------------------------------
'
Public Property Get index() As Integer
   On Error GoTo IndexGet_Error

   index = mIndex

   On Error GoTo 0
   Exit Property

IndexGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Index of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Index
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let index(ByVal newValue As Integer)
   On Error GoTo IndexLet_Error

    If mIndex <> newValue Then mIndex = newValue Else Exit Property
    
    If mIndex = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

IndexLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Index of Class Module cImageGDIP"
End Property
'
'---------------------------------------------------------------------------------------
' Property  : Left
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The image's X/Hoffset position
'---------------------------------------------------------------------------------------
'
Public Property Get Left() As Long
   On Error GoTo LeftGet_Error

   Left = m_Base.x

   On Error GoTo 0
   Exit Property

LeftGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Left of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Left
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Left(ByVal newValue As Long)
   On Error GoTo LeftLet_Error

    If m_Base.x <> newValue Then m_Base.x = newValue Else Exit Property
    
    If m_Base.x = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

LeftLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Left of Class Module cImageGDIP"
End Property

'
'---------------------------------------------------------------------------------------
' Property  : Top
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The image's Y/Voffset position
'---------------------------------------------------------------------------------------
'
Public Property Get Top() As Long
   On Error GoTo TopGet_Error

   Top = m_Base.y

   On Error GoTo 0
   Exit Property

TopGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Top of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Top
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Top(ByVal newValue As Long)
   On Error GoTo TopLet_Error

    If m_Base.y <> newValue Then m_Base.y = newValue Else Exit Property
    
    If m_Base.y = True Then
        
    Else
        
    End If

   On Error GoTo 0
   Exit Property

TopLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Top of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Enabled
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Enabled() As Boolean
   On Error GoTo EnabledGet_Error

   Enabled = m_Base.Enabled

   On Error GoTo 0
   Exit Property

EnabledGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Enabled of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Enabled
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Enabled(ByVal newValue As Boolean)
   On Error GoTo EnabledLet_Error

    If m_Base.Enabled <> newValue Then m_Base.Enabled = newValue Else Exit Property
    
    If m_Base.Enabled = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

EnabledLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Enabled of Class Module cImageGDIP"
End Property

'
'---------------------------------------------------------------------------------------
' Property  : Height
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get height() As Long
   On Error GoTo HeightGet_Error

   height = m_Base.height

   On Error GoTo 0
   Exit Property

HeightGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Height of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Height
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let height(ByVal newValue As Long)
   On Error GoTo HeightLet_Error

    If m_Base.height <> newValue Then m_Base.height = newValue Else Exit Property
    
    If m_Base.height = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

HeightLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Height of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Width
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get width() As Long
   On Error GoTo WidthGet_Error

   width = m_Base.width

   On Error GoTo 0
   Exit Property

WidthGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Width of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Width
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let width(ByVal newValue As Long)
   On Error GoTo WidthLet_Error

    If m_Base.width <> newValue Then m_Base.width = newValue Else Exit Property
    
    If m_Base.width = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

WidthLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Width of Class Module cImageGDIP"
End Property

'
'---------------------------------------------------------------------------------------
' Property  : Opacity
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get opacity() As Long
   On Error GoTo OpacityGet_Error

   opacity = m_Base.opacity

   On Error GoTo 0
   Exit Property

OpacityGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Opacity of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Opacity
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let opacity(ByVal newValue As Long)
   On Error GoTo OpacityLet_Error

    If m_Base.opacity <> newValue Then m_Base.opacity = newValue Else Exit Property
    
    If m_Base.opacity = True Then
    
    Else
    
    End If

   On Error GoTo 0
   Exit Property

OpacityLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Opacity of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Name
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Name() As String
   On Error GoTo NameGet_Error

   Name = mName

   On Error GoTo 0
   Exit Property

NameGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Name of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Name
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Name(ByVal newValue As String)
   On Error GoTo NameLet_Error

    If mName <> newValue Then mName = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

NameLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Name of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Function  : Refresh
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Function Refresh() As String
   On Error GoTo RefreshGet_Error

    Call m_Base.RequestRefresh
    
   On Error GoTo 0
   Exit Function

RefreshGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Function Refresh of Class Module cImageGDIP"
End Function

'---------------------------------------------------------------------------------------
' Property  : Visible
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Visible() As Boolean
   On Error GoTo VisibleGet_Error

   Visible = m_Base.Visible

   On Error GoTo 0
   Exit Property

VisibleGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Visible of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Visible
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Visible(ByVal newValue As Boolean)
   On Error GoTo VisibleLet_Error

    If m_Base.Visible <> newValue Then m_Base.Visible = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

VisibleLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Visible of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : ScaleSize
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get ScaleSize() As Single
   ScaleSize = m_Base.ScaleSize
End Property
'---------------------------------------------------------------------------------------
' Property  : ScaleSize
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let ScaleSize(ByVal newValue As Single)
   m_Base.ScaleSize = newValue
End Property

'---------------------------------------------------------------------------------------
' Property  : Rotate
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Rotate() As Single
   On Error GoTo RotateGet_Error

   Rotate = m_Base.Rotate

   On Error GoTo 0
   Exit Property

RotateGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Rotate of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Rotate
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Rotate(ByVal newValue As Single)
   On Error GoTo RotateLet_Error

    If m_Base.Rotate <> newValue Then m_Base.Rotate = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

RotateLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Rotate of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Tooltip
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Tooltip() As String
   On Error GoTo TooltipGet_Error

   Tooltip = mTooltip

   On Error GoTo 0
   Exit Property

TooltipGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Tooltip of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Tooltip
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Tooltip(ByVal newValue As String)
   On Error GoTo TooltipLet_Error

    If mTooltip <> newValue Then mTooltip = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

TooltipLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Tooltip of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Bitmap
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The bitmap is the data that comprises the PNG image converted using GDI+
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Property Get bitmap() As LongPtr
#Else
Public Property Get bitmap() As Long
#End If
   On Error GoTo BitmapGet_Error

   bitmap = mBitmap

   On Error GoTo 0
   Exit Property

BitmapGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Bitmap of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Bitmap
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : The bitmap is the data that comprises the PNG image converted using GDI+
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Property Let bitmap(ByVal newValue As LongPtr)
#Else
Public Property Let bitmap(ByVal newValue As Long)
#End If
   On Error GoTo BitmapLet_Error

    If mBitmap = newValue Then Exit Property
    Dim rebuildAlpha As Boolean
    rebuildAlpha = mAlphaReady
    Call UnlockBitmap
    mBitmap = newValue
    If rebuildAlpha Then Call LockBitmap
    
   On Error GoTo 0
   Exit Property

BitmapLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Bitmap of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Scan0
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Scan0 values to calculate pointer used to determine Alpha transparency levels
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Property Get Scan0() As LongPtr
#Else
Public Property Get Scan0() As Long
#End If
   On Error GoTo Scan0Get_Error

   Scan0 = mScan0

   On Error GoTo 0
   Exit Property

Scan0Get_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Scan0 of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Scan0
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride determines the distance across the specific image row structure for the image type (24,32bpp)
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Property Let Scan0(ByVal newValue As LongPtr)
#Else
Public Property Let Scan0(ByVal newValue As Long)
#End If
   On Error GoTo Scan0Let_Error

    If mScan0 <> newValue Then mScan0 = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

Scan0Let_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Scan0 of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Stride
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride determines the distance across the specific image row structure for the image type (24,32bpp)
'---------------------------------------------------------------------------------------
'
Public Property Get Stride() As Long
   On Error GoTo StrideGet_Error

   Stride = mStride

   On Error GoTo 0
   Exit Property

StrideGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Stride of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Stride
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : Stride values used to determine Alpha transparency levels
'---------------------------------------------------------------------------------------
'
Public Property Let Stride(ByVal newValue As Long)
   On Error GoTo StrideLet_Error

    If mStride <> newValue Then mStride = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

StrideLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Stride of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : Locked
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get Locked() As Long
   On Error GoTo LockedGet_Error

   Locked = mLocked

   On Error GoTo 0
   Exit Property

LockedGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Locked of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : Locked
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let Locked(ByVal newValue As Long)
   On Error GoTo LockedLet_Error

    If mLocked <> newValue Then mLocked = newValue Else Exit Property

   On Error GoTo 0
   Exit Property

LockedLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property Locked of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : RotationPointX
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get RotationPointX() As Long
   On Error GoTo RotationPointXGet_Error

   RotationPointX = m_Base.RotationPointX

   On Error GoTo 0
   Exit Property

RotationPointXGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointX of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : RotationPointX
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let RotationPointX(ByVal newValue As Long)
   On Error GoTo RotationPointXLet_Error

    If m_Base.RotationPointX <> newValue Then m_Base.RotationPointX = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

RotationPointXLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointX of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Property  : RotationPointY
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Get RotationPointY() As Long
   On Error GoTo RotationPointYGet_Error

   RotationPointY = m_Base.RotationPointY

   On Error GoTo 0
   Exit Property

RotationPointYGet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointY of Class Module cImageGDIP"
End Property
'---------------------------------------------------------------------------------------
' Property  : RotationPointY
' Author    : beededea
' Date      : 20/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Property Let RotationPointY(ByVal newValue As Long)
   On Error GoTo RotationPointYLet_Error

    If m_Base.RotationPointY <> newValue Then m_Base.RotationPointY = newValue Else Exit Property
    
   On Error GoTo 0
   Exit Property

RotationPointYLet_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Property RotationPointY of Class Module cImageGDIP"
End Property

'---------------------------------------------------------------------------------------
' Procedure : HitTest
' Author    : beededea
' Date      : 19/03/2026
' Purpose   : Called from the subclassed form on an intercepted Mouse event
'---------------------------------------------------------------------------------------
'
Public Function HitTest(ByVal x As Long, ByVal y As Long) As Boolean
    
    Dim lx As Double: lx = 0
    Dim ly As Double: ly = 0
    
    On Error GoTo HitTest_Error

    If Not m_Base.EffectiveVisible Then Exit Function
    If Not m_Base.EffectiveEnabled Then Exit Function
    If m_Base.EffectiveOpacity <= 0 Then Exit Function
    
    ' Invert the complete transform before testing the original local bounds.
    ' A transformed image may extend beyond its original rectangle.
    If mBitmap = 0 Then Exit Function
    Call HostToLocal(x, y, lx, ly)
    If lx < 0 Or ly < 0 Then Exit Function
    If lx >= m_Base.width Or ly >= m_Base.height Then Exit Function

    ' alpha transparency test at the click point in the image
    
    If mAlphaReady Then
        If GetAlphaAt(lx, ly) > 10 Then ' alpha threshold tweakable
            HitTest = True
        End If
    Else
        HitTest = True ' fallback
    End If

    On Error GoTo 0
    Exit Function

HitTest_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure HitTest of Class Module cImageGDIP"
End Function

'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseDown
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseDown
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseDown(button As Integer, shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseDown_Error

    RaiseEvent MouseDown(button, shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseDown_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseDown of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseMove
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseMove
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseMove(button As Integer, shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseMove_Error

    RaiseEvent MouseMove(button, shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseMove_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseMove of Class Module cImageGDIP"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : RaiseMouseUp
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_MouseUp
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseMouseUp(button As Integer, shift As Integer, x As Single, y As Single)
    On Error GoTo RaiseMouseUp_Error

    RaiseEvent MouseUp(button, shift, x, y) ' cImageEventHost as bubblingEventImg

    On Error GoTo 0
    Exit Sub

RaiseMouseUp_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseMouseUp of Class Module cImageGDIP"
End Sub
'---------------------------------------------------------------------------------------
' Procedure : RaiseDblClick
' Author    : beededea
' Date      : 21/03/2026
' Purpose   : Event raiser called directly by the subClassed form on an intercepted WM_LBUTTONDBLCLK
'---------------------------------------------------------------------------------------
'
Friend Sub RaiseDblClick()
    On Error GoTo RaiseDblClick_Error

    RaiseEvent DblClick

    On Error GoTo 0
    Exit Sub

RaiseDblClick_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure RaiseDblClick of Class Module cImageGDIP"
End Sub
'---------------------------------------------------------------------------------------
' Procedure : ScreenToLocal
' Author    : beededea
' Date      : 19/03/2026
' Purpose   : convert screen from VB6 form to image coordinates
'---------------------------------------------------------------------------------------
'
Public Sub ScreenToLocal(ByVal x As Long, ByVal y As Long, ByRef lx As Single, ByRef ly As Single)
    Dim localX As Double, localY As Double
    On Error GoTo ScreenToLocal_Error

    Call HostToLocal(x, y, localX, localY)
    lx = CSng(localX)
    ly = CSng(localY)

    On Error GoTo 0
    Exit Sub

ScreenToLocal_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ScreenToLocal of Class Module cImageGDIP"
End Sub

' Stage 8C2: delegate inverse transformation of the entire parent chain.
' Host coordinates are relative to the drawing surface, not desktop origin.
' Keep fractional local coordinates until the source alpha pixel is selected.
Private Sub HostToLocal(ByVal x As Long, ByVal y As Long, _
                        ByRef lx As Double, ByRef ly As Double)
    lx = CDbl(x)
    ly = CDbl(y)
    Call m_Base.HostToLocal(lx, ly)
End Sub

'---------------------------------------------------------------------------------------
' Procedure : LockBitmap
' Author    : beededea
' Date      : 25/03/2026
' Purpose   : for each image to be added to the hit test collection we lock the bitmap to allow alpha hit-testing
'             Stage 5: copies the alpha channel and immediately releases the native lock.
'---------------------------------------------------------------------------------------
'
Public Sub LockBitmap()

    ' Retain alpha bytes, not a persistent GDI+ lock. One byte per source pixel.
    Dim rct As RECT
    Dim rowData() As Byte
    Dim x As Long, y As Long
    Dim status As Long
#If TWINBASIC Then
    Dim rowAddress As LongPtr
#End If
    Dim message As String

    On Error GoTo LockBitmap_Error

    If mBitmap = 0 Or mAlphaReady Then Exit Sub
    If mLocked Then Call ReleaseNativeLock

    Call GetVisualBitmapSize(mBitmap, mAlphaWidth, mAlphaHeight)
    If mAlphaWidth <= 0 Or mAlphaHeight <= 0 Then Err.Raise 5, , "Invalid bitmap dimensions"

#If TWINBASIC Then
    ' WDL uses RECT for GdipBitmapLockBits. GDI+ reads X, Y, Width, Height.
    rct.Left = 0
    rct.Top = 0
#End If
    rct.Right = mAlphaWidth
    rct.Bottom = mAlphaHeight
    ReDim mAlpha(0 To mAlphaWidth - 1, 0 To mAlphaHeight - 1)
    ReDim rowData(0 To mAlphaWidth * 4 - 1)

    status = GdipBitmapLockBits(mBitmap, rct, ImageLockModeRead, _
                                PixelFormat32bppARGB, mBmpData)
    If status <> 0 Then Err.Raise vbObjectError + 2002, , "GdipBitmapLockBits: " & status

    mLocked = True
    mScan0 = mBmpData.Scan0
    mStride = mBmpData.Stride

    For y = 0 To mAlphaHeight - 1
        ' Signed stride also handles bottom-up source data.
#If TWINBASIC Then
        rowAddress = mScan0 + CLngPtr(y) * mStride
        CopyMemory rowData(0), ByVal rowAddress, CLngPtr(mAlphaWidth) * 4
#Else
        CopyMemory rowData(0), ByVal (mScan0 + y * mStride), mAlphaWidth * 4
#End If
        For x = 0 To mAlphaWidth - 1
            mAlpha(x, y) = rowData(x * 4 + 3)
        Next x
    Next y

    Call ReleaseNativeLock
    mAlphaReady = True
    Exit Sub

LockBitmap_Error:
    message = Err.Description
    ' Preserve the original rectangular fallback when alpha extraction fails.
    Call UnlockBitmap
    Debug.Print "Alpha cache failed for " & mName & ": " & message
End Sub

'---------------------------------------------------------------------------------------
' Procedure : UnlockBitmap
' Author    : beededea
' Date      : 25/03/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Public Sub UnlockBitmap()
    ' Release the alpha cache as well as any outstanding native lock.
    On Error GoTo UnlockBitmap_Error
    Call ReleaseNativeLock
    Erase mAlpha
    mAlphaReady = False
    mAlphaWidth = 0
    mAlphaHeight = 0
    Exit Sub
UnlockBitmap_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in UnlockBitmap of cImageGDIP"
End Sub

Private Sub ReleaseNativeLock()
    Dim status As Long
    If mLocked Then
        status = GdipBitmapUnlockBits(mBitmap, mBmpData)
        If status <> 0 Then Err.Raise vbObjectError + 2003, , "GdipBitmapUnlockBits: " & status
        mLocked = False
    End If
    mScan0 = 0
    mStride = 0
End Sub

'---------------------------------------------------------------------------------------
' Procedure : GetAlphaAt
' Author    : beededea
' Date      : 26/03/2026
' Purpose   : obtain the alpha transparency of an image at the point selected/clicked
'---------------------------------------------------------------------------------------
'
Private Function GetAlphaAt(ByVal x As Double, ByVal y As Double) As Byte
    Dim sourceX As Long, sourceY As Long
    If Not mAlphaReady Then Exit Function
    If x < 0 Or y < 0 Then Exit Function
    If x >= m_Base.width Or y >= m_Base.height Then Exit Function

    ' Map the displayed pixel to the original bitmap pixel.
    sourceX = CLng(Fix(CDbl(x) * mAlphaWidth / m_Base.width))
    sourceY = CLng(Fix(CDbl(y) * mAlphaHeight / m_Base.height))
    GetAlphaAt = mAlpha(sourceX, sourceY)
End Function

'---------------------------------------------------------------------------------------
' Stage 3 : IVisual interface implementation using clsVisualBase.
' Existing public properties and event dispatch remain unchanged.
' Common visual state and parent-relative calculations are delegated to m_Base.
'---------------------------------------------------------------------------------------

Private Property Get IVisual_Parent() As IVisual
    Set IVisual_Parent = m_Base.parent
End Property

Private Property Set IVisual_Parent(ByVal Value As IVisual)
    Set m_Base.parent = Value
End Property

Private Property Get IVisual_EffectiveVisible() As Boolean
    IVisual_EffectiveVisible = m_Base.EffectiveVisible
End Property

Private Property Get IVisual_EffectiveEnabled() As Boolean
    IVisual_EffectiveEnabled = m_Base.EffectiveEnabled
End Property

Private Property Get IVisual_EffectiveOpacity() As Double
    IVisual_EffectiveOpacity = m_Base.EffectiveOpacity
End Property

Private Function IVisual_GetAbsoluteX() As Long
    IVisual_GetAbsoluteX = m_Base.GetAbsoluteX
End Function

Private Function IVisual_GetAbsoluteY() As Long
    IVisual_GetAbsoluteY = m_Base.GetAbsoluteY
End Function

#If TWINBASIC Then
Private Sub IVisual_Render(ByVal gpGraphics As LongPtr)
#Else
Private Sub IVisual_Render(ByVal gpGraphics As Long)
#End If
    Dim ancestor As IVisual
    Dim inheritedOpacity As Double
    inheritedOpacity = 1#
    Set ancestor = m_Base.parent
    If Not ancestor Is Nothing Then inheritedOpacity = ancestor.EffectiveOpacity
    Call IVisual_RenderWithOpacity(gpGraphics, inheritedOpacity)
End Sub

#If TWINBASIC Then
Private Sub IVisual_RenderWithOpacity(ByVal gpGraphics As LongPtr, ByVal inheritedOpacity As Double)
#Else
Private Sub IVisual_RenderWithOpacity(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
#End If
    Dim passOpacity As Double
    Dim visual As IVisual
    If Not m_Base.EffectiveVisible Then Exit Sub
    passOpacity = inheritedOpacity * (CDbl(m_Base.opacity) / 100#)
    If passOpacity <= 0# Then Exit Sub
    If mBitmap = 0 Then Exit Sub
    If m_Base.width <= 0 Or m_Base.height <= 0 Then Exit Sub
    If mLocked Then Err.Raise vbObjectError + 2004, , "Cannot render a locked bitmap: " & mName

    Set visual = Me
    Call DrawVisualBitmap(gpGraphics, mBitmap, visual, _
                          m_Base.width, m_Base.height, passOpacity)
End Sub

Private Function IVisual_GetRenderBounds(ByRef minX As Double, ByRef minY As Double, _
                                        ByRef maxX As Double, ByRef maxY As Double) As Boolean
    Dim visual As IVisual
    If Not m_Base.EffectiveVisible Then Exit Function
    If m_Base.EffectiveOpacity <= 0# Then Exit Function
    If mBitmap = 0 Then Exit Function
    If m_Base.width <= 0 Or m_Base.height <= 0 Then Exit Function
    Set visual = Me
    Call GetTransformedImageBounds(visual, m_Base.width, m_Base.height, minX, minY, maxX, maxY)
    IVisual_GetRenderBounds = True
End Function

Private Function IVisual_HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    ' Both the legacy and interface entry points now use host coordinates.
    If HitTest(x, y) Then Set IVisual_HitTest = Me
End Function

Private Sub IVisual_MouseDown(button As Integer, shift As Integer, x As Long, y As Long)
    Dim lx As Single, ly As Single
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    Call ScreenToLocal(x, y, lx, ly)
    Call RaiseMouseDown(button, shift, lx, ly)
End Sub

Private Sub IVisual_MouseMove(button As Integer, shift As Integer, x As Long, y As Long)
    Dim lx As Single, ly As Single
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    Call ScreenToLocal(x, y, lx, ly)
    Call RaiseMouseMove(button, shift, lx, ly)
End Sub

Private Sub IVisual_MouseUp(button As Integer, shift As Integer, x As Long, y As Long)
    Dim lx As Single, ly As Single
    ' A captured press may end after the visual becomes hidden or disabled.
    ' Allow the matching release to reach its original event handler.
    Call ScreenToLocal(x, y, lx, ly)
    Call RaiseMouseUp(button, shift, lx, ly)
End Sub
Private Sub IVisual_DblClick()
    Dim lx As Single, ly As Single
    If Not IVisual_EffectiveVisible Or Not IVisual_EffectiveEnabled Then Exit Sub
    'Call ScreenToLocal(x, y, lx, ly)
    Call RaiseDblClick
End Sub
' Stage 8C2: use the same point transformations for all visual types.
Private Sub IVisual_LocalToHost(ByRef px As Double, ByRef py As Double)
    Call m_Base.LocalToHost(px, py)
End Sub

Private Sub IVisual_HostToLocal(ByRef px As Double, ByRef py As Double)
    Call m_Base.HostToLocal(px, py)
End Sub
