VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsVisualBase"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsVisualBase
' Author    : beededea
' Date      : 10/12/2026
' Purpose   :
'---------------------------------------------------------------------------------------

Option Explicit

Private m_Parent As IVisual
Private m_x As Long
Private m_y As Long
Private m_Width As Long
Private m_Height As Long
Private m_Visible As Boolean
Private m_Enabled As Boolean
Private m_Opacity As Long

' Shared rotation and scaling state for both images and Canvases.
Private m_ScaleSize As Single
Private m_Rotate As Single
Private m_RotationPointX As Long
Private m_RotationPointY As Long
Private m_Cosine As Double
Private m_Sine As Double

Private Sub Class_Initialize()
    m_Visible = True
    m_Enabled = True
    m_Opacity = 100
    m_Cosine = 1#
    m_ScaleSize = 1!
End Sub

Public Property Get x() As Long
    x = m_x
End Property

Public Property Let x(ByVal Value As Long)
    m_x = Value
End Property

Public Property Get y() As Long
    y = m_y
End Property

Public Property Let y(ByVal Value As Long)
    m_y = Value
End Property

Public Property Get Width() As Long
    Width = m_Width
End Property

Public Property Let Width(ByVal Value As Long)
    m_Width = Value
End Property

Public Property Get Height() As Long
    Height = m_Height
End Property

Public Property Let Height(ByVal Value As Long)
    m_Height = Value
End Property

Public Property Get Visible() As Boolean
    Visible = m_Visible
End Property

Public Property Let Visible(ByVal Value As Boolean)
    m_Visible = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = m_Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    m_Enabled = Value
End Property

Public Property Get Opacity() As Long
    Opacity = m_Opacity
End Property
Public Property Let Opacity(ByVal Value As Long)
    If Value < 0 Or Value > 100 Then Err.Raise 5
    m_Opacity = Value
End Property

Public Property Get Parent() As IVisual
    Set Parent = m_Parent
End Property
Public Property Set Parent(ByVal Value As IVisual)
    Set m_Parent = Value
End Property

Public Function GetAbsoluteX() As Long
    Dim px As Double, py As Double
    Call LocalToHost(px, py)
    GetAbsoluteX = CLng(px)
End Function

Public Function GetAbsoluteY() As Long
    Dim px As Double, py As Double
    Call LocalToHost(px, py)
    GetAbsoluteY = CLng(py)
End Function

Public Property Get EffectiveVisible() As Boolean
    EffectiveVisible = m_Visible
    If Not m_Parent Is Nothing Then EffectiveVisible = EffectiveVisible And m_Parent.EffectiveVisible
End Property

Public Property Get EffectiveEnabled() As Boolean
    EffectiveEnabled = m_Enabled
    If Not m_Parent Is Nothing Then EffectiveEnabled = EffectiveEnabled And m_Parent.EffectiveEnabled
End Property

Public Property Get EffectiveOpacity() As Double
    EffectiveOpacity = m_Opacity / 100#
    If Not m_Parent Is Nothing Then EffectiveOpacity = EffectiveOpacity * m_Parent.EffectiveOpacity
End Property

Public Function ContainsPoint(ByVal x As Long, ByVal y As Long) As Boolean
    Dim px As Double, py As Double
    px = x
    py = y
    Call HostToLocal(px, py)
    ContainsPoint = (px >= 0 And px < m_Width And py >= 0 And py < m_Height)
End Function

'---------------------------------------------------------------------------------------
' Stage 8C2: common rotation properties and hierarchical point transformations.
' All pivots are in local displayed pixels. Positive angles are clockwise.
'---------------------------------------------------------------------------------------
Public Property Get Rotate() As Single
    Rotate = m_Rotate
End Property

Public Property Let Rotate(ByVal Value As Single)
    Dim cosine As Double, sine As Double
    If m_Rotate = Value Then Exit Property
    Call GetVisualRotation(Value, cosine, sine)
    m_Cosine = cosine
    m_Sine = sine
    m_Rotate = Value
End Property

Public Property Get RotationPointX() As Long
    RotationPointX = m_RotationPointX
End Property

Public Property Let RotationPointX(ByVal Value As Long)
    m_RotationPointX = Value
End Property

Public Property Get RotationPointY() As Long
    RotationPointY = m_RotationPointY
End Property

Public Property Let RotationPointY(ByVal Value As Long)
    m_RotationPointY = Value
End Property

' Stage 8C3: uniform positive scaling around the existing rotation pivot.
' ScaleSize is a multiplier: 1 = normal size, 0.5 = half, 2 = double.
Public Property Get ScaleSize() As Single
    ScaleSize = m_ScaleSize
End Property

Public Property Let ScaleSize(ByVal Value As Single)
    ' A zero scale has no inverse. Negative scales are not supported yet.
    If Value <= 0! Then Err.Raise 5, "clsVisualBase.ScaleSize", "ScaleSize must be greater than zero"
    m_ScaleSize = Value
End Property

' Apply scale and rotation about the pivot, then translation and ancestors.
Public Sub LocalToHost(ByRef px As Double, ByRef py As Double)
    Dim dx As Double, dy As Double

    If m_ScaleSize <> 1! Or m_Cosine <> 1# Or m_Sine <> 0# Then
        dx = px - m_RotationPointX
        dy = py - m_RotationPointY
        If m_ScaleSize <> 1! Then
            dx = dx * m_ScaleSize
            dy = dy * m_ScaleSize
        End If
        px = m_RotationPointX + m_Cosine * dx - m_Sine * dy
        py = m_RotationPointY + m_Sine * dx + m_Cosine * dy
    End If

    px = px + m_x
    py = py + m_y

    If Not m_Parent Is Nothing Then Call m_Parent.LocalToHost(px, py)
End Sub

' Inverse: undo ancestors, translation, rotation and finally scale.
Public Sub HostToLocal(ByRef px As Double, ByRef py As Double)
    Dim dx As Double, dy As Double

    If Not m_Parent Is Nothing Then Call m_Parent.HostToLocal(px, py)

    px = px - m_x
    py = py - m_y

    If m_ScaleSize <> 1! Or m_Cosine <> 1# Or m_Sine <> 0# Then
        dx = px - m_RotationPointX
        dy = py - m_RotationPointY
        px = m_RotationPointX + (m_Cosine * dx + m_Sine * dy) / m_ScaleSize
        py = m_RotationPointY + (-m_Sine * dx + m_Cosine * dy) / m_ScaleSize
    End If
End Sub

' Request presentation from this visual's own parent tree. Detached images do nothing.
Friend Sub RequestRefresh()
    Dim ancestor As IVisual, parent As IVisual
    Dim canvas As clsWidgetCanvas
    Set ancestor = m_Parent
    Do While Not ancestor Is Nothing
        Set parent = ancestor.Parent
        If parent Is Nothing Then
            If TypeOf ancestor Is clsWidgetCanvas Then
                Set canvas = ancestor
                Call canvas.NotifyRefresh
            End If
            Exit Sub
        End If
        Set ancestor = parent
    Loop
End Sub
