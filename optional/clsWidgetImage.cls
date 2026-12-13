VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsWidgetImage"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsWidgetImage
' Author    : beededea
' Date      : 10/12/2026
' Purpose   : Represents an individual image.
'---------------------------------------------------------------------------------------

Option Explicit

Implements IVisual
Private m_Base As clsVisualBase
Private m_Name As String
Private m_Tooltip As String
Public Event MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
Public Event MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
Public Event MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

Private Sub Class_Initialize()
    Set m_Base = New clsVisualBase
End Sub

Public Property Get x() As Long
    x = m_Base.x
End Property

Public Property Let x(ByVal Value As Long)
    m_Base.x = Value
End Property

Public Property Get y() As Long
    y = m_Base.y
End Property

Public Property Let y(ByVal Value As Long)
    m_Base.y = Value
End Property

Public Property Get Width() As Long
    Width = m_Base.Width
End Property

Public Property Let Width(ByVal Value As Long)
    m_Base.Width = Value
End Property

Public Property Get Height() As Long
    Height = m_Base.Height
End Property

Public Property Let Height(ByVal Value As Long)
    m_Base.Height = Value
End Property

Public Property Get Visible() As Boolean
    Visible = m_Base.Visible
End Property

Public Property Let Visible(ByVal Value As Boolean)
    m_Base.Visible = Value
End Property

Public Property Get Enabled() As Boolean
    Enabled = m_Base.Enabled
End Property

Public Property Let Enabled(ByVal Value As Boolean)
    m_Base.Enabled = Value
End Property

Public Property Get Opacity() As Long
    Opacity = m_Base.Opacity
End Property

Public Property Let Opacity(ByVal Value As Long)
    m_Base.Opacity = Value
End Property

Public Property Get Left() As Long
    Left = m_Base.x
End Property

Public Property Let Left(ByVal Value As Long)
    m_Base.x = Value
End Property

Public Property Get Top() As Long
    Top = m_Base.y
End Property

Public Property Let Top(ByVal Value As Long)
    m_Base.y = Value
End Property

Public Property Get Name() As String
    Name = m_Name
End Property

Public Property Let Name(ByVal Value As String)
    m_Name = Value
End Property

Public Property Get Tooltip() As String
    Tooltip = m_Tooltip
End Property

Public Property Let Tooltip(ByVal Value As String)
    m_Tooltip = Value
End Property

Public Property Get Parent() As IVisual
    Set Parent = m_Base.Parent
End Property
Public Property Set Parent(ByVal Value As IVisual)
    Set m_Base.Parent = Value
End Property
Private Property Get IVisual_Parent() As IVisual
    Set IVisual_Parent = Parent
End Property
Private Property Set IVisual_Parent(ByVal Value As IVisual)
    Set Parent = Value
End Property
Public Property Get EffectiveVisible() As Boolean
    EffectiveVisible = m_Base.EffectiveVisible
End Property
Private Property Get IVisual_EffectiveVisible() As Boolean
    IVisual_EffectiveVisible = EffectiveVisible
End Property
Public Property Get EffectiveEnabled() As Boolean
    EffectiveEnabled = m_Base.EffectiveEnabled
End Property
Private Property Get IVisual_EffectiveEnabled() As Boolean
    IVisual_EffectiveEnabled = EffectiveEnabled
End Property
Public Property Get EffectiveOpacity() As Double
    EffectiveOpacity = m_Base.EffectiveOpacity
End Property
Private Property Get IVisual_EffectiveOpacity() As Double
    IVisual_EffectiveOpacity = EffectiveOpacity
End Property
Public Function GetAbsoluteX() As Long
    GetAbsoluteX = m_Base.GetAbsoluteX
End Function
Private Function IVisual_GetAbsoluteX() As Long
    IVisual_GetAbsoluteX = GetAbsoluteX
End Function
Public Function GetAbsoluteY() As Long
    GetAbsoluteY = m_Base.GetAbsoluteY
End Function
Private Function IVisual_GetAbsoluteY() As Long
    IVisual_GetAbsoluteY = GetAbsoluteY
End Function
Public Sub Render(ByVal gpGraphics As Long)
    If Not EffectiveVisible Then Exit Sub
    If EffectiveOpacity = 0 Then Exit Sub
    RenderSelf gpGraphics
End Sub
Private Sub IVisual_Render(ByVal gpGraphics As Long)
    Render gpGraphics
End Sub
Public Sub RenderSelf(ByVal gpGraphics As Long)
    ' TODO: draw using GetAbsoluteX, GetAbsoluteY, Width, Height, EffectiveOpacity.
End Sub
Public Function HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Function
    If EffectiveOpacity = 0 Then Exit Function
    If m_Base.ContainsPoint(x, y) Then Set HitTest = Me
End Function
Private Function IVisual_HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    Set IVisual_HitTest = HitTest(x, y)
End Function
Private Sub IVisual_MouseDown(Button As Integer, Shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseDown(Button, Shift, CSng(px), CSng(py))
End Sub
Private Sub IVisual_MouseMove(Button As Integer, Shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseMove(Button, Shift, CSng(px), CSng(py))
End Sub
Private Sub IVisual_MouseUp(Button As Integer, Shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseUp(Button, Shift, CSng(px), CSng(py))
End Sub

' Stage 8C2: use the same point transformations for all visual types.
Private Sub IVisual_LocalToHost(ByRef px As Double, ByRef py As Double)
    Call m_Base.LocalToHost(px, py)
End Sub

Private Sub IVisual_HostToLocal(ByRef px As Double, ByRef py As Double)
    Call m_Base.HostToLocal(px, py)
End Sub

' Compatibility only: this experimental class still has no drawing implementation.
Private Sub IVisual_RenderWithOpacity(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
    If inheritedOpacity > 0# Then Call Render(gpGraphics)
End Sub

Private Function IVisual_GetRenderBounds(ByRef minX As Double, ByRef minY As Double, _
                                        ByRef maxX As Double, ByRef maxY As Double) As Boolean
    ' RenderSelf is a stub, so there is no drawable content.
End Function
