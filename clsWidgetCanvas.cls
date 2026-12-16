VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsWidgetCanvas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : clsWidgetCanvas
' Author    : beededea
' Date      : 20/11/2025
' Purpose   : A class that encapsulates the properties of a 'widgetForm'.
'             Owns and manages child images
'             A combination of my form code and code provided by chatGPT
'---------------------------------------------------------------------------------------

Option Explicit

Implements IVisual
Private m_Base As clsVisualBase
Private m_Name As String
Private m_Tooltip As String
Private m_Locked As Long
Private m_Draggable As Boolean
Private m_CompositeOpacity As Boolean
Private m_Children As Collection
Public Event RefreshRequested()
Public Event MouseDown(button As Integer, shift As Integer, x As Single, y As Single)
Public Event MouseMove(button As Integer, shift As Integer, x As Single, y As Single)
Public Event MouseUp(button As Integer, shift As Integer, x As Single, y As Single)
Public Event DblClick()

Private Sub Class_Initialize()
    Set m_Base = New clsVisualBase
    Set m_Children = New Collection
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

Public Property Get width() As Long
    width = m_Base.width
End Property

Public Property Let width(ByVal Value As Long)
    m_Base.width = Value
End Property

Public Property Get height() As Long
    height = m_Base.height
End Property

Public Property Let height(ByVal Value As Long)
    m_Base.height = Value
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

Public Property Get CompositeOpacity() As Boolean
    CompositeOpacity = m_CompositeOpacity
End Property

Public Property Let CompositeOpacity(ByVal Value As Boolean)
    m_CompositeOpacity = Value
End Property

Public Property Get opacity() As Long
    opacity = m_Base.opacity
End Property

Public Property Let opacity(ByVal Value As Long)
    m_Base.opacity = Value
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

Public Property Get ScaleSize() As Single
    ScaleSize = m_Base.ScaleSize
End Property

Public Property Let ScaleSize(ByVal Value As Single)
    m_Base.ScaleSize = Value
End Property

Public Property Get Rotate() As Single
    Rotate = m_Base.Rotate
End Property

Public Property Let Rotate(ByVal Value As Single)
    m_Base.Rotate = Value
End Property

Public Property Get Draggable() As Boolean
    Draggable = m_Draggable
End Property

Public Property Let Draggable(ByVal Value As Boolean)
    m_Draggable = Value
End Property

Public Property Get Locked() As Long
    Locked = m_Locked
End Property

Public Property Let Locked(ByVal Value As Long)
    m_Locked = Value
End Property

Public Property Get RotationPointX() As Long
    RotationPointX = m_Base.RotationPointX
End Property

Public Property Let RotationPointX(ByVal Value As Long)
    m_Base.RotationPointX = Value
End Property

Public Property Get RotationPointY() As Long
    RotationPointY = m_Base.RotationPointY
End Property

Public Property Let RotationPointY(ByVal Value As Long)
    m_Base.RotationPointY = Value
End Property

Public Property Get parent() As IVisual
    Set parent = m_Base.parent
End Property
Public Property Set parent(ByVal Value As IVisual)
    Dim ancestor As IVisual
    Dim selfVisual As IVisual
    Set selfVisual = Me
    Set ancestor = Value
    ' Reject self-parenting and ancestor cycles.
    Do While Not ancestor Is Nothing
        If ancestor Is selfVisual Then Err.Raise 5, , "Canvas parent cycle"
        Set ancestor = ancestor.parent
    Loop
    Set m_Base.parent = Value
End Property
Private Property Get IVisual_Parent() As IVisual
    Set IVisual_Parent = parent
End Property
Private Property Set IVisual_Parent(ByVal Value As IVisual)
    Set parent = Value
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
Public Sub AddChild(ByVal child As IVisual)
    Dim errNumber As Long, errDescription As String
    If child Is Nothing Then Err.Raise 5
    If Not child.parent Is Nothing Then Err.Raise 5, , "Child already has a parent"

    ' If the parent assignment fails (e.g. a cycle), roll back the insertion.
    m_Children.Add child
    On Error GoTo AddChild_Error
    Set child.parent = Me
    Exit Sub

AddChild_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    m_Children.Remove m_Children.count
    Err.Raise errNumber, "clsWidgetCanvas.AddChild", errDescription
End Sub
Public Sub RemoveChild(ByVal child As IVisual)
    Dim i As Long
    Dim item As IVisual
    For i = m_Children.count To 1 Step -1
        Set item = m_Children(i)
        If item Is child Then
            Set item.parent = Nothing
            m_Children.Remove i
            Exit Sub
        End If
    Next
End Sub
Public Sub RemoveAllChildren()
    Dim child As IVisual
    Dim childCanvas As clsWidgetCanvas
    ' Explicitly dismantle nested containers before detaching them.
    Do While m_Children.count > 0
        Set child = m_Children(m_Children.count)
        If TypeOf child Is clsWidgetCanvas Then
            Set childCanvas = child
            childCanvas.RemoveAllChildren
            Set childCanvas = Nothing
        End If
        RemoveChild child
    Loop
End Sub
Public Property Get ChildCount() As Long
    ChildCount = m_Children.count
End Property
Public Function GetChild(ByVal index As Long) As IVisual
    Set GetChild = m_Children(index)
End Function
Public Function Refresh() As String
    If parent Is Nothing Then
        Call NotifyRefresh
    Else
        Call m_Base.RequestRefresh
    End If
End Function

' Raised only on the root Canvas. The host chooses when to present.
Friend Sub NotifyRefresh()
    RaiseEvent RefreshRequested
End Sub
#If TWINBASIC Then
Public Sub Render(ByVal gpGraphics As LongPtr)
#Else
Public Sub Render(ByVal gpGraphics As Long)
#End If
    ' Direct rendering of an attached subtree keeps its inherited opacity.
    Dim inheritedOpacity As Double
    Dim ancestor As IVisual
    inheritedOpacity = 1#
    Set ancestor = parent
    If Not ancestor Is Nothing Then inheritedOpacity = ancestor.EffectiveOpacity
    Call RenderWithOpacity(gpGraphics, inheritedOpacity)
End Sub

#If TWINBASIC Then
Private Sub RenderWithOpacity(ByVal gpGraphics As LongPtr, ByVal inheritedOpacity As Double)
#Else
Private Sub RenderWithOpacity(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
#End If
    Dim passOpacity As Double
    If Not EffectiveVisible Then Exit Sub
    passOpacity = inheritedOpacity * (CDbl(opacity) / 100#)
    If passOpacity <= 0# Then Exit Sub

    If m_CompositeOpacity And passOpacity < 1# Then
        ' Treat this subtree as a single layer in its parent's render pass.
        Call DrawCompositeCanvas(gpGraphics, Me, passOpacity)
    Else
        Call RenderChildren(gpGraphics, passOpacity)
    End If
End Sub

' Used by the ordinary path and the isolated off-screen group path.
#If TWINBASIC Then
Friend Sub RenderChildren(ByVal gpGraphics As LongPtr, ByVal inheritedOpacity As Double)
#Else
Friend Sub RenderChildren(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
#End If
    Dim child As IVisual
    For Each child In m_Children
        Call child.RenderWithOpacity(gpGraphics, inheritedOpacity)
    Next child
End Sub

#If TWINBASIC Then
Private Sub IVisual_Render(ByVal gpGraphics As LongPtr)
#Else
Private Sub IVisual_Render(ByVal gpGraphics As Long)
#End If
    Call Render(gpGraphics)
End Sub

#If TWINBASIC Then
Private Sub IVisual_RenderWithOpacity(ByVal gpGraphics As LongPtr, ByVal inheritedOpacity As Double)
#Else
Private Sub IVisual_RenderWithOpacity(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
#End If
    Call RenderWithOpacity(gpGraphics, inheritedOpacity)
End Sub

' Union of descendant rectangles in host coordinates. The nominal Canvas
' Width and Height do not restrict this rectangle.
Public Function GetRenderBounds(ByRef minX As Double, ByRef minY As Double, _
                                ByRef maxX As Double, ByRef maxY As Double) As Boolean
    Dim child As IVisual
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double
    Dim found As Boolean
    If Not EffectiveVisible Then Exit Function
    If EffectiveOpacity <= 0# Then Exit Function
    For Each child In m_Children
        If child.GetRenderBounds(x0, y0, x1, y1) Then
            If Not found Then
                minX = x0: minY = y0: maxX = x1: maxY = y1
                found = True
            Else
                If x0 < minX Then minX = x0
                If y0 < minY Then minY = y0
                If x1 > maxX Then maxX = x1
                If y1 > maxY Then maxY = y1
            End If
        End If
    Next child
    GetRenderBounds = found
End Function

Private Function IVisual_GetRenderBounds(ByRef minX As Double, ByRef minY As Double, _
                                        ByRef maxX As Double, ByRef maxY As Double) As Boolean
    IVisual_GetRenderBounds = GetRenderBounds(minX, minY, maxX, maxY)
End Function

Public Function HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Function
    If EffectiveOpacity = 0 Then Exit Function
    Dim i As Long
    Dim child As IVisual, hit As IVisual
    For i = m_Children.count To 1 Step -1
        Set child = m_Children(i)
        Set hit = child.HitTest(x, y)
        If Not hit Is Nothing Then
            Set HitTest = hit
            Exit Function
        End If
    Next
End Function
Private Function IVisual_HitTest(ByVal x As Long, ByVal y As Long) As IVisual
    Set IVisual_HitTest = HitTest(x, y)
End Function
Private Sub IVisual_MouseDown(button As Integer, shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseDown(button, shift, CSng(px), CSng(py))
End Sub
Private Sub IVisual_MouseMove(button As Integer, shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseMove(button, shift, CSng(px), CSng(py))
End Sub
Private Sub IVisual_MouseUp(button As Integer, shift As Integer, x As Long, y As Long)
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent MouseUp(button, shift, CSng(px), CSng(py))
End Sub
Private Sub IVisual_DblClick()
    Dim px As Double, py As Double
    If Not EffectiveVisible Or Not EffectiveEnabled Then Exit Sub
    px = x
    py = y
    Call m_Base.HostToLocal(px, py)
    RaiseEvent DblClick
End Sub

' Stage 8C2: use the same point transformations for all visual types.
Private Sub IVisual_LocalToHost(ByRef px As Double, ByRef py As Double)
    Call m_Base.LocalToHost(px, py)
End Sub

Private Sub IVisual_HostToLocal(ByRef px As Double, ByRef py As Double)
    Call m_Base.HostToLocal(px, py)
End Sub
