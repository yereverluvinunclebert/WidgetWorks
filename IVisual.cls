VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IVisual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : IVisual
' Author    : beededea
' Date      : 07/04/2026
' Purpose   : Defines the Base Visual Object interface class. A shared abstraction for anything drawable.
' clsWidgetCanvas and cImageGDIP implement this interface.
'---------------------------------------------------------------------------------------

Option Explicit

Public Property Get parent() As IVisual
End Property
Public Property Set parent(ByVal Value As IVisual)
End Property
Public Property Get EffectiveVisible() As Boolean
End Property
Public Property Get EffectiveEnabled() As Boolean
End Property
Public Property Get EffectiveOpacity() As Double
End Property
' Rounded host position of the transformed local origin (0, 0).
' Use the point conversion methods for precise geometric calculations.
Public Function GetAbsoluteX() As Long
End Function
Public Function GetAbsoluteY() As Long
End Function
' Stage 8C2: convert a point in place, retaining fractional coordinates.
Public Sub LocalToHost(ByRef px As Double, ByRef py As Double)
End Sub
Public Sub HostToLocal(ByRef px As Double, ByRef py As Double)
End Sub
' Render receives a borrowed GDI+ Graphics handle (not an HDC).
#If TWINBASIC Then
Public Sub Render(ByVal gpGraphics As LongPtr)
#Else
Public Sub Render(ByVal gpGraphics As Long)
#End If
End Sub
' Stage 8E4: inheritedOpacity is the render-pass multiplier, not EffectiveOpacity.
#If TWINBASIC Then
Public Sub RenderWithOpacity(ByVal gpGraphics As LongPtr, ByVal inheritedOpacity As Double)
#Else
Public Sub RenderWithOpacity(ByVal gpGraphics As Long, ByVal inheritedOpacity As Double)
#End If
End Sub
' Host-space bounds of drawable content. False means no drawable content.
Public Function GetRenderBounds(ByRef minX As Double, ByRef minY As Double, _
                                ByRef maxX As Double, ByRef maxY As Double) As Boolean
End Function
Public Function HitTest(ByVal x As Long, ByVal y As Long) As IVisual
End Function
Public Sub MouseDown(button As Integer, shift As Integer, x As Long, y As Long)
End Sub
Public Sub MouseMove(button As Integer, shift As Integer, x As Long, y As Long)
End Sub
Public Sub MouseUp(button As Integer, shift As Integer, x As Long, y As Long)
End Sub
Public Sub DblClick()
End Sub
