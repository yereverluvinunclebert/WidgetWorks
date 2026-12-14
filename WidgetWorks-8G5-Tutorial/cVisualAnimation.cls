VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cVisualAnimation"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stage 8D2: one independent elapsed-time animation of one visual property.
' The host owns scheduling and the collection; this class never renders.
Private mTarget As IVisual
Private mMember As VisualAnimationProperty
Private mEasing As VisualAnimationEasing
Private mStart As Currency
Private mDurationMs As Long
Private mFrom As Double
Private mTo As Double
Private mResult As VisualAnimationResult
Private mNotified As Boolean

' Delivered by the scheduler, never by Advance or cancellation itself.
Public Event Finished(ByVal result As VisualAnimationResult, ByVal visual As IVisual)

Public Property Get Result() As VisualAnimationResult
    Result = mResult
End Property

Friend Sub MarkFinished(ByVal outcome As VisualAnimationResult)
    If mResult <> vaRunning Then Exit Sub
    mResult = outcome
End Sub

Friend Sub DeliverFinished()
    Dim visual As IVisual
    If mResult = vaRunning Or mNotified Then Exit Sub
    mNotified = True
    Set visual = mTarget
    ' Do not keep a detached visual alive through an application-held handle.
    Set mTarget = Nothing
    On Error GoTo Event_Error
    RaiseEvent Finished(mResult, visual)
    Exit Sub
Event_Error:
    Debug.Print "Animation Finished event: " & Err.Number & " - " & Err.Description
End Sub

' Shutdown and scheduler failure suppress callbacks, but release targets.
Friend Sub DiscardNotification(ByVal outcome As VisualAnimationResult)
    Call MarkFinished(outcome)
    mNotified = True
    Set mTarget = Nothing
End Sub

Friend Sub Initialise(ByVal visual As IVisual, _
                      ByVal propertyId As VisualAnimationProperty, _
                      ByVal destination As Double, _
                      ByVal durationMs As Long, _
                      ByVal easing As VisualAnimationEasing, _
                      ByVal started As Currency)
    If visual Is Nothing Then Err.Raise 5, "cVisualAnimation", "Missing target"
    If Not TypeOf visual Is clsWidgetCanvas And Not TypeOf visual Is cImageGDIP Then
        Err.Raise 5, "cVisualAnimation", "Unsupported visual type"
    End If
    If propertyId < vaLeft Or propertyId > vaOpacity Then Err.Raise 5, "cVisualAnimation", "Unknown property"
    If easing < vaLinear Or easing > vaEaseInOut Then Err.Raise 5, "cVisualAnimation", "Unknown easing"
    If durationMs <= 0 Then Err.Raise 5, "cVisualAnimation", "Duration must be positive"
    If propertyId = vaOpacity Then
        If destination < 0# Or destination > 100# Then Err.Raise 5, "cVisualAnimation", "Opacity must be 0 to 100"
    End If
    If propertyId = vaScaleSize Then
        If destination <= 0# Then Err.Raise 5, "cVisualAnimation", "Scale must be positive"
    End If

    Set mTarget = visual
    mMember = propertyId
    mEasing = easing
    mStart = started
    mDurationMs = durationMs
    mTo = PropertyValue(destination)
    If propertyId = vaScaleSize Then
        If mTo <= 0# Then Err.Raise 5, "cVisualAnimation", "Scale too small for Single"
    End If
    mFrom = ReadValue()
End Sub

Public Property Get Target() As IVisual
    Set Target = mTarget
End Property

Public Property Get AnimatedProperty() As VisualAnimationProperty
    AnimatedProperty = mMember
End Property

Friend Property Get IsNoOp() As Boolean
    IsNoOp = (mFrom = mTo)
End Property

' Convert once to the actual destination property's precision. This also
' rejects values outside its representable range before replacing a track.
Private Function PropertyValue(ByVal v As Double) As Double
    Select Case mMember
        Case vaLeft, vaTop, vaOpacity
            PropertyValue = CDbl(CLng(v))
        Case vaRotate, vaScaleSize
            PropertyValue = CDbl(CSng(v))
    End Select
End Function

Private Function ReadValue() As Double
    Dim canvas As clsWidgetCanvas, img As cImageGDIP
    If TypeOf mTarget Is clsWidgetCanvas Then
        Set canvas = mTarget
        Select Case mMember
            Case vaLeft: ReadValue = canvas.Left
            Case vaTop: ReadValue = canvas.Top
            Case vaRotate: ReadValue = canvas.Rotate
            Case vaScaleSize: ReadValue = canvas.ScaleSize
            Case vaOpacity: ReadValue = canvas.Opacity
        End Select
    Else
        Set img = mTarget
        Select Case mMember
            Case vaLeft: ReadValue = img.Left
            Case vaTop: ReadValue = img.Top
            Case vaRotate: ReadValue = img.Rotate
            Case vaScaleSize: ReadValue = img.ScaleSize
            Case vaOpacity: ReadValue = img.Opacity
        End Select
    End If
End Function

Private Sub WriteValue(ByVal v As Double)
    Dim canvas As clsWidgetCanvas, img As cImageGDIP
    If TypeOf mTarget Is clsWidgetCanvas Then
        Set canvas = mTarget
        Select Case mMember
            Case vaLeft: canvas.Left = CLng(v)
            Case vaTop: canvas.Top = CLng(v)
            Case vaRotate: canvas.Rotate = CSng(v)
            Case vaScaleSize: canvas.ScaleSize = CSng(v)
            Case vaOpacity: canvas.Opacity = CLng(v)
        End Select
    Else
        Set img = mTarget
        Select Case mMember
            Case vaLeft: img.Left = CLng(v)
            Case vaTop: img.Top = CLng(v)
            Case vaRotate: img.Rotate = CSng(v)
            Case vaScaleSize: img.ScaleSize = CSng(v)
            Case vaOpacity: img.Opacity = CLng(v)
        End Select
    End If
End Sub

Private Function EaseProgress(ByVal t As Double) As Double
    Select Case mEasing
        Case vaLinear: EaseProgress = t
        Case vaEaseIn: EaseProgress = t * t * t
        Case vaEaseOut: EaseProgress = 1# - (1# - t) ^ 3
        Case vaEaseInOut: EaseProgress = t * t * (3# - 2# * t)
    End Select
End Function

' Return True when complete. Only set dirty; never clear another track's flag.
Friend Function Advance(ByVal counter As Currency, _
                        ByVal frequency As Currency, _
                        ByRef dirty As Boolean) As Boolean
    Dim elapsedMs As Double, t As Double, v As Double
    elapsedMs = CDbl(counter - mStart) / CDbl(frequency) * 1000#
    t = elapsedMs / CDbl(mDurationMs)
    If t >= 1# Then
        v = mTo
        Advance = True
    ElseIf t <= 0# Then
        v = mFrom
    Else
        v = PropertyValue(mFrom + (mTo - mFrom) * EaseProgress(t))
    End If
    If v <> ReadValue() Then
        Call WriteValue(v)
        dirty = True
    End If
End Function
