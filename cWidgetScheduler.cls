VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cWidgetScheduler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stage 8E2: host-driven animation scheduler. No form, HWND, or GDI+ surface.
' The host calls AdvanceVisualAnimations, consumes a refresh request, presents
' the scene, then calls DispatchAnimationNotifications on the same UI thread.
' The host owns this scheduler; the engine does not retain it (no COM cycle).
' Currency is an eight-byte LARGE_INTEGER buffer; its scale cancels in the ratio.
#If TWINBASIC Then
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef counter As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As Currency) As Long
#Else
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef counter As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As Currency) As Long
#End If

Private mEngine As cWidgetEngine
Private mSchedulerReady As Boolean
Private mFramePending As Boolean
Private mDispatching As Boolean
Private mDispatchOutcome As VisualAnimationResult
Private mAnimations As Collection
Private mAnimationFrequency As Currency
Private mAnimationNotifications As Collection

Public Sub Initialise(ByVal engine As cWidgetEngine)
    If mSchedulerReady Or mDispatching Then Err.Raise 5, "cWidgetScheduler.Initialise", "Scheduler already active"
    If engine Is Nothing Then Err.Raise 5, "cWidgetScheduler.Initialise", "Engine required"
    If engine.Root Is Nothing Then Err.Raise 5, "cWidgetScheduler.Initialise", "Engine not initialised"
    Set mAnimations = New Collection
    Set mAnimationNotifications = New Collection
    Set mEngine = engine
    mAnimationFrequency = 0
    mFramePending = False
    mSchedulerReady = True
End Sub

Public Property Get Ready() As Boolean
    Ready = mSchedulerReady
End Property

Public Property Get FramePending() As Boolean
    FramePending = mFramePending
End Property

Public Property Get HasWork() As Boolean
    HasWork = mSchedulerReady And (mFramePending Or AnimationCount() > 0 Or NotificationCount() > 0)
End Property

Public Sub RequestWidgetRefresh()
    If Not mSchedulerReady Then Exit Sub
    mFramePending = True
End Sub

' Clear before presentation: a later refresh request must not be lost.
Public Function ConsumeRefresh() As Boolean
    If Not mSchedulerReady Then Exit Function
    ConsumeRefresh = mFramePending
    mFramePending = False
End Function

Public Function AnimationCount() As Long
    If Not mAnimations Is Nothing Then AnimationCount = mAnimations.Count
End Function

Public Function NotificationCount() As Long
    If Not mAnimationNotifications Is Nothing Then NotificationCount = mAnimationNotifications.Count
End Function

Public Sub AnimateVisual(ByVal visual As IVisual, _
                         ByVal propertyId As VisualAnimationProperty, _
                         ByVal destination As Double, _
                         ByVal durationMs As Long, _
                         Optional ByVal easing As VisualAnimationEasing = vaLinear)
    Dim animation As cVisualAnimation
    Set animation = StartVisualAnimation(visual, propertyId, destination, durationMs, easing)
End Sub

Public Function StartVisualAnimation(ByVal visual As IVisual, _
                         ByVal propertyId As VisualAnimationProperty, _
                         ByVal destination As Double, _
                         ByVal durationMs As Long, _
                         Optional ByVal easing As VisualAnimationEasing = vaLinear) As cVisualAnimation
    Dim rootVisual As IVisual
    Dim animation As cVisualAnimation, oldAnimation As cVisualAnimation
    Dim target As IVisual, started As Currency
    Dim i As Long

    If Not mSchedulerReady Then Err.Raise 5, "StartVisualAnimation", "Scheduler not ready"
    If Not mEngine.IsAttachedVisual(visual) Then Err.Raise 5, "StartVisualAnimation", "Visual is not attached"
    Set rootVisual = mEngine.Root
    If visual Is rootVisual Then Err.Raise 5, "StartVisualAnimation", "Cannot animate the root Canvas"
    If mAnimationFrequency <= 0 Then
        If QueryPerformanceFrequency(mAnimationFrequency) = 0 Or mAnimationFrequency <= 0 Then
            mAnimationFrequency = 0
            Err.Raise vbObjectError + 2060, "StartVisualAnimation", "Performance counter frequency unavailable"
        End If
    End If
    If QueryPerformanceCounter(started) = 0 Then
        Err.Raise vbObjectError + 2061, "StartVisualAnimation", "Performance counter unavailable"
    End If

    ' Validate the new request before touching existing tracks.
    Set animation = New cVisualAnimation
    Call animation.Initialise(visual, propertyId, destination, durationMs, easing, started)
    If mAnimations Is Nothing Then Set mAnimations = New Collection

    ' A no-op request still cancels a previous track for the same property.
    If Not animation.IsNoOp Then
        mAnimations.Add animation
    End If

    For i = mAnimations.Count To 1 Step -1
        Set oldAnimation = mAnimations(i)
        If Not oldAnimation Is animation Then
            Set target = oldAnimation.Target
            If target Is visual Then
                If oldAnimation.AnimatedProperty = propertyId Then Call RetireAnimation(i, vaReplaced)
            End If
        End If
    Next i
    ' A no-op is a successful, deferred completion, not a running track.
    If animation.IsNoOp Then Call QueueAnimationResult(animation, vaCompleted)
    Set StartVisualAnimation = animation
End Function

Private Sub QueueAnimationResult(ByVal animation As cVisualAnimation, _
                                 ByVal outcome As VisualAnimationResult)
    If animation.Result <> vaRunning Then Exit Sub
    If mAnimationNotifications Is Nothing Then Set mAnimationNotifications = New Collection
    mAnimationNotifications.Add animation
    Call animation.MarkFinished(outcome)
End Sub

Private Sub RetireAnimation(ByVal index As Long, ByVal outcome As VisualAnimationResult)
    Dim animation As cVisualAnimation
    Set animation = mAnimations(index)
    Call QueueAnimationResult(animation, outcome)
    mAnimations.Remove index
End Sub

Public Sub CancelAnimation(ByVal animation As cVisualAnimation)
    Dim item As cVisualAnimation, i As Long
    If animation Is Nothing Then Exit Sub
    If mAnimations Is Nothing Then Exit Sub
    For i = mAnimations.Count To 1 Step -1
        Set item = mAnimations(i)
        If item Is animation Then
            Call RetireAnimation(i, vaCancelled)
            Exit For
        End If
    Next i
End Sub

Public Sub StopAllAnimations()
    Dim i As Long
    If Not mAnimations Is Nothing Then
        For i = mAnimations.Count To 1 Step -1
            Call RetireAnimation(i, vaCancelled)
        Next i
    End If
End Sub

Public Sub CancelAnimationForVisual(ByVal visual As IVisual, _
                                    Optional ByVal outcome As VisualAnimationResult = vaCancelled)
    Dim animation As cVisualAnimation
    Dim current As IVisual
    Dim i As Long

    If visual Is Nothing Then Exit Sub
    If outcome <> vaCancelled And outcome <> vaDetached Then Err.Raise 5, "CancelAnimationForVisual", "Invalid cancellation outcome"
    If mAnimations Is Nothing Then Exit Sub
    For i = mAnimations.Count To 1 Step -1
        Set animation = mAnimations(i)
        Set current = animation.Target
        Do While Not current Is Nothing
            If current Is visual Then
                Call RetireAnimation(i, outcome)
                Exit Do
            End If
            Set current = current.Parent
        Loop
    Next i
End Sub

Public Sub AdvanceVisualAnimations()
    Dim animation As cVisualAnimation
    Dim target As IVisual
    Dim counter As Currency
    Dim i As Long

    If Not mSchedulerReady Or mDispatching Then Exit Sub
    If AnimationCount() = 0 Then Exit Sub
    If QueryPerformanceCounter(counter) = 0 Then
        Err.Raise vbObjectError + 2062, "AdvanceVisualAnimations", "Performance counter unavailable"
    End If

    ' All tracks use the same counter sample for this frame. Walk backwards
    ' so completed or detached tracks can be removed without skipping any.
    For i = mAnimations.Count To 1 Step -1
        Set animation = mAnimations(i)
        Set target = animation.Target
        If Not mEngine.IsAttachedVisual(target) Then
            Call RetireAnimation(i, vaDetached)
        ElseIf animation.Advance(counter, mAnimationFrequency, mFramePending) Then
            Call RetireAnimation(i, vaCompleted)
        End If
    Next i
End Sub

' Swap the queue before dispatch. Callbacks may add/cancel tracks, remove
' visuals, or shut down the host. New notifications wait for the next frame.
Public Sub DispatchAnimationNotifications()
    Dim batch As Collection, animation As cVisualAnimation
    Dim errNumber As Long, errDescription As String
    If Not mSchedulerReady Or mDispatching Then Exit Sub
    If NotificationCount() = 0 Then Exit Sub
    On Error GoTo Dispatch_Error
    Set batch = mAnimationNotifications
    Set mAnimationNotifications = New Collection
    mDispatching = True
    mDispatchOutcome = vaRunning
    For Each animation In batch
        If mSchedulerReady And mDispatchOutcome = vaRunning Then
            Call animation.DeliverFinished
        Else
            Call animation.DiscardNotification(mDispatchOutcome)
        End If
    Next animation
    mDispatching = False
    Exit Sub
Dispatch_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    ' Release references even in the detached batch on an unexpected error.
    If Not batch Is Nothing Then
        For Each animation In batch
            Call animation.DiscardNotification(vaFailed)
        Next animation
    End If
    mDispatching = False
    Err.Raise errNumber, "cWidgetScheduler.DispatchAnimationNotifications", errDescription
End Sub

Private Sub DiscardAnimations(ByVal outcome As VisualAnimationResult)
    Dim animation As cVisualAnimation
    If Not mAnimations Is Nothing Then
        For Each animation In mAnimations
            Call animation.DiscardNotification(outcome)
        Next animation
    End If
    If Not mAnimationNotifications Is Nothing Then
        For Each animation In mAnimationNotifications
            Call animation.DiscardNotification(outcome)
        Next animation
    End If
    Set mAnimations = Nothing
    Set mAnimationNotifications = Nothing
End Sub

' Recover from a failed host frame. The next explicit request can restart work.
Public Sub AbortFrame()
    If mDispatching Then mDispatchOutcome = vaFailed
    Call DiscardAnimations(vaFailed)
    mFramePending = False
End Sub

' Suppress pending callbacks and release track targets before tree destruction.
Public Sub Shutdown()
    If mDispatching Then mDispatchOutcome = vaShutdown
    mSchedulerReady = False
    mFramePending = False
    Call DiscardAnimations(vaShutdown)
    Set mEngine = Nothing
    mAnimationFrequency = 0
End Sub

Private Sub Class_Terminate()
    On Error GoTo Terminate_Error
    Call Shutdown
    Exit Sub
Terminate_Error:
    Debug.Print "cWidgetScheduler termination: "; Err.Number; Err.Description
End Sub
