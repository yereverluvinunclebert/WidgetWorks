VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cWidgetInput"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

#If TWINBASIC = 0 Then
Private Const WM_MOUSEMOVE = &H200
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONDBLCLK As Long = &H203
Private Const WM_LBUTTONUP = &H202
Private Const WM_CANCELMODE = &H1F
Private Const WM_CAPTURECHANGED = &H215
Private Const MK_LBUTTON = &H1
Private Const MK_RBUTTON = &H2
Private Const MK_SHIFT = &H4
Private Const MK_CONTROL = &H8
Private Const MK_MBUTTON = &H10

Private Declare Function GetCapture Lib "user32" () As Long
#End If

' One controller per logical host. The native hook is installed separately.
Public Event WorkRequested()
Private mEngine As cWidgetEngine
Private mScheduler As cWidgetScheduler
#If TWINBASIC Then
Private mHwnd As LongPtr
#Else
Private mHwnd As Long
#End If
Private mActiveVisual As IVisual
' Drag state is separate from ordinary image mouse capture.
Private mDragCanvas As clsWidgetCanvas
Private mDragOffsetX As Double
Private mDragOffsetY As Double

Private mSuspended As Boolean

' The native bridge snapshots this before processing move/up messages.
Friend Property Get Dragging() As Boolean
    Dragging = Not (mDragCanvas Is Nothing)
End Property

#If TWINBASIC Then
Public Sub Initialise(ByVal hwnd As LongPtr, ByVal engine As cWidgetEngine, _
                      ByVal scheduler As cWidgetScheduler)
#Else
Public Sub Initialise(ByVal hwnd As Long, ByVal engine As cWidgetEngine, _
                      ByVal scheduler As cWidgetScheduler)
#End If
    If mHwnd <> 0 Then Err.Raise 5, "cWidgetInput.Initialise", "Input already initialised"
    If hwnd = 0 Or engine Is Nothing Or scheduler Is Nothing Then Err.Raise 5, "cWidgetInput.Initialise", "Window, engine and scheduler required"
    If engine.root Is Nothing Or Not scheduler.Ready Then Err.Raise 5, "cWidgetInput.Initialise", "Engine or scheduler not ready"
    Set mEngine = engine
    Set mScheduler = scheduler
    mHwnd = hwnd
    mSuspended = False
End Sub

#If TWINBASIC Then
Public Property Get WindowHandle() As LongPtr
#Else
Public Property Get WindowHandle() As Long
#End If
    WindowHandle = mHwnd
End Property

' Detach the native hook before releasing controller dependencies.
Public Sub Shutdown()
    Call SuspendInput
    mHwnd = 0
    Set mScheduler = Nothing
    Set mEngine = Nothing
End Sub

' The nearest opted-in Canvas is the drag target. A locked target
' does not fall through to an outer Canvas. Never drag the root.
Private Function FindDragCanvas(ByVal visual As IVisual) As clsWidgetCanvas
    Dim ancestor As IVisual
    Dim canvas As clsWidgetCanvas
    Dim img As cImageGDIP

    ' The topmost alpha-hit image decides whether this is an action or a drag.
    ' Never search through an interactive image for a passive layer below it.
    If Not TypeOf visual Is cImageGDIP Then Exit Function
    Set img = visual
    If img.HasPressAction Then Exit Function

    Set ancestor = visual.parent
    Do While Not ancestor Is Nothing
        If TypeOf ancestor Is clsWidgetCanvas Then
            Set canvas = ancestor
            If canvas Is mEngine.root Then Exit Function
            If canvas.Draggable Then
                If canvas.Locked = 0 Then Set FindDragCanvas = canvas
                Exit Function
            End If
        End If
        Set ancestor = ancestor.parent
    Loop
End Function

' Map the host mouse position into the drag target's parent coordinate space.
' The target's Left and Top are expressed in that same space.
Private Sub DragParentPoint(ByVal canvas As clsWidgetCanvas, _
                            ByVal x As Long, ByVal y As Long, _
                            ByRef px As Double, ByRef py As Double)
    Dim parent As IVisual
    px = CDbl(x)
    py = CDbl(y)
    Set parent = canvas.parent
    If Not parent Is Nothing Then Call parent.HostToLocal(px, py)
End Sub

Private Sub BeginCanvasDrag(ByVal x As Long, ByVal y As Long)
    Dim px As Double, py As Double
    Call DragParentPoint(mDragCanvas, x, y, px, py)
    mDragOffsetX = px - mDragCanvas.Left
    mDragOffsetY = py - mDragCanvas.Top
End Sub

Private Sub ClearDragState()
    Set mDragCanvas = Nothing
    mDragOffsetX = 0
    mDragOffsetY = 0
End Sub

Private Sub UpdateCanvasDrag(ByVal x As Long, ByVal y As Long)
    Dim px As Double, py As Double
    Dim newX As Long, newY As Long

    If mDragCanvas Is Nothing Then Exit Sub
    If Not mDragCanvas.Draggable Or mDragCanvas.Locked <> 0 Or _
       Not mDragCanvas.EffectiveVisible Or Not mDragCanvas.EffectiveEnabled Or _
       mDragCanvas.EffectiveOpacity = 0 Then
        Call CancelVisualCapture
        Exit Sub
    End If

    ' Preserve the grab offset in parent-local coordinates, even if the
    ' parent is rotated. Round only when assigning the Long properties.
    Call DragParentPoint(mDragCanvas, x, y, px, py)
    newX = CLng(px - mDragOffsetX)
    newY = CLng(py - mDragOffsetY)

    If newX = mDragCanvas.Left And newY = mDragCanvas.Top Then Exit Sub
    mDragCanvas.Left = newX
    mDragCanvas.Top = newY
    Call mScheduler.RequestWidgetRefresh
    RaiseEvent WorkRequested
End Sub

' Release only capture belonging to our window. Clear the reference first,
' because ReleaseCapture can synchronously send WM_CAPTURECHANGED.
Public Sub CancelVisualCapture()
    Set mActiveVisual = Nothing
    Call ClearDragState
    If mHwnd <> 0 And GetCapture() = mHwnd Then Call ReleaseCapture
End Sub

' Return True if candidate is the target itself or a descendant.
Private Function IsWithinVisual(ByVal candidate As IVisual, _
                                ByVal target As IVisual) As Boolean
    Do While Not candidate Is Nothing
        If candidate Is target Then
            IsWithinVisual = True
            Exit Function
        End If
        Set candidate = candidate.parent
    Loop
End Function

Public Sub CancelCaptureForVisual(ByVal target As IVisual)
    Dim dragVisual As IVisual
    Set dragVisual = mDragCanvas

    If IsWithinVisual(mActiveVisual, target) Or _
       IsWithinVisual(dragVisual, target) Then
        Call CancelVisualCapture
    End If
End Sub

' The standard-module callback forwards host-client Windows messages here.
#If TWINBASIC Then
Friend Sub ProcessMessage(ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr)
#Else
Friend Sub ProcessMessage(ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long)
#End If
    Dim x As Long, y As Long
    Dim button As Integer, shift As Integer
    Dim visual As IVisual
    Dim rootCanvas As clsWidgetCanvas
    If mSuspended Then Exit Sub
    If mHwnd = 0 Or mEngine Is Nothing Then Exit Sub
    On Error GoTo Input_Error
    Select Case Msg
        Case WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_LBUTTONDBLCLK
            Set rootCanvas = mEngine.root
            ' LPARAM contains two signed 16-bit client coordinates.
#If TWINBASIC Then
            x = CLng(lParam And &HFFFF&)
#Else
            x = lParam And &HFFFF&
#End If
            If x >= &H8000& Then x = x - &H10000
#If TWINBASIC Then
            ' The sign of the high WORD, not the whole LPARAM, determines Y.
            y = CLng((lParam And &H7FFF0000) \ &H10000)
            #If Win64 Then
            If (lParam And &H80000000^) <> 0 Then y = y - &H8000&
#Else
            If (lParam And &H80000000) <> 0 Then y = y - &H8000&
#End If
#Else
            y = (lParam And &H7FFF0000) \ &H10000
            If lParam < 0 Then y = y - &H8000&
#End If

            If (wParam And MK_LBUTTON) <> 0 Then button = button Or 1
            If (wParam And MK_RBUTTON) <> 0 Then button = button Or 2
            If (wParam And MK_MBUTTON) <> 0 Then button = button Or 4
            If (wParam And MK_SHIFT) <> 0 Then shift = shift Or 1
            If (wParam And MK_CONTROL) <> 0 Then shift = shift Or 2

            Select Case Msg
                Case WM_LBUTTONDOWN
                    If Not mDragCanvas Is Nothing Or Not mActiveVisual Is Nothing Then Call CancelVisualCapture
                    If Not rootCanvas Is Nothing Then Set visual = rootCanvas.HitTest(x, y)
                    If Not visual Is Nothing Then
                        ' A passive image initiates dragging without Shift.
                        ' Interactive images always retain their own press action.
                        Set mDragCanvas = FindDragCanvas(visual)
                        If Not mDragCanvas Is Nothing Then
                            ' Manual dragging takes precedence over animation of this branch.
                            Call mScheduler.CancelAnimationForVisual(mDragCanvas)
                            Call BeginCanvasDrag(x, y)
                            Call SetCapture(mHwnd)
                            If GetCapture() <> mHwnd Then Call ClearDragState
                            RaiseEvent WorkRequested
                            Exit Sub
                        End If
                        Set mActiveVisual = visual
                        Call SetCapture(mHwnd)
                        If GetCapture() <> mHwnd Then Set mActiveVisual = Nothing
                        button = 1
                        Call visual.MouseDown(button, shift, x, y)
                    End If
                Case WM_LBUTTONDBLCLK
                    If Not mDragCanvas Is Nothing Or Not mActiveVisual Is Nothing Then Call CancelVisualCapture
                    If Not rootCanvas Is Nothing Then Set visual = rootCanvas.HitTest(x, y)
                    If Not visual Is Nothing Then
                        Set mActiveVisual = visual
                        Call SetCapture(mHwnd)
                        If GetCapture() <> mHwnd Then Set mActiveVisual = Nothing
                        button = 1
                        Call visual.DblClick
                    End If
                Case WM_MOUSEMOVE
                    If Not mDragCanvas Is Nothing Then
                        If (button And 1) <> 0 And GetCapture() = mHwnd Then
                            Call UpdateCanvasDrag(x, y)
                        Else
                            Call CancelVisualCapture
                        End If
                        Exit Sub
                    End If
                    ' During capture, send movement to the original pressed visual.
                    If Not mActiveVisual Is Nothing Then
                        Set visual = mActiveVisual
                    ElseIf Not rootCanvas Is Nothing Then
                        Set visual = rootCanvas.HitTest(x, y)
                    End If
                    If Not visual Is Nothing Then Call visual.MouseMove(button, shift, x, y)

                Case WM_LBUTTONUP
                    If Not mDragCanvas Is Nothing Then
                        Call UpdateCanvasDrag(x, y)
                        Call CancelVisualCapture
                        Exit Sub
                    End If
                    ' MouseUp does not depend upon another successful hit test.
                    Set visual = mActiveVisual
                    If Not visual Is Nothing Then
                        Call CancelVisualCapture
                        button = 1
                        Call visual.MouseUp(button, shift, x, y)
                    End If
            End Select

        Case WM_CAPTURECHANGED
            ' End capture on notification; never reacquire it here.
            ' The bridge consumes the custom drag gesture, preventing the
            ' original form procedure from competing for that capture.
            Set mActiveVisual = Nothing
            Call ClearDragState

        Case WM_CANCELMODE
            Call CancelVisualCapture
    End Select

    Exit Sub
Input_Error:
    Debug.Print "cWidgetInput: " & Err.Number & " - " & Err.Description
    Call CancelVisualCapture
End Sub

' Stop input and release our capture before restoring the native hook.
Friend Sub SuspendInput()
    mSuspended = True
    Call CancelVisualCapture

    If mHwnd <> 0 Then
        If GetCapture() = mHwnd Then _
            Err.Raise 5, "cWidgetInput.SuspendInput", "Native capture not released"
    End If
End Sub
