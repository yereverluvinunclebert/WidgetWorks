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

Private Const WM_MOUSEMOVE = &H200
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONUP = &H202
Private Const WM_CANCELMODE = &H1F
Private Const WM_CAPTURECHANGED = &H215
Private Const MK_LBUTTON = &H1
Private Const MK_RBUTTON = &H2
Private Const MK_SHIFT = &H4
Private Const MK_CONTROL = &H8
Private Const MK_MBUTTON = &H10

Private Declare Function GetCapture Lib "user32" () As Long
Private Declare Function GetForegroundWindow Lib "user32" () As Long


' One controller per logical host. The native hook is installed separately.
Public Event WorkRequested()
Private mEngine As cWidgetEngine
Private mScheduler As cWidgetScheduler
Private mHwnd As Long
Private mActiveVisual As IVisual
' Drag state is separate from ordinary image mouse capture.
Private mDragCanvas As clsWidgetCanvas
Private mDragOffsetX As Double
Private mDragOffsetY As Double
Private mTraceDragging As Boolean
Private mTraceFirstMove As Boolean
Private mTracePositionLogged As Boolean

' Diagnostic build only. Disable this flag after the investigation.
Private Const TRACE_ON_START As Boolean = True

Friend Property Get Dragging() As Boolean
    Dragging = Not (mDragCanvas Is Nothing)
End Property

' Write only transitions, not every mouse move. This also works in an EXE
' without the IDE Immediate window. Logging must not interrupt input.
Private Sub TraceLine(ByVal message As String)
    Dim fileNumber As Integer
    Dim opened As Boolean
    Dim path As String
    If Not mTraceDragging Then Exit Sub
    On Error GoTo Trace_Error
    Debug.Print message
    path = Environ$("TEMP")
    If Len(path) = 0 Then Exit Sub
    fileNumber = FreeFile
    Open path & "\WidgetWorks-drag.log" For Append As #fileNumber
    opened = True
    Print #fileNumber, Format$(Now, "hh:nn:ss") & " " & message
    Close #fileNumber
    Exit Sub
Trace_Error:
    ' Diagnostic failure must not cancel a drag.
    On Error GoTo Trace_Exit
    If opened Then Close #fileNumber
Trace_Exit:
End Sub

Friend Sub TraceNativeState(ByVal message As String)
    If Not mTraceDragging Then Exit Sub
    Call TraceLine(message & " hwnd=" & CStr(mHwnd) & _
        " capture=" & CStr(GetCapture()) & _
        " foreground=" & CStr(GetForegroundWindow()) & _
        " dragging=" & CStr(Dragging))
End Sub

Public Property Get TraceDragging() As Boolean
    TraceDragging = mTraceDragging
End Property

Public Property Let TraceDragging(ByVal Value As Boolean)
    mTraceDragging = Value
End Property

Public Sub Initialise(ByVal hwnd As Long, ByVal engine As cWidgetEngine, _
                      ByVal scheduler As cWidgetScheduler)
    If mHwnd <> 0 Then Err.Raise 5, "cWidgetInput.Initialise", "Input already initialised"
    If hwnd = 0 Or engine Is Nothing Or scheduler Is Nothing Then Err.Raise 5, "cWidgetInput.Initialise", "Window, engine and scheduler required"
    If engine.Root Is Nothing Or Not scheduler.Ready Then Err.Raise 5, "cWidgetInput.Initialise", "Engine or scheduler not ready"
    Set mEngine = engine
    Set mScheduler = scheduler
    mHwnd = hwnd
    mTraceDragging = TRACE_ON_START
    Call TraceLine("--- Input initialised ---")
    Call TraceNativeState("Initial state")
End Sub

Public Property Get WindowHandle() As Long
    WindowHandle = mHwnd
End Property

' Detach native hook before calling Shutdown.
Public Sub Shutdown()
    Call CancelVisualCapture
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
    If mTraceDragging Then Call TraceLine("Drag hit: " & img.Name & " HasPressAction=" & CStr(img.HasPressAction))
    If img.HasPressAction Then Exit Function

    Set ancestor = visual.Parent
    Do While Not ancestor Is Nothing
        If TypeOf ancestor Is clsWidgetCanvas Then
            Set canvas = ancestor
            If mTraceDragging Then Call TraceLine("Ancestor: " & canvas.Name & _
                " Draggable=" & CStr(canvas.Draggable) & " Locked=" & CStr(canvas.Locked))
            If canvas Is mEngine.Root Then Exit Function
            If canvas.Draggable Then
                If canvas.Locked = 0 Then Set FindDragCanvas = canvas
                Exit Function
            End If
        End If
        Set ancestor = ancestor.Parent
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
    Set parent = canvas.Parent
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
    mTraceFirstMove = False
    mTracePositionLogged = False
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
    If mTraceDragging And Not mTracePositionLogged Then
        mTracePositionLogged = True
        Call TraceLine("First position changed: " & CStr(newX) & "," & CStr(newY) & _
            " FramePending=" & CStr(mScheduler.FramePending))
        RaiseEvent WorkRequested
        Call TraceLine("WorkRequested returned")
    Else
        RaiseEvent WorkRequested
    End If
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
        Set candidate = candidate.Parent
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
Friend Sub ProcessMessage(ByVal Msg As Long, ByVal wParam As Long, ByVal lParam As Long)
    Dim x As Long, y As Long
    Dim button As Integer, shift As Integer
    Dim visual As IVisual
    Dim rootCanvas As clsWidgetCanvas
    Dim errMessage As String
    If mHwnd = 0 Or mEngine Is Nothing Then Exit Sub
    On Error GoTo Input_Error
    Select Case Msg
        Case WM_MOUSEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP
            Set rootCanvas = mEngine.Root
            ' LPARAM contains two signed 16-bit client coordinates.
            x = lParam And &HFFFF&
            If x >= &H8000& Then x = x - &H10000
            y = (lParam And &H7FFF0000) \ &H10000
            If lParam < 0 Then y = y - &H8000&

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
                            If mTraceDragging Then Call TraceNativeState("Drag begin: " & mDragCanvas.Name)
                            Call SetCapture(mHwnd)
                            Call TraceNativeState("After SetCapture")
                            If GetCapture() <> mHwnd Then
                                Call ClearDragState
                            ElseIf Not mDragCanvas Is Nothing Then
                                mTraceFirstMove = True
                            End If
                            RaiseEvent WorkRequested
                            Exit Sub
                        End If
                        Call TraceLine("Drag not selected; ordinary image press")
                        Set mActiveVisual = visual
                        Call SetCapture(mHwnd)
                        If GetCapture() <> mHwnd Then Set mActiveVisual = Nothing
                        button = 1
                        Call visual.MouseDown(button, shift, x, y)
                    Else
                        Call TraceLine("Drag hit: no visual")
                    End If

                Case WM_MOUSEMOVE
                    If Not mDragCanvas Is Nothing Then
                        If mTraceDragging And mTraceFirstMove Then
                            Call TraceNativeState("Drag first move: button=" & CStr(button) & _
                                " x=" & CStr(x) & " y=" & CStr(y))
                            mTraceFirstMove = False
                        End If
                        If (button And 1) <> 0 And GetCapture() = mHwnd Then
                            Call UpdateCanvasDrag(x, y)
                        Else
                            Call TraceNativeState("Drag stopped: left button or capture lost")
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
                        Call TraceLine("Drag end: mouse up")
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
            If mTraceDragging And Not mDragCanvas Is Nothing Then Call TraceNativeState("Drag WM_CAPTURECHANGED: new hwnd=" & CStr(lParam))
            ' Another window took capture. Do not reacquire it here.
            Set mActiveVisual = Nothing
            Call ClearDragState

        Case WM_CANCELMODE
            If mTraceDragging And Not mDragCanvas Is Nothing Then Call TraceNativeState("Drag WM_CANCELMODE")
            Call CancelVisualCapture
    End Select

    Exit Sub
Input_Error:
    errMessage = "cWidgetInput: " & Err.Number & " - " & Err.Description
    Debug.Print errMessage
    Call TraceLine(errMessage)
    Call CancelVisualCapture
End Sub
