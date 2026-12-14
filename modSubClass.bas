Attribute VB_Name = "modSubClass"
'---------------------------------------------------------------------------------------
' Module    : modSubClass
' Author    : beededea
' Date      : 27/03/2026
' Purpose   : This module sub classes fullScreenForm to intercept mouse-move and mouse-down messages, performs hit-tests and raises events.
'---------------------------------------------------------------------------------------

Option Explicit

Public Declare Function SetWindowLong Lib "user32" Alias "SetWindowLongA" _
    (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long

Public Declare Function CallWindowProc Lib "user32" Alias "CallWindowProcA" _
    (ByVal lpPrevWndFunc As Long, ByVal hwnd As Long, ByVal Msg As Long, _
     ByVal wParam As Long, ByVal lParam As Long) As Long

Public Const GWL_WNDPROC = -4


Private Declare Function IsWindow Lib "user32" (ByVal hwnd As Long) As Long
Private mInput As cWidgetInput
Private mHookHwnd As Long
Private mPreviousProc As Long
Private mHookProc As Long

' WidgetWorks owns the native capture for a Canvas drag. In twinBASIC
' forwarding the handled WM_LBUTTONDOWN to the original form procedure
' was observed to generate WM_CAPTURECHANGED even with the same HWND.
' Consume only the owned drag gesture; forward ordinary form messages.
Private Const WM_MOUSEMOVE = &H200
Private Const WM_LBUTTONDOWN = &H201
Private Const WM_LBUTTONUP = &H202

Private Function ProcAddress(ByVal address As Long) As Long
    ProcAddress = address
End Function

' One active native subclass at a time in this demonstration bridge.
Public Sub AttachWidgetInput(ByVal inputHost As cWidgetInput)
    Dim hwnd As Long, previous As Long, callback As Long
    If Not mInput Is Nothing Then Err.Raise 5, "AttachWidgetInput", "Native input already attached"
    If inputHost Is Nothing Then Err.Raise 5, "AttachWidgetInput", "Input controller required"
    hwnd = inputHost.WindowHandle
    If hwnd = 0 Then Err.Raise 5, "AttachWidgetInput", "Input not initialised"
    If IsWindow(hwnd) = 0 Then Err.Raise 5, "AttachWidgetInput", "Invalid window"
    callback = ProcAddress(AddressOf SubclassProc)
    previous = SetWindowLong(hwnd, GWL_WNDPROC, callback)
    If previous = 0 Then Err.Raise 5, "AttachWidgetInput", "SetWindowLong failed: " & Err.LastDllError
    mHookHwnd = hwnd
    mPreviousProc = previous
    mHookProc = GetWindowLong(hwnd, GWL_WNDPROC)
    If mHookProc = 0 Then mHookProc = callback
    Set mInput = inputHost
End Sub

Public Sub DetachWidgetInput(ByVal inputHost As cWidgetInput)
    If mInput Is Nothing Then Exit Sub
    If Not mInput Is inputHost Then Err.Raise 5, "DetachWidgetInput", "Wrong input controller"
    If IsWindow(mHookHwnd) <> 0 Then
        ' Do not silently overwrite another subclass installed after ours.
        If GetWindowLong(mHookHwnd, GWL_WNDPROC) <> mHookProc Then Err.Raise 5, "DetachWidgetInput", "Another subclass is above this hook"
        If SetWindowLong(mHookHwnd, GWL_WNDPROC, mPreviousProc) = 0 Then Err.Raise 5, "DetachWidgetInput", "Could not restore window procedure"
    End If
    Set mInput = Nothing
    mHookHwnd = 0
    mPreviousProc = 0
    mHookProc = 0
End Sub

' AddressOf requires a standard-module callback in VB6. Keep the callback thin.
Public Function SubclassProc(ByVal hwnd As Long, ByVal Msg As Long, _
    ByVal wParam As Long, ByVal lParam As Long) As Long
    Dim inputHost As cWidgetInput
    Dim previous As Long
    Dim ownedDragMessage As Boolean
    Dim wasDragging As Boolean
    previous = mPreviousProc
    Set inputHost = mInput
    On Error GoTo Callback_Error
    If hwnd = mHookHwnd Then
        If Not inputHost Is Nothing Then
            wasDragging = inputHost.Dragging
            Call inputHost.ProcessMessage(Msg, wParam, lParam)
            Select Case Msg
                Case WM_LBUTTONDOWN
                    ownedDragMessage = inputHost.Dragging
                Case WM_MOUSEMOVE, WM_LBUTTONUP
                    ownedDragMessage = wasDragging
            End Select
            ' MouseUp can clear Dragging; use the pre-dispatch state for
            ' move/up so those messages cannot leak into the form handler.
            If ownedDragMessage Then
                SubclassProc = 0
                Exit Function
            End If
        End If
    End If
ForwardMessage:
    On Error GoTo 0
    If previous <> 0 And IsWindow(hwnd) <> 0 Then
        SubclassProc = CallWindowProc(previous, hwnd, Msg, wParam, lParam)
    End If
    Exit Function
Callback_Error:
    Debug.Print "SubclassProc: "; Err.Number; Err.Description
    Resume ForwardMessage
End Function
