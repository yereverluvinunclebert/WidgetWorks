VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cWidgetEngine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Stage 8E1: visual-tree ownership and shared image resource access.
' No form, timer, window handle or application-specific event sink is required.
Private mRoot As clsWidgetCanvas
Private mImageList As cGdipImageList

Public Sub Initialise(ByVal imageList As cGdipImageList, _
                      ByVal rootName As String, _
                      ByVal rootWidth As Long, ByVal rootHeight As Long)
    If Not mRoot Is Nothing Then Err.Raise 5, "cWidgetEngine.Initialise", "Engine already initialised"
    If Not mImageList Is Nothing Then _
        Err.Raise 5, "cWidgetEngine.Initialise", "Image list still retained"
    If imageList Is Nothing Then Err.Raise 5, "cWidgetEngine.Initialise", "Image list required"
    If rootWidth <= 0 Or rootHeight <= 0 Then Err.Raise 5, "cWidgetEngine.Initialise", "Invalid root dimensions"
    Dim canvas As clsWidgetCanvas
    Set canvas = New clsWidgetCanvas
    canvas.Name = rootName
    canvas.width = rootWidth
    canvas.height = rootHeight
    Call imageList.AcquireUse
    Set mImageList = imageList
    Set mRoot = canvas
End Sub

Public Property Get root() As clsWidgetCanvas
    Set root = mRoot
End Property

' The host must not remove cached bitmaps while attached images borrow them.
Public Sub Shutdown()
    Dim child As IVisual
    If Not mRoot Is Nothing Then
        Do While mRoot.ChildCount > 0
            Set child = mRoot.GetChild(mRoot.ChildCount)
            Call DestroyVisual(child)
        Loop
    End If
    Set child = Nothing
    Set mRoot = Nothing
    If Not mImageList Is Nothing Then
        Call mImageList.ReleaseUse
        Set mImageList = Nothing
    End If
End Sub

Private Sub Class_Terminate()
    On Error GoTo Terminate_Error
    Call Shutdown
    Exit Sub
Terminate_Error:
    Debug.Print "cWidgetEngine termination: "; Err.Number; Err.Description
End Sub

Public Function IsAttachedVisual(ByVal visual As IVisual) As Boolean
    Dim current As IVisual, parent As IVisual, rootVisual As IVisual
    Dim parentCanvas As clsWidgetCanvas, item As IVisual
    Dim i As Long, found As Boolean

    If mRoot Is Nothing Then Exit Function
    Set rootVisual = mRoot
    Set current = visual
    Do While Not current Is Nothing
        If current Is rootVisual Then
            IsAttachedVisual = True
            Exit Function
        End If
        Set parent = current.parent
        If parent Is Nothing Then Exit Function
        If Not TypeOf parent Is clsWidgetCanvas Then Exit Function
        Set parentCanvas = parent
        found = False
        For i = 1 To parentCanvas.ChildCount
            Set item = parentCanvas.GetChild(i)
            If item Is current Then
                found = True
                Exit For
            End If
        Next i
        If Not found Then Exit Function
        Set current = parent
    Loop
End Function

' True for the branch itself or any of its attached descendants.
Public Function IsInBranch(ByVal visual As IVisual, ByVal branch As IVisual) As Boolean
    Dim current As IVisual
    If branch Is Nothing Then Exit Function
    If Not IsAttachedVisual(visual) Then Exit Function
    Set current = visual
    Do While Not current Is Nothing
        If current Is branch Then
            IsInBranch = True
            Exit Function
        End If
        Set current = current.parent
    Loop
End Function

' Names are a convenience, not identity. Duplicate names are allowed,
' but an ambiguous name lookup is rejected instead of choosing arbitrarily.
' A missing name returns Nothing. Search includes the root.
Public Function FindCanvas(ByVal thisName As String) As clsWidgetCanvas
    Dim match As clsWidgetCanvas
    If Not mRoot Is Nothing Then Call FindCanvasIn(mRoot, thisName, match)
    Set FindCanvas = match
End Function

Private Sub FindCanvasIn(ByVal canvas As clsWidgetCanvas, _
                         ByVal thisName As String, ByRef match As clsWidgetCanvas)
    Dim child As IVisual, childCanvas As clsWidgetCanvas
    Dim i As Long
    If StrComp(canvas.Name, thisName, vbTextCompare) = 0 Then
        If Not match Is Nothing Then Err.Raise 5, "cWidgetEngine.FindCanvas", "Ambiguous canvas name: " & thisName
        Set match = canvas
    End If
    For i = 1 To canvas.ChildCount
        Set child = canvas.GetChild(i)
        If TypeOf child Is clsWidgetCanvas Then
            Set childCanvas = child
            Call FindCanvasIn(childCanvas, thisName, match)
        End If
    Next i
End Sub

Public Function CreateCanvas(ByVal parentCanvas As clsWidgetCanvas, _
                             ByVal thisName As String, _
                             ByVal thisX As Long, ByVal thisY As Long, _
                             ByVal thisWidth As Long, ByVal thisHeight As Long, _
                             Optional ByVal thisDraggable As Boolean = False) As clsWidgetCanvas
    Dim canvas As clsWidgetCanvas
    
    If Not IsAttachedVisual(parentCanvas) Then Err.Raise 5, "CreateCanvas", "Parent is not in the visual tree"
    If thisWidth <= 0 Or thisHeight <= 0 Then Err.Raise 5, "CreateCanvas", "Invalid canvas dimensions"

    Set canvas = New clsWidgetCanvas
    With canvas
        .Name = thisName
        .Left = thisX
        .Top = thisY
        .width = thisWidth
        .height = thisHeight
        .Draggable = thisDraggable
    End With

    parentCanvas.AddChild canvas
    Set CreateCanvas = canvas
End Function

Public Function CreateImage(ByVal parentCanvas As clsWidgetCanvas, _
                            ByVal thisKey As String, _
                            ByVal thisX As Long, ByVal thisY As Long, _
                            ByVal thisWidth As Long, ByVal thisHeight As Long, _
                            ByVal thisName As String, _
                            Optional ByVal thisOpacity As Integer = 100, _
                            Optional ByVal thisTooltip As String = "") As cImageGDIP
    Dim img As cImageGDIP
    Dim cleanupDescription As String
    
#If TWINBASIC Then
    Dim thisBitmap As LongPtr, attached As Boolean
#Else
    Dim thisBitmap As Long, attached As Boolean
#End If
    Dim errNumber As Long, errDescription As String

    On Error GoTo CreateImage_Error

    If Not IsAttachedVisual(parentCanvas) Then Err.Raise 5, , "Parent is not in the visual tree"
    If mImageList Is Nothing Then Err.Raise 5, , "Image list not initialised"
    If thisWidth <= 0 Or thisHeight <= 0 Then Err.Raise 5, , "Invalid image dimensions"
    If thisOpacity < 0 Or thisOpacity > 100 Then Err.Raise 5, , "Invalid image opacity"

    If Not mImageList.Exists(thisKey) Then Err.Raise 5, , "Unknown bitmap key: " & thisKey
    thisBitmap = mImageList.bitmap(thisKey)
    If thisBitmap = 0 Then Err.Raise 5, , "Unknown bitmap key: " & thisKey

    Set img = New cImageGDIP
    With img
        .bitmap = thisBitmap
        .Left = thisX
        .Top = thisY
        .width = thisWidth
        .height = thisHeight
        .Name = thisName
        .opacity = thisOpacity
        .Tooltip = thisTooltip
    End With

    parentCanvas.AddChild img
    attached = True
    Call img.LockBitmap
    Set CreateImage = img
    Exit Function

CreateImage_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    Resume CreateImageCleanup

CreateImageCleanup:
    On Error GoTo CreateImageCleanup_Error

    ' Release the borrowed handle before removing the visual from its owner.
    If Not img Is Nothing Then
        Call img.UnlockBitmap
        img.bitmap = 0
    End If

    If attached Then Call parentCanvas.RemoveChild(img)

    On Error GoTo 0
    Err.Raise errNumber, "CreateImage", errDescription

CreateImageCleanup_Error:
    cleanupDescription = Err.Description
    Err.Raise errNumber, "CreateImage", errDescription & _
              " | rollback failed: " & cleanupDescription
End Function

' Host must first cancel animation/capture and detach its event sinks.
Public Sub RemoveVisual(ByVal visual As IVisual)
    Dim rootVisual As IVisual

    If Not IsAttachedVisual(visual) Then Err.Raise 5, "cWidgetEngine.RemoveVisual", "Visual is not in the tree"
    Set rootVisual = mRoot
    If visual Is rootVisual Then Err.Raise 5, "cWidgetEngine.RemoveVisual", "Cannot remove the root canvas"
    Call DestroyVisual(visual)
End Sub

Private Sub DestroyVisual(ByVal visual As IVisual)
    Dim parentCanvas As clsWidgetCanvas, canvas As clsWidgetCanvas
    Dim child As IVisual, img As cImageGDIP

    Set parentCanvas = visual.parent

    If TypeOf visual Is clsWidgetCanvas Then
        Set canvas = visual
        Do While canvas.ChildCount > 0
            Set child = canvas.GetChild(canvas.ChildCount)
            Call DestroyVisual(child)
        Loop
    ElseIf TypeOf visual Is cImageGDIP Then
        Set img = visual
        img.UnlockBitmap
        img.bitmap = 0
    Else
        Err.Raise 5, "DestroyVisual", "Unsupported visual type"
    End If

    ' RemoveChild breaks both sides of the parent/child relationship.
    parentCanvas.RemoveChild visual
End Sub
