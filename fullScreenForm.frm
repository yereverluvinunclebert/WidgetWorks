VERSION 5.00
Begin VB.Form fullScreenForm 
   BorderStyle     =   0  'None
   ClientHeight    =   3135
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   209
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   312
   Begin VB.Timer tmrWidgetFrame 
      Enabled         =   0   'False
      Interval        =   16
      Left            =   3540
      Top             =   2220
   End
   Begin VB.Label lblForm 
      Caption         =   "This form is made invisible at runtime and unused except for timers"
      Height          =   735
      Left            =   390
      TabIndex        =   0
      Top             =   2220
      Width           =   2145
   End
End
Attribute VB_Name = "fullScreenForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'---------------------------------------------------------------------------------------
' Module    : fullScreenForm
' Author    : beededea
' Date      : 29/03/2026
' Purpose   : fullScreenForm.form_load         The main program entry point
'---------------------------------------------------------------------------------------
'
' Main program classes & modules:
'   fullScreenForm        The main VB6 form that provides the main program entry point. The form itself is invisible and used solely as a code holder for some routines.
'   cImageGDIP            The main class that provides the image properties, hit testing and raising events, uses GDI+ to paint.
'   cImageEventHost       Eventhost bridge class to capture/enable withEvents for all the images of type cImageGDIP within the collection.
'   MenuForm              Not visible at runtime, provides a right click menu to the main form.
'   modAPIDeclarations    Module containing all the API declarations specific to this program not already declared elsewhere.
'   modMain               This module, containing useful public routines used by this program
'   modSubClass           This module sub classes fullScreenForm to intercept mouse-move and mouse-down messages, performs hit-tests and raises events.
'   modWindowAPI          Module that may provide a user-created window rather than a VB6 form (currently unused).

' Supporting classes & modules:

'   cGdipImageList        Wrapper class for VB6 alone giving a 'Richclient' imageList interface to a collection whilst using GDI+ to load, resize and read images from it.
'   cTBImageList          As above but using a native TwinBasic collection whilst still using GDI+ to resize images where needed.
'   Dictionary            Christian Buse's Scripting.Dictionary (collection) replacement.
'   mGDIPImageList        Module to support cGdipImageList & cTBImageList, subs, functions and API declarations.

'   cImageEventHost       An event bridge helper class between the collection of images and the cImageGDIP image types to sink events.

'   clsWidgetCanvas       A fundamental canvas object acting as a parent for the child images using the IVisual interface to implement common methods and properties in clsvisualBase.cls
'                         an equivalent to the
'   IVisual               Defines the Base Visual Object interface class that is used by both clsWidgetCanvas and cImageGDIP.
'   clsVisualBase         A supporting class that contains the logic for positioning/handling of either a canvas or an image maintaining their positional and other relationships to its parent
'                         through the use of the common Ivisual interface that is implemented within both clsWidgetCanvas and cImageGDIP.

' The critical parts of this program are:

' addSingleImagesToImageList - that loads the PNGs into a dictionary collection (imageList).
' addSingleImagesToFullScreenDisplay - that puts single images on the pre-prepared screen using the addThisImage routine.
' InitialiseImageSurfacesFromXML - that puts mutiple images on screen from an XML definition, using the addThisImage routine.
' SubclassProc - the routine from which all hit tests and event trapping is initiated.

' Description:

' Transparent Cairo, despite what the name says it is currently a lightweight GDI+ widget engine, Cairo will come later.

' Program uses GDI+ to read transparent PNGs from a folder into a dictionary. The details of each image are stored in an XML file,
' which is read line by line and used to identify and place each transparent image layer on screen in the correct location and order.
' The dictionary is Christian Buse's - VBA Dictionary. The data for each PNG is loaded as a ADODB.Stream object and GDI+ is used to
' resize and place an image into a dictionary and from that, onto the screen. The main VB6 form is invisible and appears unused, but
' it exists as a receptacle to allow GDI+ to paint images directly to the device context associated with the form, ie. the screen.
' The form is sub-classed, ie. messages to and from the window are intercepted to allow manual handling of mouse events, hit-testing
' and raising of events, replicating what would occur if we were using VB6 controls. Each image layer is represented by one persistent
' cImageGDIP object, used for painting and retained in the hit-test collection and by an event host. The bounds and transparency
' determine which image layer has been clicked. The event host acts as an event sink for that same image object.
'
' For a multi-platform graphics alternative, Cairo will eventually be be an option that can be selected to read and place the images
' on screen but GDI+ is being used in the interim as it is easier to implement, allowing program construction and to prove the
' utility of the program until the Cairo code is complete and working. When Cairo is implemented GDI+ will probably still be used to
' resize and load the images into the various collections.

' Credits:

' Olaf Schmidt -
' Christian Buse - VBA Dictionary
' Andrew Heinlein  - creating a custom window
' Joaquim - Color Matrix

Option Explicit

Private mEngine As cWidgetEngine
Private mEventHostCollection As Collection
Private mGaugeCanvas As clsWidgetCanvas
Private mDemoCanvas As clsWidgetCanvas
Private mNextEventIndex As Long
Private Const GAUGE_CANVAS_NAME As String = "CPU gauge"

' Stage 8D2: one UI-thread frame scheduler and independent property animations.
' Currency provides an eight-byte buffer for the Win32 LARGE_INTEGER outputs.
' Its fixed-point scaling cancels when the counter difference is divided by frequency.
Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef counter As Currency) As Long
Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As Currency) As Long

Private mSchedulerReady As Boolean
Private mFramePending As Boolean
Private mFrameBusy As Boolean
Private mScheduledFrames As Double
Private mAnimations As Collection
Private mAnimationFrequency As Currency
' Terminal tracks wait here until collection traversal and rendering finish.
Private mAnimationNotifications As Collection
Private WithEvents mDemoPuffScale As cVisualAnimation
Attribute mDemoPuffScale.VB_VarHelpID = -1
Private WithEvents mDemoPuffFade As cVisualAnimation
Attribute mDemoPuffFade.VB_VarHelpID = -1
Private WithEvents mDemoWatch As cVisualAnimation
Attribute mDemoWatch.VB_VarHelpID = -1
Private mWatchReturn As Boolean
Private mWatchStart As Long
Private mWatchDuration As Long


'---------------------------------------------------------------------------------------
' Procedure : Form_Load
' Author    : beededea
' Date      : 18/03/2026
' Purpose   : calls vbFormSetup to allow the program to be VB6 or user-created custom form based
'---------------------------------------------------------------------------------------
'
Private Sub Form_Load()

    On Error GoTo Form_Load_Error
    
    Call vbFormSetup
    
    On Error GoTo 0
    Exit Sub

Form_Load_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_Load of Form fullScreenForm"

End Sub


'---------------------------------------------------------------------------------------
' Procedure : vbFormSetup
' Author    : beededea
' Date      : 16/03/2026
' Purpose   : Used by VB6 fullScreenForm.Form_Load or user-created custom form via Main
'---------------------------------------------------------------------------------------
Public Sub vbFormSetup()

    Dim sWidgetOpacity As String: sWidgetOpacity = vbNullString
    Dim sWidgetZOrder As String: sWidgetZOrder = vbNullString

    On Error GoTo vbFormSetup_Error

    hVBFormHwnd = fullScreenForm.hwnd
    thisHDC = fullScreenForm.hDC
    sWidgetOpacity = "100"
    sWidgetZOrder = "2"
    CanvasName = "Transparent Cairo"
    
    ' standard VB6 collection used for event capture
    Set mEventHostCollection = New Collection
    mNextEventIndex = 0
    
    ' subclass the form to capture events
    gFormHwnd = fullScreenForm.hwnd
    gPrevWndProc = SetWindowLong(fullScreenForm.hwnd, GWL_WNDPROC, AddressOf SubclassProc)
    
    ' check the selected monitor properties and determine the number of twips per pixel for this screen
    Call monitorProperties
    
    ' resolve VB6 sizing width bug
    Call resolveVB6SizeBug ' requires MonitorProperties to be in place above to assign a value to screenTwipsPerPixelY
    
    'set the main form upon which the dock resides to the size of the whole monitor, has to be done in twips
    Call setInvisibleFormDimensions
        
    ' update some characteristics for the underlying invisible form
    Call setWindowCharacteristics(sWidgetZOrder, sWidgetOpacity)
    
    ' The image list starts GDI+ and remains alive until the drawing surface is released.
    Set thisImageList = New cGdipImageList
    If lngGDI = 0 Then Err.Raise vbObjectError + 2030, , "GDI+ startup failed"
    
    ' sets bmpInfo object to create a bitmap of the whole screen size and get a handle to the Device Context
    Call createGDIStructures
    
    ' create a canvas root object
    Set mEngine = New cWidgetEngine
    Call mEngine.Initialise(thisImageList, CanvasName, 900, 750)
    Set Root = mEngine.Root  ' Compatibility alias for renderer and subclass
    Root.Tooltip = "Test widget"
    
    ' add single images to image list (dictionary)
    Call addSingleImagesToImageList

    'creates a bitmap section in memory that applications can write to directly
    Call createNewGDIPBitmap ' allocate the drawing surface once
    
    ' Create the visual objects from the pre-loaded image dictionary.
    Call addSingleImagesToFullScreenDisplay
    
    'load the XML image data (previously extracted directly from the PSD)
    Call InitialiseImageSurfacesFromXML
    
    ' Render the complete visual tree and present the finished bitmap once.
    Call RedrawWidgets
    mScheduledFrames = 0
    Set mAnimations = New Collection
    Set mAnimationNotifications = New Collection
    mAnimationFrequency = 0
    mSchedulerReady = True
    
    ' now we paint the image using Cairo, (unfinished) Cairo HAS to load from file as the process to get Cairo to load from a collection is rather tricky using VB6 (Cairo requires a callback as input)
    'Call drawAlphaPngCairo(GetDC(0&), hVBFormHwnd, App.Path & "\player.png", 50, 350)

    Call TestIndependentEngine

    On Error GoTo 0
    Exit Sub

vbFormSetup_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure vbFormSetup of Module modMain"

End Sub
'---------------------------------------------------------------------------------------
' Procedure : Form_MouseUp
' Author    : beededea
' Date      : 18/03/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)

    On Error GoTo Form_MouseUp_Error

    If Button = 2 Then 'right click to display a menu
        PopupMenu menuForm.mnuMainMenu, vbPopupMenuRightButton
    End If

    On Error GoTo 0
    Exit Sub

Form_MouseUp_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Form_MouseUp of Form fullScreenForm"

End Sub



'---------------------------------------------------------------------------------------
' Procedure : Form_Unload
' Author    : beededea
' Date      : 29/03/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Form_Unload_Error

    Call ReleaseVisuals
    Call ReleaseDrawingSurface

    ' Release the resource owner last. Its Class_Terminate clears the
    ' image list and shuts down GDI+ when the last list is released.
    Set thisImageList = Nothing

    ' The form owns its HDC; do not release it using ReleaseDC.
    thisHDC = 0
    hVBFormHwnd = 0
    gFormHwnd = 0

    Unload menuForm
    Exit Sub

Form_Unload_Error:
    Cancel = 1
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in Form_Unload of fullScreenForm"
End Sub

    





Public Sub ReleaseVisuals()
    Dim eventHost As cImageEventHost

    ' Stop scheduled work and native input before dismantling the tree.
    mSchedulerReady = False
    tmrWidgetFrame.Enabled = False
    mFramePending = False
    Call DiscardAnimations(vaShutdown)
    If gPrevWndProc <> 0 Then
        SetWindowLong Me.hwnd, GWL_WNDPROC, gPrevWndProc
        gPrevWndProc = 0
    End If
    Call CancelVisualCapture(Me.hwnd)

    ' Application event sinks are owned by the host, not by the engine.
    If Not mEventHostCollection Is Nothing Then
        For Each eventHost In mEventHostCollection
            If Not eventHost.bubblingEventImg Is Nothing Then
                ' Defensive cleanup for any legacy sink outside the tree.
                If Not IsAttachedVisual(eventHost.bubblingEventImg) Then
                    eventHost.bubblingEventImg.UnlockBitmap
                    eventHost.bubblingEventImg.bitmap = 0
                End If
                Set eventHost.bubblingEventImg = Nothing
            End If
        Next eventHost
    End If
    Set mEventHostCollection = Nothing
    Set mDemoCanvas = Nothing
    Set mGaugeCanvas = Nothing
    If Not mEngine Is Nothing Then Call mEngine.Shutdown
    Set Root = Nothing
    Set mEngine = Nothing
    ' The form still retains thisImageList until after ReleaseDrawingSurface.
End Sub


' ----------------------------------------------------------------
' Procedure : InitialiseImageSurfacesFromXML
' Purpose   :  Creates a GDIP surface object from each and every PSD layer in the PSD file.
'              For all the interactive UI elements it creates surface objects with corresponding keynames,
'              locations and sizes as per the original PSD for each layer. The surfaces are populated from PNGs whose metric
'              data are held in an extracted XML file. It creates an instance of each image using the cImageGDIP class
'
'              The images are stored as GDIP images within an imageList.
'
'              NOTE: The XML data is created using the Create Widget 2.0.js using Photoshop and the PSD found in the RES folder.
'              The XML file is renamed from .KON and placed in the RES folder.
'
' Procedure Kind: Sub
' Procedure Access: Public
' Author: beededea
' Date: 28/08/2025
' ----------------------------------------------------------------
Public Sub InitialiseImageSurfacesFromXML()

    'Dim answer As VbMsgBoxResult
    Dim answerMsg  As String: answerMsg = vbNullString

    Dim num_results As Integer: num_results = 0
    Dim windowWidth As String: windowWidth = vbNullString
    Dim windowHeight As String: windowHeight = vbNullString
    Dim sSrc  As String: sSrc = vbNullString
    Dim sName As String: sName = vbNullString
    Dim sWidth As String: sWidth = vbNullString
    Dim sHeight As String: sHeight = vbNullString
'    Dim sHOffset As String: sHOffset = vbNullString
'    Dim sVOffset As String: sVOffset = vbNullString
    Dim sOpacity As String: sOpacity = vbNullString
    Dim Width As Long: Width = 0
    Dim Height As Long: Height = 0
    Dim hOffset As Long: hOffset = 0
    Dim vOffset As Long: vOffset = 0
    Dim Opacity As Integer: Opacity = 0
    Dim someOpacity As Double: someOpacity = 0
    Dim xmlFileToLoad As String: xmlFileToLoad = vbNullString
    Dim pngFileToLoad As String: pngFileToLoad = vbNullString
    
    Dim nodeList As MSXML2.IXMLDOMNodeList
    Dim objxmldoc As MSXML2.DOMDocument60
   
    Set objxmldoc = New MSXML2.DOMDocument60
    
    Dim node As MSXML2.IXMLDOMNode
    Dim MainNode As MSXML2.IXMLDOMNode
'    Dim ImageNode As MSXML2.IXMLDOMNode
'    Dim ImageNodes As MSXML2.IXMLDOMNodeList

    On Error GoTo InitialiseImageSurfacesFromXML_Error
    
    someOpacity = Val(sOpacity) / 100
    xmlFileToLoad = App.Path & "\RES\CPUimagesXML.xml"
    'xmlFileToLoad = App.Path & "\RES\clockcalendarimagesXML.xml"
    
    If fFExists(xmlFileToLoad) Then
        objxmldoc.Load xmlFileToLoad
    Else
        MsgBox "The XML file that contains the image data is missing " & xmlFileToLoad
    End If
    
    ' obtain the overall widget width and height
    Set MainNode = objxmldoc.selectSingleNode("widget/window")
            
    windowWidth = MainNode.selectSingleNode("@width").Text
    windowHeight = MainNode.selectSingleNode("@height").Text

    ' The XML layers form one logical widget. Start at the original origin.
    If Not mGaugeCanvas Is Nothing Then Exit Sub
    Set mGaugeCanvas = CreateCanvas(Root, GAUGE_CANVAS_NAME, 0, 0, _
                                    CLng(Val(windowWidth)), CLng(Val(windowHeight)), True)

    ' get the image values from the XML data, the num results should be non-zero
    Set nodeList = objxmldoc.selectNodes("widget/window/image")
    num_results = nodeList.Length
    
    ' no results found, go on as normal using the sampling interval
    If num_results = 0 Then
        answerMsg = "1. There is a problem with the XML data file that describes the image, seems to contain no valid data"
        'msgBoxA answerMsg, vbOKOnly + vbExclamation, "XML Warning", True, "InitialiseImageSurfacesFromXMLPollingWarning"
        MsgBox answerMsg
        Exit Sub ' Return
    End If

    If Not nodeList Is Nothing Then
         For Each node In nodeList
         
            On Error Resume Next
            
            sSrc = node.selectSingleNode("@src").Text
            sSrc = Replace(sSrc, "/", "\")
            sName = node.selectSingleNode("@name").Text
                        
            sWidth = node.selectSingleNode("@width").Text
            If sWidth <> "" Then
                If InStr(sWidth, " px") Then
                    Width = CLng(Left$(sWidth, (InStr(sWidth, " px") - 1)))
                Else
                    Width = CLng(sWidth)
                End If
            Else
                Width = 0
            End If
            
            sHeight = node.selectSingleNode("@height").Text
            If sHeight <> "" Then
                If InStr(sHeight, " px") Then
                    Height = CLng(Left$(sHeight, (InStr(sHeight, " px") - 1)))
                Else
                    Height = CLng(sHeight)
                End If
            Else
                Height = 0
            End If
            hOffset = CLng(node.selectSingleNode("@hOffset").Text)
            vOffset = CLng(node.selectSingleNode("@vOffset").Text)
            Opacity = CInt(node.selectSingleNode("@opacity").Text) / 2.55
            
            On Error GoTo InitialiseImageSurfacesFromXML_Error
            
            If Opacity > 0 Then ' only handles layers that have an opacity greater than 0 - need to note this for the future, this will cause a problem!
            
               'add each current Layer path and surface object into the global ImageList collection (using LayerPath as the ImageKey)
                pngFileToLoad = App.Path & "\Res\" & sSrc
                If fFExists(pngFileToLoad) Then
                    
                    ' add the image named in the XML to the image list
                    If Not thisImageList.Exists(sName) Then _
                        thisImageList.AddImage sName, pngFileToLoad
                        
                    ' create an image object and write it to the full screen bitmap
                    Call addThisImage(GAUGE_CANVAS_NAME, sName, hOffset, vOffset, Width, Height, sName, Opacity, vbNullString, False)
                    
                Else
                    MsgBox "Error, this PNG resource file seems to be missing " & pngFileToLoad
                End If

            End If
          Next node
    End If
   
    'Cleanup
    Set nodeList = Nothing
    Set MainNode = Nothing
    
    On Error GoTo 0
    Exit Sub

InitialiseImageSurfacesFromXML_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure InitialiseImageSurfacesFromXML, line " & Erl & "."

End Sub



'---------------------------------------------------------------------------------------
' Procedure : registerImageEvents
' Author    : beededea
' Date      : 24/03/2026
' Purpose   : Caches image alpha and registers an event sink for an existing image.
'
'---------------------------------------------------------------------------------------
'
Public Sub registerImageEvents(ByVal img As cImageGDIP, _
                               Optional ByVal alphaPrepared As Boolean = False)
    Dim eventHost As cImageEventHost
    Dim errNumber As Long, errDescription As String

    On Error GoTo registerImageEvents_Error

    ' Cache alpha for hit testing; no native lock remains after this call.
    If Not alphaPrepared Then img.LockBitmap

    Set eventHost = New cImageEventHost
    ' A monotonically increasing ID is not a collection position.
    mNextEventIndex = mNextEventIndex + 1
    eventHost.index = mNextEventIndex
    eventHost.Name = img.Name
    Set eventHost.bubblingEventImg = img
    mEventHostCollection.Add eventHost
    Exit Sub

registerImageEvents_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not eventHost Is Nothing Then Set eventHost.bubblingEventImg = Nothing
    Err.Raise errNumber, "registerImageEvents", errDescription
End Sub


Public Function FindCanvas(ByVal thisName As String) As clsWidgetCanvas
    If Not mEngine Is Nothing Then Set FindCanvas = mEngine.FindCanvas(thisName)
End Function


'---------------------------------------------------------------------------------------
' Procedure : addThisImage
' Author    : beededea
' Date      : 27/03/2026
' Purpose   : From the previously populated image list, creates an image of type cImageGDIP with associated properties,
'             then adds hit testing and event handling for each layer
'---------------------------------------------------------------------------------------
'
Public Sub addThisImage(ByVal thisCanvasName As String, ByVal thisKey As String, ByVal thisX As Long, ByVal thisY As Long, ByVal thisWidth As Long, ByVal thisHeight As Long, ByVal thisName As String, ByVal thisOpacity As Integer, ByVal thisTooltip As String, ByVal thisRefresh As Boolean)
    Dim img As cImageGDIP
    Dim parentCanvas As clsWidgetCanvas

    On Error GoTo addThisImage_Error

    ' Preserve the existing name-based API for the original loaders.
    Set parentCanvas = FindCanvas(thisCanvasName)
    If parentCanvas Is Nothing Then Err.Raise 5, , "Unknown canvas: " & thisCanvasName
    Set img = CreateImage(parentCanvas, thisKey, thisX, thisY, thisWidth, _
                          thisHeight, thisName, thisOpacity, thisTooltip)
    If thisRefresh Then Call RedrawWidgets
    Exit Sub

addThisImage_Error:
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure addThisImage of Form fullScreenForm"
End Sub



    
'---------------------------------------------------------------------------------------
' Procedure : addSingleImagesToFullScreenDisplay
' Author    : beededea
' Date      : 18/03/2026
' Purpose   : paint the images using GDI+ extracting the image from the pre-loaded dictionary/imageList
'             populate the hitlist collection with an image and size/location parameters
'             populate the event collection
'---------------------------------------------------------------------------------------
'
Public Sub addSingleImagesToFullScreenDisplay()
    
    On Error GoTo addSingleImagesToFullScreenDisplay_Error

    Call addThisImage(CanvasName, "tardis", 750, 250, 200, 200, "tardis", 100, vbNullString, False)
    Call addThisImage(CanvasName, "player", 950, 250, 200, 200, "player", 100, vbNullString, False)

    On Error GoTo 0
    Exit Sub

addSingleImagesToFullScreenDisplay_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure addSingleImagesToFullScreenDisplay of Module modMain"
End Sub

' Stage 5: move the logical gauge without modifying any individual image offsets.
Public Sub MoveGauge(ByVal x As Long, ByVal y As Long)
    If mGaugeCanvas Is Nothing Then Exit Sub
    Call CancelAnimationForVisual(mGaugeCanvas)
    mGaugeCanvas.Left = x
    mGaugeCanvas.Top = y
    Call RedrawWidgets
End Sub


' Stage 8B: object-based visual creation and removal.
' The existing name-based loader delegates to these routines.
' Use the returned objects to identify visuals, not their names or bitmap handles.

Private Function IsAttachedVisual(ByVal visual As IVisual) As Boolean
    If Not mEngine Is Nothing Then IsAttachedVisual = mEngine.IsAttachedVisual(visual)
End Function

Public Function CreateCanvas(ByVal parentCanvas As clsWidgetCanvas, _
                             ByVal thisName As String, _
                             ByVal thisX As Long, ByVal thisY As Long, _
                             ByVal thisWidth As Long, ByVal thisHeight As Long, _
                             Optional ByVal thisDraggable As Boolean = False) As clsWidgetCanvas
    If mEngine Is Nothing Then Err.Raise 5, "CreateCanvas", "Engine not initialised"
    Set CreateCanvas = mEngine.CreateCanvas(parentCanvas, thisName, thisX, thisY, _
                                            thisWidth, thisHeight, thisDraggable)
End Function

Public Function CreateImage(ByVal parentCanvas As clsWidgetCanvas, _
                            ByVal thisKey As String, _
                            ByVal thisX As Long, ByVal thisY As Long, _
                            ByVal thisWidth As Long, ByVal thisHeight As Long, _
                            ByVal thisName As String, _
                            Optional ByVal thisOpacity As Integer = 100, _
                            Optional ByVal thisTooltip As String = "") As cImageGDIP
    Dim img As cImageGDIP
    Dim errNumber As Long, errDescription As String
    On Error GoTo CreateImage_Error
    If mEngine Is Nothing Then Err.Raise 5, , "Engine not initialised"
    Set img = mEngine.CreateImage(parentCanvas, thisKey, thisX, thisY, _
                                  thisWidth, thisHeight, thisName, thisOpacity, thisTooltip)
    Call registerImageEvents(img, True)
    Set CreateImage = img
    Exit Function
CreateImage_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not img Is Nothing Then
        Call UnregisterImageEvents(img)
        Call mEngine.RemoveVisual(img)
    End If
    Err.Raise errNumber, "CreateImage", errDescription
End Function

Private Sub UnregisterImageEvents(ByVal img As cImageGDIP)
    Dim i As Long
    Dim eventHost As cImageEventHost

    If Not mEventHostCollection Is Nothing Then
        For i = mEventHostCollection.count To 1 Step -1
            Set eventHost = mEventHostCollection(i)
            If eventHost.bubblingEventImg Is img Then
                Set eventHost.bubblingEventImg = Nothing
                mEventHostCollection.Remove i
            End If
        Next i
    End If

End Sub

Public Sub RemoveVisual(ByVal visual As IVisual, _
                        Optional ByVal thisRefresh As Boolean = True)
    Dim rootVisual As IVisual

    If Not IsAttachedVisual(visual) Then Err.Raise 5, "RemoveVisual", "Visual is not in the tree"
    Set rootVisual = Root
    If visual Is rootVisual Then Err.Raise 5, "RemoveVisual", "Cannot remove the root canvas"

    ' Stop capture before detaching the target or any of its descendants.
    Call CancelAnimationForVisual(visual, vaDetached)
    Call CancelCaptureForVisual(visual)
    Call UnregisterBranchEvents(visual)
    If mEngine.IsInBranch(mGaugeCanvas, visual) Then Set mGaugeCanvas = Nothing
    If mEngine.IsInBranch(mDemoCanvas, visual) Then Set mDemoCanvas = Nothing
    Call mEngine.RemoveVisual(visual)
    If thisRefresh Then Call RedrawWidgets
End Sub

Private Sub UnregisterBranchEvents(ByVal branch As IVisual)
    Dim eventHost As cImageEventHost, i As Long
    If mEventHostCollection Is Nothing Then Exit Sub
    For i = mEventHostCollection.count To 1 Step -1
        Set eventHost = mEventHostCollection(i)
        If mEngine.IsInBranch(eventHost.bubblingEventImg, branch) Then
            Set eventHost.bubblingEventImg = Nothing
            mEventHostCollection.Remove i
        End If
    Next i
End Sub

' Optional runtime diagnostics: no new PNG files required.
Public Sub CreateDemoWidget()
    Dim img As cImageGDIP
    Dim errNumber As Long, errDescription As String

    If Not mDemoCanvas Is Nothing Then Exit Sub
    On Error GoTo CreateDemoWidget_Error

    Set mDemoCanvas = CreateCanvas(Root, "Demo widget", 100, 100, 240, 120, True)
    Set img = CreateImage(mDemoCanvas, "tardis", 0, 0, 120, 120, "tardis")
    Set img = CreateImage(mDemoCanvas, "player", 120, 0, 120, 120, "player")
    Call RedrawWidgets
    Call PrintVisualCounts
    Exit Sub

CreateDemoWidget_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not mDemoCanvas Is Nothing Then Call RemoveVisual(mDemoCanvas)
    Err.Raise errNumber, "CreateDemoWidget", errDescription
End Sub

Public Sub RemoveDemoImage()
    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Call RemoveVisual(mDemoCanvas.GetChild(mDemoCanvas.ChildCount))
    Call PrintVisualCounts
End Sub

Public Sub RemoveDemoWidget()
    If mDemoCanvas Is Nothing Then Exit Sub
    Call RemoveVisual(mDemoCanvas)
    Call PrintVisualCounts
End Sub

Public Sub PrintVisualCounts()
    If Root Is Nothing Then Exit Sub
    Debug.Print "Root children: "; Root.ChildCount; _
                "  Event hosts: "; mEventHostCollection.count; _
                "  Cached bitmaps: "; thisImageList.count
End Sub

' Stage 8C1: rotate only the demonstration TARDIS, not its Canvas.
' CreateDemoWidget must have been called first. No new PNGs are needed.
Public Sub RotateDemoImage(ByVal degrees As Single, _
                           Optional ByVal useCentre As Boolean = True)
    Dim img As cImageGDIP

    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Set img = mDemoCanvas.GetChild(1)

    If useCentre Then
        img.RotationPointX = img.Width \ 2
        img.RotationPointY = img.Height \ 2
    Else
        img.RotationPointX = 0
        img.RotationPointY = 0
    End If

    img.Rotate = degrees
    Call RedrawWidgets
End Sub

' Supply coordinates relative to the physical host, not the desktop.
Public Sub PrintDemoLocal(ByVal x As Long, ByVal y As Long)
    Dim img As cImageGDIP
    Dim lx As Single, ly As Single

    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Set img = mDemoCanvas.GetChild(1)
    Call img.ScreenToLocal(x, y, lx, ly)
    Debug.Print "Demo local: "; lx; ly; "  Hit: "; img.HitTest(x, y)
End Sub

' Stage 8C2: rotate all images in a Canvas around a shared pivot.
Private Sub RotateCanvas(ByVal canvas As clsWidgetCanvas, _
                         ByVal degrees As Single, ByVal useCentre As Boolean)
    If canvas Is Nothing Then Exit Sub

    If useCentre Then
        canvas.RotationPointX = canvas.Width \ 2
        canvas.RotationPointY = canvas.Height \ 2
    Else
        canvas.RotationPointX = 0
        canvas.RotationPointY = 0
    End If

    canvas.Rotate = degrees
    Call RedrawWidgets
End Sub

Public Sub RotateDemoCanvas(ByVal degrees As Single, _
                            Optional ByVal useCentre As Boolean = True)
    Call RotateCanvas(mDemoCanvas, degrees, useCentre)
End Sub

Public Sub RotateGauge(ByVal degrees As Single, _
                       Optional ByVal useCentre As Boolean = True)
    Call RotateCanvas(mGaugeCanvas, degrees, useCentre)
End Sub

' Inspect a forward transformation and its inverse without pixel rounding.
Public Sub PrintDemoHost(ByVal x As Double, ByVal y As Double)
    Dim visual As IVisual
    Dim px As Double, py As Double

    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Set visual = mDemoCanvas.GetChild(1)

    px = x
    py = y
    Call visual.LocalToHost(px, py)
    Debug.Print "Demo host: "; px; py
    Call visual.HostToLocal(px, py)
    Debug.Print "Round trip local: "; px; py
End Sub

' Optional nested drag test: call after CreateDemoWidget, before removing images.
' This Canvas deliberately sits outside its parent's nominal bounds (no clipping).
Public Sub CreateNestedDemoWidget()
    Dim canvas As clsWidgetCanvas, img As cImageGDIP
    Dim errNumber As Long, errDescription As String

    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount <> 2 Then Exit Sub
    On Error GoTo CreateNestedDemoWidget_Error

    Set canvas = CreateCanvas(mDemoCanvas, "Nested demo", 260, 0, 80, 80, True)
    Set img = CreateImage(canvas, "tardis", 0, 0, 80, 80, "tardis")
    canvas.RotationPointX = 40
    canvas.RotationPointY = 40
    canvas.Rotate = 30
    Call RedrawWidgets
    Exit Sub

CreateNestedDemoWidget_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not canvas Is Nothing Then Call RemoveVisual(canvas)
    Err.Raise errNumber, "CreateNestedDemoWidget", errDescription
End Sub

' Stage 8C3: ScaleSize is a multiplier, not a percentage.
' These diagnostics preserve the current rotation angle and use a shared pivot.
Public Sub ScaleDemoImage(ByVal factor As Single, _
                          Optional ByVal useCentre As Boolean = True)
    Dim child As IVisual, img As cImageGDIP

    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Set child = mDemoCanvas.GetChild(1)
    If Not TypeOf child Is cImageGDIP Then Exit Sub
    Set img = child

    ' Validate the scale before changing the pivot.
    img.ScaleSize = factor
    If useCentre Then
        img.RotationPointX = img.Width \ 2
        img.RotationPointY = img.Height \ 2
    Else
        img.RotationPointX = 0
        img.RotationPointY = 0
    End If
    Call RedrawWidgets
End Sub

Private Sub ScaleCanvas(ByVal canvas As clsWidgetCanvas, _
                        ByVal factor As Single, ByVal useCentre As Boolean)
    If canvas Is Nothing Then Exit Sub

    canvas.ScaleSize = factor
    If useCentre Then
        canvas.RotationPointX = canvas.Width \ 2
        canvas.RotationPointY = canvas.Height \ 2
    Else
        canvas.RotationPointX = 0
        canvas.RotationPointY = 0
    End If
    Call RedrawWidgets
End Sub

Public Sub ScaleDemoCanvas(ByVal factor As Single, _
                           Optional ByVal useCentre As Boolean = True)
    Call ScaleCanvas(mDemoCanvas, factor, useCentre)
End Sub

Public Sub ScaleGauge(ByVal factor As Single, _
                      Optional ByVal useCentre As Boolean = True)
    Call ScaleCanvas(mGaugeCanvas, factor, useCentre)
End Sub


' Stage 8D1: request a redraw without rendering immediately. Multiple requests
' before the next timer event are represented by a single dirty flag.
Public Sub RequestWidgetRefresh()
    If Not mSchedulerReady Then Exit Sub
    mFramePending = True
    Call UpdateFrameTimer
End Sub

Private Function AnimationCount() As Long
    If Not mAnimations Is Nothing Then AnimationCount = mAnimations.count
End Function

Private Function NotificationCount() As Long
    If Not mAnimationNotifications Is Nothing Then NotificationCount = mAnimationNotifications.count
End Function

Private Sub UpdateFrameTimer()
    Dim needed As Boolean
    needed = mSchedulerReady And (mFramePending Or AnimationCount() > 0 Or NotificationCount() > 0)
    If tmrWidgetFrame.Enabled <> needed Then tmrWidgetFrame.Enabled = needed
End Sub

' One animation per visual/property pair; other tracks remain independent.
' Call on the UI thread outside rendering and subclass callbacks.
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
    Dim Target As IVisual, started As Currency
    Dim i As Long

    If Not mSchedulerReady Then Err.Raise 5, "StartVisualAnimation", "Scheduler not ready"
    If Not IsAttachedVisual(visual) Then Err.Raise 5, "StartVisualAnimation", "Visual is not attached"
    Set rootVisual = Root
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
        Call CancelCaptureForVisual(visual)
        mAnimations.Add animation
    End If

    For i = mAnimations.count To 1 Step -1
        Set oldAnimation = mAnimations(i)
        If Not oldAnimation Is animation Then
            Set Target = oldAnimation.Target
            If Target Is visual Then
                If oldAnimation.AnimatedProperty = propertyId Then Call RetireAnimation(i, vaReplaced)
            End If
        End If
    Next i
    ' A no-op is a successful, deferred completion, not a running track.
    If animation.IsNoOp Then Call QueueAnimationResult(animation, vaCompleted)
    Set StartVisualAnimation = animation
    Call UpdateFrameTimer
End Function

' Stage 8D1 compatibility entry point (now replaces only this Left track).
Public Sub AnimateCanvasLeft(ByVal canvas As clsWidgetCanvas, _
                             ByVal destinationX As Long, _
                             ByVal durationMs As Long)
    Call AnimateVisual(canvas, vaLeft, destinationX, durationMs, vaLinear)
End Sub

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

' Cancel precisely one track using its returned object reference.
Public Sub CancelAnimation(ByVal animation As cVisualAnimation)
    Dim item As cVisualAnimation, i As Long
    If animation Is Nothing Then Exit Sub
    If mAnimations Is Nothing Then Exit Sub
    For i = mAnimations.count To 1 Step -1
        Set item = mAnimations(i)
        If item Is animation Then
            Call RetireAnimation(i, vaCancelled)
            Exit For
        End If
    Next i
    Call UpdateFrameTimer
End Sub

Public Sub StopAllAnimations()
    Dim i As Long
    If Not mAnimations Is Nothing Then
        For i = mAnimations.count To 1 Step -1
            Call RetireAnimation(i, vaCancelled)
        Next i
    End If
    Call UpdateFrameTimer
End Sub

' A snapshot prevents event handlers from modifying the collection being
' dispatched. New results stay queued for a subsequent timer event.
Private Sub DispatchAnimationNotifications()
    Dim batch As Collection, animation As cVisualAnimation
    If NotificationCount() = 0 Then Exit Sub
    Set batch = mAnimationNotifications
    Set mAnimationNotifications = New Collection
    For Each animation In batch
        If mSchedulerReady Then
            Call animation.DeliverFinished
        Else
            Call animation.DiscardNotification(vaShutdown)
        End If
    Next animation
End Sub

' No application callbacks during native teardown or a failed frame.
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
    Set mDemoPuffScale = Nothing
    Set mDemoPuffFade = Nothing
    Set mDemoWatch = Nothing
    mWatchReturn = False
End Sub

' Retain the old global stop entry point; it now stops all tracks.
Public Sub StopCanvasAnimation()
    Call StopAllAnimations
End Sub

' Called before a branch is removed or manually dragged.
Public Sub CancelAnimationForVisual(ByVal visual As IVisual, _
                                    Optional ByVal outcome As VisualAnimationResult = vaCancelled)
    Dim animation As cVisualAnimation
    Dim current As IVisual
    Dim i As Long

    If visual Is Nothing Then Exit Sub
    If outcome <> vaCancelled And outcome <> vaDetached Then Err.Raise 5, "CancelAnimationForVisual", "Invalid cancellation outcome"
    If mAnimations Is Nothing Then Exit Sub
    For i = mAnimations.count To 1 Step -1
        Set animation = mAnimations(i)
        Set current = animation.Target
        Do While Not current Is Nothing
            If current Is visual Then
                Call RetireAnimation(i, outcome)
                Exit Do
            End If
            Set current = current.parent
        Loop
    Next i
    Call UpdateFrameTimer
End Sub

Private Sub AdvanceVisualAnimations()
    Dim animation As cVisualAnimation
    Dim Target As IVisual
    Dim counter As Currency
    Dim i As Long

    If AnimationCount() = 0 Then Exit Sub
    If QueryPerformanceCounter(counter) = 0 Then
        Err.Raise vbObjectError + 2062, "AdvanceVisualAnimations", "Performance counter unavailable"
    End If

    ' All tracks use the same counter sample for this frame. Walk backwards
    ' so completed or detached tracks can be removed without skipping any.
    For i = mAnimations.count To 1 Step -1
        Set animation = mAnimations(i)
        Set Target = animation.Target
        If Not IsAttachedVisual(Target) Then
            Call RetireAnimation(i, vaDetached)
        ElseIf animation.Advance(counter, mAnimationFrequency, mFramePending) Then
            Call RetireAnimation(i, vaCompleted)
        End If
    Next i
End Sub

Private Sub tmrWidgetFrame_Timer()
    If Not mSchedulerReady Or mFrameBusy Then Exit Sub
    On Error GoTo Frame_Error
    mFrameBusy = True

    Call AdvanceVisualAnimations

    If mFramePending Then
        ' Clear the flag before rendering so a new request is not lost.
        mFramePending = False
        Call RedrawWidgets(True)
        mScheduledFrames = mScheduledFrames + 1#
    End If

    ' The final property values have been applied and any dirty frame presented.
    ' Application callbacks may now add/cancel tracks or remove visuals safely.
    Call DispatchAnimationNotifications

    mFrameBusy = False
    If mSchedulerReady Then Call UpdateFrameTimer
    Exit Sub

Frame_Error:
    ' Do not open a modal error dialog from a scheduled frame.
    Debug.Print "Widget frame: " & Err.Number & " - " & Err.Description
    Call DiscardAnimations(vaFailed)
    mFramePending = False
    mFrameBusy = False
    tmrWidgetFrame.Enabled = False
End Sub

' Diagnostics: use the existing demo Canvas and no additional images.
Public Sub AnimateDemoCanvas(ByVal destinationX As Long, _
                             Optional ByVal durationMs As Long = 2000)
    If mDemoCanvas Is Nothing Then Exit Sub
    Call AnimateCanvasLeft(mDemoCanvas, destinationX, durationMs)
End Sub

Public Sub PrintFrameScheduler()
    Debug.Print "Timer enabled: "; tmrWidgetFrame.Enabled; _
                "  Pending: "; mFramePending; _
                "  Animating: "; (AnimationCount() > 0); _
                "  Active tracks: "; AnimationCount(); _
                "  Pending results: "; NotificationCount(); _
                "  Scheduled redraws: "; mScheduledFrames
    If Not mDemoCanvas Is Nothing Then Debug.Print "Demo Left: "; mDemoCanvas.Left
End Sub

' Stage 8D2 diagnostics. CreateDemoWidget must be called first.
Public Sub AnimateDemoProperty(ByVal propertyId As VisualAnimationProperty, _
                               ByVal destination As Double, _
                               Optional ByVal durationMs As Long = 2000, _
                               Optional ByVal easing As VisualAnimationEasing = vaEaseInOut, _
                               Optional ByVal onImage As Boolean = False)
    Dim visual As IVisual
    If mDemoCanvas Is Nothing Then Exit Sub
    If onImage Then
        If mDemoCanvas.ChildCount = 0 Then Exit Sub
        Set visual = mDemoCanvas.GetChild(1)
        If Not TypeOf visual Is cImageGDIP Then Exit Sub
    Else
        Set visual = mDemoCanvas
    End If
    Call AnimateVisual(visual, propertyId, destination, durationMs, easing)
End Sub

Public Sub AnimateDemoEffects(Optional ByVal durationMs As Long = 3000)
    Dim img As cImageGDIP
    Dim visual As IVisual
    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    If durationMs <= 0 Then Err.Raise 5, "AnimateDemoEffects", "Duration must be positive"
    Set visual = mDemoCanvas.GetChild(1)
    If Not TypeOf visual Is cImageGDIP Then Exit Sub
    Set img = visual

    ' Set a common centre pivot for each visual before starting the tracks.
    mDemoCanvas.RotationPointX = mDemoCanvas.Width \ 2
    mDemoCanvas.RotationPointY = mDemoCanvas.Height \ 2
    img.RotationPointX = img.Width \ 2
    img.RotationPointY = img.Height \ 2
    Call AnimateVisual(mDemoCanvas, vaLeft, 450, durationMs, vaEaseInOut)
    Call AnimateVisual(mDemoCanvas, vaTop, 180, durationMs, vaEaseInOut)
    Call AnimateVisual(mDemoCanvas, vaScaleSize, 0.75, durationMs, vaEaseOut)
    Call AnimateVisual(mDemoCanvas, vaOpacity, 60, durationMs, vaEaseIn)
    Call AnimateVisual(img, vaRotate, CDbl(img.Rotate) + 360#, durationMs, vaLinear)
    Call RequestWidgetRefresh
End Sub


' Stage 8D3: use two independent tracks, but remove the visual only if
' BOTH have completed successfully. No extra PNGs are required.
Public Sub PuffDemoWidget(Optional ByVal durationMs As Long = 1000)
    Dim destinationScale As Single
    Dim errNumber As Long, errDescription As String
    If mDemoCanvas Is Nothing Then Exit Sub
    If durationMs <= 0 Then Err.Raise 5, "PuffDemoWidget", "Duration must be positive"
    If Not mDemoPuffScale Is Nothing Or Not mDemoPuffFade Is Nothing Then Exit Sub
    destinationScale = CSng(CDbl(mDemoCanvas.ScaleSize) * 1.7)
    On Error GoTo Puff_Error
    mDemoCanvas.RotationPointX = mDemoCanvas.Width \ 2
    mDemoCanvas.RotationPointY = mDemoCanvas.Height \ 2
    Set mDemoPuffScale = StartVisualAnimation(mDemoCanvas, vaScaleSize, destinationScale, durationMs, vaEaseOut)
    Set mDemoPuffFade = StartVisualAnimation(mDemoCanvas, vaOpacity, 0, durationMs, vaEaseOut)
    Call RequestWidgetRefresh
    Exit Sub
Puff_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    Call CancelAnimation(mDemoPuffScale)
    Call CancelAnimation(mDemoPuffFade)
    Set mDemoPuffScale = Nothing
    Set mDemoPuffFade = Nothing
    Err.Raise errNumber, "PuffDemoWidget", errDescription
End Sub

Private Sub mDemoPuffScale_Finished(ByVal Result As VisualAnimationResult, ByVal visual As IVisual)
    Call HandleDemoPuffFinished(Result, visual)
End Sub

Private Sub mDemoPuffFade_Finished(ByVal Result As VisualAnimationResult, ByVal visual As IVisual)
    Call HandleDemoPuffFinished(Result, visual)
End Sub

Private Sub HandleDemoPuffFinished(ByVal Result As VisualAnimationResult, ByVal visual As IVisual)
    Dim demo As IVisual
    Debug.Print "Puff track finished: "; Result
    If mDemoPuffScale Is Nothing Then Exit Sub
    If mDemoPuffFade Is Nothing Then Exit Sub
    If Result <> vaCompleted Then
        ' If one track is interrupted, stop the other. Keep current values.
        Call CancelAnimation(mDemoPuffScale)
        Call CancelAnimation(mDemoPuffFade)
    Else
        If mDemoPuffScale.Result = vaRunning Or mDemoPuffFade.Result = vaRunning Then Exit Sub
        If mDemoPuffScale.Result = vaCompleted And mDemoPuffFade.Result = vaCompleted Then
            Set demo = mDemoCanvas
            If Not demo Is Nothing Then
                If visual Is demo Then
                    If IsAttachedVisual(demo) Then
                        ' The completion callback is outside track traversal.
                        ' Defer the removal redraw to the next frame.
                        Call RemoveVisual(demo, False)
                        Call RequestWidgetRefresh
                        Call PrintVisualCounts
                    End If
                End If
            End If
        Else
            Call CancelAnimation(mDemoPuffScale)
            Call CancelAnimation(mDemoPuffFade)
        End If
    End If
    Set mDemoPuffScale = Nothing
    Set mDemoPuffFade = Nothing
End Sub

' Restore a cancelled demo effect, including an almost invisible widget.
Public Sub RestoreDemoPuff()
    Call CancelAnimation(mDemoPuffScale)
    Call CancelAnimation(mDemoPuffFade)
    Set mDemoPuffScale = Nothing
    Set mDemoPuffFade = Nothing
    If mDemoCanvas Is Nothing Then Exit Sub
    mDemoCanvas.ScaleSize = 1!
    mDemoCanvas.Opacity = 100
    Call RequestWidgetRefresh
End Sub


' Observe a single track, optionally chaining a return journey on completion.
Public Sub WatchDemoLeft(ByVal destinationX As Long, _
                         Optional ByVal durationMs As Long = 2000, _
                         Optional ByVal returnToStart As Boolean = False)
    If mDemoCanvas Is Nothing Then Exit Sub
    If Not mDemoWatch Is Nothing Then Err.Raise 5, "WatchDemoLeft", "A watched track is awaiting its result"
    mWatchStart = mDemoCanvas.Left
    mWatchDuration = durationMs
    mWatchReturn = returnToStart
    Set mDemoWatch = StartVisualAnimation(mDemoCanvas, vaLeft, destinationX, durationMs, vaEaseInOut)
End Sub

Public Sub CancelWatchedDemoAnimation()
    Call CancelAnimation(mDemoWatch)
End Sub

Private Sub mDemoWatch_Finished(ByVal Result As VisualAnimationResult, ByVal visual As IVisual)
    Dim shouldReturn As Boolean
    shouldReturn = mWatchReturn
    mWatchReturn = False
    Debug.Print "Watched Left result: "; Result
    Set mDemoWatch = Nothing
    If Result <> vaCompleted Or Not shouldReturn Then Exit Sub
    If Not IsAttachedVisual(visual) Then Exit Sub
    ' This creates a new track from within the completed track's event.
    Set mDemoWatch = StartVisualAnimation(visual, vaLeft, mWatchStart, mWatchDuration, vaEaseInOut)
End Sub


' Stage 8E1 diagnostics: check name lookup without changing the visual tree.
Public Sub PrintCanvasLookup(ByVal thisName As String)
    Dim canvas As clsWidgetCanvas
    Set canvas = FindCanvas(thisName)
    If canvas Is Nothing Then
        Debug.Print "Canvas not found: "; thisName
    Else
        Debug.Print "Canvas found: "; canvas.Name; "  Children: "; canvas.ChildCount
    End If
End Sub


Public Sub TestIndependentEngine()

    Dim otherEngine As cWidgetEngine
    Dim canvas As clsWidgetCanvas
    Dim img As cImageGDIP

    Set otherEngine = New cWidgetEngine

    Call otherEngine.Initialise( _
        thisImageList, "Second root", 300, 300)

    Set canvas = otherEngine.CreateCanvas( _
        otherEngine.Root, "Independent widget", _
        0, 0, 120, 120)

    Set img = otherEngine.CreateImage( _
        canvas, "tardis", _
        0, 0, 120, 120, "Independent TARDIS")

    Debug.Print otherEngine.Root.ChildCount
    Debug.Print canvas.ChildCount
    Debug.Print otherEngine.IsAttachedVisual(img)

    Call otherEngine.Shutdown

    Debug.Print otherEngine.IsAttachedVisual(img)
    Debug.Print img.bitmap

    Set img = Nothing
    Set canvas = Nothing
    Set otherEngine = Nothing

End Sub

