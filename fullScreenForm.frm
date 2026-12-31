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

Private Enum WidgetLifecycleState
    wlsStopped = 0
    wlsStarting = 1
    wlsRunning = 2
    wlsStopping = 3
    wlsCleanupFailed = 4
End Enum

Private mLifecycle As WidgetLifecycleState

Private mEngine As cWidgetEngine
Private mSurface As cWidgetSurface
Private WithEvents mInput As cWidgetInput
Attribute mInput.VB_VarHelpID = -1
Private WithEvents mRoot As clsWidgetCanvas
Attribute mRoot.VB_VarHelpID = -1
Private mWindowOpacity As Long
Private mEventHostCollection As Collection
Private mGaugeCanvas As clsWidgetCanvas
Private mDemoCanvas As clsWidgetCanvas
Private mNextEventIndex As Long
Private Const GAUGE_CANVAS_NAME As String = "CPU gauge"

' Stage 8E2: the host owns the native timer and presentation counter.
Private mScheduler As cWidgetScheduler
Private mFrameBusy As Boolean
Private mScheduledFrames As Double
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
    
    'Call TestDuplicateStartup
    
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
    Dim errNumber As Long, errSource As String, errDescription As String
    Dim cleanupDescription As String
    
    ' Reject a second startup without touching the current environment.
    If mLifecycle <> wlsStopped Then _
        Err.Raise 5, "vbFormSetup", "WidgetWorks is not stopped"
    
    mLifecycle = wlsStarting

    On Error GoTo vbFormSetup_Error
    
    tmrWidgetFrame.Enabled = False

#If TWINBASIC Then
    #If Win64 Then
    Debug.Print "WidgetWorks 8G5 WDL Win64 - preflight"
    #Else
    Debug.Print "WidgetWorks 8G5 WDL Win32 - preflight"
    #End If
#Else
    Debug.Print "WidgetWorks 8G5 VB6 Win32 - preflight"
#End If
    Debug.Print "App.Path: " & App.Path
#If TWINBASIC Then
    Debug.Print "8G5: 01 Structure preflight"
    Call CheckWdlNativeLayout
    Call CheckDictionaryPointerRoundTrip
#End If

    ' 8G5: redundant experimental API-host reference, absent from active VBP.
    ' hVBFormHwnd = fullScreenForm.hwnd
    Debug.Print "8G5: 02 Obtain host DC"
    thisHDC = fullScreenForm.hDC
    mWindowOpacity = 100
    sWidgetOpacity = "100"
    sWidgetZOrder = "2"
    CanvasName = "Demo. Widget"
    
    ' standard VB6 collection used for event capture
    Set mEventHostCollection = New Collection
    mNextEventIndex = 0
    
    ' check the selected monitor properties and determine the number of twips per pixel for this screen
    Debug.Print "8G5: 03 Monitor properties"
    Call monitorProperties
    
    ' resolve VB6 sizing width bug
    Debug.Print "8G5: 04 Screen dimensions"
    Call resolveVB6SizeBug ' requires MonitorProperties to be in place above to assign a value to screenTwipsPerPixelY
    Debug.Print "Screen: " & screenWidthPixels & " x " & screenHeightPixels & "; HDC: " & thisHDC
    
    'set the main form upon which the dock resides to the size of the whole monitor, has to be done in twips
    Debug.Print "8G5: 05 Size host form"
    Call setInvisibleFormDimensions
        
    ' update some characteristics for the underlying invisible form
    Debug.Print "8G5: 06 Window styles"
    Call setWindowCharacteristics(sWidgetZOrder, sWidgetOpacity)
    
    ' The image list starts GDI+ and remains alive until the drawing surface is released.
    Debug.Print "8G5: 07 Start GDI+ and image list"
    Set thisImageList = New cGdipImageList
    If lngGDI = 0 Then Err.Raise vbObjectError + 2030, , "GDI+ startup failed"
    Debug.Print "GDI+ token: " & CStr(lngGDI)
    
    ' create a canvas root object
    Debug.Print "8G5: 08 Initialise engine"
    Set mEngine = New cWidgetEngine
    Call mEngine.Initialise(thisImageList, CanvasName, 900, 750)
    Set mRoot = mEngine.root
    mRoot.Tooltip = "Test widget"
    
    ' add single images to image list (dictionary)
    Debug.Print "8G5: 09 Load single PNGs"
    Call addSingleImagesToImageList
    Debug.Print "Cached images: " & thisImageList.count
    If thisImageList.Exists("tardis") Then Debug.Print "TARDIS bitmap: " & CStr(thisImageList.bitmap("tardis"))

    ' Instance-owned drawing surface, allocated once and reused.
    Debug.Print "8G5: 10 Allocate drawing surface"
    Set mSurface = New cWidgetSurface
    Call mSurface.Initialise(thisImageList, thisHDC, screenWidthPixels, screenHeightPixels)
    
    ' Temporary Stage 1C1 fault injection - Test A.
    'Err.Raise 5, "Stage1C1Test", "Forced startup failure after surface allocation"
    
    ' Create the visual objects from the pre-loaded image dictionary.
    Debug.Print "8G5: 11 Create single images"
    Call addSingleImagesToFullScreenDisplay
    
    'load the XML image data (previously extracted directly from the PSD)
    Debug.Print "8G5: 12 Load XML gauge"
    Call InitialiseImageSurfacesFromXML
    Debug.Print "Root children: " & mRoot.ChildCount & "; cached images: " & thisImageList.count
    
    
    ' Call TestImageListLifetime
    
    ' Render the complete visual tree and present the finished bitmap once.
    Debug.Print "8G5: 13 Initial render and presentation"
     
    Call RedrawWidgets(True)
 
    mScheduledFrames = 0
    Debug.Print "8G5: 14 Initialise scheduler"
    Set mScheduler = New cWidgetScheduler
    Call mScheduler.Initialise(mEngine)

    ' Attach input only after the tree, scheduler and surface are ready.
    Debug.Print "8G5: 15 Initialise input"
    Set mInput = New cWidgetInput
    Call mInput.Initialise(Me.hwnd, mEngine, mScheduler)
    Debug.Print "8G5: 16 Attach subclass"
    
    ' Phase IIA Stage 1B temporary diagnostic test.
    'Call TestInputLifecycle(10)
    
    Call AttachWidgetInput(mInput)
    Debug.Print "8G5: Startup completed"
    
    ' Temporary Stage 1C1 fault injection - Test B.
    'Err.Raise 5, "Stage1C1Test", "Forced startup failure after native attachment"
    
    ' Demo: How to control the taskbar visibility at runtime
    fullScreenForm.Caption = CanvasName
    Call SetTaskbarVisibility(fullScreenForm, True)
    
    'subclass the widget form to generate the balloon tooltip
    'If Not InIde Then Call SubclassForm(fullScreenForm.hwnd, ObjPtr(fullScreenForm))
    
    ' now we paint the image using Cairo, (unfinished) Cairo HAS to load from file as the process to get Cairo to load from a collection is rather tricky using VB6 (Cairo requires a callback as input)
    'Call drawAlphaPngCairo(GetDC(0&), hVBFormHwnd, App.Path & "\player.png", 50, 350)

    mLifecycle = wlsRunning
    Call UpdateFrameTimer
    Debug.Print "WidgetWorks lifecycle: Running"

    On Error GoTo 0
    Exit Sub

vbFormSetup_Error:
    errNumber = Err.Number
    errSource = Err.Source
    errDescription = Err.Description
    Debug.Print "WidgetWorks startup failed: "; errNumber; errSource; errDescription

    mLifecycle = wlsCleanupFailed
    Resume StartupRollback

StartupRollback:
    On Error GoTo StartupRollback_Error
    Call ShutdownWidgetEngine
    
'Debug.Print "Rollback - stopped: "; (mLifecycle = wlsStopped)
'Debug.Print "Rollback - native input detached: "; NativeWidgetInputDetached()
'Debug.Print "Rollback - input released: "; (mInput Is Nothing)
'Debug.Print "Rollback - scheduler released: "; (mScheduler Is Nothing)
'Debug.Print "Rollback - engine released: "; (mEngine Is Nothing)
'Debug.Print "Rollback - root released: "; (mRoot Is Nothing)
'Debug.Print "Rollback - surface released: "; (mSurface Is Nothing)
'Debug.Print "Rollback - image list released: "; (thisImageList Is Nothing)
'Debug.Print "Rollback - event sinks released: "; (mEventHostCollection Is Nothing)
'Debug.Print "Rollback - timer disabled: "; Not tmrWidgetFrame.Enabled
'Debug.Print "Rollback - borrowed HDC cleared: "; (thisHDC = 0)
    
    On Error GoTo 0
    Err.Raise errNumber, errSource, errDescription

StartupRollback_Error:
    cleanupDescription = Err.Description
    On Error GoTo 0
    Err.Raise errNumber, errSource, errDescription & _
              " | Startup rollback failed: " & cleanupDescription

End Sub
'---------------------------------------------------------------------------------------
' Procedure : Form_MouseUp
' Author    : beededea
' Date      : 18/03/2026
' Purpose   :
'---------------------------------------------------------------------------------------
'
Private Sub Form_MouseUp(button As Integer, shift As Integer, x As Single, y As Single)

    On Error GoTo Form_MouseUp_Error
    
    If mLifecycle = wlsStopping Then Exit Sub ' dean

    If button = 2 Then 'right click to display a menu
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
' Unload the host only after WidgetWorks has shut down successfully.
Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Form_Unload_Error
    
    'Call TestWidgetShutdown
    
    Call ShutdownWidgetEngine
    Unload menuForm
    Exit Sub

Form_Unload_Error:
    Cancel = 1
    MsgBox "Error " & Err.Number & " (" & Err.Description & _
           ") in Form_Unload of fullScreenForm"
End Sub

' Release the visual tree and its input, animation and event dependencies.
Private Sub ReleaseVisuals()
    Dim eventHost As cImageEventHost

    Debug.Print "Shutdown: input"
    If Not mInput Is Nothing Then
        Call mInput.SuspendInput
        Call DetachWidgetInput(mInput)
    End If
    If Not NativeWidgetInputDetached() Then _
        Err.Raise 5, "ReleaseVisuals", "Native input still attached"

    If Not mInput Is Nothing Then Call mInput.Shutdown
    Set mInput = Nothing

    Debug.Print "Shutdown: scheduler"
    If Not mScheduler Is Nothing Then Call mScheduler.Shutdown
    Set mScheduler = Nothing
    Call ClearDemoAnimationReferences

    Debug.Print "Shutdown: event sinks"
    If Not mEventHostCollection Is Nothing Then
        For Each eventHost In mEventHostCollection
            If Not eventHost.bubblingEventImg Is Nothing Then
                ' Defensive cleanup for a legacy image outside the tree.
                If Not IsAttachedVisual(eventHost.bubblingEventImg) Then
                    Call eventHost.bubblingEventImg.UnlockBitmap
                    eventHost.bubblingEventImg.bitmap = 0
                End If
                Set eventHost.bubblingEventImg = Nothing
            End If
        Next eventHost
    End If
    Set mEventHostCollection = Nothing
    Set mDemoCanvas = Nothing
    Set mGaugeCanvas = Nothing

    Debug.Print "Shutdown: visual tree"
    If Not mEngine Is Nothing Then Call mEngine.Shutdown
    Set mRoot = Nothing
    Set mEngine = Nothing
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
    Dim width As Long: width = 0
    Dim height As Long: height = 0
    Dim hOffset As Long: hOffset = 0
    Dim vOffset As Long: vOffset = 0
    Dim opacity As Integer: opacity = 0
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
        Err.Raise 53, "InitialiseImageSurfacesFromXML", _
                  "XML file not found: " & xmlFileToLoad
    End If
    
    ' obtain the overall widget width and height
    Set MainNode = objxmldoc.selectSingleNode("widget/window")
            
    windowWidth = MainNode.selectSingleNode("@width").Text
    windowHeight = MainNode.selectSingleNode("@height").Text

    ' The XML layers form one logical widget. Start at the original origin.
    If Not mGaugeCanvas Is Nothing Then Exit Sub
    Set mGaugeCanvas = CreateCanvas(root, GAUGE_CANVAS_NAME, 0, 0, _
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
                    width = CLng(Left$(sWidth, (InStr(sWidth, " px") - 1)))
                Else
                    width = CLng(sWidth)
                End If
            Else
                width = 0
            End If
            
            sHeight = node.selectSingleNode("@height").Text
            If sHeight <> "" Then
                If InStr(sHeight, " px") Then
                    height = CLng(Left$(sHeight, (InStr(sHeight, " px") - 1)))
                Else
                    height = CLng(sHeight)
                End If
            Else
                height = 0
            End If
            hOffset = CLng(node.selectSingleNode("@hOffset").Text)
            vOffset = CLng(node.selectSingleNode("@vOffset").Text)
            opacity = CInt(node.selectSingleNode("@opacity").Text) / 2.55
            
            On Error GoTo InitialiseImageSurfacesFromXML_Error
            
            If opacity > 0 Then ' only handles layers that have an opacity greater than 0 - need to note this for the future, this will cause a problem!
            
               'add each current Layer path and surface object into the global ImageList collection (using LayerPath as the ImageKey)
                pngFileToLoad = App.Path & "\Res\" & sSrc
                If fFExists(pngFileToLoad) Then
                    
                    ' add the image named in the XML to the image list
                    If Not thisImageList.Exists(sName) Then _
                        thisImageList.AddImage sName, pngFileToLoad
                        
                    ' create an image object and write it to the full screen bitmap
                    Call addThisImage(GAUGE_CANVAS_NAME, sName, hOffset, vOffset, width, height, sName, opacity, vbNullString, False)
                    
                Else
                    Err.Raise 53, "InitialiseImageSurfacesFromXML", _
                              "PNG resource not found: " & pngFileToLoad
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
    Err.Raise Err.Number, "fullScreenForm.InitialiseImageSurfacesFromXML", Err.Description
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

    If Not EngineAcceptsWork() Then _
        Err.Raise 5, "registerImageEvents", "Engine is not accepting work"
    ' Cache alpha for hit testing; no native lock remains after this call.
    If Not alphaPrepared Then img.LockBitmap

    Set eventHost = New cImageEventHost
    ' A monotonically increasing ID is not a collection position.
    mNextEventIndex = mNextEventIndex + 1
    eventHost.index = mNextEventIndex
    eventHost.Name = img.Name
    Set eventHost.bubblingEventImg = img
    ' Only images with actual application press actions reserve the gesture.
    ' Preserve any explicit True already set by another application handler.
    If eventHost.HasPressAction Then img.HasPressAction = True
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
    Err.Raise Err.Number, "fullScreenForm.addThisImage", Err.Description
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
    Err.Raise Err.Number, "fullScreenForm.addSingleImagesToFullScreenDisplay", Err.Description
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
    If Not EngineAcceptsWork() Then _
    Err.Raise 5, "CreateCanvas", "Engine is not accepting work"
        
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
    
    If Not EngineAcceptsWork() Then _
        Err.Raise 5, "CreateImage", "Engine is not accepting work"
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
    If Not EngineAcceptsWork() Then _
        Err.Raise 5, "RemoveVisual", "Engine is not accepting work"
    If Not IsAttachedVisual(visual) Then Err.Raise 5, "RemoveVisual", "Visual is not in the tree"
    Set rootVisual = root
    If visual Is rootVisual Then Err.Raise 5, "RemoveVisual", "Cannot remove the root canvas"

    ' Stop capture before detaching the target or any of its descendants.
    Call CancelAnimationForVisual(visual, vaDetached)
    Call CancelHostCaptureForVisual(visual)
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

    Set mDemoCanvas = CreateCanvas(root, "Demo widget", 100, 100, 240, 120, True)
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
    If root Is Nothing Then Exit Sub
    Debug.Print "Root children: "; root.ChildCount; _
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
        img.RotationPointX = img.width \ 2
        img.RotationPointY = img.height \ 2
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
        canvas.RotationPointX = canvas.width \ 2
        canvas.RotationPointY = canvas.height \ 2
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
        img.RotationPointX = img.width \ 2
        img.RotationPointY = img.height \ 2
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
        canvas.RotationPointX = canvas.width \ 2
        canvas.RotationPointY = canvas.height \ 2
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
    If Not EngineAcceptsWork() Then Exit Sub
    If mScheduler Is Nothing Then Exit Sub
    Call mScheduler.RequestWidgetRefresh
    Call UpdateFrameTimer
End Sub

' Enable the timer only when the running environment has pending work.
Private Sub UpdateFrameTimer()
    Dim needed As Boolean

    If mLifecycle = wlsRunning Then
        If Not mScheduler Is Nothing Then needed = mScheduler.HasWork
    End If

    If tmrWidgetFrame.Enabled <> needed Then tmrWidgetFrame.Enabled = needed
End Sub

' Compatibility entry points: the host wakes the timer after each request.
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
    Dim animation As cVisualAnimation
    If Not EngineAcceptsWork() Then _
        Err.Raise 5, "StartVisualAnimation", "Engine is not accepting work"
    If mScheduler Is Nothing Then Err.Raise 5, "StartVisualAnimation", "Scheduler not ready"
    Set animation = mScheduler.StartVisualAnimation(visual, propertyId, destination, durationMs, easing)
    ' Native capture is a host responsibility, not a scheduler responsibility.
    ' Only a validated, running animation interrupts capture.
    If animation.Result = vaRunning Then Call CancelHostCaptureForVisual(visual)
    Set StartVisualAnimation = animation
    Call UpdateFrameTimer
End Function

' Stage 8D1 compatibility entry point (now replaces only this Left track).
Public Sub AnimateCanvasLeft(ByVal canvas As clsWidgetCanvas, _
                             ByVal destinationX As Long, _
                             ByVal durationMs As Long)
    Call AnimateVisual(canvas, vaLeft, destinationX, durationMs, vaLinear)
End Sub

' Cancel precisely one track using its returned object reference.
Public Sub CancelAnimation(ByVal animation As cVisualAnimation)
    If mScheduler Is Nothing Then Exit Sub
    Call mScheduler.CancelAnimation(animation)
    Call UpdateFrameTimer
End Sub

Public Sub StopAllAnimations()
    If mScheduler Is Nothing Then Exit Sub
    Call mScheduler.StopAllAnimations
    Call UpdateFrameTimer
End Sub

' Release application-owned event references after scheduler shutdown/failure.
Private Sub ClearDemoAnimationReferences()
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
    If mScheduler Is Nothing Then Exit Sub
    Call mScheduler.CancelAnimationForVisual(visual, outcome)
    Call UpdateFrameTimer
End Sub

Private Sub tmrWidgetFrame_Timer()
    Dim scheduler As cWidgetScheduler
    If mLifecycle <> wlsRunning Then Exit Sub
    If mScheduler Is Nothing Or mFrameBusy Then Exit Sub
    Set scheduler = mScheduler
    If Not scheduler.Ready Then Exit Sub
    On Error GoTo Frame_Error
    mFrameBusy = True

    Call scheduler.AdvanceVisualAnimations
    If scheduler.ConsumeRefresh Then
        Call RedrawWidgets(True)
        mScheduledFrames = mScheduledFrames + 1#
    End If

    ' Keep a local scheduler reference: a Finished handler may unload this host.
    Call scheduler.DispatchAnimationNotifications
    mFrameBusy = False
    If Not mScheduler Is Nothing Then Call UpdateFrameTimer
    Exit Sub

Frame_Error:
    Debug.Print "Widget frame: " & Err.Number & " - " & Err.Description
    Call scheduler.AbortFrame
    Call ClearDemoAnimationReferences
    mFrameBusy = False
    If Not mScheduler Is Nothing Then Call UpdateFrameTimer
End Sub

' Diagnostics: use the existing demo Canvas and no additional images.
Public Sub AnimateDemoCanvas(ByVal destinationX As Long, _
                             Optional ByVal durationMs As Long = 2000)
    If mDemoCanvas Is Nothing Then Exit Sub
    Call AnimateCanvasLeft(mDemoCanvas, destinationX, durationMs)
End Sub

Public Sub PrintFrameScheduler()
    If mScheduler Is Nothing Then
        Debug.Print "Scheduler not initialised"
        Exit Sub
    End If
    Debug.Print "Timer enabled: "; tmrWidgetFrame.Enabled; _
                "  Pending: "; mScheduler.FramePending; _
                "  Animating: "; (mScheduler.AnimationCount() > 0); _
                "  Active tracks: "; mScheduler.AnimationCount(); _
                "  Pending results: "; mScheduler.NotificationCount(); _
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
    mDemoCanvas.RotationPointX = mDemoCanvas.width \ 2
    mDemoCanvas.RotationPointY = mDemoCanvas.height \ 2
    img.RotationPointX = img.width \ 2
    img.RotationPointY = img.height \ 2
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
    mDemoCanvas.RotationPointX = mDemoCanvas.width \ 2
    mDemoCanvas.RotationPointY = mDemoCanvas.height \ 2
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
    mDemoCanvas.opacity = 100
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

' Stage 8E2: deterministic scheduler test, independent of the visible scene.
' No native timer, drawing surface, new bitmap, or busy-wait is involved.
Public Sub TestIndependentScheduler()
    Dim engine As cWidgetEngine, scheduler As cWidgetScheduler
    Dim canvas As clsWidgetCanvas
    Dim first As cVisualAnimation, second As cVisualAnimation, noOp As cVisualAnimation
    Dim consumed As Boolean
    Dim errNumber As Long, errDescription As String
    On Error GoTo Test_Error
    Set engine = New cWidgetEngine
    Call engine.Initialise(thisImageList, "Scheduler test root", 300, 300)
    Set canvas = engine.CreateCanvas(engine.root, "Scheduler test canvas", 100, 0, 80, 80)
    Set scheduler = New cWidgetScheduler
    Call scheduler.Initialise(engine)
    If Not (Not scheduler.HasWork) Then Err.Raise 5, , "Initial idle state"
    Call scheduler.RequestWidgetRefresh
    Call scheduler.RequestWidgetRefresh
    consumed = scheduler.ConsumeRefresh
    If Not (consumed) Then Err.Raise 5, , "Coalesced refresh not consumed"
    consumed = scheduler.ConsumeRefresh
    If Not (Not consumed) Then Err.Raise 5, , "Unexpected second refresh"

    Set first = scheduler.StartVisualAnimation(canvas, vaLeft, 200, 2000)
    Set second = scheduler.StartVisualAnimation(canvas, vaLeft, 300, 2000)
    If Not (first.Result = vaReplaced) Then Err.Raise 5, , "Old track not replaced"
    If Not (scheduler.AnimationCount = 1) Then Err.Raise 5, , "Replacement track count"
    Call scheduler.CancelAnimation(second)
    If Not (second.Result = vaCancelled) Then Err.Raise 5, , "Cancellation result"
    Set noOp = scheduler.StartVisualAnimation(canvas, vaLeft, 100, 2000)
    If Not (noOp.Result = vaCompleted) Then Err.Raise 5, , "No-op result"
    If Not (scheduler.AnimationCount = 0) Then Err.Raise 5, , "Unexpected running track"
    If Not (scheduler.NotificationCount = 3) Then Err.Raise 5, , "Notification count"
    If Not (scheduler.HasWork) Then Err.Raise 5, , "Pending results must keep scheduler awake"
    Call scheduler.DispatchAnimationNotifications
    If Not (Not scheduler.HasWork) Then Err.Raise 5, , "Scheduler not idle after dispatch"
    If Not ((first.target Is Nothing)) Then Err.Raise 5, , "Replaced target not released"
    If Not ((second.target Is Nothing)) Then Err.Raise 5, , "Cancelled target not released"
    If Not ((noOp.target Is Nothing)) Then Err.Raise 5, , "Completed target not released"
    ' Failure recovery and shutdown must release live targets too.
    Set first = scheduler.StartVisualAnimation(canvas, vaLeft, 200, 2000)
    Call scheduler.AbortFrame
    If first.Result <> vaFailed Then Err.Raise 5, , "Failure result"
    If Not (first.target Is Nothing) Then Err.Raise 5, , "Failed target not released"
    If scheduler.HasWork Then Err.Raise 5, , "Unexpected work after failure"
    Set second = scheduler.StartVisualAnimation(canvas, vaLeft, 300, 2000)
    Call scheduler.Shutdown
    If second.Result <> vaShutdown Then Err.Raise 5, , "Shutdown result"
    If Not (second.target Is Nothing) Then Err.Raise 5, , "Shutdown target not released"
    If scheduler.HasWork Or scheduler.Ready Then Err.Raise 5, , "Scheduler not shut down"
    Call engine.Shutdown
    Debug.Print "Independent scheduler: all checks passed"
    Exit Sub
Test_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not scheduler Is Nothing Then Call scheduler.Shutdown
    If Not engine Is Nothing Then Call engine.Shutdown
    Err.Raise errNumber, "TestIndependentScheduler", errDescription
End Sub

' Read-only compatibility property: the engine owns the logical root.
Public Property Get root() As clsWidgetCanvas
    Set root = mRoot
End Property

Public Property Get WindowOpacity() As Long
    WindowOpacity = mWindowOpacity
End Property

Public Property Let WindowOpacity(ByVal Value As Long)
    If Value < 0 Or Value > 100 Then Err.Raise 5, "WindowOpacity", "Opacity must be 0 to 100"
    mWindowOpacity = Value
End Property

' Visual.Refresh is a request on its own root, not a global redraw.
Private Sub mRoot_RefreshRequested()
    Call RequestWidgetRefresh
End Sub

Private Sub mInput_WorkRequested()
    Call UpdateFrameTimer
End Sub

Private Sub CancelHostCaptureForVisual(ByVal visual As IVisual)
    If Not mInput Is Nothing Then Call mInput.CancelCaptureForVisual(visual)
End Sub

' Presentation policy belongs to this host; native resource ownership does not.
Public Sub RedrawWidgets(Optional ByVal raiseOnError As Boolean = False)
    On Error GoTo Redraw_Error
    If Not EngineAcceptsWork() Then Exit Sub
    If mSurface Is Nothing Or mRoot Is Nothing Then Exit Sub
    If Not mSurface.Ready Then Exit Sub
        'Err.Raise 5, "Stage1C1Test", "Artificially caused error"
    Call mSurface.Render(mRoot)
    Call mSurface.Present(Me.hwnd, thisHDC, mWindowOpacity)
    Exit Sub
Redraw_Error:
    If raiseOnError Then Err.Raise Err.Number, Err.Source, Err.Description
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in RedrawWidgets of fullScreenForm"
End Sub

' Stage 8E3: a second drawing surface and tree, with no native window.
' The shared image list keeps GDI+ alive; rendering does not present anything.
Public Sub TestIndependentSurface()
    Dim engine As cWidgetEngine, surface As cWidgetSurface
    Dim canvas As clsWidgetCanvas, img As cImageGDIP
    Dim pendingBefore As Boolean, framesBefore As Double
    Dim errNumber As Long, errDescription As String
    On Error GoTo Test_Error
    If mScheduler Is Nothing Then Err.Raise 5, , "Main scheduler not ready"
    pendingBefore = mScheduler.FramePending
    framesBefore = mScheduledFrames
    Set engine = New cWidgetEngine
    Call engine.Initialise(thisImageList, "Offscreen root", 160, 160)
    Set canvas = engine.CreateCanvas(engine.root, "Offscreen canvas", 20, 20, 120, 120)
    Set img = engine.CreateImage(canvas, "tardis", 0, 0, 120, 120, "Offscreen image")
    Set surface = New cWidgetSurface
    Call surface.Initialise(thisImageList, 0, 160, 160)
    If Not surface.Ready Then Err.Raise 5, , "Surface not ready"
    Call surface.Render(engine.root)
    img.Rotate = 45
    img.ScaleSize = 0.75
    Call img.Refresh
    Call canvas.Refresh
    Call surface.Render(engine.root)
    If mScheduler.FramePending <> pendingBefore Then Err.Raise 5, , "Offscreen refresh leaked to main host"
    If mScheduledFrames <> framesBefore Then Err.Raise 5, , "Main host rendered unexpectedly"
    Call surface.Shutdown
    Call surface.Shutdown
    If surface.Ready Then Err.Raise 5, , "Surface still ready after shutdown"
    Call engine.Shutdown
    If img.bitmap <> 0 Then Err.Raise 5, , "Borrowed bitmap not invalidated"
    Debug.Print "Independent surface: all checks passed"
    Exit Sub
Test_Error:
    errNumber = Err.Number
    errDescription = Err.Description
    If Not surface Is Nothing Then Call surface.Shutdown
    If Not engine Is Nothing Then Call engine.Shutdown
    Err.Raise errNumber, "TestIndependentSurface", errDescription
End Sub

' Exercise the real root event through a nested child, not a global redraw.
Public Sub RequestDemoImageRefresh()
    Dim child As IVisual, img As cImageGDIP
    If mDemoCanvas Is Nothing Then Exit Sub
    If mDemoCanvas.ChildCount = 0 Then Exit Sub
    Set child = mDemoCanvas.GetChild(1)
    If TypeOf child Is cImageGDIP Then
        Set img = child
        Call img.Refresh
    End If
End Sub

' Stage 8E4: switch between the two opacity mechanisms on the same gauge.
Public Sub SetGaugeCompositeOpacity(ByVal Enabled As Boolean, Optional ByVal opacity As Long = 50)
    If mGaugeCanvas Is Nothing Then Err.Raise 5, , "Gauge not created"
    mGaugeCanvas.opacity = opacity
    mGaugeCanvas.CompositeOpacity = Enabled
    Call RedrawWidgets
End Sub

Public Sub SetDemoCompositeOpacity(ByVal Enabled As Boolean, Optional ByVal opacity As Long = 50)
    If mDemoCanvas Is Nothing Then Err.Raise 5, , "Demo widget not created"
    mDemoCanvas.opacity = opacity
    mDemoCanvas.CompositeOpacity = Enabled
    Call RedrawWidgets
End Sub

Public Sub TestCompositeOpacity()
    Call TestCompositeOpacityPixels
End Sub


' Exercise input disposal and recreation without disturbing the engine.
Private Sub TestInputLifecycle(ByVal testCount As Long)
    Dim i As Long

    If mInput Is Nothing Then Err.Raise 5, "TestInputLifecycle", "Input not initialised"

    For i = 1 To testCount
        Debug.Print "=== Input lifecycle test "; i; " of "; testCount; " ==="

        Call TestWidgetInputDetach(mInput)

        Call mInput.Shutdown
        If mInput.WindowHandle <> 0 Then _
            Err.Raise 5, "TestInputLifecycle", "Input HWND not cleared"
        Set mInput = Nothing

        Set mInput = New cWidgetInput
        Call mInput.Initialise(Me.hwnd, mEngine, mScheduler)
    Next i

    Debug.Print "Input lifecycle: "; testCount; " cycles passed"
End Sub


' Shut down the widget environment without unloading its host form.
Public Sub ShutdownWidgetEngine()
    Dim errNumber As Long, errSource As String, errDescription As String

    If mLifecycle = wlsStopped Then
        Debug.Print "Shutdown: already stopped"
        Exit Sub
    End If

    If mLifecycle = wlsStarting Or mLifecycle = wlsStopping Then _
        Err.Raise 5, "ShutdownWidgetEngine", "A lifecycle operation is in progress"

    If mFrameBusy Then _
        Err.Raise 5, "ShutdownWidgetEngine", "A widget frame is still in progress"

    On Error GoTo Shutdown_Error
    mLifecycle = wlsStopping
    Debug.Print "WidgetWorks lifecycle: Stopping"

    ' Prevent the frame timer from restarting during disposal.
    tmrWidgetFrame.Enabled = False

    Call ReleaseVisuals

    Debug.Print "Shutdown: drawing surface"
    If Not mSurface Is Nothing Then Call mSurface.Shutdown
    Set mSurface = Nothing

    Debug.Print "Shutdown: image list"
    If Not thisImageList Is Nothing Then Call thisImageList.Shutdown
    Set thisImageList = Nothing

    ' The HDC belongs to the form, not the engine.
    thisHDC = 0

    Call ShowWindow(Me.hwnd, SW_HIDE)

    mLifecycle = wlsStopped
    Debug.Print "WidgetWorks lifecycle: Stopped"
    Debug.Print "GDI+ image lists="; gGdipImageListInstanceCount; _
                " token="; lngGDI
    Exit Sub

Shutdown_Error:
    errNumber = Err.Number
    errSource = Err.Source
    errDescription = Err.Description

    mLifecycle = wlsCleanupFailed

    Debug.Print "WidgetWorks shutdown failed: "; _
                errNumber; errSource; errDescription

    Err.Raise errNumber, errSource, errDescription
End Sub

' Verify disposal even when the caller retains old object references.
Private Sub TestWidgetShutdown()
    Dim oldInput As cWidgetInput
    Dim oldScheduler As cWidgetScheduler
    Dim oldEngine As cWidgetEngine
    Dim oldSurface As cWidgetSurface
    Dim oldRoot As clsWidgetCanvas
    Dim child As IVisual
    Dim oldImage As cImageGDIP

    Set oldInput = mInput
    Set oldScheduler = mScheduler
    Set oldEngine = mEngine
    Set oldSurface = mSurface
    Set oldRoot = mRoot

    ' The demo's first root child is an image.
    If Not oldRoot Is Nothing Then
        If oldRoot.ChildCount > 0 Then
            Set child = oldRoot.GetChild(1)
            If TypeOf child Is cImageGDIP Then Set oldImage = child
        End If
    End If

    Call ShutdownWidgetEngine

    If mLifecycle <> wlsStopped Then Err.Raise 5, "TestWidgetShutdown", "Engine not stopped"
    If tmrWidgetFrame.Enabled Then Err.Raise 5, "TestWidgetShutdown", "Timer still enabled"
    If Not NativeWidgetInputDetached() Then Err.Raise 5, "TestWidgetShutdown", "Native input still attached"

    If Not oldInput Is Nothing Then
        If oldInput.WindowHandle <> 0 Then Err.Raise 5, "TestWidgetShutdown", "Input still initialised"
    End If
    If Not oldScheduler Is Nothing Then
        If oldScheduler.Ready Or oldScheduler.HasWork Then _
            Err.Raise 5, "TestWidgetShutdown", "Scheduler still active"
        If oldScheduler.AnimationCount <> 0 Or oldScheduler.NotificationCount <> 0 Then _
            Err.Raise 5, "TestWidgetShutdown", "Animation references retained"
    End If
    If Not oldEngine Is Nothing Then
        If Not oldEngine.root Is Nothing Then Err.Raise 5, "TestWidgetShutdown", "Engine still owns root"
    End If
    If Not oldRoot Is Nothing Then
        If oldRoot.ChildCount <> 0 Then Err.Raise 5, "TestWidgetShutdown", "Root still owns children"
    End If
    If Not oldImage Is Nothing Then
        If oldImage.bitmap <> 0 Then Err.Raise 5, "TestWidgetShutdown", "Borrowed bitmap still set"
        If Not child.parent Is Nothing Then Err.Raise 5, "TestWidgetShutdown", "Image still has parent"
    End If
    If Not oldSurface Is Nothing Then
        If oldSurface.Ready Then Err.Raise 5, "TestWidgetShutdown", "Surface still ready"
    End If

    If Not mInput Is Nothing Or Not mScheduler Is Nothing Or _
       Not mEngine Is Nothing Or Not mRoot Is Nothing Or _
       Not mSurface Is Nothing Or Not thisImageList Is Nothing Or _
       Not mEventHostCollection Is Nothing Then _
        Err.Raise 5, "TestWidgetShutdown", "Host still retains a component"

    Call ShutdownWidgetEngine
    Debug.Print "Widget shutdown: all checks passed"
End Sub

' Verify that an accidental second startup cannot replace the running engine.
Private Sub TestDuplicateStartup()
    Dim oldEngine As cWidgetEngine
    Dim oldRoot As clsWidgetCanvas
    Dim errNumber As Long, errSource As String, errDescription As String

    Set oldEngine = mEngine
    Set oldRoot = mRoot
    On Error GoTo StartupRejected
    Call vbFormSetup
    On Error GoTo 0
    Err.Raise 5, "TestDuplicateStartup", "Second startup was accepted"

StartupRejected:
    errNumber = Err.Number
    errSource = Err.Source
    errDescription = Err.Description
    On Error GoTo 0

    If errNumber <> 5 Or errSource <> "vbFormSetup" Or _
       errDescription <> "WidgetWorks is not stopped" Then _
        Err.Raise errNumber, errSource, errDescription

    If Not mEngine Is oldEngine Or Not mRoot Is oldRoot Or _
       mLifecycle <> wlsRunning Then _
        Err.Raise 5, "TestDuplicateStartup", "Running environment changed"

    Debug.Print "Duplicate startup: correctly rejected"
End Sub



' Allow setup to create visuals, but reject work during or after shutdown.
Private Function EngineAcceptsWork() As Boolean
    EngineAcceptsWork = (mLifecycle = wlsStarting Or mLifecycle = wlsRunning)
End Function
