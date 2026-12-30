Attribute VB_Name = "modMain"
'---------------------------------------------------------------------------------------
' Module    : modMain
' Author    : beededea
' Date      : 12/03/2026
' Purpose   : Test program to write images to a transparent form using Cairo and GDI+
'---------------------------------------------------------------------------------------

Option Explicit

' Stage 8D2: supported animation properties and easing curves.
Public Enum VisualAnimationProperty
    vaLeft = 1
    vaTop = 2
    vaRotate = 3
    vaScaleSize = 4
    vaOpacity = 5
End Enum

Public Enum VisualAnimationEasing
    vaLinear = 0
    vaEaseIn = 1
    vaEaseOut = 2
    vaEaseInOut = 3
End Enum

' Stage 8D3: terminal outcomes are not all successful completions.
Public Enum VisualAnimationResult
    vaRunning = 0
    vaCompleted = 1
    vaCancelled = 2
    vaReplaced = 3
    vaDetached = 4
    vaShutdown = 5
    vaFailed = 6
End Enum

Private pbDebugMode As Boolean


'---------------------------------------------------------------------------------------
' Procedure : Main
' Author    : beededea
' Date      : 12/03/2026
' Purpose   : Creates a transparent form with one image and a close button
'             one of the images is generated using Cairo
'---------------------------------------------------------------------------------------
'
'Public Sub Main()
'
'    Dim rc As Long
'    Dim useVBForm As Boolean
'
'    On Error GoTo Main_Error
'
'    useVBForm = True
'
'
'
'    If useVBForm = True Then
'        Call vbFormSetup
'    Else
'        'rc = initiateAPIWindow("API Window in VB6", "VbWndClass")
'        'MsgBox "Your window exited with code: " & rc
'    End If
'
'    On Error GoTo 0
'    Exit Sub
'
'Main_Error:
'
'     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Main of Module modMain"
'End Sub

'---------------------------------------------------------------------------------------
' Procedure : setInvisibleFormDimensions
' Author    : beededea
' Date      : 31/10/2025
' Purpose   : set the main form upon which the dock resides to the size of the whole monitor, has to be done in twips
'---------------------------------------------------------------------------------------
'
Public Sub setInvisibleFormDimensions()
    '
    On Error GoTo setInvisibleFormDimensions_Error

    fullScreenForm.Height = screenHeightTwips
    fullScreenForm.Width = screenWidthTwips

    On Error GoTo 0
    Exit Sub

setInvisibleFormDimensions_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setInvisibleFormDimensions of Form dock"

End Sub

'---------------------------------------------------------------------------------------
' Procedure : monitorProperties
' Author    : beededea
' Date      : 06/11/2025
' Purpose   : All this subroutine does at the moment is to set the screenTwipsPerPixel
'---------------------------------------------------------------------------------------
'
Public Sub monitorProperties()

    ' only calling TwipsPerPixelX/Y once on startup
    On Error GoTo monitorProperties_Error

    screenTwipsPerPixelX = fTwipsPerPixelX
    screenTwipsPerPixelY = fTwipsPerPixelY

    On Error GoTo 0
    Exit Sub

monitorProperties_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure monitorProperties of Form frmMain"
    
End Sub

'---------------------------------------------------------------------------------------
' Procedure : resolveVB6SizeBug
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : VB6 has a bug - it should return 28800 on my screen but often returns 16200 when a game runs full screen, changing the resolution
'             the screen width determination is incorrect, the API call below resolves this.
'             NOTE: the dock program is the size of the whole screen
'---------------------------------------------------------------------------------------
'
Public Sub resolveVB6SizeBug()

    On Error GoTo resolveVB6SizeBug_Error
    
'    Me.Height = Screen.Height '16200 correct
'    Me.Width = Screen.Width ' 16200 < VB6 bug here
    
    ' pixels for Cairo and GDI
    screenHeightPixels = GetDeviceCaps(thisHDC, VERTRES)
    screenWidthPixels = GetDeviceCaps(thisHDC, HORZRES)
    
    'twips for VB6 forms and controls
    screenHeightTwips = screenHeightPixels * screenTwipsPerPixelY
    screenWidthTwips = screenWidthPixels * screenTwipsPerPixelX
    
   On Error GoTo 0
   Exit Sub

resolveVB6SizeBug_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure resolveVB6SizeBug of Form dock"
End Sub
'---------------------------------------------------------------------------------------
' Procedure : setWindowCharacteristics
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : update some characteristics for the underlying form we will be updating using UpdateLayeredWindow API
'---------------------------------------------------------------------------------------
'
Public Sub setWindowCharacteristics(ByVal rDzOrderMode As String, ByVal thisOpacity As String)

    On Error GoTo setWindowCharacteristics_Error
    
    'set the transparency of the underlying form with click through
#If TWINBASIC Then
    windowLngReturn = GetWindowLongA(fullScreenForm.hWnd, GWL_EXSTYLE)
    SetWindowLongA fullScreenForm.hWnd, GWL_EXSTYLE, windowLngReturn Or WS_EX_LAYERED
#Else
    windowLngReturn = GetWindowLong(fullScreenForm.hwnd, GWL_EXSTYLE)
    SetWindowLong fullScreenForm.hwnd, GWL_EXSTYLE, windowLngReturn Or WS_EX_LAYERED
#End If
    
    If rDzOrderMode = "0" Then
        SetWindowPos fullScreenForm.hWnd, HWND_TOPMOST, 0, 0, 0, 0, SWP_NOSIZE
    ElseIf rDzOrderMode = "1" Then
        SetWindowPos fullScreenForm.hWnd, HWND_NOTOPMOST, 0, 0, 0, 0, SWP_NOSIZE
    ElseIf rDzOrderMode = "2" Then
        SetWindowPos fullScreenForm.hWnd, HWND_BOTTOM, 0, 0, 0, 0, SWP_NOSIZE
    End If
    
    ' Preserve whole-window opacity for the application host.
    fullScreenForm.WindowOpacity = CLng(Val(thisOpacity))

   On Error GoTo 0
   Exit Sub

setWindowCharacteristics_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure setWindowCharacteristics of module mdlMain.bas"
End Sub

'---------------------------------------------------------------------------------------
' Procedure : readImageFromDictionary
' Author    : beededea
' Date      : 07/04/2020
' Purpose   : This utility extracts a specified image, by key from a named collection using GDI+.
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Public Function readImageFromDictionary(ByVal Key As String) As LongPtr
#Else
Public Function readImageFromDictionary(ByVal Key As String) As Long
#End If

    On Error GoTo readImageFromDictionary_Error
    
    ' get the stored image from the collection if it exists

'    #If TWINBASIC Then
'        If thisImageList.ImageExists(Key) <> 0 Then
'            readImageFromDictionary = thisImageList.bitmap(Key) ' return value
'        End If
'    #Else
        If thisImageList.Exists(Key) <> 0 Then
            readImageFromDictionary = thisImageList.bitmap(Key) ' return value
        End If
'    #End If
    
   Exit Function

readImageFromDictionary_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure readImageFromDictionary of Form dock"

    On Error GoTo 0
    Exit Function
    
End Function

'---------------------------------------------------------------------------------------
' Procedure : fTwipsPerPixelX
' Author    : Elroy from Vbforums
' Date      : 23/01/2021
' Purpose   : This works even on Tablet PC.  The problem is: when the tablet screen is rotated, the "Screen" object of VB doesn't pick it up.
'---------------------------------------------------------------------------------------
'
Public Function fTwipsPerPixelX() As Single
#If TWINBASIC Then
    Dim hDC As LongPtr: hDC = 0
#Else
    Dim hDC As Long: hDC = 0
#End If
    Dim lPixelsPerInch As Long: lPixelsPerInch = 0
    
    Const LOGPIXELSX = 88              '  Logical pixels/inch in X
    Const POINTS_PER_INCH As Long = 72 ' A point is defined as 1/72 inches.
    Const TWIPS_PER_POINT As Long = 20 ' Also, by definition.
    
    On Error GoTo fTwipsPerPixelX_Error
    
    ' 23/01/2021 .01 monitorModule.bas DAEB added if then else if you can't get device context
    hDC = GetDC(0)
    If hDC <> 0 Then
        lPixelsPerInch = GetDeviceCaps(hDC, LOGPIXELSX)
        ReleaseDC 0, hDC
        fTwipsPerPixelX = TWIPS_PER_POINT * (POINTS_PER_INCH / lPixelsPerInch) ' Cancel units to see it.
    Else
        fTwipsPerPixelX = Screen.TwipsPerPixelX
    End If

   On Error GoTo 0
   Exit Function

fTwipsPerPixelX_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fTwipsPerPixelX of Module Module1"
End Function

'---------------------------------------------------------------------------------------
' Procedure : fTwipsPerPixelY
' Author    : Elroy from Vbforums
' Date      : 23/01/2021
' Purpose   : This works even on Tablet PC.  The problem is: when the tablet screen is rotated, the "Screen" object of VB doesn't pick it up.
'---------------------------------------------------------------------------------------
'
Public Function fTwipsPerPixelY() As Single
#If TWINBASIC Then
    Dim hDC As LongPtr: hDC = 0
#Else
    Dim hDC As Long: hDC = 0
#End If
    Dim lPixelsPerInch As Long: lPixelsPerInch = 0
    
    Const LOGPIXELSY = 90        '  Logical pixels/inch in Y
    Const POINTS_PER_INCH As Long = 72 ' A point is defined as 1/72 inches.
    Const TWIPS_PER_POINT As Long = 20 ' Also, by definition.
    
    On Error GoTo fTwipsPerPixelY_Error
   
    ' 23/01/2021 .01 monitorModule.bas DAEB added if then else if you can't get device context
    hDC = GetDC(0)
    If hDC <> 0 Then
        lPixelsPerInch = GetDeviceCaps(hDC, LOGPIXELSY)
        ReleaseDC 0, hDC
        fTwipsPerPixelY = TWIPS_PER_POINT * (POINTS_PER_INCH / lPixelsPerInch) ' Cancel units to see it.
    Else
        fTwipsPerPixelY = Screen.TwipsPerPixelY
    End If

   On Error GoTo 0
   Exit Function

fTwipsPerPixelY_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fTwipsPerPixelY of Module Module1"

End Function

'---------------------------------------------------------------------------------------
' Procedure : Command_Click
' Author    : beededea
' Date      : 27/10/2025
' Purpose   : closes the form
'---------------------------------------------------------------------------------------
'
'Private Sub Command_Click()
'    On Error GoTo Command_Click_Error
'
'    ' delete temporary objects
'
'    Call SelectObject(dcMemory, hOldBmp) ' releases memory used by any open GDI handles
'    Call DeleteObject(hBmpMemory)
'    Call DeleteDC(dcMemory)
'    Call ReleaseDC(hVBFormHwnd, dcMemory)
'
'    End
'
'    On Error GoTo 0
'    Exit Sub
'
'Command_Click_Error:
'
'     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Command_Click of Form frmMain"
'End Sub

'#If twinbasic Then
'
'    ' --- The callback prototype ---
'    Private Function CairoPngReadFunc( _
'        ByVal closure As LongPtr, _
'        ByVal data As LongPtr, _
'        ByVal Length As Long) As Long
'
'        Dim ctx As PngReadContext
'        CopyMemory ByVal VarPtr(ctx), ByVal closure, LenB(ctx)
'
'        Dim remaining As Long
'        remaining = ctx.DataSize - ctx.Position
'        If remaining < Length Then Length = remaining
'
'        ' Copy the next chunk of bytes into Cairo's buffer
'        CopyMemory ByVal data, ByVal (ctx.dataPtrPixelBuffer + ctx.Position), Length
'        ctx.Position = ctx.Position + Length
'
'        ' Write updated ctx back
'        CopyMemory ByVal closure, ByVal VarPtr(ctx), LenB(ctx)
'
'        CairoPngReadFunc = CAIRO_STATUS_SUCCESS
'    End Function
'
'
'    Public Sub Example_CreateCairoSurfaceFromDictionary()
'        ' --- Create and populate dictionary ---
'        Dim dict As Object
'        Set dict = CreateObject("Scripting.Dictionary")
'
'        Dim pngBytes() As Byte
'        pngBytes = LoadFileToBytes("C:\example.png")
'
'        dict.Add "Logo", pngBytes
'
'        ' --- Build read context ---
'        Dim ctx As PngReadContext
'        ctx.dataPtrPixelBuffer = VarPtr(dict("Logo")(0))
'        ctx.DataSize = UBound(dict("Logo")) + 1
'        ctx.Position = 0
'
'        ' --- Create surface from memory ---
'        Dim surf As LongPtr
'        surf = cairo_image_surface_create_from_png_stream(AddressOf CairoPngReadFunc, VarPtr(ctx))
'
'        If cairo_surface_status(surf) = CAIRO_STATUS_SUCCESS Then
'            MsgBox "Cairo surface created successfully!"
'        Else
'            MsgBox "Failed to create Cairo surface"
'        End If
'    End Sub
'
'    Private Function LoadFileToBytes(ByVal path As String) As Byte()
'        Dim f As Integer
'        f = FreeFile
'        Open path For Binary As #f
'        ReDim LoadFileToBytes(LOF(f) - 1)
'        Get #f, , LoadFileToBytes
'        Close #f
'    End Function
'
'
'    Public Function CairoSurfaceFromPngBytes(PNGData() As Byte) As LongPtr
'        Dim ctx As PngReadContext
'        ctx.dataPtrPixelBuffer = VarPtr(PNGData(0))
'        ctx.DataSize = UBound(PNGData) + 1
'        ctx.Position = 0
'        CairoSurfaceFromPngBytes = cairo_image_surface_create_from_png_stream(AddressOf CairoPngReadFunc, VarPtr(ctx))
'    End Function
'
'#End If

'---------------------------------------------------------------------------------------
' Procedure : Timer_Timer
' Author    : beededea
' Date      : 07/11/2025
' Purpose   :
'---------------------------------------------------------------------------------------
'
'Private Sub Timer_Timer()
'    'Me.Refresh
'
'    ' Create a GDI bitmap with width and height of what we are going to draw into it
'    On Error GoTo Timer_Timer_Error
'
'    'Call createNewGDIPBitmap
'
'    ' that's the native VB6/TwinBasic stuff done, now we play with Cairo
'    Call drawAlphaPngCairo(hdcScreen, Me.hwnd, App.Path & "\tardis.png", 20, 20)
'
'    'Call UpdateLayeredWindowUsingGDIBitmap
'
'    On Error GoTo 0
'    Exit Sub
'
'Timer_Timer_Error:
'
'     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure Timer_Timer of Form frmMain"
'End Sub

'---------------------------------------------------------------------------------------
' Procedure : drawAlphaPngCairo
' Author    : beededea
' Date      : 31/10/2025
' Purpose   : draw a PNG image with a transparent background using Cairo only, no GDI+
'---------------------------------------------------------------------------------------
'
' Experimental drawAlphaPngCairo is retained in legacy-not-in-project/modMain.bas.

'---------------------------------------------------------------------------------------
' Procedure : addSingleImagesToImageList
' Author    : beededea
' Date      : 13/03/2026
' Purpose   : addition of any single images required that are not within the PSD-derived XML
'             inserts the image into a dictionary, in this case Christian Buse's VBA dictionary replacement
'---------------------------------------------------------------------------------------
'
Public Sub addSingleImagesToImageList()
    
    On Error GoTo addSingleImagesToImageList_Error

    thisImageList.AddImage "tardis", App.Path & "\tardis.png"
    thisImageList.AddImage "player", App.Path & "\player.png"
    
    On Error GoTo 0
    Exit Sub

addSingleImagesToImageList_Error:

    Err.Raise Err.Number, "modMain.addSingleImagesToImageList", Err.Description
End Sub

'---------------------------------------------------------------------------------------
' Stage 8E3: compatibility wrapper for the demonstration application.
'---------------------------------------------------------------------------------------
Public Sub RedrawWidgets(Optional ByVal raiseOnError As Boolean = False)
    ' Legacy application convenience only. Engine classes never call this.
    Call fullScreenForm.RedrawWidgets(raiseOnError)
End Sub

' Stage 8F: normal host shutdown, independent of the API window experiment.
Public Sub thisForm_Unload()
    'If Not InIde Then Call DestroyToolTip
    Unload fullScreenForm
End Sub
#If TWINBASIC Then
' Stage 8G2: preflight the imported SDK types before entering native code.
' This is a size/selected-offset sanity check, not proof of API ABI correctness.
Public Sub CheckWdlNativeLayout()
    Dim startup As GdiplusStartupInput
    Dim Data As BitmapData
    Dim hdr As BITMAPINFOHEADER
    Dim info As BITMAPINFO
    Dim blend As BLENDFUNCTION
    Dim pt As POINT
    Dim extent As SIZE
    Dim gpPt As POINTF
    Dim gpBounds As RECTF
    Dim gpIntBounds As RECT
    Dim matrix As ColorMatrix
    Dim pointer As LongPtr
#If Win64 Then
    Call CheckWdlSize("LongPtr", LenB(pointer), 8)
    Call CheckWdlSize("GdiplusStartupInput", LenB(startup), 24)
    Call CheckWdlSize("GdiplusStartupInput.DebugEventCallback offset", VarPtr(startup.DebugEventCallback) - VarPtr(startup), 8)
    Call CheckWdlSize("BitmapData", LenB(Data), 32)
    Call CheckWdlSize("BitmapData.Reserved offset", VarPtr(Data.Reserved) - VarPtr(Data), 24)
#Else
    Call CheckWdlSize("LongPtr", LenB(pointer), 4)
    Call CheckWdlSize("GdiplusStartupInput", LenB(startup), 16)
    Call CheckWdlSize("GdiplusStartupInput.DebugEventCallback offset", VarPtr(startup.DebugEventCallback) - VarPtr(startup), 4)
    Call CheckWdlSize("BitmapData", LenB(Data), 24)
    Call CheckWdlSize("BitmapData.Reserved offset", VarPtr(Data.Reserved) - VarPtr(Data), 20)
#End If
    Call CheckWdlSize("BitmapData.Scan0 offset", VarPtr(Data.scan0) - VarPtr(Data), 16)
    Call CheckWdlSize("BITMAPINFOHEADER", LenB(hdr), 40)
    Call CheckWdlSize("BITMAPINFO", LenB(info), 44)
    Call CheckWdlSize("BLENDFUNCTION", LenB(blend), 4)
    Call CheckWdlSize("POINT", LenB(pt), 8)
    Call CheckWdlSize("SIZE", LenB(extent), 8)
    Call CheckWdlSize("POINTF", LenB(gpPt), 8)
    Call CheckWdlSize("RECTF", LenB(gpBounds), 16)
    Call CheckWdlSize("RECT", LenB(gpIntBounds), 16)
    Call CheckWdlSize("ColorMatrix", LenB(matrix), 100)
    Debug.Print "WDL native layout: all checks passed"
End Sub

Private Sub CheckWdlSize(ByVal typeName As String, ByVal actual As LongPtr, ByVal expected As Long)
    Debug.Print typeName & ": " & actual & " (expected " & expected & ")"
    If actual <> expected Then Err.Raise 5, "CheckWdlNativeLayout", typeName & " layout mismatch; do not enter native code"
End Sub

' Store a non-address sentinel in a Variant through the existing Dictionary.
' Never dereference this value. On x64 it deliberately exceeds 32 bits.
Public Sub CheckDictionaryPointerRoundTrip()
    Dim store As Dictionary
    Dim lateBound As Object
    Dim original As LongPtr, retrieved As LongPtr
#If Win64 Then
    original = &H123456789ABC^
#Else
    original = &H12345678
#End If
    Set store = New Dictionary
    Set lateBound = store
    lateBound.Add "pointer test", original
    retrieved = store("pointer test")
    If retrieved <> original Then Err.Raise 5, "CheckDictionaryPointerRoundTrip", "Pointer value changed in Dictionary"
    store.RemoveAll
    Set lateBound = Nothing
    Set store = Nothing
    Debug.Print "Dictionary pointer round trip passed: " ; CStr(retrieved)
End Sub
#End If

'---------------------------------------------------------------------------------------
' Procedure : SetTaskbarVisibility
' Author    : beededea
' Date      : 16/12/2026
' Purpose   : Controls the taskbar visibility of the supplied form.
'---------------------------------------------------------------------------------------
'
Public Sub SetTaskbarVisibility(ByVal frm As Form, ByVal bShow As Boolean)
    Dim lStyle As Long

    On Error GoTo SetTaskbarVisibility_Error

    ' Hide the window briefly so Windows refreshes the taskbar state.
    Call ShowWindow(frm.hWnd, SW_HIDE)

#If TWINBASIC Then
    lStyle = CLng(GetWindowLongA(frm.hWnd, GWL_EXSTYLE))
#Else
    lStyle = GetWindowLong(frm.hwnd, GWL_EXSTYLE)
#End If

    If bShow Then
        lStyle = lStyle Or WS_EX_APPWINDOW
    Else
        lStyle = lStyle And Not WS_EX_APPWINDOW
    End If

#If TWINBASIC Then
    Call SetWindowLongA(frm.hWnd, GWL_EXSTYLE, lStyle)
#Else
    Call SetWindowLong(frm.hwnd, GWL_EXSTYLE, lStyle)
#End If

    ' Restore the window.
    Call ShowWindow(frm.hWnd, SW_SHOW)

    On Error GoTo 0
    Exit Sub

SetTaskbarVisibility_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure SetTaskbarVisibility of Module modMain"
End Sub


'---------------------------------------------------------------------------------------
' Procedure : InIDE
' Author    :
' Date      : 09/02/2021
' Purpose   : checks whether the code is running in the VB6 IDE or not
'---------------------------------------------------------------------------------------
'
Public Function InIde() As Boolean

   On Error GoTo InIDE_Error

    ' .30 DAEB 03/03/2021 frmMain.frm replaced the inIDE function that used a variant to one without
    ' This will only be done if in the IDE
    Debug.Assert InDebugMode
    If pbDebugMode Then
        InIde = True
    End If

   On Error GoTo 0
   Exit Function

InIDE_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure InIDE of Module Module1"
End Function


'---------------------------------------------------------------------------------------
' Procedure : InDebugMode
' Author    : beededea
' Date      : 02/03/2021
' Purpose   : ' .30 DAEB 03/03/2021 frmMain.frm replaced the inIDE function that used a variant to one without
'---------------------------------------------------------------------------------------
'
Private Function InDebugMode() As Boolean
   On Error GoTo InDebugMode_Error

    pbDebugMode = True
    InDebugMode = True

   On Error GoTo 0
   Exit Function

InDebugMode_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure InDebugMode of Module Module1"
End Function

Public Sub TestImageListLifetime()
    Dim testList As cGdipImageList
    Dim oldCount As Long
#If TWINBASIC Then
    Dim oldToken As LongPtr
#Else
    Dim oldToken As Long
#End If

    oldCount = gGdipImageListInstanceCount
    oldToken = lngGDI

    Set testList = New cGdipImageList
    Call testList.AddImage("one", App.Path & "\tardis.png")
    Call testList.AddImage("two", App.Path & "\player.png")

    If gGdipImageListInstanceCount <> oldCount + 1 Then _
        Err.Raise 5, "TestImageListLifetime", "Incorrect instance count"

    If oldToken <> 0 Then
        If lngGDI <> oldToken Then _
            Err.Raise 5, "TestImageListLifetime", "Unexpected token change"
    End If

    Call testList.Remove("one")
    If testList.count <> 1 Then _
        Err.Raise 5, "TestImageListLifetime", "Remove failed"

    Call testList.Shutdown
    If testList.count <> 0 Then _
        Err.Raise 5, "TestImageListLifetime", "Cache was not emptied"

    Call testList.Shutdown
    If gGdipImageListInstanceCount <> oldCount Then _
        Err.Raise 5, "TestImageListLifetime", "Shutdown changed the count incorrectly"

    Set testList = Nothing

    If lngGDI <> oldToken Or gGdipImageListInstanceCount <> oldCount Then _
        Err.Raise 5, "TestImageListLifetime", "Lifetime not restored"

    Debug.Print "Stage 1C2: independent image list passed"
End Sub

