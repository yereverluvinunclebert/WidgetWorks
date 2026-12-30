Attribute VB_Name = "mGDIPImageList"
'---------------------------------------------------------------------------------------
' Module    : mGDIPImageList
' Author    : beededea
' Date      : 29/03/2026
' Purpose   : Module to support cGdipImageList & cTBImageList, subs, functions and API declarations.
'---------------------------------------------------------------------------------------

Option Explicit

' Stage 8C1: three destination points describe a transformed image.
#If TWINBASIC = 0 Then
Private Type VisualPointF
    x As Single
    y As Single
End Type

' Stage 8E4: isolated group compositing (host-space coordinates in pixels).
Private Type CompositeRectF
    x As Single
    y As Single
    width As Single
    height As Single
End Type
Private Declare Function GdipGetVisibleClipBounds Lib "gdiplus" _
    (ByVal graphics As Long, ByRef bounds As CompositeRectF) As Long
Private Declare Function GdipTranslateWorldTransform Lib "gdiplus" _
    (ByVal graphics As Long, ByVal dx As Single, ByVal dy As Single, ByVal matrixOrder As Long) As Long
Public Declare Function GdipSetPageUnit Lib "gdiplus" _
    (ByVal graphics As Long, ByVal unit As Long) As Long
Private Declare Function GdipBitmapGetPixel Lib "gdiplus" _
    (ByVal bitmap As Long, ByVal x As Long, ByVal y As Long, ByRef argb As Long) As Long
#End If
Private Const MaxCompositeBytes As Double = 268435456# ' 256 MiB per temporary bitmap

#If TWINBASIC Then
Public Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal cb As LongPtr)

Private Declare PtrSafe Function OleCreatePictureIndirect Lib "oleaut32" _
    (ByRef PicDesc As PICTDESC, _
     ByRef RefIID As GUID, _
     ByVal fPictureOwnsHandle As Long, _
     ByRef IPic As StdPicture) As Long

' ===========================
' GDI+
' ===========================

Private Declare PtrSafe Function GdipGetImageEncoders Lib "gdiplus" (ByVal numEncoders As Long, ByVal Size As Long, encoders As Any) As GpStatus

' APIs image cropping

' Windows constants Start

' global GDI+ Types START
#Else
Private Declare Function GdipDrawImagePointsRect Lib "gdiplus" _
    (ByVal gpGraphics As Long, ByVal image As Long, _
     ByRef points As VisualPointF, ByVal count As Long, _
     ByVal SrcX As Single, ByVal SrcY As Single, _
     ByVal srcWidth As Single, ByVal srcHeight As Single, _
     ByVal srcUnit As Long, ByVal imageAttributes As Long, _
     ByVal Callback As Long, ByVal CallbackData As Long) As Long

Public Declare Function CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Dest As Any, Src As Any, ByVal cb As Long) As Long
Private Declare Function lstrlenW Lib "kernel32" (ByVal psString As Any) As Long

Private Declare Function CreateDIBSection Lib "gdi32" _
    (ByVal hDC As Long, _
     ByRef pbmi As BITMAPINFO, _
     ByVal iUsage As Long, _
     ByRef ppvBits As Long, _
     ByVal hSection As Long, _
     ByVal dwOffset As Long) As Long

Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObj As Long) As Long

Private Declare Function OleCreatePictureIndirect Lib "oleaut32" _
    (ByRef PicDesc As PICTDESC, _
     ByRef RefIID As GUID, _
     ByVal fPictureOwnsHandle As Long, _
     ByRef IPic As StdPicture) As Long

' ===========================
' GDI+
' ===========================
Private Declare Function GdipCreateBitmapFromFile Lib "gdiplus" _
    (ByVal filename As Long, ByRef bitmap As Long) As Long

Public Declare Function GdipDisposeImage Lib "gdiplus" _
    (ByVal image As Long) As Long

Private Declare Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As Long, ByRef hbmReturn As Long, ByVal background As Long) As Long
Private Declare Function GdipGetImageWidth Lib "GdiPlus.dll" (ByVal image As Long, width As Long) As Long
Private Declare Function GdipGetImageHeight Lib "GdiPlus.dll" (ByVal image As Long, height As Long) As Long
Private Declare Function GdipCreateBitmapFromScan0 Lib "gdiplus" (ByVal dx As Long, ByVal dy As Long, ByVal Stride As Long, ByVal PixelFormat As Long, ByVal pScanData As Long, image As Long) As Long
Private Declare Function GdipGetImageGraphicsContext Lib "gdiplus" (ByVal img As Long, Context As Long) As Long
Private Declare Function GdipSetPixelOffsetMode Lib "gdiplus" (ByVal Context As Long, ByVal PixOffsetMode As Long) As Long
Private Declare Function GdipSetInterpolationMode Lib "GdiPlus.dll" (ByVal graphics As Long, ByVal InterMode As Long) As Long
Private Declare Function GdipSetSmoothingMode Lib "GdiPlus.dll" (ByVal graphics As Long, ByVal SmoothingMode As Long) As Long
Private Declare Function GdipDisposeImageAttributes Lib "gdiplus" (ByVal imageAttr As Long) As Long
Private Declare Function GdipCreateImageAttributes Lib "gdiplus" (ByRef imageAttr As Long) As Long
Private Declare Function GdipSetImageAttributesColorMatrix Lib "gdiplus" (ByVal imageAttr As Long, ByVal ClrAdjType As ColorAdjustType, ByVal enableFlag As Long, colourMatrix As Any, grayMatrix As Any, ByVal flags As ColorMatrixFlags) As GpStatus
Private Declare Function GdipDrawImageRectRectI Lib "gdiplus" (ByVal Context As Long, ByVal image As Long, ByVal dstX As Long, ByVal dstY As Long, ByVal dstWidth As Long, ByVal dstHeight As Long, ByVal SrcX As Long, ByVal SrcY As Long, ByVal srcWidth As Long, ByVal srcHeight As Long, ByVal srcUnit As Long, ByVal imageAttributes As Long, ByVal Callback As Long, ByVal CallbackData As Long) As Long
Private Declare Function GdipDeleteGraphics Lib "GdiPlus.dll" (ByVal graphics As Long) As Long
Private Declare Function GdipGetImageEncodersSize Lib "gdiplus" (numEncoders As Long, Size As Long) As GpStatus
Private Declare Function GdipGetImageEncoders Lib "gdiplus" (ByVal numEncoders As Long, ByVal Size As Long, encoders As Any) As GpStatus
Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal Token As Long)
'Private Declare Function GdiplusShutdown Lib "gdiplus" (ByVal Token As Long) As Long
Private Declare Function GdiplusStartup Lib "GdiPlus.dll" (Token As Long, gdipInput As GDIPLUS_STARTINPUT, GdiplusStartupOutput As Long) As Long
Private Declare Function GdipCreateBitmapFromHBITMAP Lib "GdiPlus.dll" (ByVal hBmp As Long, ByVal hPal As Long, GpBitmap As Long) As Long

' APIs image cropping
Private Declare Function GdipGetImagePixelFormat Lib "gdiplus" (ByVal image As Long, ByRef PixelFormat As Long) As Long
Private Declare Function GdipCloneBitmapAreaI Lib "gdiplus" (ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, ByVal PixelFormat As Long, ByVal srcBitmap As Long, dstBitmap As Long) As GpStatus

Private Declare Function GdipCreateFromHDC Lib "gdiplus" _
    (ByVal hDC As Long, ByRef graphics As Long) As Long

Private Declare Function GdipDrawImageRectI Lib "gdiplus" _
    (ByVal graphics As Long, _
     ByVal image As Long, _
     ByVal x As Long, _
     ByVal y As Long, _
     ByVal width As Long, _
     ByVal height As Long) As Long
     
' Windows constants Start

Private Const PixelFormat32bppPARGB = &HE200B
Public Const PixelFormat32bppARGB = &H26200A

' global GDI+ Types START
Private Type BITMAPINFOHEADER
    biSize As Long
    biWidth As Long
    biHeight As Long
    biPlanes As Integer
    biBitCount As Integer
    biCompression As Long
    biSizeImage As Long
    biXPelsPerMeter As Long
    biYPelsPerMeter As Long
    biClrUsed As Long
    biClrImportant As Long
End Type

Private Type GDIPLUS_STARTINPUT
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type

Private Type BITMAPINFO
    bmiHeader As BITMAPINFOHEADER
    bmiColors(0 To 0) As Long
End Type
#End If

Private Type CLSID
   Data1 As Long
   Data2 As Integer
   Data3 As Integer
   Data4(0 To 7) As Byte
End Type

#If TWINBASIC Then
Private Type ImageCodecInfo
   ClassID As CLSID
   FormatID As CLSID
   CodecName As LongPtr      ' String Pointer; const WCHAR*
   DllName As LongPtr        ' String Pointer; const WCHAR*
   FormatDescription As LongPtr ' String Pointer; const WCHAR*
   FilenameExtension As LongPtr ' String Pointer; const WCHAR*
   MimeType As LongPtr       ' String Pointer; const WCHAR*
   flags As ImageCodecFlags   ' Should be a Long equivalent
   Version As Long
   SigCount As Long
   SigSize As Long
   SigPattern As LongPtr      ' Byte Array Pointer; BYTE*
   SigMask As LongPtr         ' Byte Array Pointer; BYTE*
End Type

#Else
Private Type ImageCodecInfo
   ClassID As CLSID
   FormatID As CLSID
   CodecName As Long      ' String Pointer; const WCHAR*
   DllName As Long        ' String Pointer; const WCHAR*
   FormatDescription As Long ' String Pointer; const WCHAR*
   FilenameExtension As Long ' String Pointer; const WCHAR*
   MimeType As Long       ' String Pointer; const WCHAR*
   flags As ImageCodecFlags   ' Should be a Long equivalent
   Version As Long
   SigCount As Long
   SigSize As Long
   SigPattern As Long      ' Byte Array Pointer; BYTE*
   SigMask As Long         ' Byte Array Pointer; BYTE*
End Type

Private Type ColorMatrix
    m(0 To 4, 0 To 4) As Single
End Type
#End If
' global GDI+ Types END

Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

#If TWINBASIC Then
Private Type PICTDESC
    cbSizeofStruct As Long
    picType As Long
    hImage As LongPtr
    hPalette As LongPtr
#If Not Win64 Then
    reservedUnionTail As Long ' Win32 union also accommodates metafile dimensions.
#End If
End Type

' global GDI+ Enums START
#Else
Private Type PICTDESC
    cbSizeofStruct As Long
    picType As Long
    hImage As Long
    xExt As Long
    yExt As Long
End Type

' global GDI+ Enums START
Private Enum GDIPLUS_UNIT
    UnitWorld
    UnitDisplay
    UnitPixel
    UnitPoint
    UnitInch
    UnitDocument
    UnitMillimeter
End Enum
#End If

' NOTE: Enums evaluate to a Long
Private Enum GpStatus   ' aka Status
   Ok = 0
   GenericError = 1
   InvalidParameter = 2
   OutOfMemory = 3
   ObjectBusy = 4
   InsufficientBuffer = 5
   NotImplemented = 6
   Win32Error = 7
   WrongState = 8
   Aborted = 9
   FileNotFound = 10
   ValueOverflow = 11
   AccessDenied = 12
   UnknownImageFormat = 13
   FontFamilyNotFound = 14
   FontStyleNotFound = 15
   NotTrueTypeFont = 16
   UnsupportedGdiplusVersion = 17
   GdiplusNotInitialized = 18
   PropertyNotFound = 19
   PropertyNotSupported = 20
   ProfileNotFound = 21
End Enum

' Information flags about image codecs
Private Enum ImageCodecFlags
   ImageCodecFlagsEncoder = &H1
   ImageCodecFlagsDecoder = &H2
   ImageCodecFlagsSupportBitmap = &H4
   ImageCodecFlagsSupportVector = &H8
   ImageCodecFlagsSeekableEncode = &H10
   ImageCodecFlagsBlockingDecode = &H20
   ImageCodecFlagsBuiltin = &H10000
   ImageCodecFlagsSystem = &H20000
   ImageCodecFlagsUser = &H40000
End Enum

#If TWINBASIC Then
' Enum vars for GDI+ colour matrix STARTS

Public lngGDI As LongPtr

Private gdipInit As GdiplusStartupInput
#Else
Public Enum SmoothingModeEnum
    SmoothingModeDefault = 0&
    SmoothingModeHighSpeed = 1&
    SmoothingModeHighQuality = 2&
    SmoothingModeNone = 3&
    SmoothingModeAntiAlias8x4 = 4&
    SmoothingModeAntiAlias = 4&
    SmoothingModeAntiAlias8x8 = 5&
End Enum

' Enum vars for GDI+ colour matrix STARTS
Private Enum ColorAdjustType
   ColorAdjustTypeDefault
   ColorAdjustTypeBitmap
   ColorAdjustTypeBrush
   ColorAdjustTypePen
   ColorAdjustTypeText
   ColorAdjustTypeCount
   ColorAdjustTypeAny
End Enum
 
Private Enum ColorMatrixFlags
   ColorMatrixFlagsDefault = 0
   ColorMatrixFlagsSkipGrays = 1
   ColorMatrixFlagsAltGray = 2
End Enum
' Enum vars for GDI+ colour matrix ENDS

Public lngGDI As Long
Private gdipInit As GDIPLUS_STARTINPUT

#End If

' A resource owner was destroyed without completing native cleanup.
Public gGdipOrphanedCache As Boolean

'#If TWINBASIC Then
'    ' Wrapper around TwinBasic's collection
'    Public thisImageList As New cTBImageList
'#Else
    ' new GDI+ image list instance
    Public thisImageList As cGdipImageList
'#End If

' counter for each usage of the class
Public gGdipImageListInstanceCount As Long

'------------------------------------------------------ STARTS
' APIs, constants and types defined for determining existence of files and folders
Private Const OF_EXIST         As Long = &H4000
Private Const OFS_MAXPATHNAME  As Long = 128
Private Const HFILE_ERROR      As Long = -1
 
Private Type OFSTRUCT
    cBytes As Byte
    fFixedDisk As Byte
    nErrCode As Integer
    Reserved1 As Integer
    Reserved2 As Integer
    szPathName(OFS_MAXPATHNAME) As Byte
End Type
     
#If TWINBASIC Then
Private Declare PtrSafe Function OpenFile Lib "kernel32" (ByVal lpFileName As String, _
                            lpReOpenBuff As OFSTRUCT, ByVal wStyle As Long) As Long
'------------------------------------------------------ ENDS

'---------------------------------------------------------------------------------------
' Procedure : fBmpToStdPicture
' Author    : beededea
' Date      : 05/01/2026
' Purpose   : Obtain a stdPicture handle to a bitmap image from collection or provided by a GDIP function
'---------------------------------------------------------------------------------------
'
Public Function fBmpToStdPicture(ByVal lhImageBitmap As LongPtr, ByVal width As Long, ByVal height As Long) As StdPicture

    Dim hDC As LongPtr: hDC = 0
    Dim hDibBitmap As LongPtr: hDibBitmap = 0
    Dim hOld As LongPtr: hOld = 0
    Dim lhGraphics As LongPtr: lhGraphics = 0
#Else
Private Declare Function OpenFile Lib "kernel32" (ByVal lpFileName As String, _
                            lpReOpenBuff As OFSTRUCT, ByVal wStyle As Long) As Long
Private Declare Function PathFileExists Lib "shlwapi" Alias "PathFileExistsA" (ByVal pszPath As String) As Long
Private Declare Function PathIsDirectory Lib "shlwapi" Alias "PathIsDirectoryA" (ByVal pszPath As String) As Long
'------------------------------------------------------ ENDS

'---------------------------------------------------------------------------------------
' Procedure : fBmpToStdPicture
' Author    : beededea
' Date      : 05/01/2026
' Purpose   : Obtain a stdPicture handle to a bitmap image from collection or provided by a GDIP function
'---------------------------------------------------------------------------------------
'
Public Function fBmpToStdPicture(ByVal lhImageBitmap As Long, ByVal width As Long, ByVal height As Long) As StdPicture

    Dim hDC As Long: hDC = 0
    Dim hDibBitmap As Long: hDibBitmap = 0
    Dim hOld As Long: hOld = 0
    Dim lhGraphics As Long: lhGraphics = 0
#End If
    Dim dx As Long: dx = 0
    Dim dy As Long: dy = 0
    
    On Error GoTo fBmpToStdPicture_Error
    
    ' Initialises the hDC to draw upon, a handle to the Device Context (HDC) is obtained before output is written and then released after elements have been written.
    ' Get a device context compatible with the screen
    hDC = CreateCompatibleDC(ByVal 0&)

    'GDI+ API to determine image dimensions - note that using GDIP to resize can result in ghost boundaries or 'edging'
    Call GdipGetImageWidth(lhImageBitmap, dx) ' cairo_image_surface_get_width ' the width of the surface in pixels.
    If width <= 0 Then width = dx ' if no supplied width then use the original width
    
    Call GdipGetImageHeight(lhImageBitmap, dy) ' cairo_image_surface_get_height ()
    If height <= 0 Then height = dy

    ' create an alpha channel RGB DIB target bitmap
    hDibBitmap = fCreateNewGdipDIBsection(width, height, hDC)

    If hDibBitmap <> 0 Then
        ' select the bitmap into the memory DC
        ' make the device context hDC use the bitmap.  hOld is a return value giving a handle which determines success and allows reverting later to release GDI handles
        hOld = SelectObject(hDC, hDibBitmap)
    Else
      DeleteDC hDC
      Err.Raise 1, "InitDC", "Bitmap creation failed"
    End If

    ' Create GDI+ graphics, wrap target DC in GDI+, creating a GDIP graphic object with a pointer 'lhGraphics' using a handle to the bitmap graphic section assigned to the device context
    GdipCreateFromHDC hDC, lhGraphics

    ' Draw image (scaled if required)
    GdipDrawImageRectI lhGraphics, lhImageBitmap, 0, 0, width, height

    ' Convert hDibBitmap to StdPicture
    Set fBmpToStdPicture = fOleCreatePicFromHBitmap(hDibBitmap) ' return

    ' StdPicture now owns the bitmap
    
    GoTo fBmpToStdPicture_CleanUp

fBmpToStdPicture_Error:

    On Error GoTo 0
    
    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fBmpToStdPicture of BAS Module mGDIPImageList"
     
fBmpToStdPicture_CleanUp:
    
    ' Cleanup GDI+
    GdipDeleteGraphics lhGraphics
    SelectObject hDC, hOld
    DeleteDC hDC

    Exit Function

End Function

'---------------------------------------------------------------------------------------
' Procedure : fCreateNewGdipDIBsection
' Author    : beededea
' Date      : 05/01/2026
' Purpose   : create an alpha channel RGB DIB bitmap
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Private Function fCreateNewGdipDIBsection(ByVal CX As Long, ByVal CY As Long, ByRef hDC As LongPtr) As LongPtr
#Else
Private Function fCreateNewGdipDIBsection(ByVal CX As Long, ByVal CY As Long, ByRef hDC As Long) As Long
#End If
    Dim bmi As BITMAPINFO
#If TWINBASIC Then
    Dim bits As LongPtr: bits = 0
    Dim hBmpMemory As LongPtr: hBmpMemory = 0
#Else
    Dim bits As Long: bits = 0
    Dim hBmpMemory As Long: hBmpMemory = 0
#End If
    
    On Error GoTo fCreateNewGdipDIBsection_Error

    'load the bitmap information with pertinent properties
    With bmi.bmiHeader
        .biSize = Len(bmi.bmiHeader)
        .biWidth = CX
        .biHeight = -CY           ' top-down DIB
        .biPlanes = 1
        .biBitCount = 32
        .biCompression = 0        ' BI_RGB
    End With
    
    ' create a device independent bitmap and return a handle, hBmpMemory, providing it a handle to device context allocated memory previously created with CreateCompatibleDC,
    ' providing size information in bmpInfo and setting any attributes to the new bitmap
    hBmpMemory = CreateDIBSection(hDC, bmi, 0, bits, 0, 0)
    
    fCreateNewGdipDIBsection = hBmpMemory ' return

    On Error GoTo 0
    Exit Function

fCreateNewGdipDIBsection_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fCreateNewGdipDIBsection of BAS Module mGDIPImageList"
End Function

'---------------------------------------------------------------------------------------
' Procedure : fOleCreatePicFromHBitmap
' Author    : beededea
' Date      : 05/01/2026
' Purpose   : Creates a VB compatible stdPicture Object from a handle to a bitmap
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Private Function fOleCreatePicFromHBitmap(ByVal hBmp As LongPtr) As StdPicture
#Else
Private Function fOleCreatePicFromHBitmap(ByVal hBmp As Long) As StdPicture
#End If
    Dim pic As PICTDESC
    Dim IID_IPicture As GUID
    Dim oPicture As StdPicture

    On Error GoTo fOleCreatePicFromHBitmap_Error

    ' Initialize the PICTDESC structure
#If TWINBASIC Then
#If Win64 Then
    If LenB(pic) <> 24 Then Err.Raise 5, , "PICTDESC layout mismatch"
#Else
    If LenB(pic) <> 20 Then Err.Raise 5, , "PICTDESC layout mismatch"
#End If
#End If
    With pic
#If TWINBASIC Then
        .cbSizeofStruct = LenB(pic)
#Else
        .cbSizeofStruct = Len(pic)
#End If
        .picType = 1 ' PICTYPE_BITMAP
        .hImage = hBmp
    End With

    ' Fill in OLE IDispatch Interface ID
    With IID_IPicture
        .Data1 = &H7BF80980
        .Data2 = &HBF32
        .Data3 = &H101A
        .Data4(0) = &H8B
        .Data4(1) = &HBB
        .Data4(2) = &H0
        .Data4(3) = &HAA
        .Data4(4) = &H0
        .Data4(5) = &H30
        .Data4(6) = &HC
        .Data4(7) = &HAB
    End With
    
    ' Creates a new picture object initialized according to a PICTDESC structure.
    OleCreatePictureIndirect pic, IID_IPicture, True, oPicture
    Set fOleCreatePicFromHBitmap = oPicture ' return
    
    On Error GoTo 0
    Exit Function

fOleCreatePicFromHBitmap_Error:

     MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fOleCreatePicFromHBitmap of BAS Module mGDIPImageList"
End Function

'---------------------------------------------------------------------------------------
' Procedure : ReadBytesFromFile
' Author    : Credit to Olaf Schmidt
' Date      : 07/04/2020
' Purpose   : Reads the file as a stream of data using the ADODB.Stream object
'---------------------------------------------------------------------------------------
'
Private Function ReadBytesFromFile(ByVal filename As String) As Byte()
    Dim ab As Object
   
    On Error GoTo ReadBytesFromFile_Error
    
    ' COM object, which is used to represent a stream of data or text
    Set ab = CreateObject("ADODB.Stream")
    
    With ab
      .Open
        .Type = 1 'adTypeBinary
        .LoadFromFile filename
        ReadBytesFromFile = .Read
      .Close
    End With
  
   On Error GoTo 0
   Exit Function

ReadBytesFromFile_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure ReadBytesFromFile of BAS Module mGDIPImageList"
End Function

'---------------------------------------------------------------------------------------
' Procedure : GetEncoderClsid
' Author    : beededea
' Date      : 21/08/2020
' Purpose   :
'             The function calls GetImageEncoders to get an array of ImageCodecInfo objects. If one of the
'             ImageCodecInfo objects in that array represents the requested encoder, the function returns
'             the index of the ImageCodecInfo object and copies the CLSID into the variable pointed to by
'             pClsid. If the function fails, it returns –1.
'
' Built-in encoders for saving: (You can *try* to get other types also)
'   image/bmp
'   image/jpeg
'   image/gif
'   image/tiff
'   image/pngI received a
'
' Notes When Saving:
'The JPEG encoder supports the Transformation, Quality, LuminanceTable, and ChrominanceTable parameter categories.
'The TIFF encoder supports the Compression, ColorDepth, and SaveFlag parameter categories.
'The BMP, PNG, and GIF encoders no do not support additional parameters.
'
'---------------------------------------------------------------------------------------

Private Function GetEncoderClsid(strMimeType As String, ClassID As CLSID) As Long
   Dim num As Long: num = 0
   Dim Size As Long: Size = 0
   Dim i As Long: i = 0

   Dim ICI() As ImageCodecInfo
   Dim Buffer() As Byte
   
   On Error GoTo GetEncoderClsid_Error

   GetEncoderClsid = -1 'Failure flag

   ' Get the encoder array size
   Call GdipGetImageEncodersSize(num, Size)
   If Size = 0 Then Exit Function ' Failed!

   ' Allocate room for the arrays dynamically
#If TWINBASIC Then
   If num <= 0 Or Size <= 0 Then Exit Function
#End If
   ReDim ICI(1 To num) As ImageCodecInfo
#If TWINBASIC Then
#If Win64 Then
   If LenB(ICI(1)) <> 104 Then Err.Raise 5, , "ImageCodecInfo layout mismatch"
#Else
   If LenB(ICI(1)) <> 76 Then Err.Raise 5, , "ImageCodecInfo layout mismatch"
#End If
   If CDbl(LenB(ICI(1))) * num > Size Then Err.Raise 5, , "Encoder buffer size mismatch"
#End If
   ReDim Buffer(1 To Size) As Byte

   ' Get the array and string data
   Call GdipGetImageEncoders(num, Size, Buffer(1))
   
   ' Copy the class headers
#If TWINBASIC Then
   Call CopyMemory(ICI(1), Buffer(1), (CLngPtr(LenB(ICI(1))) * num))
#Else
   Call CopyMemory(ICI(1), Buffer(1), (Len(ICI(1)) * num))
#End If

   ' Loop through all the codecs
   For i = 1 To num
      ' Must convert the pointer into a usable string
      If StrComp(PtrToStrW(ICI(i).MimeType), strMimeType, vbTextCompare) = 0 Then
         ClassID = ICI(i).ClassID   ' Save the class id
         GetEncoderClsid = i        ' return the index number for success
         Exit For
      End If
   Next
   
   ' Free the memory
   Erase ICI
   Erase Buffer

   On Error GoTo 0
   Exit Function

GetEncoderClsid_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure GetEncoderClsid of BAS Module mGDIPImageList"
End Function

'---------------------------------------------------------------------------------------
' Procedure : PtrToStrW
' Author    : From www.mvps.org/vbnet...I think
' Date      : 21/08/2020
' Purpose   : Dereferences an ANSI or Unicode string pointer
'             and returns a normal VB BSTR used in GetEncoderClsid above
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Private Function PtrToStrW(ByVal lpsz As LongPtr) As String
#Else
Private Function PtrToStrW(ByVal lpsz As Long) As String
#End If
    Dim sOut As String: sOut = 0
    Dim lLen As Long: lLen = 0

    On Error GoTo PtrToStrW_Error

#If TWINBASIC Then
    If lpsz = 0 Then Exit Function
#End If
    lLen = lstrlenW(lpsz)

    If (lLen > 0) Then
#If TWINBASIC Then
        sOut = String$(lLen, vbNullChar)
        Call CopyMemory(ByVal StrPtr(sOut), ByVal lpsz, CLngPtr(lLen) * 2)
        PtrToStrW = sOut
#Else
        sOut = StrConv(String$(lLen, vbNullChar), vbUnicode)
        Call CopyMemory(ByVal sOut, ByVal lpsz, lLen * 2)
        PtrToStrW = StrConv(sOut, vbFromUnicode)
#End If
    End If

    On Error GoTo 0
    Exit Function

PtrToStrW_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure PtrToStrW of BAS Module mGDIPImageList"
End Function

'---------------------------------------------------------------------------------------
' Procedure : createGdipBitmap
' Author    : Credit to Olaf Schmidt for original idea
'             also to Joaquim https://www.vbforums.com/showthread.php?840601-RESOLVED-how-use-ColorMatrix
' Date      : 07/04/2020
' Purpose   : Creates the scaled image with quality and opacity attributes
'---------------------------------------------------------------------------------------
'
#If TWINBASIC Then
Private Function createGdipBitmap(SrcImg As LongPtr, dxSrc As Long, dySrc As Long, dxDst As Long, dyDst As Long, opacity As Integer) As LongPtr
    Dim img As LongPtr, Ctx As LongPtr, imgAttr As LongPtr
#Else
Private Function createGdipBitmap(SrcImg As Long, dxSrc As Long, dySrc As Long, dxDst As Long, dyDst As Long, opacity As Integer) As Long
    Dim img As Long, Ctx As Long, imgAttr As Long
#End If
    Dim clrMatrix As ColorMatrix
    Dim status As Long, errNumber As Long, errDescription As String

    On Error GoTo Failed

    If SrcImg = 0 Or dxSrc <= 0 Or dySrc <= 0 Or dxDst <= 0 Or dyDst <= 0 Then _
        Err.Raise 5, "createGdipBitmap", "Invalid bitmap dimensions or source"
    If opacity < 0 Or opacity > 100 Then Err.Raise 5, "createGdipBitmap", "Opacity must be 0 to 100"
    If CDbl(dxDst) * 4# > 2147483647# Then Err.Raise 6, "createGdipBitmap", "Stride exceeds Long range"

    ' Preserve the original PARGB format, quality settings and colour matrix.
    clrMatrix.m(0, 0) = 1!
    clrMatrix.m(1, 1) = 1!
    clrMatrix.m(2, 2) = 1!
    clrMatrix.m(3, 3) = CSng(CDbl(opacity) / 100#)
    clrMatrix.m(4, 4) = 1!

' WDL scan0 is ByRef As Any; explicitly pass a null address.
' The VB6 declaration already takes its scan pointer ByVal.
#If TWINBASIC Then
    Call CheckImageLoadStatus(GdipCreateBitmapFromScan0(dxDst, dyDst, dxDst * 4, PixelFormat32bppPARGB, ByVal vbNullPtr, img), "Allocate resized bitmap")
#Else
    Call CheckImageLoadStatus(GdipCreateBitmapFromScan0(dxDst, dyDst, dxDst * 4, PixelFormat32bppPARGB, 0, img), "Allocate resized bitmap")
#End If
    Call CheckImageLoadStatus(GdipGetImageGraphicsContext(img, Ctx), "Create resize Graphics")
    Call CheckImageLoadStatus(GdipSetPixelOffsetMode(Ctx, 3), "Set pixel offset")
    Call CheckImageLoadStatus(GdipSetInterpolationMode(Ctx, 7), "Set high-quality bicubic interpolation")
    Call CheckImageLoadStatus(GdipSetSmoothingMode(Ctx, SmoothingModeHighQuality), "Set smoothing")
    Call CheckImageLoadStatus(GdipCreateImageAttributes(imgAttr), "Create resize attributes")
#If TWINBASIC Then
    Call CheckImageLoadStatus(GdipSetImageAttributesColorMatrix(imgAttr, ColorAdjustTypeBitmap, 1, clrMatrix, ByVal vbNullPtr, ColorMatrixFlagsDefault), "Set resize colour matrix")
#Else
    Call CheckImageLoadStatus(GdipSetImageAttributesColorMatrix(imgAttr, ColorAdjustTypeBitmap, 1, clrMatrix, ByVal 0&, ColorMatrixFlagsDefault), "Set resize colour matrix")
#End If
    Call CheckImageLoadStatus(GdipDrawImageRectRectI(Ctx, SrcImg, 0, 0, dxDst, dyDst, 0, 0, dxSrc, dySrc, 2, imgAttr, 0, 0), "Draw resized bitmap")

    status = GdipDisposeImageAttributes(imgAttr)
    If status = 0 Then imgAttr = 0
    Call CheckImageLoadStatus(status, "Release resize attributes")
    status = GdipDeleteGraphics(Ctx)
    If status = 0 Then Ctx = 0
    Call CheckImageLoadStatus(status, "Release resize Graphics")
    createGdipBitmap = img
    Exit Function

Failed:
    errNumber = Err.Number
    errDescription = Err.Description
    If imgAttr <> 0 Then status = GdipDisposeImageAttributes(imgAttr)
    If Ctx <> 0 Then status = GdipDeleteGraphics(Ctx)
    If img <> 0 Then status = GdipDisposeImage(img)
    Err.Raise errNumber, "createGdipBitmap", errDescription
End Function

Private Sub CheckImageLoadStatus(ByVal status As Long, ByVal operation As String)
    If status <> 0 Then Err.Raise vbObjectError + 2090, "GDI+ image loading", operation & ": GDI+ status " & status
End Sub

' Stage 8F: the decoder receives a Unicode filename, not an arbitrary Byte-array pointer.
' The independent resized bitmap is the only image retained by the caller.
#If TWINBASIC Then
Private Function LoadScaledFileBitmap(ByVal strFilename As String, ByVal width As Long, ByVal height As Long, ByVal ImageOpacity As Integer) As LongPtr
    Dim img As LongPtr, picBitmap As LongPtr, dx As Long, dy As Long
#Else
Private Function LoadScaledFileBitmap(ByVal strFilename As String, ByVal width As Long, ByVal height As Long, ByVal ImageOpacity As Integer) As Long
    Dim img As Long, picBitmap As Long, dx As Long, dy As Long
#End If
    Dim status As Long, errNumber As Long, errDescription As String

    On Error GoTo Failed

    Call CheckImageLoadStatus(GdipCreateBitmapFromFile(StrPtr(strFilename), img), "Open " & strFilename)
    Call CheckImageLoadStatus(GdipGetImageWidth(img, dx), "Read source width")
    Call CheckImageLoadStatus(GdipGetImageHeight(img, dy), "Read source height")
    If width <= 0 Then width = dx
    If height <= 0 Then height = dy
    picBitmap = createGdipBitmap(img, dx, dy, width, height, ImageOpacity)
    status = GdipDisposeImage(img)
    If status = 0 Then img = 0
    Call CheckImageLoadStatus(status, "Release file-backed bitmap")
    LoadScaledFileBitmap = picBitmap
    Exit Function

Failed:
    errNumber = Err.Number
    errDescription = Err.Description
    If img <> 0 Then status = GdipDisposeImage(img)
    If picBitmap <> 0 Then status = GdipDisposeImage(picBitmap)
    Err.Raise errNumber, "LoadScaledFileBitmap", errDescription
End Function

' Retain the original public entry points; the old stream implementation is archived.
Public Sub resizeAndLoadImgToDict(ByVal thisDictionary As Object, ByVal Key As String, ByVal strFilename As String, ByVal width As Long, ByVal height As Long, Optional ByVal fullStringKey As String = "", Optional ByVal ImageOpacity As Integer)
#If TWINBASIC Then
    Dim thisKey As String, picBitmap As LongPtr, status As Long
#Else
    Dim thisKey As String, picBitmap As Long, status As Long
#End If
    Dim errNumber As Long, errDescription As String

    On Error GoTo Failed
    If fullStringKey = "" Then
        thisKey = Key
    Else
        thisKey = fullStringKey
    End If
    ' A cached bitmap can be borrowed by live visuals; never replace it silently.
    If thisDictionary.Exists(thisKey) Then Err.Raise 457, "resizeAndLoadImgToDict", "Key already exists"
    picBitmap = LoadScaledFileBitmap(strFilename, width, height, ImageOpacity)
    thisDictionary.Add thisKey, picBitmap
    picBitmap = 0 ' ownership transferred to image list
    Exit Sub

Failed:
    errNumber = Err.Number
    errDescription = Err.Description
    If picBitmap <> 0 Then status = GdipDisposeImage(picBitmap)
    Err.Raise errNumber, "resizeAndLoadImgToDict", errDescription
End Sub

' Compatibility entry point used by the experimental TB image list (not in the 8F build).
#If TWINBASIC Then
Public Function loadResizeGDIPImage(ByVal thisDictionary As Object, ByVal Key As String, ByVal strFilename As String, ByVal width As Long, ByVal height As Long, Optional ByVal fullStringKey As String = "", Optional ByVal ImageOpacity As Integer) As LongPtr
#Else
Public Function loadResizeGDIPImage(ByVal thisDictionary As Object, ByVal Key As String, ByVal strFilename As String, ByVal width As Long, ByVal height As Long, Optional ByVal fullStringKey As String = "", Optional ByVal ImageOpacity As Integer) As Long
#End If
    loadResizeGDIPImage = LoadScaledFileBitmap(strFilename, width, height, ImageOpacity)
End Function

'---------------------------------------------------------------------------------------
' Procedure : initialiseGDIPStartup
' Author    : beededea
' Date      : 18/09/2020
' Purpose   : Initialises GDI Plus
'---------------------------------------------------------------------------------------
'
Public Sub initialiseGDIPStartup()
    Dim status As Long
#If TWINBASIC Then
    Dim newToken As LongPtr
#Else
    Dim newToken As Long
#End If

    If gGdipOrphanedCache Then _
        Err.Raise 5, "initialiseGDIPStartup", "A previous GDI+ cleanup was abandoned"
    If lngGDI <> 0 Then Exit Sub

    gdipInit.GdiplusVersion = 1

#If TWINBASIC Then
    status = GdiplusStartup(newToken, gdipInit, ByVal vbNullPtr)
#Else
    status = GdiplusStartup(newToken, gdipInit, ByVal 0&)
#End If

    If status <> 0 Then _
        Err.Raise vbObjectError + 2090, "initialiseGDIPStartup", "GdiplusStartup: " & status
    If newToken = 0 Then _
        Err.Raise 5, "initialiseGDIPStartup", "GDI+ startup returned no token"

    lngGDI = newToken
End Sub


'---------------------------------------------------------------------------------------
' Procedure : shutdownGdiplus
' Author    : beededea
' Date      : 13/02/2026
' Purpose   : shutdown GDI+ using the API
'---------------------------------------------------------------------------------------
'
Public Sub shutdownGdiplus()
    ' The last image-list owner alone may release the shared token.
    If gGdipOrphanedCache Then _
        Err.Raise 5, "shutdownGdiplus", "Previous GDI+ cleanup was abandoned"
    If gGdipImageListInstanceCount > 1 Then _
        Err.Raise 5, "shutdownGdiplus", "Other GDI+ image lists remain active"
    If lngGDI = 0 Then Exit Sub

    Call GdiplusShutdown(lngGDI)
    lngGDI = 0
End Sub

'---------------------------------------------------------------------------------------
' Procedure : fFExists
' Author    : RobDog888 https://www.vbforums.com/member.php?17511-RobDog888
' Date      : 19/07/2023
' Purpose   : Test for file existence using the OpenFile API
'---------------------------------------------------------------------------------------
'
Public Function fFExists(ByVal Fname As String) As Boolean
 
    Dim lRetVal As Long
    Dim OfSt As OFSTRUCT
    
    On Error GoTo fFExists_Error
    
    lRetVal = OpenFile(Fname, OfSt, OF_EXIST)
    If lRetVal <> HFILE_ERROR Then
        fFExists = True
    Else
        fFExists = False
    End If

   On Error GoTo 0
   Exit Function

fFExists_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fFExists of Module Module1"
    
End Function

'---------------------------------------------------------------------------------------
' Procedure : fDirExists
' Author    : zeezee https://www.vbforums.com/member.php?90054-zeezee
' Date      : 19/07/2023
' Purpose   : Test for file existence using the PathFileExists API
'---------------------------------------------------------------------------------------
'
Public Function fDirExists(ByVal pstrFolder As String) As Boolean
   On Error GoTo fDirExists_Error

#If TWINBASIC Then
    fDirExists = (PathFileExistsA(pstrFolder) = 1)
    If fDirExists Then fDirExists = (PathIsDirectoryA(pstrFolder) <> 0)
#Else
    fDirExists = (PathFileExists(pstrFolder) = 1)
    If fDirExists Then fDirExists = (PathIsDirectory(pstrFolder) <> 0)
#End If

   On Error GoTo 0
   Exit Function

fDirExists_Error:

    MsgBox "Error " & Err.Number & " (" & Err.Description & ") in procedure fDirExists of Module Module1"
End Function

'

'---------------------------------------------------------------------------------------
' Stage 5: draw a visual without allocating or altering its source bitmap.
' gpGraphics is borrowed from the physical host. Opacity is a fraction (0 to 1).
'---------------------------------------------------------------------------------------
#If TWINBASIC Then
Public Sub GetVisualBitmapSize(ByVal img As LongPtr, ByRef dx As Long, ByRef dy As Long)
#Else
Public Sub GetVisualBitmapSize(ByVal img As Long, ByRef dx As Long, ByRef dy As Long)
#End If
    Dim status As Long
    status = GdipGetImageWidth(img, dx)
    If status <> 0 Then Err.Raise vbObjectError + 2010, , "GdipGetImageWidth: " & status
    status = GdipGetImageHeight(img, dy)
    If status <> 0 Then Err.Raise vbObjectError + 2011, , "GdipGetImageHeight: " & status
End Sub

' Stage 8C1: shared rotation coefficients for drawing and inverse hit testing.
' Positive degrees rotate clockwise in the screen coordinate system (Y down).
Public Sub GetVisualRotation(ByVal degrees As Single, _
                             ByRef cosine As Double, ByRef sine As Double)
    Const PI As Double = 3.14159265358979
    Dim radians As Double

    If degrees = 0 Then
        cosine = 1
        sine = 0
        Exit Sub
    End If

    radians = CDbl(degrees) * PI / 180#
    cosine = Cos(radians)
    sine = Sin(radians)

    ' Remove floating point residue at exact quarter turns.
    If Abs(cosine) < 0.000000000001 Then cosine = 0
    If Abs(sine) < 0.000000000001 Then sine = 0
    If Abs(Abs(cosine) - 1#) < 0.000000000001 Then cosine = Sgn(cosine)
    If Abs(Abs(sine) - 1#) < 0.000000000001 Then sine = Sgn(sine)
End Sub

#If TWINBASIC Then
Public Sub DrawVisualBitmap(ByVal gpGraphics As LongPtr, ByVal img As LongPtr, _
                            ByVal visual As IVisual, _
                            ByVal dx As Long, ByVal dy As Long, ByVal opacity As Double)
    Dim imageAttr As LongPtr
#Else
Public Sub DrawVisualBitmap(ByVal gpGraphics As Long, ByVal img As Long, _
                            ByVal visual As IVisual, _
                            ByVal dx As Long, ByVal dy As Long, ByVal opacity As Double)
    Dim imageAttr As Long
#End If
    Dim matrix As ColorMatrix
    Dim srcWidth As Long, srcHeight As Long
    Dim status As Long, cleanupStatus As Long
#If TWINBASIC Then
    Dim points(0 To 2) As POINTF
#Else
    Dim points(0 To 2) As VisualPointF
#End If
    Dim x0 As Double, y0 As Double
    Dim x1 As Double, y1 As Double
    Dim x2 As Double, y2 As Double
    Dim x As Long, y As Long
    Dim usePoints As Boolean

    If opacity <= 0 Or dx <= 0 Or dy <= 0 Then Exit Sub

    ' Transform the three corners through the whole visual hierarchy.
    x1 = dx
    y2 = dy
    Call visual.LocalToHost(x0, y0)
    Call visual.LocalToHost(x1, y1)
    Call visual.LocalToHost(x2, y2)

    ' Preserve the integer rectangle fast path for pure integral translation.
    ' Fractional origins and any other transform use the three-point API.
    usePoints = (x0 <> Fix(x0) Or y0 <> Fix(y0) Or _
                 x1 <> x0 + dx Or y1 <> y0 Or _
                 x2 <> x0 Or y2 <> y0 + dy)

    If Not usePoints Then
        x = CLng(x0)
        y = CLng(y0)
    End If

    If Not usePoints And opacity >= 1 Then
        status = GdipDrawImageRectI(gpGraphics, img, x, y, dx, dy)
    Else
        Call GetVisualBitmapSize(img, srcWidth, srcHeight)

        If usePoints Then
            points(0).x = CSng(x0)
            points(0).y = CSng(y0)
            points(1).x = CSng(x1)
            points(1).y = CSng(y1)
            points(2).x = CSng(x2)
            points(2).y = CSng(y2)
        End If

        If opacity < 1 Then
            matrix.m(0, 0) = 1
            matrix.m(1, 1) = 1
            matrix.m(2, 2) = 1
            matrix.m(3, 3) = CSng(opacity)
            matrix.m(4, 4) = 1

            status = GdipCreateImageAttributes(imageAttr)
            If status = 0 Then
#If TWINBASIC Then
                status = GdipSetImageAttributesColorMatrix(imageAttr, ColorAdjustTypeBitmap, _
                            1, matrix, ByVal vbNullPtr, ColorMatrixFlagsDefault)
#Else
                status = GdipSetImageAttributesColorMatrix(imageAttr, ColorAdjustTypeBitmap, _
                            1, matrix, ByVal 0&, ColorMatrixFlagsDefault)
#End If
            End If
        End If

        If status = 0 Then
            If usePoints Then
                ' UnitPixel = 2. No change to the shared Graphics transform.
                status = GdipDrawImagePointsRect(gpGraphics, img, points(0), 3, _
                            0!, 0!, CSng(srcWidth), CSng(srcHeight), 2, imageAttr, 0, 0)
            Else
                status = GdipDrawImageRectRectI(gpGraphics, img, x, y, dx, dy, _
                            0, 0, srcWidth, srcHeight, 2, imageAttr, 0, 0)
            End If
        End If
        If imageAttr <> 0 Then cleanupStatus = GdipDisposeImageAttributes(imageAttr)
    End If

    If status <> 0 Then Err.Raise vbObjectError + 2012, , "DrawVisualBitmap: GDI+ status " & status
    If cleanupStatus <> 0 Then Err.Raise vbObjectError + 2013, , "GdipDisposeImageAttributes: " & cleanupStatus
End Sub

' Transform all four corners, including the lower-right corner. The
' enclosing host-space rectangle is not necessarily the nominal Canvas.
Public Sub GetTransformedImageBounds(ByVal visual As IVisual, ByVal width As Long, _
                                     ByVal height As Long, ByRef minX As Double, _
                                     ByRef minY As Double, ByRef maxX As Double, ByRef maxY As Double)
    Dim i As Long, px As Double, py As Double
    For i = 0 To 3
        px = 0#: py = 0#
        If (i And 1) <> 0 Then px = width
        If (i And 2) <> 0 Then py = height
        Call visual.LocalToHost(px, py)
        If i = 0 Then
            minX = px: maxX = px: minY = py: maxY = py
        Else
            If px < minX Then minX = px
            If px > maxX Then maxX = px
            If py < minY Then minY = py
            If py > maxY Then maxY = py
        End If
    Next i
End Sub

Private Sub CheckCompositeStatus(ByVal status As Long, ByVal operation As String)
    If status <> 0 Then Err.Raise vbObjectError + 2080, "Widget compositing", operation & ": GDI+ status " & status
End Sub

' Scratch pixels correspond to host pixels, with an integer translation.
' All allocations are owned by this pass, not by the image resource list.
#If TWINBASIC Then
Public Sub DrawCompositeCanvas(ByVal destination As LongPtr, ByVal canvas As clsWidgetCanvas, _
                               ByVal opacity As Double)
#Else
Public Sub DrawCompositeCanvas(ByVal destination As Long, ByVal canvas As clsWidgetCanvas, _
                               ByVal opacity As Double)
#End If
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
#If TWINBASIC Then
    Dim clip As RECTF
#Else
    Dim clip As CompositeRectF
#End If
    Dim x As Long, y As Long, width As Long, height As Long
#If TWINBASIC Then
    Dim bitmap As LongPtr, graphics As LongPtr, imageAttr As LongPtr
#Else
    Dim bitmap As Long, graphics As Long, imageAttr As Long
#End If
    Dim matrix As ColorMatrix
    Dim status As Long, errNumber As Long, errDescription As String
    If opacity <= 0# Then Exit Sub
    If Not canvas.GetRenderBounds(minX, minY, maxX, maxY) Then Exit Sub

    ' Round outwards, including negative coordinates. Leave two pixels of
    ' padding for interpolation at transformed image edges.
    minX = Int(minX) - 2#: minY = Int(minY) - 2#
    maxX = -Int(-maxX) + 2#: maxY = -Int(-maxY) + 2#
    Call CheckCompositeStatus(GdipGetVisibleClipBounds(destination, clip), "GetVisibleClipBounds")
#If TWINBASIC Then
    ' GDI+ returns X, Y, Width, Height in the four RECTF slots.
    ' Right and Bottom here hold dimensions, NOT absolute edge coordinates.
    If clip.Right <= 0! Or clip.Bottom <= 0! Then Exit Sub
    ' Only the real destination's visible rectangle constrains allocation.
    ' For a nested group this is the enclosing group's scratch surface.
    If minX < Int(CDbl(clip.Left)) Then minX = Int(CDbl(clip.Left))
    If minY < Int(CDbl(clip.Top)) Then minY = Int(CDbl(clip.Top))
    If maxX > -Int(-(CDbl(clip.Left) + clip.Right)) Then maxX = -Int(-(CDbl(clip.Left) + clip.Right))
    If maxY > -Int(-(CDbl(clip.Top) + clip.Bottom)) Then maxY = -Int(-(CDbl(clip.Top) + clip.Bottom))
#Else
    If clip.width <= 0! Or clip.height <= 0! Then Exit Sub
    ' Only the real destination's visible rectangle constrains allocation.
    ' For a nested group this is the enclosing group's scratch surface.
    If minX < Int(CDbl(clip.x)) Then minX = Int(CDbl(clip.x))
    If minY < Int(CDbl(clip.y)) Then minY = Int(CDbl(clip.y))
    If maxX > -Int(-(CDbl(clip.x) + clip.width)) Then maxX = -Int(-(CDbl(clip.x) + clip.width))
    If maxY > -Int(-(CDbl(clip.y) + clip.height)) Then maxY = -Int(-(CDbl(clip.y) + clip.height))
#End If
    If maxX <= minX Or maxY <= minY Then Exit Sub
    If (maxX - minX) * (maxY - minY) * 4# > MaxCompositeBytes Then _
        Err.Raise 5, "DrawCompositeCanvas", "Composite bitmap exceeds 256 MiB"
    x = CLng(minX): y = CLng(minY)
    width = CLng(maxX - minX): height = CLng(maxY - minY)

    On Error GoTo Composite_Error
' Preserve the WDL explicit null pointer; see createGdipBitmap.
#If TWINBASIC Then
    Call CheckCompositeStatus(GdipCreateBitmapFromScan0(width, height, 0, _
                               PixelFormat32bppPARGB, ByVal vbNullPtr, bitmap), "Create group bitmap")
#Else
    Call CheckCompositeStatus(GdipCreateBitmapFromScan0(width, height, 0, _
                               PixelFormat32bppPARGB, 0, bitmap), "Create group bitmap")
#End If
    Call CheckCompositeStatus(GdipGetImageGraphicsContext(bitmap, graphics), "Get group Graphics")
    Call CheckCompositeStatus(GdipSetPageUnit(graphics, 2&), "Set group UnitPixel")
    Call CheckCompositeStatus(GdipGraphicsClear(graphics, 0&), "Clear group bitmap")
    Call CheckCompositeStatus(GdipTranslateWorldTransform(graphics, -CSng(x), -CSng(y), 0&), "Translate group origin")

    ' The group's own multiplier is deliberately NOT passed to its children.
    Call canvas.RenderChildren(graphics, 1#)
    Call CheckCompositeStatus(GdipFlush(graphics, 1&), "Flush group Graphics")
    Call CheckCompositeStatus(GdipDeleteGraphics(graphics), "Delete group Graphics")
    graphics = 0

    matrix.m(0, 0) = 1!: matrix.m(1, 1) = 1!: matrix.m(2, 2) = 1!
    matrix.m(3, 3) = CSng(opacity): matrix.m(4, 4) = 1!
    Call CheckCompositeStatus(GdipCreateImageAttributes(imageAttr), "Create group ImageAttributes")
#If TWINBASIC Then
    Call CheckCompositeStatus(GdipSetImageAttributesColorMatrix(imageAttr, ColorAdjustTypeBitmap, _
                              1, matrix, ByVal vbNullPtr, ColorMatrixFlagsDefault), "Set group alpha")
#Else
    Call CheckCompositeStatus(GdipSetImageAttributesColorMatrix(imageAttr, ColorAdjustTypeBitmap, _
                              1, matrix, ByVal 0&, ColorMatrixFlagsDefault), "Set group alpha")
#End If
    ' The bitmap is already transformed. Draw it 1:1 in host coordinates.
    Call CheckCompositeStatus(GdipDrawImageRectRectI(destination, bitmap, x, y, width, height, _
                              0, 0, width, height, 2&, imageAttr, 0, 0), "Draw group bitmap")
    Call CheckCompositeStatus(GdipDisposeImageAttributes(imageAttr), "Dispose group ImageAttributes")
    imageAttr = 0
    Call CheckCompositeStatus(GdipDisposeImage(bitmap), "Dispose group bitmap")
    bitmap = 0
    Exit Sub
Composite_Error:
    errNumber = Err.Number: errDescription = Err.Description
    ' Native cleanup returns a status, rather than throwing a VB error.
    If imageAttr <> 0 Then
        status = GdipDisposeImageAttributes(imageAttr)
        If status <> 0 Then Debug.Print "Group ImageAttributes cleanup: "; status
    End If
    If graphics <> 0 Then
        status = GdipDeleteGraphics(graphics)
        If status <> 0 Then Debug.Print "Group Graphics cleanup: "; status
    End If
    If bitmap <> 0 Then
        status = GdipDisposeImage(bitmap)
        If status <> 0 Then Debug.Print "Group bitmap cleanup: "; status
    End If
    Err.Raise errNumber, "DrawCompositeCanvas", errDescription
End Sub

' The following diagnostic uses synthetic opaque source images, no PNG
' resources and no window. Sampling occurs after the Graphics is deleted.
#If TWINBASIC Then
Private Sub CreateOpacityTestBitmap(ByVal width As Long, ByVal height As Long, _
                                    ByVal argb As Long, ByRef bitmap As LongPtr, ByRef graphics As LongPtr)
    Call CheckCompositeStatus(GdipCreateBitmapFromScan0(width, height, 0, _
                               PixelFormat32bppPARGB, ByVal vbNullPtr, bitmap), "Create test bitmap")
#Else
Private Sub CreateOpacityTestBitmap(ByVal width As Long, ByVal height As Long, _
                                    ByVal argb As Long, ByRef bitmap As Long, ByRef graphics As Long)
    Call CheckCompositeStatus(GdipCreateBitmapFromScan0(width, height, 0, _
                               PixelFormat32bppPARGB, 0, bitmap), "Create test bitmap")
#End If
    Call CheckCompositeStatus(GdipGetImageGraphicsContext(bitmap, graphics), "Get test Graphics")
    Call CheckCompositeStatus(GdipSetPageUnit(graphics, 2&), "Set test UnitPixel")
    Call CheckCompositeStatus(GdipGraphicsClear(graphics, argb), "Clear test bitmap")
    Call CheckCompositeStatus(GdipDeleteGraphics(graphics), "Delete test Graphics")
    graphics = 0
End Sub

#If TWINBASIC Then
Private Sub RenderOpacityTest(ByVal root As IVisual, ByVal bitmap As LongPtr, ByRef graphics As LongPtr)
#Else
Private Sub RenderOpacityTest(ByVal root As IVisual, ByVal bitmap As Long, ByRef graphics As Long)
#End If
    Call CheckCompositeStatus(GdipGetImageGraphicsContext(bitmap, graphics), "Get test Graphics")
    Call CheckCompositeStatus(GdipSetPageUnit(graphics, 2&), "Set test UnitPixel")
    Call CheckCompositeStatus(GdipGraphicsClear(graphics, 0&), "Clear test scene")
    Call root.Render(graphics)
    Call CheckCompositeStatus(GdipFlush(graphics, 1&), "Flush test scene")
    Call CheckCompositeStatus(GdipDeleteGraphics(graphics), "Delete test Graphics")
    graphics = 0
End Sub

#If TWINBASIC Then
Private Sub CheckOpacityTestPixel(ByVal bitmap As LongPtr, ByVal x As Long, ByVal y As Long, _
                                  ByVal expectedAlpha As Long, ByVal testName As String, _
                                  Optional ByVal expectBlue As Boolean = False)
#Else
Private Sub CheckOpacityTestPixel(ByVal bitmap As Long, ByVal x As Long, ByVal y As Long, _
                                  ByVal expectedAlpha As Long, ByVal testName As String, _
                                  Optional ByVal expectBlue As Boolean = False)
#End If
    Dim argb As Long, alpha As Long
    Call CheckCompositeStatus(GdipBitmapGetPixel(bitmap, x, y, argb), "Read test pixel")
    alpha = (argb And &H7F000000) \ &H1000000
    If argb < 0 Then alpha = alpha + 128
    Debug.Print testName & ": alpha = "; alpha; " expected "; expectedAlpha
    If Abs(alpha - expectedAlpha) > 2 Then Err.Raise 5, "TestCompositeOpacityPixels", testName & ": unexpected alpha"
    If expectBlue Then
        If (argb And &HFF&) < 245 Or (argb And &HFF0000) > &HA0000 Then _
            Err.Raise 5, "TestCompositeOpacityPixels", testName & ": underlying red layer visible"
    End If
End Sub

Public Sub TestCompositeOpacityPixels()
    Dim root As clsWidgetCanvas, group As clsWidgetCanvas
    Dim red As cImageGDIP, blue As cImageGDIP, sibling As cImageGDIP
#If TWINBASIC Then
    Dim redBitmap As LongPtr, blueBitmap As LongPtr, target As LongPtr, graphics As LongPtr
#Else
    Dim redBitmap As Long, blueBitmap As Long, target As Long, graphics As Long
#End If
    Dim minX As Double, minY As Double, maxX As Double, maxY As Double
    Dim errNumber As Long, errDescription As String, status As Long
    On Error GoTo Test_Error
    If lngGDI = 0 Then Err.Raise 5, , "GDI+ not started"
    Call CreateOpacityTestBitmap(24, 24, &HFFFF0000, redBitmap, graphics)
    Call CreateOpacityTestBitmap(24, 24, &HFF0000FF, blueBitmap, graphics)
    Call CreateOpacityTestBitmap(80, 80, 0&, target, graphics)

    Set root = New clsWidgetCanvas
    root.width = 5: root.height = 5
    Set sibling = New cImageGDIP
    sibling.bitmap = redBitmap
    sibling.width = 8: sibling.height = 8
    sibling.Left = 4: sibling.Top = 4
    Call root.AddChild(sibling)
    Set group = New clsWidgetCanvas
    group.width = 5: group.height = 5
    group.Left = 20: group.Top = 20
    Call root.AddChild(group)
    Set red = New cImageGDIP
    red.bitmap = redBitmap
    red.width = 24: red.height = 24
    Call group.AddChild(red)
    Set blue = New cImageGDIP
    blue.bitmap = blueBitmap
    blue.width = 24: blue.height = 24
    blue.Left = 12
    Call group.AddChild(blue)
    group.opacity = 50

    If Not group.GetRenderBounds(minX, minY, maxX, maxY) Then Err.Raise 5, , "Missing group bounds"
    If minX <> 20# Or minY <> 20# Or maxX <> 56# Or maxY <> 44# Then Err.Raise 5, , "Incorrect group bounds"
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 36, 32, 191, "Inherited overlap")
    Call CheckOpacityTestPixel(target, 24, 32, 128, "Inherited single layer")

    group.CompositeOpacity = True
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 36, 32, 128, "Composited overlap", True)
    Call CheckOpacityTestPixel(target, 48, 32, 128, "Outside nominal Canvas", True)
    Call CheckOpacityTestPixel(target, 70, 70, 0, "Outside descendants")

    blue.opacity = 50
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 36, 32, 128, "Independent image alpha over opaque base")
    Call CheckOpacityTestPixel(target, 48, 32, 64, "Independent image alpha outside overlap", True)
    blue.opacity = 100

    root.CompositeOpacity = True
    root.opacity = 50
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 36, 32, 64, "Nested compositing", True)
    Call CheckOpacityTestPixel(target, 8, 8, 128, "Sibling unaffected by inner opacity")

    ' Rotate past the physical left edge. Nested scratch origins now differ.
    group.Rotate = 90
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 8, 36, 64, "Rotated nested composite", True)
    Call CheckOpacityTestPixel(target, 8, 50, 64, "Rotated overflow", True)
    Call CheckOpacityTestPixel(target, 30, 36, 0, "Rotated outside")

    root.opacity = 100
    group.opacity = 100
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 8, 36, 255, "Fully opaque fast path", True)
    group.opacity = 0
    Call RenderOpacityTest(root, target, graphics)
    Call CheckOpacityTestPixel(target, 8, 36, 0, "Zero opacity fast path")

    GoTo Test_Cleanup
Test_Error:
    errNumber = Err.Number: errDescription = Err.Description
    Resume Test_Cleanup
Test_Cleanup:
    On Error GoTo 0
    If Not root Is Nothing Then Call root.RemoveAllChildren
    If Not red Is Nothing Then red.bitmap = 0
    If Not blue Is Nothing Then blue.bitmap = 0
    If Not sibling Is Nothing Then sibling.bitmap = 0
    If graphics <> 0 Then
        status = GdipDeleteGraphics(graphics)
        If status <> 0 Then Debug.Print "Test Graphics cleanup: "; status
    End If
    If target <> 0 Then
        status = GdipDisposeImage(target)
        If status <> 0 Then Debug.Print "Test target cleanup: "; status
    End If
    If blueBitmap <> 0 Then
        status = GdipDisposeImage(blueBitmap)
        If status <> 0 Then Debug.Print "Test blue bitmap cleanup: "; status
    End If
    If redBitmap <> 0 Then
        status = GdipDisposeImage(redBitmap)
        If status <> 0 Then Debug.Print "Test red bitmap cleanup: "; status
    End If
    If errNumber <> 0 Then Err.Raise errNumber, "TestCompositeOpacityPixels", errDescription
    Debug.Print "Composite opacity: all pixel checks passed"
End Sub
