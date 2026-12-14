# 8G2 declaration comparison register

Locations refer to the original 8F files, before comments were inserted. Disabled means a WDL candidate, not confirmed present. Hover/go to definition in your installed WDL and check the library, alias, parameter direction, type and result. The original declarations are preserved in place. Dictionary.cls is outside this experiment.

| File:8F line | Declaration | Action | Reason |
|---|---|---|---|
| `mGDIPImageList.bas:25` | `GdipGetVisibleClipBounds` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:27` | `GdipTranslateWorldTransform` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:29` | `GdipSetPageUnit` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:31` | `GdipBitmapGetPixel` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:35` | `GdipDrawImagePointsRect` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:43` | `CopyMemory` | Retained | As Any and existing row-copy convention; audit separately |
| `mGDIPImageList.bas:44` | `lstrlenW` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:46` | `CreateDIBSection` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:54` | `CreateCompatibleDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:55` | `DeleteDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:56` | `SelectObject` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:58` | `OleCreatePictureIndirect` | Retained | optional StdPicture COM output and local PICTDESC |
| `mGDIPImageList.bas:67` | `GdipCreateBitmapFromFile` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:70` | `GdipDisposeImage` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:73` | `GdipCreateHBITMAPFromBitmap` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:74` | `GdipGetImageWidth` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:75` | `GdipGetImageHeight` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:76` | `GdipCreateBitmapFromScan0` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:77` | `GdipGetImageGraphicsContext` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:78` | `GdipSetPixelOffsetMode` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:79` | `GdipSetInterpolationMode` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:80` | `GdipSetSmoothingMode` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:81` | `GdipDisposeImageAttributes` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:82` | `GdipCreateImageAttributes` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:83` | `GdipSetImageAttributesColorMatrix` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:84` | `GdipDrawImageRectRectI` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:85` | `GdipDeleteGraphics` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:86` | `GdipGetImageEncodersSize` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:87` | `GdipGetImageEncoders` | Retained | optional legacy raw encoder buffer |
| `mGDIPImageList.bas:88` | `GdiplusShutdown` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:89` | `GdiplusStartup` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:90` | `GdipCreateBitmapFromHBITMAP` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:93` | `GdipGetImagePixelFormat` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:94` | `GdipCloneBitmapAreaI` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:96` | `GdipCreateFromHDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:99` | `GdipDrawImageRectI` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:292` | `OpenFile` | Retained | ANSI file-existence routine and local OFSTRUCT; no semantic change |
| `mGDIPImageList.bas:294` | `PathFileExists` | Disabled | Resolve through installed WDL; verify exact signature |
| `mGDIPImageList.bas:295` | `PathIsDirectory` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:24` | `GetWindowLong` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:26` | `SetLayeredWindowAttributes` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:31` | `UpdateLayeredWindow` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:67` | `ReleaseCapture` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:68` | `SendMessage` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:98` | `GetDeviceCaps` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:99` | `CreateCompatibleDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:100` | `CreateCompatibleBitmap` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:103` | `SetDIBits` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:105` | `GetDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:106` | `CreateDIBSection` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:182` | `SelectObject` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:183` | `DeleteObject` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:184` | `DeleteDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:185` | `ReleaseDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:187` | `GdipGraphicsClear` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:188` | `GdipFlush` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:189` | `GdipCreateFromHDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:190` | `GdipDrawImageRectI` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:198` | `GdipDeleteGraphics` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:199` | `GdipReleaseDC` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:200` | `GdiplusShutdown` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:202` | `SetWindowPos` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:215` | `GdipBitmapLockBits` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:222` | `GdipBitmapUnlockBits` | Disabled | Resolve through installed WDL; verify exact signature |
| `modAPIDeclarations.bas:228` | `SetCapture` | Disabled | Resolve through installed WDL; verify exact signature |
| `modOther.bas:4` | `GetObjectAPI` | Retained | project alias of GetObjectA; optional picture helper |
| `modOther.bas:10` | `CreateDCAsNull` | Retained | project alias of CreateDCA; optional picture helper |
| `modOther.bas:27` | `BitBlt` | Disabled | Resolve through installed WDL; verify exact signature |
| `modSubClass.bas:11` | `SetWindowLong` | Disabled | Resolve through installed WDL; verify exact signature |
| `modSubClass.bas:14` | `CallWindowProc` | Disabled | Resolve through installed WDL; verify exact signature |
| `modSubClass.bas:21` | `IsWindow` | Disabled | Resolve through installed WDL; verify exact signature |
| `cWidgetInput.cls:27` | `GetCapture` | Disabled | Resolve through installed WDL; verify exact signature |
| `cWidgetScheduler.cls:21` | `QueryPerformanceCounter` | Retained | existing Currency buffer contract |
| `cWidgetScheduler.cls:22` | `QueryPerformanceFrequency` | Retained | existing Currency buffer contract |
