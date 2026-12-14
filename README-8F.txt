STAGE 8F - TWINBASIC WIN32 IMPORT CANDIDATE
=========================================
This is a reconstructed, separate source project based on Stage 8E4. It is
not a compiled or runtime-tested twinBASIC project. Keep the tested VB6
Stage 8E4 project (and your own modifications) unchanged.

1. Extract this archive into a NEW directory.
2. Copy tardis.png and player.png from your working project into that
   directory. Copy your complete Res directory, preserving its subfolders.
   The supplied XML is the original CPUimagesXML.xml; your PNGs were not
   included in the source archive. The original XML refers to
   Res\Resources\clockface.png and the other gauge images.
3. Open WidgetEngine8F.vbp in VB6 first and run the regression checks below.
   Close the application normally, not with the IDE Stop button.
4. Open the same VBP using twinBASIC File > Open Project or Import from VBP.
   Choose win32, keep Option Explicit on and use the existing startup form
   fullScreenForm. Save a new WidgetEngine8F.twinproj beside the VBP.
   Keep the executable output beside the assets (App.Path is used).
   Initially use the default DPI setting NONE and do not change native
   declarations, add WinDevLib or select win64 yet.
5. Inspect Diagnostics and build Win32. If there are errors, record exact
   messages, procedure/file names and the twinBASIC build number. If a
   library cannot be resolved, check OLE Automation and Microsoft XML v6.0
   in Library References. WinNativeForms is normally imported automatically.
6. Run, exercise the diagnostics below and shut down normally. If an IDE
   debugging issue arises with subclassing, test the compiled Win32 EXE
   separately. Do not run both desktop hosts over each other.

Regression checks (execute in the normal application message loop or via
suitable debug/test entry points; resume execution for timer-based effects):
- All original widgets and gauge buttons display and work, including alpha
  hit testing, menu Quit, and passive-layer dragging without Shift.
- PrintVisualCounts: expected original baseline 3 root children, 17 event
  hosts, 17 cached bitmaps if the original resources all loaded.
- TestIndependentScheduler; TestIndependentSurface; TestCompositeOpacity.
- CreateDemoWidget; AnimateDemoEffects(3000); after completion,
  SetDemoCompositeOpacity(True, 100); PuffDemoWidget(1500).
- Recreate demo and WatchDemoLeft(450, 2000, True); verify return journey.
- SetGaugeCompositeOpacity(True, 50); RotateGauge(30); ScaleGauge(0.75).
- WindowOpacity=50 and 100 (redraw after assigning); verify correct opacity.
- Remove demo and PrintFrameScheduler after any notifications are delivered:
  expect active tracks=0, pending results=0, timer disabled.
- Close during a running animation, then relaunch. Verify normal cleanup.

Changes:
- cGdipImageList.cls consistently declares the existing Dictionary class,
  rather than selecting an incompatible Collection branch in twinBASIC.
  Dictionary.cls itself is unchanged.
- mGDIPImageList.bas: file decoder uses the existing
  GdipCreateBitmapFromFile(StrPtr(...)) declaration, not a Byte-array address
  supplied as an HGLOBAL to CreateStreamOnHGlobal. Existing resize format,
  interpolation, smoothing and opacity matrix preserved. Temporary source
  bitmap, Graphics and attributes are released; cached image remains owned
  by the image list. Duplicate keys are rejected instead of silently replaced.
  The two loader entry points now take the dictionary object ByVal; they
  never reassign the caller's object. Error propagation now reaches the
  existing outer image-list error handler. The legacy ReadBytesFromFile
  helper is still present but not used by the new file loader.
- modMain.bas: experimental Cairo routine omitted from active build; the
  existing normal-form shutdown wrapper is moved here from modWindowAPI.
- New VBP contains all 19 active source files, OLE Automation and MSXML6.
  No VbCairo/oleexp reference, no unfinished API-created window or alternate
  image-list class in the active project. The original experimental files
  are preserved in legacy-not-in-project for reference ONLY. Its old VBP
  is an historical manifest, not a runnable standalone project.
- Sixteen of nineteen active source files are byte-for-byte identical to
  the reconstructed Stage 8E4 project. Geometry, rendering, compositing,
  input, scheduling, form and diagnostics are unchanged.

Verification: static manifest/file existence, CRLF and Attribute lines,
procedure balance (excluding Dictionary's conditional implementations),
no active Cairo calls, unchanged DrawVisualBitmap/DrawCompositeCanvas and
GetTransformedImageBounds. No Windows compiler or runtime available here.
Do not treat this as a Win32 acceptance result. Win64 and WinDevLib are
explicitly deferred until the Win32 regression tests pass.
