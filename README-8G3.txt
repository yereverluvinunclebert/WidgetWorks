WidgetWorks - Stage 8G3 / native Win64 compilation candidate
==========================================================

Baseline: the supplied 8G2 Win32 clean source, overlaid with the rectangle
fix, the three ByVal vbNullPtr corrections and the vbFormSetup startup trace.
Dean's actual saved WDL32 .twinproj is the authoritative tested baseline;
it was not supplied. Other local edits (including automatic diagnostic calls)
are not assumed. Keep that project unmodified.

This is a TwinBASIC-only intermediate build, targeting BOTH Win32 and Win64
with WinDevLib 9.5.778.0, IDE Beta 1060. No VB6 restore/conditional declaration
work yet. The Dictionary class is unchanged. No new package dependencies.

FIRST TEST: COMPILE ONLY
------------------------
1. Extract to a new directory. Copy the original tardis.png, player.png and
   complete Res tree. The supplied XML is included, but the original PNGs
   were not available in the source archives.
2. Create a new project by opening/importing WidgetWorks8G3.vbp in twinBASIC.
   Do not replace the files inside the existing .twinproj VFS. This VBP is
   for the importer, NOT for running or compiling under VB6.
3. Reattach WinDevLib 9.5.778.0 to this project. Save the new .twinproj.
   The .vbp cannot contain the twinBASIC-specific package dependency.
4. Confirm Win32. Build and, if it compiles, compare the normal startup and
   diagnostic tests with the saved 8G2 project. The new source should support
   the same Win32 behaviour; this has not been tested here.
5. Select Win64. Build ONLY; do not run. Send all compiler diagnostics.
   In particular check actual WDL GetWindowLongPtrA / SetWindowLongPtrA
   signatures if those names are flagged by the compiler.
6. Leave AllowWin64NativeStartup=False (in fullScreenForm) until the full
   compilation diagnostics and remaining native pointer audit are reviewed.
   The guard allows startup layout checks before refusing further startup;
   it is not a substitute for avoiding execution of the unverified build.

WHAT HAS CHANGED
----------------
- LongPtr throughout the GDI+ image/token/graphics/attributes/bitmap chain,
  including dictionary storage consumers, IVisual and both implementations.
- HWND/HDC/HBITMAP, DIB output pointer, input message parameters and LRESULT.
- Separate x86 and x64 native window procedure accessors, using WDL A APIs.
  GWL_EXSTYLE stays a 32-bit style value; it is NOT a procedure address.
- CopyMemory is a void native Sub with pointer-sized byte count. Alpha-cache
  row address and row offset arithmetic use LongPtr. Stride remains Long.
- Signed high WORD of LPARAM is used for Y, not the sign of the whole LPARAM.
  CLng is applied only after masking to the small coordinate range.
- SelectObject cleanup uses a LongPtr result, not a GDI+ status Long.
- Remaining local native declarations marked PtrSafe. Legacy picture and
  encoder helpers widened and have basic size checks; not runtime-tested.
- Win32 and Win64 structure-size/selected-offset preflight, plus a non-address
  pointer-sized sentinel passed through the unchanged Dictionary using the
  late-bound Add path. Never dereference the sentinel.
- Startup checkpoints preserved; full-width decimal handle logging added.

UNCHANGED
---------
Visual geometry, opacity, compositing mathematics, animation/easing/timing
calculations, event policies and native drag-message consumption are unchanged.
The QPC Currency buffers already occupy eight bytes on both targets. Their
local declarations now use PtrSafe; the timing implementation is unchanged.
Experimental Cairo and API-created window modules remain excluded. The old
source is preserved in the earlier archives / GitHub. Unused Cairo globals
in modAPIDeclarations are not being migrated in this stage.

AFTER COMPILATION AND NATIVE AUDIT REVIEW
----------------------------------------
For controlled native Win64 testing only, the startup gate can be set True
by changing the private AllowWin64NativeStartup constant in fullScreenForm.
The preflight should show LongPtr=8, GdiplusStartupInput=24, BitmapData=32,
BitmapData.Scan0 offset=16, BitmapData.Reserved offset=24. Other sizes remain
unchanged. The Dictionary sentinel must round trip before native graphics.
Normal startup must report 2 initially cached images, then 3 root children
and 17 cached images with the original resources. Test the compiled binary
as well as IDE run. Use normal close, not IDE Stop whilst subclassed.

Regression tests (after normal startup):
 Call fullScreenForm.TestIndependentScheduler
 Call fullScreenForm.TestIndependentSurface
 Call fullScreenForm.TestCompositeOpacity

Compare the 14 alpha tests to the 8G2 log (inherited overlap 191/192, all
others as in the test). Exercise opaque/transparent hit testing, natural
passive-layer dragging, interactive buttons, nested/rotated dragging,
composited puff/fade and animations, then normal shutdown including active
animation. Verify the MSXML6 reference is usable under Win64.

VERIFICATION / LIMITATIONS
--------------------------
This archive is a reconstructed source candidate, not a compiled binary.
No Windows VB6/twinBASIC compiler or installed WDL package is available in
this environment. The native 64-bit runtime is NOT certified; do not infer
correctness from compile success. WDL published GDI+ declarations checked
for key signatures/structures, but not all installed package declarations
could be retrieved. The Dictionary class's native internals were not changed
or independently verified at Win64. The optional StdPicture / encoder /
HBitmapFromPicture helpers require independent tests if actually used.
Source comparison, project membership, CRLF and ZIP integrity checked.
See CHANGES.txt for modified source list and source diff for exact edits.
