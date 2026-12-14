# Stage 8G2 — WinDevLib compiler-assisted comparison (Win32)

## Status
This is an experimental source import, not a compiled or certified build. It is the original distributed 8G2 WDL probe plus the consolidated 8F-final input changes; not a new export of the locally tested project. Accept 8F-final in both 32-bit compilers first. The five input-related files are merged, not overwritten with VB6 declarations. The 8F archive and legacy-not-in-project folder are preserved. The image-list selection remains cGdipImageList and Dictionary.cls is byte-identical. No pointer-width migration or collection replacement is included. Do not run as Win64: startup explicitly refuses it. A successful Win32 compile alone is not an ABI check.

## Import and compare
1. Retain a copy of the working Stage 8F VB6 and TwinBASIC Win32 projects; preferably tag that baseline. Extract this ZIP into a different directory, copying the PNGs and full Res folder from the working project (not all image resources were supplied). Import WidgetEngine8G2.vbp into TwinBASIC, save under a new .twinproj name, target Win32. This is not a VB6-compilable variant; the WDL package must be added after import.
2. Add Windows Development Library for twinBASIC via Settings > Library References > Available Packages. Use the normal package, not the separate Implements package; leave WINDEVLIB_LITE off and do not change structure packing or WDL_NOQUADLI. Record the exact tB build and WDL package version. Official README inspected on 2026-12-13 reports WDL 9.5.776 (2026-12-11) and minimum tB Beta 954. Verify your actual package version. https://github.com/fafalone/WinDevLib
3. Review compile diagnostics before execution. The 66 disabled declarations are candidates for WDL resolution; no claim of exact coverage is made. Individual WDL exported source files were not accessible in the preparation environment. GpRect, GpRectF, GpPointF and GdiplusStartupInput are provisional SDK-style type names; use the names returned by the installed package's declarations. Check ColorMatrix.m and BITMAPINFO.bmiHeader too. Do not fix a ByRef mismatch by forcing a coercion or by passing an untyped address to an unverified structure. Compare the actual type, field layout, parameter passing mode and native entry point first.
4. Use WDL-comparison.md as the exact 74-declaration register (locations refer to 8F). The originals have been commented in place, including multiline continuations. Restore an entire declaration if a genuine missing API is found; for duplicate declarations restore only the appropriate scope. Retain the same library entry point when comparing. Note missing functions separately from mismatches. Keep the original declarations even after replacements compile.
5. Review the high-risk call sites below, including any implicitly coerced parameters, and run the Win32 layout preflight before native operation. The new CheckWdlWin32Layout runs at the start of vbFormSetup; expected output is 'WDL Win32 layout: all checks passed'. If it fails, resolve it before continuing. Size and selected-offset checks do not validate every field or signature. The preflight expects a conventional one-entry BITMAPINFO; inspect rather than bypass any size difference. No native API is called by this check.
6. Only after Win32 compilation and API/ABI review, launch the demo and run the previous 8E4 tests. Do not run the Win64 configuration. If desired, use the Win64 compiler as a diagnostic in a separate copy, after Win32 acceptance, without executing the result.

## Deliberately retained declarations (8)
- QueryPerformanceCounter and QueryPerformanceFrequency: both use the original Currency-backed LARGE_INTEGER buffers; avoid changing the scheduler and cVisualAnimation clock representation in this comparison.
- CopyMemory: leave the established As Any call convention in place for this stage; the old function result is unused and will need correction in the native memory audit.
- OpenFile: retains existing ANSI file-existence behaviour and OFSTRUCT. The active XML and PNG loaders use fFExists, so it is not removed.
- GetObjectAPI and CreateDCAsNull: private project aliases used by optional StdPicture helper.
- OleCreatePictureIndirect and GdipGetImageEncoders: optional legacy COM/buffer routines, with local supporting types. These remain x86-only until specifically audited.
Dictionary.cls has its own declarations and compiler conditions; no edits there.

## Boundary review before running Win32
| Area | What to compare against the installed WDL declaration |
|---|---|
| GdiplusStartup | token ByRef; startup input UDT; optional output null; returned status |
| GdipCreateBitmapFromFile | Unicode filename pointer vs DeclareWide String; retain StrPtr only for a pointer parameter |
| GdipCreateBitmapFromScan0 | input scan pointer vs byte ByRef; null on allocation; output handle ByRef |
| GdipDrawImagePointsRect, GdipGetVisibleClipBounds | exact point/rectangle UDT names and member layouts; array element ByRef; callback and callback data null convention |
| GdipSetImageAttributesColorMatrix | typed ColorMatrix, optional gray matrix null; enum and BOOL values |
| GdipBitmapLockBits / UnlockBits | GDI+ rectangle is x/y/width/height, not Win32 RECT edges; BitmapData layout and Scan0/Reserved |
| CreateDIBSection | BITMAPINFO.bmiHeader; bits output pointer ByRef; no unintended coercion |
| UpdateLayeredWindow | null destination POINT; SIZE, origin POINT, BLENDFUNCTION by reference; COLORREF ByVal; confirm WDL expects blend UDT rather than raw pointer |
| GetWindowLongA / SetWindowLongA / CallWindowProcA | all three ANSI entry points preserved for x86; confirm callback parameter and forwarding signature; do not mix W/A chains; x64 conversion deferred |
| PathFileExistsA / PathIsDirectoryA | original ANSI semantics; use exact ANSI variants and confirm String versus pointer |
| CopyMemory and scheduler clock | local retained for Win32; audit before any Win64 attempt |
| Auxiliary picture/codec helpers | retained local definitions or candidate scalar imports; not tested by the main demo |

Use ByVal vbNullPtr for optional typed ByRef UDT arguments where the installed definition requires it, as documented by WDL. If it instead expects a raw ByVal pointer, use the appropriate pointer expression. Do not assume the spelling or signature based on the original declaration. For explicit ANSI functions confirm the compiler's marshaling before changing any string argument. See WDL README's migration guide.

## Expected behavioural regression tests
- Original TARDIS, player and CPU gauge load. No alpha cache failure messages. Verify transparent pixel hit testing separately from rectangular fallback.
- Mouse clicks and MouseUp actions, passive-layer dragging without Shift, nested transformations and capture loss match 8F-final.
- TestIndependentScheduler, TestIndependentSurface and TestCompositeOpacity pass.
- AnimateDemoEffects, WatchDemoLeft and PuffDemoWidget; idle timer stops; normal close during animation restores subclass and releases resources.
- SetGaugeCompositeOpacity(True, 50) preserves layer relationships; WindowOpacity 0-100 still works.
- Optional StdPicture and file/directory helpers are not covered by main demo; keep separate tests for them.

## Report format
Record compiler build / WDL version / target. For each error: source file, line, exact error, original declaration, actual WDL declaration (hover/go to definition). Group as missing symbol, type/enum name, argument mismatch, pointer/ABI issue or ambiguity. A missing original name is not necessarily missing API coverage. No silent fallback for unsafe memory calls.

## Scope decisions
The only operational edits are proposed native declaration-consumer adaptations, the 32-bit preflight, Win64 startup guard, and commenting two redundant hVBFormHwnd assignments that referenced a legacy module excluded from 8F. Native handles and other variables remain Long. Visual transformation, interpolation, scene traversal, opacity mathematics, GDI+ image-list storage and timer behavior are unchanged. GDI+ SDK names and field spellings are provisional pending installed WDL. The experimental Cairo files remain untouched. The baseline retains VB6 compatibility; this branch intentionally requires WDL in tB and will be reconciled later.

Suggested commit after local compiler review: Stage 8G2: Compare WinDevLib declarations under TwinBASIC Win32

## Input consolidation
The confirmed CONSUME_DRAG_MESSAGES=True policy is permanent: consume custom Canvas drag down/move/up only; ordinary messages still forward. The second experimental WM_CAPTURECHANGED workaround is not included. All WDL declarations and preflight remain as in the original 8G2 probe. WDL coverage and signatures remain unverified against the installed package. Original Z-order (2) retained; use the same tested value in both branches.
