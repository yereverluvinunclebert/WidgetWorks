STAGE 8F-FINAL - consolidated Win32 baseline

Open WidgetEngine8F.vbp in VB6, then import in twinBASIC Win32 (WDL OFF).
Copy the original PNGs and full Res directory from your local project.
The supplied source is reconstructed from 8F + 8F-input + the confirmed
CONSUME_DRAG_MESSAGES=True experiment, not a fresh export of your local code.

Changes: passive-image Canvas dragging, HasPressAction metadata, and the
confirmed native bridge message-consumption policy. Removed temporary trace
properties, file logging and switches; retained ordinary error diagnostics.
No additional WM_CAPTURECHANGED workaround was applied. Normal image
press messages and other non-drag messages still reach the original form.

The archived VBP excluded modWindowAPI; two redundant hVBFormHwnd assignments
are commented and the original RECT declaration moved into modAPIDeclarations.
If merging into your local project with modWindowAPI still present, keep only
one public RECT declaration. No other original APIs or Dictionary changed.
Original startup Z-order (2) retained. If you changed it locally in testing,
keep your tested value and record it for the comparison.

Test both compilers: repeated fresh-launch passive dragging, drag release,
clicks AND MouseUp on interactive images (notably lockbutton), right-click menu,
locked/nested/rotated canvases, capture loss, shutdown. The prior diagnostic
identified the drag conflict but did not prove that ordinary interactive image
MouseUp is unaffected under twinBASIC. Report any regression before WDL.
Do not run Win64. Neither compiler was available for local verification.
