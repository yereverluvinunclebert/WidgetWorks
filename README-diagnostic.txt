WidgetWorks Stage 8F input diagnostic (Win32 only, no WDL)

Replace cWidgetInput.cls from the input refinement, and modSubClass.bas from 8F.
Keep all other files, including your local form and image-list fixes.

The default CONSUME_DRAG_MESSAGES = False preserves original forwarding.
The input trace is enabled on startup. Delete %TEMP%\WidgetWorks-drag.log
before each run, then try dragging the opaque CPU gauge surround. Close normally.
Save the log. If the log is missing, check that TEMP is writable.

A/B experiments (one change at a time):
1. Default build with your original sWidgetZOrder = "2" in vbFormSetup.
2. Set sWidgetZOrder = "1" (normal Z-order); leave forwarding False.
3. Restore sWidgetZOrder = "2" and set CONSUME_DRAG_MESSAGES = True
   in modSubClass.bas. Repeat with Win32 in both compilers if possible.

Do not use Win64 or WDL for these tests. The A/B switch is not an accepted fix.
If the first changed position and WorkRequested appear but no visible movement
occurs, inspect the frame timer and scheduled redraw count next.
No drag math, press-action policy, or renderer changes are intended.
Logging opens a small file per significant transition and can affect timing.
Static source checks only; not compiled or run under Windows here.
