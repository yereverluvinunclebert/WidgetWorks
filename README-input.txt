Stage 8F input refinement (pre-WDL, VB6 / TwinBASIC Win32)

Replace the four source files in your tested local project, or merge the
changes if you have edited those files. This is a patch archive, NOT a new
complete project. No project reference, WDL, pointer-width or Dictionary
change. Retain your corrected Public thisImageList As cGdipImageList.

The archived 8F form references hVBFormHwnd, which may be declared in your
local project. Keep your local fix/definition if you have one. The only
form changes needed are the one line in registerImageEvents (after Set
 eventHost.bubblingEventImg = img) and the optional TraceWidgetDrag helper.

HasPressAction defaults to False. A passive image initiates a drag of its
nearest draggable, unlocked ancestor Canvas. The root is never dragged.
The seven actual gauge button handlers are marked True automatically by
cImageEventHost.HasPressAction during registration. A TARDIS stub with no
active action is intentionally passive; its old procedure is retained.
For a custom MouseDown/MouseUp/Click action, set img.HasPressAction = True
when connecting the handler; clear it when removing the last press action.
VB6 WithEvents cannot reliably detect a meaningful handler automatically.
The flag is conservative: it also permits an application to reserve a press
without a handler. Hover handlers need not reserve the press.

Hit testing and z-order are unchanged. There is no Shift override; button
images remain interactive even with Shift held. Passive images under a
non-draggable or locked Canvas retain ordinary event delivery as before.
Top-level demo images attached directly to the root cannot drag the root.
For a movable single-image widget, place it inside its own draggable Canvas.

Test in VB6 and compiled TwinBASIC Win32, no WDL:
1. Drag the gauge by a passive layer with no Shift. Repeat after activation
   changes, after button clicks and after restarting the binary.
2. Click each functional gauge button, verify no movement. Test right menu.
3. Lock the gauge, verify no drag; unlock and verify drag again.
4. Create demo + nested demo. Drag each via passive image. Rotate/scale
   and repeat. Test release outside original image and animation cancellation.
5. If intermittent failure persists, enable TraceWidgetDrag True in a
   debugging session (or call it after input initialisation at startup).
   Check hit selection, capture result, first move, capture loss/cancel mode.
   Debug.Print output depends on the debugger. No native callback forwarding
   changes have been made; this isolates the gesture-policy change.

Static source changes only. No Windows VB6/TwinBASIC runtime available here.
