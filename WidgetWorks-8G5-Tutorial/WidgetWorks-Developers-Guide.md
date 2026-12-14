# WidgetWorks

## Developer's guide — 8G5

*A lightweight GDI+ widget engine for classic BASIC*

**One source codebase. Three compilation targets.**  
Visual Basic 6 (Win32) · twinBASIC (Win32) · twinBASIC (Win64)

**Edition:** 1.0, 14 December 2026  
**Source baseline:** `WidgetWorks-8G5-combined.zip`  
**Audience:** BASIC developers, including former RichClient and desktop widget developers.

> Easy to use. Easy to understand. Easy to extend.

WidgetWorks is a small retained-mode 2D scene graph intended primarily for transparent desktop widgets, gauges and animated image-based interfaces. It is not a replacement for the whole of RichClient, nor a general-purpose Windows GUI toolkit. The aim is to make a small, useful part of graphical application development accessible in VB6 and native 64-bit twinBASIC without requiring a separate graphics runtime.

This guide describes the actual 8G5 source rather than a proposed future API. The author has reported successful operation of the combined project on all three targets; the earlier WDL32 baseline also passed the supplied scheduler, surface and fourteen pixel tests. The accompanying tutorial is a new application example derived from the same source, statically checked but not yet compiled or run in a Windows BASIC IDE. Run the regression tests on your own builds before making release claims.

## Contents

**Part I — Using WidgetWorks**

1. [Installation and the first run](#1-installation-and-the-first-run)
2. [The four concepts to learn first](#2-the-four-concepts-to-learn-first)
3. [Your first single-image widget](#3-your-first-single-image-widget)
4. [Building a layered gauge](#4-building-a-layered-gauge)
5. [Movement, rotation and scale](#5-movement-rotation-and-scale)
6. [Transparency and group compositing](#6-transparency-and-group-compositing)
7. [Mouse interaction and dragging](#7-mouse-interaction-and-dragging)
8. [Animation and completion events](#8-animation-and-completion-events)
9. [XML artwork and a real-world gauge](#9-xml-artwork-and-a-real-world-gauge)
10. [Removing widgets and managing assets](#10-removing-widgets-and-managing-assets)

**Part II — Understanding the engine**

11. [Architecture and source map](#11-architecture-and-source-map)
12. [Recursion and the visual tree](#12-recursion-and-the-visual-tree)
13. [Rendering, hit testing and resource ownership](#13-rendering-hit-testing-and-resource-ownership)
14. [The frame scheduler and host contract](#14-the-frame-scheduler-and-host-contract)
15. [Practical API reference](#15-practical-api-reference)
16. [Portability and native API migration](#16-portability-and-native-api-migration)
17. [Testing and troubleshooting](#17-testing-and-troubleshooting)
18. [Scope, distribution and future work](#18-scope-distribution-and-future-work)

---

# Part I — Using WidgetWorks

## 1. Installation and the first run

WidgetWorks 8G5 is distributed as source, with a demonstration Standard EXE project. It is not yet a registered COM component or an independently published twinBASIC package. Use the supplied host application initially; it already implements the rather more difficult native window, surface, timing and input arrangements.

### Requirements

| Environment | Requirements |
|---|---|
| VB6 | VB6 development environment and normal VB6 runtime; original API declarations are included |
| twinBASIC Win32 | twinBASIC IDE; WinDevLib package |
| twinBASIC Win64 | twinBASIC IDE with Win64 target support; WinDevLib package |
| Both | Windows GDI+; the supplied project's OLE Automation and Microsoft XML v6.0 references |

The tested migration used **twinBASIC IDE BETA 1060 and WinDevLib 9.5.778.0**. These identify the known baseline, not a claim that other versions are incompatible. Cristian Buse's `Dictionary.cls` is supplied as source and is unchanged across targets. No RichClient DLL or Cairo DLL is required by the active project.

### Original demonstration

Extract `WidgetWorks-8G5-combined.zip` to a fresh directory. Place `tardis.png`, `player.png`, and the original `Res` directory beside `WidgetWorks8G5.vbp`. The migration archive contains `Res/CPUimagesXML.xml` but does not contain the original PNG artwork. Obtain that artwork from the original project, or use the independent tutorial project described below instead.

The original application's startup should build two independent images and a fifteen-layer CPU gauge. With the original resources, it reports three root children and seventeen cached images. The window is transparent except where images are rendered. Right-click on a visible region to reach the supplied menu and exit normally.

For VB6, open the VBP and run. For twinBASIC, import the VBP into a new project, then:

1. **Download and attach WinDevLib 9.5.778.0!** A VBP does not retain a twinBASIC package reference. Do not mistake missing package symbols for errors in WidgetWorks.
2. Choose Win32 or Win64.
3. Save your `.twinproj`.
4. Build and run.

When changing architecture within that saved project, the reference should remain in place. Preserve known working projects separately. Because the twinBASIC project holds its source in a virtual file system, editing files in the original extraction directory does not necessarily update the imported project.

### Independent learning project

The companion `WidgetWorks-8G5-Tutorial.zip` provides a complete source example with three small, original PNG assets (face, needle and button). No original TARDIS, player or gauge artwork is required. Open `WidgetWorksTutorial.vbp` in VB6 or import it into twinBASIC and attach WDL. Keep the `TutorialAssets` directory beside the running EXE (see `App.Path` in startup diagnostics).

It starts as a single-image draggable dial. The next chapters progressively turn it into a functional layered gauge. The tutorial changes the host form only; the reusable engine source files are identical to 8G5. It is a learning application, not a replacement for the original regression-test project. Some original demo/test routines remain present but depend on the original assets and are not applicable to this variant.

**Important:** exit normally before stopping the IDE. The host subclasses a native window. Forcibly stopping execution while a native callback remains installed is unsafe.

## 2. The four concepts to learn first

A developer using the supplied host does not need to begin by learning GDI+, Windows messages or pointers. Four concepts are enough to start.

| Concept | Class / API | Meaning |
|---|---|---|
| Asset | `cGdipImageList` | A named, loaded bitmap shared by one or more visuals |
| Visual | `cImageGDIP` | An instance of an image, with its own position, size, visibility and transform |
| Canvas | `clsWidgetCanvas` | A logical container for images and other Canvases |
| Host | `fullScreenForm` | Owns the engine, native window, frame timer, drawing surface and event connections |

A bitmap is not a widget. It is the raw graphical resource from which a visual is constructed. Two images may use the same bitmap while possessing entirely separate positions, rotations and opacities. The image list owns the bitmap; the visuals borrow it.

A Canvas is not a Windows form or a device context. It is a logical group. A Canvas may contain images and other Canvases, allowing a complete gauge to be moved or scaled without rewriting any individual layer coordinates.

The root Canvas represents the top of the scene. Think of it as the invisible stage upon which all your widgets are placed.

```text
Root
  +-- Clock widget (Canvas)
  |     +-- Face (image)
  |     +-- Hands (Canvas)
  |     |     +-- Hour hand (image)
  |     |     +-- Minute hand (image)
  |     +-- Glass reflection (image)
  +-- CPU gauge (Canvas)
        +-- Dial (image)
        +-- Needle (image)
        +-- Button (image)
```

The three fundamental operations are **load an asset**, **create a visual** and **request a refresh**. Everything else builds upon them.

## 3. Your first single-image widget

In the tutorial application, startup loads three assets. This is the essence of the asset-loading code:

```vb
thisImageList.AddImage "tutorial.face", App.Path & "\TutorialAssets\face.png"
```

Here `thisImageList` is the existing image list created in `vbFormSetup`. The key is a unique identifier for the cached bitmap, not the filename of a particular image instance. The default image-list dimensions are zero (use the source bitmap dimensions), and its default load opacity is 100. Normally leave these settings alone and control displayed size and opacity through the visual instead.

After startup, you can use the existing form as a convenient high-level API. In an application procedure:

```vb
Dim widget As clsWidgetCanvas
Dim face As cImageGDIP

Set widget = fullScreenForm.CreateCanvas( _
    fullScreenForm.Root, "My dial", 100, 100, 240, 240, True)

Set face = fullScreenForm.CreateImage( _
    widget, "tutorial.face", 0, 0, 240, 240, "Dial face")

Call fullScreenForm.RequestWidgetRefresh
```

This snippet assumes the tutorial assets have already been loaded and the host is initialised. It creates an additional dial; the supplied example creates the first one automatically. Inside `fullScreenForm` you can omit the `fullScreenForm.` prefix, as the tutorial does. In a custom application, keep the returned object references in suitable module or class members.

Arguments to `CreateCanvas` are the parent, name, left, top, width, height and optional draggable flag. `CreateImage` additionally takes an asset key and an image name, with optional opacity and tooltip. All positions and sizes are in pixels, relative to the immediate parent, not twips. At this point a Canvas is placed at host coordinates (100, 100), and its image is placed at local coordinates (0, 0).

Drag the face with the left mouse button. It is passive, so the containing draggable Canvas moves. The image itself retains its original local coordinates.

Changing properties is deliberately separate from drawing. Request a refresh after a batch of changes:

```vb
widget.Left = 300
widget.Top = 150
widget.Opacity = 75
Call widget.Refresh
```

`Refresh` requests presentation through the root's event. It does not independently draw that one object. The host will redraw the scene on a scheduled frame. For a synchronous render outside input callbacks and normal frame traversal, use `Call fullScreenForm.RedrawWidgets(True)`. The `True` argument allows rendering errors to propagate.

The original demo offers an alternative with no new artwork or source changes:

```vb
Call fullScreenForm.CreateDemoWidget
Call fullScreenForm.PrintVisualCounts
```

This uses the already cached `tardis` and `player` bitmaps to construct a draggable two-image Canvas. Use the tutorial's asset keys only in the tutorial project.

## 4. Building a layered gauge

A gauge is simply a group of image instances. Its needle is an independently transformable image. No separate native window or control is needed for each layer.

In the tutorial, use the IDE's Immediate window after startup, allowing the application to run between commands:

```vb
Call fullScreenForm.TutorialAddLayers
Call fullScreenForm.TutorialSetReading(25, True)
```

The example adds a needle above the face, then adds a test button above those layers. The needle's image is 20 x 100 pixels, points upwards in its original artwork and has its pivot at (10, 90). Its placement (110, 30) makes its pivot coincide with the face's centre (120, 120).

The core operation is:

```vb
Dim needle As cImageGDIP
Set needle = fullScreenForm.CreateImage( _
    widget, "tutorial.needle", 110, 30, 20, 100, "Needle")
needle.RotationPointX = 10
needle.RotationPointY = 90
needle.Rotate = -60
Call needle.Refresh
```

Here `widget` is the 240 x 240 Canvas created in chapter 3. Image layers are drawn in insertion order, so add background layers first and foreground layers last. Keep the needle reference so future updates can change its angle without creating a new visual or reloading its bitmap.

For a gauge with a sweep of 240 degrees, spanning -120 to +120 degrees, map a reading from 0 to 100:

```vb
Dim degrees As Double
degrees = -120# + percent * 2.4
needle.Rotate = CSng(degrees)
Call needle.Refresh
```

`percent` is your application's current reading (validate 0–100 before calculating). The framework does not supply CPU sampling, clocks or sensors; this is application logic. The tutorial's `TutorialSetReading` demonstrates both immediate and animated updates. Try 0, 50 and 100, and drag the gauge afterwards. The needle and button travel with it.

This separation is central to WidgetWorks: create the visual once, update its state when the underlying reading changes, render as needed. Do not recreate a whole set of graphics every time the value changes.

For a real gauge, use an application timer with a user-appropriate sampling interval. If animated, choose a short duration relative to that interval, or accept that a new reading replaces the preceding rotation track. When animations are disabled, cancel any active needle track before setting `Rotate` directly. Keep the data polling timer separate from the engine's frame timer.

## 5. Movement, rotation and scale

Every image and Canvas has local `Left`, `Top`, `Width`, `Height`, `Rotate`, `ScaleSize`, `RotationPointX` and `RotationPointY` properties. A rotation is expressed in degrees; positive angles are clockwise in the downward-Y coordinate system. Scale is a positive multiplier, not a percentage: `1!` is original size, `0.5` is half size and `2!` is double size.

For a complete widget rotating around its centre:

```vb
widget.RotationPointX = widget.Width \ 2
widget.RotationPointY = widget.Height \ 2
widget.Rotate = 15
widget.ScaleSize = 0.75
Call widget.Refresh
```

The pivot defaults to the local origin. Set it deliberately. Altering the displayed width or height does not automatically choose a new pivot. Zero and negative scales are not supported. Width and height on creation must be positive; preserve that invariant when editing properties.

Unlike changing each child's position, changing a Canvas transform leaves all of its children's local coordinates unchanged. Nested Canvases inherit the transformation of every ancestor. The nominal Canvas rectangle is not a clipping rectangle: an image extending beyond it can still be rendered and hit-tested, within the actual native surface.

The original demonstration has useful inspection procedures:

```vb
Call fullScreenForm.CreateDemoWidget
Call fullScreenForm.RotateDemoCanvas(30)
Call fullScreenForm.ScaleDemoCanvas(0.75)
```

The tutorial variant instead exposes `TutorialStyle`, e.g. `Call fullScreenForm.TutorialStyle(100, False, 0.75)`.

## 6. Transparency and group compositing

There are four distinct alpha concepts. Keep them separate.

- PNG alpha determines the inherent transparent and opaque parts of a bitmap.
- Image `Opacity` controls the displayed image (0–100 percent).
- Canvas `Opacity` controls the subtree (0–100 percent), with two compositing modes.
- `fullScreenForm.WindowOpacity` applies to the entire presented native window (0–100 percent).

Setting `Visible = False` excludes a visual and its descendants from drawing and hit testing. Setting `Enabled = False` excludes them from input without hiding their artwork. Opacity zero excludes them from hit testing and rendering. An image at a low but nonzero visual opacity is not necessarily noninteractive; hit testing uses source alpha rather than the final blended opacity.

### Two meanings of Canvas opacity

By default, `CompositeOpacity = False`. The Canvas opacity multiplies each descendant's individual drawing opacity. Overlapping partially transparent images accumulate coverage. Two opaque source images drawn at 50% opacity produce approximately 75% alpha in their overlap (191 or 192 on a 0–255 scale).

With `CompositeOpacity = True`, WidgetWorks first renders the group into a temporary transparent bitmap, then applies the group's opacity once when drawing the result. The same two layers now have approximately 50% alpha (128) in their overlap and elsewhere in the opaque portion of the group.

```vb
widget.Opacity = 50
widget.CompositeOpacity = True
Call widget.Refresh
```

This is particularly useful when fading an assembled gauge or a multilayered desktop widget as though it were a single object. The original demonstration can compare the modes with `SetGaugeCompositeOpacity False, 50` and `SetGaugeCompositeOpacity True, 50`. The tutorial can compare with:

```vb
Call fullScreenForm.TutorialStyle(50, False, 1!)
Call fullScreenForm.TutorialStyle(50, True, 1!)
Call fullScreenForm.TutorialStyle(100, False, 1!)
```

Run each command separately to see the difference. Group compositing is not free: it allocates a scratch surface sized to the transformed descendant bounds and destination clip. The implementation has a 256 MiB allocation guard and avoids the group allocation for the fully opaque render-pass case. Do not enable it indiscriminately when ordinary inherited opacity is sufficient.

## 7. Mouse interaction and dragging

A Canvas is a logical group, not an invisible rectangle that automatically receives clicks everywhere within its nominal bounds. The supplied input policy selects the foremost image whose alpha hit test succeeds. Images with no press action are passive, and may initiate a drag of their nearest draggable, unlocked ancestor Canvas. The root is never dragged. If the nearest draggable ancestor is locked, the search stops there.

The `HasPressAction` flag distinguishes an actual button from decorative artwork. Registering a `WithEvents` sink does not itself make an image a button. Set the flag explicitly for interactive images; otherwise a click may be interpreted as a drag.

In a form or class module (not a standard BAS module):

```vb
Private WithEvents mButton As cImageGDIP
```

In an initialisation procedure, after the widget and asset exist:

```vb
Set mButton = fullScreenForm.CreateImage( _
    widget, "tutorial.button", 90, 180, 60, 32, "Test button")
mButton.HasPressAction = True
Call mButton.Refresh
```

The event handler takes VB-style arguments but coordinates are local displayed pixels, after reversing the complete parent transform:

```vb
Private Sub mButton_MouseUp(Button As Integer, Shift As Integer, _
                            x As Single, y As Single)
    If Button <> 1 Then Exit Sub
    If x < 0 Or y < 0 Then Exit Sub
    If x >= mButton.Width Or y >= mButton.Height Then Exit Sub
    Debug.Print "Button released inside its bounds"
End Sub
```

The capture mechanism can deliver release events after the pointer has left the target. The example rejects releases outside its local rectangle; it does not perform a further alpha test on release. The tutorial button uses this pattern to toggle the reading between 25 and 75. It demonstrates an immediate visual update; more substantial application work should be deferred to a normal host timer/event, outside the native subclass callback.

The original demonstration uses `cImageEventHost` to hold one `WithEvents` reference per image and a Collection to retain these sinks. Its seven named gauge buttons are marked interactive by name. For a new widget, use your own unique names, application handlers and explicit `HasPressAction`; do not treat that demonstration-specific name routing as part of the engine's contract. Avoid registering two handlers that perform the same action.

The native input bridge currently processes left-button gestures and movement. Right-click is forwarded to the host menu. The public mouse event names do not imply comprehensive keyboard, focus, right-button or accessibility handling. Tooltip properties are stored metadata, not a complete tooltip display service.

## 8. Animation and completion events

Animation is a change of a property over a duration, not a loop of manually timed redraws. The host's scheduler owns the active tracks and coalesces refresh requests.

```vb
Call fullScreenForm.AnimateVisual(widget, vaLeft, 450, 400, vaEaseInOut)
Call fullScreenForm.AnimateVisual(widget, vaOpacity, 60, 400, vaEaseOut)
Call fullScreenForm.AnimateVisual(needle, vaRotate, 90, 300, vaEaseInOut)
```

The destination is an absolute property value, duration is in milliseconds and easing is optional. A positive duration is required. Set pivots before animating rotation or scale. Rotation destinations are numerical degrees, not automatic shortest-path angles; use an explicit destination such as `CDbl(needle.Rotate) + 360#` for a full turn.

| Property | Destination units |
|---|---|
| `vaLeft`, `vaTop` | Parent-relative pixels (Long) |
| `vaRotate` | Degrees (Single) |
| `vaScaleSize` | Positive multiplier (Single) |
| `vaOpacity` | 0–100 percent (Long) |

Easing: `vaLinear`, `vaEaseIn`, `vaEaseOut`, `vaEaseInOut`. Use linear for a constant-speed transition, ease-out for movement that settles, and ease-in-out for a gentle start and end.

A new validated animation of the same property on the same object replaces the old one. Tracks on other properties continue independently. A request with the same current and destination value completes without a running track, but its notification is still deferred. Manual drag cancels animations for the dragged branch; removing a branch cancels its tracks before detaching the visuals. Do not animate the root.

### Knowing when an animation finishes

Use `StartVisualAnimation` when you need a reference to the track or a completion event. In a form or class:

```vb
Private WithEvents mFade As cVisualAnimation
```

In a normal UI procedure, with an existing `widget` reference:

```vb
Set mFade = fullScreenForm.StartVisualAnimation( _
    widget, vaOpacity, 0, 500, vaEaseOut)
```

Then receive the result:

```vb
Private Sub mFade_Finished(ByVal result As VisualAnimationResult, _
                           ByVal visual As IVisual)
    Set mFade = Nothing
    If result = vaCompleted Then
        Call fullScreenForm.RemoveVisual(visual, False)
        Call fullScreenForm.RequestWidgetRefresh
    End If
End Sub
```

This assumes the caller has not otherwise removed or replaced the target; retain and manage your application references accordingly. Do not start a second watched track by overwriting the `WithEvents` reference while awaiting the first result. For a two-track effect, such as a simultaneous puff and fade, remove the widget only after both tracks complete successfully. The original `PuffDemoWidget`, `HandleDemoPuffFinished` and `RestoreDemoPuff` procedures show how to coordinate them. `WatchDemoLeft` demonstrates starting a return animation from a completion notification.

| Result | Meaning |
|---|---|
| `vaRunning` | Track still active |
| `vaCompleted` | Destination reached, or no-op completed |
| `vaCancelled` | Explicit cancellation or drag interruption |
| `vaReplaced` | A newer track replaced the same property |
| `vaDetached` | Target removed from the tree |
| `vaShutdown` | Scheduler shut down |
| `vaFailed` | Frame or track failure |

During shutdown or frame abort, notifications can be discarded; do not rely on every terminal status being delivered as a callback during teardown. The supplied host clears its event references explicitly.

For a live demonstration with the original resources:

```vb
Call fullScreenForm.CreateDemoWidget
Call fullScreenForm.AnimateDemoEffects(3000)
```

Allow that animation to finish before invoking `PuffDemoWidget(1000)`. The tutorial instead provides `TutorialSetReading(90, True)` for a short animated needle movement.

## 9. XML artwork and a real-world gauge

The existing CPU gauge demonstrates how a layered Photoshop/Konfabulator-style artwork description can become a WidgetWorks Canvas. `InitialiseImageSurfacesFromXML` in the host reads `App.Path & "\Res\CPUimagesXML.xml"` via MSXML6. It obtains the window width and height, creates a draggable Canvas named `CPU gauge`, then loads each `<image>` entry and creates a visual in XML order.

Example subset of the existing artwork description:

```xml
<widget minimumVersion="4.0">
  <window name="mainWindow" width="711" height="660">
    <image src="Resources/clockface.png" name="clockface"
           width="515 px" height="515 px"
           hOffset="97" vOffset="54" opacity="255" />
  </window>
</widget>
```

The XML opacity range is 0–255; the loader divides by 2.55 to obtain the engine's 0–100 scale. Relative PNG paths resolve under `Res`. The current loader skips zero-opacity layers entirely. If a layer must initially be invisible but later appear, create it explicitly and set `Visible = False` or `Opacity = 0` after creation rather than relying on that loader.

The loader is demonstration code, not a comprehensive XML format specification or Konfabulator compatibility layer. It contains older error-handling logic and is not a robust validator for arbitrary XML. A production importer should validate required attributes, ensure paths are appropriate, handle missing files and report failures before publishing a partial widget.

The original project's button behaviour is application-specific. To add a real reading or clock, retain the relevant `cImageGDIP` reference when creating its layer, set its pivot to the appropriate artwork location, and update its rotation from your application's data timer. Do not search by bitmap pointer to identify an image instance.

## 10. Removing widgets and managing assets

Use the host's `RemoveVisual` method when removing an image or Canvas from a live application. It cancels animations and native capture, disconnects the host's event sinks, recursively detaches the branch and invalidates borrowed bitmap references. The root cannot be removed by this API.

```vb
Call fullScreenForm.RemoveVisual(widget)
Set widget = Nothing
Set face = Nothing
Set needle = Nothing
```

Release application-owned `WithEvents` connections as well. If a reference survives removal, it no longer represents an attached visual. Do not reuse it as if it still owns a live image.

Removing a visual does not remove its cached bitmap. Another instance may be using the same asset, or the asset may be needed again later. The image list's `Remove` and `Clear` dispose the native resources; **never call them while any attached image still borrows those bitmaps**. The current image list does not automatically enforce that rule across all users. Remove every dependent visual first, including any in other engines sharing the list.

The host's `Form_Unload` follows a deliberate reverse dependency order. Use it rather than the `End` statement or IDE Stop.

---

# Part II — Understanding the engine

## 11. Architecture and source map

The engine is divided into distinct responsibilities. Application code speaks to the host, which delegates to engine components. The reusable engine is not dependent on the demonstration form for rendering or scheduling.

```text
Application logic / artwork / event handlers
                  |
            fullScreenForm
          /       |       \\
     Engine    Scheduler   Input <--- modSubClass <--- Windows
       |           |          |
       +-----------+----------+  (access visual tree)
       |
       Root Canvas -> Child Canvases -> cImageGDIP instances
                          |                |
                          +--- IVisual ----+
                                |
                           clsVisualBase (composition)

     cGdipImageList ---> owns shared GDI+ bitmap resources
     cWidgetSurface ---> renders Root, presents to layered HWND
```

| File | Responsibility |
|---|---|
| `IVisual.cls` | Interface for recursive rendering, bounds, parent transforms, hit testing and mouse dispatch |
| `clsVisualBase.cls` | Shared geometry, transforms, visibility, enabled state, opacity and refresh propagation |
| `clsWidgetCanvas.cls` | Child collection, group state, recursive rendering and hit testing |
| `cImageGDIP.cls` | Image state, bitmap borrowing, alpha cache, rendering and image mouse events |
| `cWidgetEngine.cls` | Root and visual-tree lifecycle; object factories and attachment checks |
| `cWidgetScheduler.cls` | Host-driven animation tracks, refresh flag and deferred result queue |
| `cVisualAnimation.cls` | One property animation, easing, target and completion result |
| `cWidgetSurface.cls` | Native DIB, device context and GDI+ Graphics; rendering and presentation |
| `cWidgetInput.cls` | Hit-test-driven capture and drag policy |
| `cGdipImageList.cls` | Keyed bitmap cache and GDI+ lifetime |
| `Dictionary.cls` | Cristian Buse's supplied dictionary implementation |
| `mGDIPImageList.bas` | Native GDI+ loading, transforms, drawing, compositing and pixel tests |
| `modAPIDeclarations.bas` | Shared/native declarations and globals |
| `modSubClass.bas` | Native WndProc bridge; one active hooked host in the current implementation |
| `modMain.bas` | Animation enums, host window configuration, legacy wrappers and native diagnostics |
| `modOther.bas` | Auxiliary/legacy native bitmap helpers |
| `fullScreenForm.frm` | Demonstration host, frame timer, public convenience methods and application logic |
| `cImageEventHost.cls` | Demonstration application's dynamic image event sinks |
| `menu.frm` | Demonstration application's context menu and normal exit |

VB6 does not provide implementation inheritance between these classes. Instead, `cImageGDIP` and `clsWidgetCanvas` each `Implements IVisual` and hold a private `clsVisualBase` instance. The interface gives the engine a common vocabulary; composition lets both concrete types share the geometry code without duplicating it.

The form is still important: it provides the real HWND, native timer and presentation policy. The current delivery is a source framework with a supplied host, not a fully host-independent packaged library. Some legacy helpers and application globals remain in the modules.

## 12. Recursion and the visual tree

Recursion is what allows a Canvas to contain another Canvas without imposing a fixed number of hierarchy levels. The renderer need not know whether a child is an image or another group. It asks each child to render itself via `IVisual`. A Canvas in turn asks its own children; an image draws its bitmap and ends that branch of the recursion.

Conceptually (simplified, not replacement code):

```vb
' Inside a Canvas render pass
Dim child As IVisual
For Each child In m_Children
    Call child.RenderWithOpacity(gpGraphics, inheritedOpacity)
Next child
```

The actual `clsWidgetCanvas.RenderChildren` follows this structure. Its surrounding `RenderWithOpacity` chooses the ordinary or group-composited path. Hit testing traverses the same tree in the opposite sibling order: the last drawn child is the first candidate for input. It returns as soon as the first valid hit is found.

### Transforming a point

For a visual with local point P, pivot C, uniform scale s, clockwise rotation matrix R and local position T, the point passed to the parent is:

```text
Pparent = C + R * (s * (P - C)) + T
```

If the parent is transformed, the same process is repeated for that parent, all the way to the root. A Canvas at (100, 50), with a child at (20, 10) and no transforms, places the child's origin at (120, 60). Introduce rotation or scaling and simply adding positions no longer suffices.

`LocalToHost(ByRef px As Double, ByRef py As Double)` modifies two variables in place. `HostToLocal` reverses the chain: undo ancestors first, subtract the local translation, undo rotation and divide by scale. This inverse is required to interpret mouse positions accurately.

```vb
Dim visual As IVisual
Dim px As Double, py As Double
Set visual = needle
px = 10: py = 90
Call visual.LocalToHost(px, py)
Debug.Print px, py
Call visual.HostToLocal(px, py)
Debug.Print px, py   ' approximately 10, 90 again
```

Use `IVisual` for the common transform methods; not every concrete class exposes the identical public member set. `GetAbsoluteX/Y` are rounded transformed origins, not the minimum X/Y of a rotated bounding box. `GetRenderBounds` obtains the actual conservative host-space bounds of drawable descendants.

A tree must remain acyclic. Parent and child references also create COM reference cycles, which is why explicit recursive detachment matters. The supported attachment path is `CreateCanvas`/`CreateImage`, and removal is through the host. Do not manipulate `Parent` directly to reparent a visual.

## 13. Rendering, hit testing and resource ownership

### Rendering pipeline

`cWidgetSurface.Initialise` creates a reusable 32-bit DIB, memory DC and GDI+ Graphics context. `Render` clears the surface to transparent, renders the root, and flushes GDI+. `Present` publishes the finished bitmap once using `UpdateLayeredWindow` with per-pixel alpha and the specified overall opacity. The host is responsible for the native layered-window style and position.

Image transforms are represented by transformed destination points and passed to GDI+. The image bitmap is not repeatedly re-created merely because its angle, scale or position changes. For group compositing, `DrawCompositeCanvas` calculates the transformed bounds of visible descendants, intersects those with the real destination clip, renders to an isolated PARGB bitmap and uses a colour matrix to apply the group alpha on the final draw. It releases the scratch resources afterwards.

### Alpha-aware hit testing

`cImageGDIP.LockBitmap` is a historical name. It now locks source pixels briefly, copies one alpha byte per pixel to a managed array, and releases the native lock. It does not hold a GDI+ bitmap lock for the lifetime of the visual.

A mouse hit is transformed from host pixels into local displayed coordinates. If it lies inside the displayed rectangle, the coordinates are mapped to source bitmap pixels. An alpha byte greater than 10 is accepted. If the cache could not be prepared, the image uses a rectangular fallback. A transparent image corner therefore normally allows a lower visual to be considered.

### Who owns what?

| Owner | Resources | Release |
|---|---|---|
| Image list | Native GDI+ image handles, GDI+ lifetime shared among list instances | `Remove`, `Clear`, final list release |
| Engine | Visual tree and image-list reference | `Shutdown`, recursive destruction |
| Image visual | Managed alpha data; borrowed bitmap handle | Clear alpha and invalidate handle; do not dispose borrowed bitmap |
| Surface | DIB, memory DC, selected bitmap state, Graphics; retains image list | `Shutdown` |
| Scheduler | Tracks, queued notifications, engine reference | `Shutdown` |
| Input/bridge | Active target, drag state, native subclass reference | Detach subclass; input `Shutdown` |
| Application | Event sinks, widget/animation references, HWND and form-owned DC | Explicitly disconnect; normal form unload |

A GDI+ image pointer is not an `HBITMAP`, and a GDI+ Graphics pointer is not an HDC. Older comments sometimes use the word bitmap or handle loosely; use the actual API contract when passing them to native functions.

Teardown restores the native WndProc first, disables the frame timer, shuts down input and scheduler, disconnects event sinks, destroys the tree, releases the drawing surface, and finally releases the image list. The host must not release a form-owned HDC through `ReleaseDC`.

## 14. The frame scheduler and host contract

The scheduler is deliberately not a native timer. It is a host-driven class using `QueryPerformanceCounter` to calculate elapsed time. The supplied form provides a 16 ms timer, enabled only when the scheduler has work. That is a requested cadence, not a guaranteed 60 FPS real-time clock. The scheduler computes property values from elapsed time rather than counting timer ticks, and completes tracks at their destinations.

A frame proceeds in this order:

1. Advance the active tracks.
2. Consume the pending refresh flag.
3. If necessary, render and present once.
4. Dispatch deferred animation completion notifications.
5. Update the timer's enabled state.

Completion notifications are separated from track traversal so an application can safely chain animations or request visual removal after a frame. The host uses a frame-busy guard and keeps a local scheduler reference while dispatching, since a handler might unload the host. There is no need for `DoEvents` or a tight animation loop.

For a custom host, first study `vbFormSetup`, `tmrWidgetFrame_Timer`, `mRoot_RefreshRequested`, `mInput_WorkRequested` and `ReleaseVisuals` in the supplied form. The lifecycle is roughly:

```text
Configure real layered window and host size
    -> create image list (GDI+ startup)
    -> initialise engine and capture root reference
    -> load bitmaps and build scene
    -> initialise surface and present initial frame
    -> initialise scheduler and input; attach subclass
    -> service input, refresh requests and animation frames
    -> detach subclass and shut down in reverse dependency order
```

The engine and scheduler do not require a form. A surface can render an independent visual tree offscreen without attaching a native window. See `TestIndependentSurface` in the original demo for an actual example. But multiple independently subclassed windows are not supported by the supplied single-hook `modSubClass` bridge; adding that facility requires changes to the host infrastructure. Begin with a single host and multiple logical Canvases.

## 15. Practical API reference

This is the recommended public surface for application developers using the supplied host. It is a selected reference rather than an exhaustive list of every historical helper. Examples use the actual 8G5 member names.

### Host factories, lifetime and presentation

```vb
Function CreateCanvas(ByVal parentCanvas As clsWidgetCanvas, _
    ByVal thisName As String, ByVal thisX As Long, ByVal thisY As Long, _
    ByVal thisWidth As Long, ByVal thisHeight As Long, _
    Optional ByVal thisDraggable As Boolean = False) As clsWidgetCanvas

Function CreateImage(ByVal parentCanvas As clsWidgetCanvas, _
    ByVal thisKey As String, ByVal thisX As Long, ByVal thisY As Long, _
    ByVal thisWidth As Long, ByVal thisHeight As Long, ByVal thisName As String, _
    Optional ByVal thisOpacity As Integer = 100, _
    Optional ByVal thisTooltip As String = "") As cImageGDIP

Sub RemoveVisual(ByVal visual As IVisual, _
    Optional ByVal thisRefresh As Boolean = True)
```

| Member of `fullScreenForm` | Contract |
|---|---|
| `Root As clsWidgetCanvas` (Get) | Current root Canvas |
| `CreateCanvas(...)` | Attach a new Canvas to an existing attached Canvas; return it |
| `CreateImage(...)` | Create a visual using an existing cached bitmap; prepare alpha and register a host event sink |
| `FindCanvas(thisName As String)` | Case-insensitive recursive lookup; Nothing if absent; error if ambiguous |
| `RemoveVisual(visual, thisRefresh)` | Cancel relevant tracks and capture; unregister host event sinks and detach branch |
| `RequestWidgetRefresh()` | Set the frame-pending flag and wake the frame timer |
| `RedrawWidgets(Optional raiseOnError As Boolean = False)` | Synchronous render/present; with True, propagate errors |
| `WindowOpacity As Long` | Entire-window opacity, 0–100; request a refresh afterwards |
| `ReleaseVisuals()` | Internal host teardown of input, scheduler, event sinks and engine (not complete form shutdown) |

The factories require an attached parent. Names are useful labels but not object identity; duplicate Canvas names are allowed, which is why ambiguous lookup is rejected. Store returned object references. If making many changes at once, use `RemoveVisual(visual, False)` and finish with one refresh request.

### Common concrete visual properties

| Property | Type | Meaning / default |
|---|---|---|
| `Left`, `Top` | Long | Local position in pixels; initially 0 |
| `Width`, `Height` | Long | Displayed logical dimensions in pixels; factories require positive values |
| `Name`, `Tooltip` | String | Application metadata; not a rendered text service |
| `Visible` | Boolean | Initially True; false hides branch |
| `Enabled` | Boolean | Initially True; false disables branch input |
| `Opacity` | Long | 0–100; initially 100 |
| `Rotate` | Single | Clockwise degrees; initially 0 |
| `ScaleSize` | Single | Positive multiplier; initially 1 |
| `RotationPointX`, `RotationPointY` | Long | Pivot in local displayed pixels; initially 0,0 |
| `Refresh()` | String (historical signature) | Use as a statement to request root refresh; no useful string result |

The concrete `clsWidgetCanvas` also has `x` and `y` aliases for the local position. Prefer `Left` and `Top` for consistency with images. Canvas-only properties and methods:

| Member | Meaning |
|---|---|
| `Draggable As Boolean` | Permit passive child images to initiate a Canvas drag; False initially |
| `Locked As Long` | Zero permits dragging, nonzero prevents dragging |
| `CompositeOpacity As Boolean` | False = inherited opacity; True = isolated group compositing |
| `ChildCount As Long` | Number of immediate children |
| `GetChild(index As Long) As IVisual` | Child by one-based collection index |
| `RefreshRequested()` | Event raised on the root to request host refresh |
| `AddChild`, `RemoveChild`, `RemoveAllChildren` | Lower-level tree operations; prefer host factories/removal in live applications |

Image-only members:

| Member | Meaning |
|---|---|
| `HasPressAction As Boolean` | True reserves left press for image interaction; defaults False |
| `bitmap` | Borrowed GDI+ image handle; Long in VB6, LongPtr in twinBASIC; normally do not change directly |
| `LockBitmap()` / `UnlockBitmap()` | Prepare/clear alpha cache; managed by the factory and lifetime code |
| `MouseDown`, `MouseMove`, `MouseUp` | Button As Integer, Shift As Integer, x As Single, y As Single; local displayed pixels |
| `HitTest(x As Long, y As Long) As Boolean` | Concrete image test at a host-client point |

### `IVisual` interface

Use an interface reference when treating images and Canvases alike. It exposes `Parent`, `EffectiveVisible`, `EffectiveEnabled`, `EffectiveOpacity` (0.0–1.0 as a multiplier), `GetAbsoluteX/Y`, `LocalToHost`, `HostToLocal`, `GetRenderBounds`, `Render`, `RenderWithOpacity`, `HitTest` and the mouse dispatch methods. It does **not** expose every concrete property. For example, to set `Rotate` directly, retain a `cImageGDIP` or `clsWidgetCanvas` reference. The scheduler already handles both concrete types internally.

`IVisual.HitTest` returns an `IVisual` reference or Nothing; this is distinct from the concrete image class's Boolean `HitTest`. The Canvas implementation searches recursively. Host-client coordinate inputs are not necessarily physical screen coordinates if the host origin is changed.

### Image-list API

| Member of `cGdipImageList` | Contract |
|---|---|
| `AddImage(Key As String, FilePath As String)` | Load and cache a GDI+ bitmap. Key must be unused. Existing method reports errors with message boxes; verify success with `Exists` and nonzero handle if necessary |
| `Exists(Key)` | Test key presence |
| `Count` | Number of cached bitmaps |
| `bitmap(Key)` / `GetImage(Key)` | Borrow native image pointer |
| `ImageWidth`, `ImageHeight` | Desired load dimensions; default 0 |
| `ImageOpacity` | Load-time opacity, Integer, default 100; prefer visual opacity for subsequent changes |
| `Remove(Key)` / `Clear()` | Dispose cached native resources; only when no visual borrows them |
| `Picture(Key)` | Auxiliary StdPicture conversion, not required for widget rendering; test separately if using it |

### Animation API

```vb
Sub AnimateVisual(ByVal visual As IVisual, _
    ByVal propertyId As VisualAnimationProperty, _
    ByVal destination As Double, ByVal durationMs As Long, _
    Optional ByVal easing As VisualAnimationEasing = vaLinear)

Function StartVisualAnimation(ByVal visual As IVisual, _
    ByVal propertyId As VisualAnimationProperty, _
    ByVal destination As Double, ByVal durationMs As Long, _
    Optional ByVal easing As VisualAnimationEasing = vaLinear) As cVisualAnimation
```

`CancelAnimation(animation)` cancels one track. `StopAllAnimations()` cancels all tracks. `CancelAnimationForVisual(visual, Optional outcome = vaCancelled)` cancels tracks for the branch. On a `cVisualAnimation`, `Target`, `AnimatedProperty` and `Result` are read-only; `Finished(result, visual)` is the deferred completion event.

### Engine-level API for host developers

The lower-level classes are useful when developing another host, not necessary for a first widget. `cWidgetEngine.Initialise(imageList, rootName, rootWidth, rootHeight)` creates the root; its `CreateCanvas` and `CreateImage` factories have the same arguments as the host wrappers, but do not wire application event sinks. `IsAttachedVisual(visual)` checks real tree membership; `IsInBranch(visual, branch)` checks ancestry for attached objects. Before calling `cWidgetEngine.RemoveVisual` yourself, cancel active capture/animation and disconnect external sinks. `Shutdown()` destroys the tree.

`cWidgetScheduler.Initialise(engine)` binds a scheduler to a tree. Its `Ready`, `FramePending`, `HasWork`, `AnimationCount()` and `NotificationCount()` expose frame state. `RequestWidgetRefresh`, `ConsumeRefresh`, `AdvanceVisualAnimations`, `DispatchAnimationNotifications`, `AbortFrame` and `Shutdown` provide the host-driven frame contract. `cWidgetSurface.Initialise(imageList, referenceDC, width, height)` sets up the native drawing surface (a zero reference DC is used for the supplied offscreen test). `Render(root)`, `Present(hwnd, destinationDC, Optional opacity = 100)` and `Shutdown()` are separate operations. Native handle types are conditional on the compiler. Consult the corresponding class for its exact declarations before implementing a new host.

## 16. Portability and native API migration

From the original Transparent Cairo proof of concept, WidgetWorks developed through a series of working stages: persistent image objects, a shared visual interface, nested Canvases, transforms, dragging, animations, separate engine/scheduler/surface/input classes, and proper group compositing. Only after that separation was established did the 64-bit native API migration begin.

The migration was intentionally performed as two separate exercises: first replace declarations with WinDevLib under Win32, then migrate the now-tested WDL version to Win64. It was not an indiscriminate Long-to-LongPtr replacement.

The combined 8G5 uses conditional compilation:

```vb
#If TWINBASIC Then
    Private mBitmap As LongPtr
#Else
    Private mBitmap As Long
#End If
```

`TWINBASIC` chooses a compiler and declaration strategy. `Win64` chooses architecture-specific behaviour within the relevant native code. Ordinary dimensions, coordinates, flags and Win32 message IDs often remain 32-bit `Long`; pointer-sized handles, WNDPROC addresses, WPARAM/LPARAM/LRESULT and actual memory addresses use `LongPtr` in twinBASIC. Trace the entire pointer chain through return values, parameters, member variables, Variant storage and callbacks.

### The null-pointer lesson

The original 32-bit declarations passed the `scan0` parameter of `GdipCreateBitmapFromScan0` by value. WDL uses `As Any` by reference, so passing a numeric zero without a call-site `ByVal` can convey the address of a temporary rather than the null pointer required for GDI+ to allocate its own storage. Compilation succeeded, but the Win32 application stopped during PNG loading. Passing an explicit `ByVal vbNullPtr` resolved the observed failure. The three affected allocation calls are preserved in the combined source:

```vb
#If TWINBASIC Then
    ' Explicit null native address in the WDL declaration.
    status = GdipCreateBitmapFromScan0(w, h, 0, _
                 PixelFormat32bppPARGB, ByVal vbNullPtr, bitmap)
#Else
    ' Our VB6 declaration already passes the address by value.
    status = GdipCreateBitmapFromScan0(w, h, 0, _
                 PixelFormat32bppPARGB, 0, bitmap)
#End If
```

This illustrative excerpt assumes declared `status`, `w`, `h` and `bitmap` variables. It is the calling-convention distinction, not a replacement for the actual checked allocation functions.

WDL also uses `RECT` and `RECTF` for certain GDI+ rectangles. Their four slots are layout-compatible with GDI+ X, Y, Width, Height but `Right` and `Bottom` represent dimensions in those specific calls. Do not apply normal Windows edge-coordinate arithmetic to those fields without checking the API contract.

### Native layout checks

| Structure / field | Win32 | Win64 |
|---|---:|---:|
| Pointer width | 4 | 8 |
| `GdiplusStartupInput` | 16 | 24 |
| `BitmapData` | 24 | 32 |
| `BitmapData.Scan0` offset | 16 | 16 |
| `BitmapData.Reserved` offset | 20 | 24 |
| `BITMAPINFOHEADER` | 40 | 40 |
| `BITMAPINFO` | 44 | 44 |
| `BLENDFUNCTION` | 4 | 4 |
| `POINT`, `SIZE`, `POINTF` | 8 | 8 |
| `RECT`, `RECTF` | 16 | 16 |
| `ColorMatrix` | 100 | 100 |

`CheckWdlNativeLayout` performs WDL preflight checks; `CheckDictionaryPointerRoundTrip` checks preservation of a pointer-sized sentinel value through the dictionary. Neither proves every native API call correct. QPC uses an eight-byte Currency buffer and the scale cancels when computing elapsed time; the code deliberately retains its own declarations for this case. The native WNDPROC bridge uses pointer-sized APIs on Win64, and packed mouse coordinates are extracted as signed 16-bit fields, not as the sign of the entire 64-bit LPARAM.

The practical migration principle: **WinDevLib solves much of the declaration problem. It cannot solve the programmer's assumptions.** Preserve a working baseline, compare the calling conventions at Win32, audit pointer chains and native structures, then execute and test Win64. Recombine the VB6 branch only when the modern build is working.

## 17. Testing and troubleshooting

Keep the original demo as your regression harness, independent of the small tutorial. The tutorial intentionally lacks the `tardis` and `player` assets needed by some of the original demos and tests. The following should be run on the original complete project with its resources present, under each supported compilation target:

```vb
Call fullScreenForm.TestIndependentScheduler
Call fullScreenForm.TestIndependentSurface
Call fullScreenForm.TestCompositeOpacity
```

Expected success messages are `Independent scheduler: all checks passed`, `Independent surface: all checks passed` and `Composite opacity: all pixel checks passed`. The pixel test covers fourteen cases, including inherited overlap, isolated groups, nested opacity, rotations, overflow outside nominal Canvas bounds, and zero/opaque paths. An inherited overlap of 192 rather than 191 is within the existing rounding tolerance.

In addition, exercise ordinary image actions, transparent hit testing, dragging, locking, nested movement and rotation, scale, animation interruption and completion, removal with live tracks, and normal shutdown. Test compiled executables as well as IDE sessions. For auxiliary StdPicture, encoder and native bitmap helpers, conduct separate tests if your application uses them. There is no claim that all dormant code paths have been validated simply because the framework starts on all three platforms.

| Symptom | First checks |
|---|---|
| Hundreds of unresolved API symbols in twinBASIC | Attach WinDevLib to the newly imported project; verify target and enabled libraries |
| No visible images | Check `App.Path`, asset files, bitmap keys, startup checkpoints, surface initialisation and root child count |
| Image properties change but screen does not | Request refresh after changing properties; confirm scheduler is initialised and frame timer wakes |
| Button drags entire widget | Set `HasPressAction = True`; attach and retain a real event sink |
| Passive image cannot drag | Check nearest draggable Canvas, Locked state, Enabled/Visible/Opacity and alpha at hit point |
| Widget disappears when moving or scaling | Check transform pivot, host-relative coordinates, surface extent, visibility and opacity |
| Overlap appears too opaque | Consider `CompositeOpacity = True` at the appropriate group |
| Image does not appear after XML import | Check required attributes, relative resource path and nonzero XML opacity |
| Animation callback never arrives | Retain WithEvents reference, check timer, result, cancellation and shutdown state |
| Native crash after disposing images | Check borrowed bitmap lifetimes, pointer width, API ByVal/ByRef and structure layout |
| IDE fails after stopping | Avoid Stop or End while subclassed; unload normally so WndProc is restored |

The startup trace deliberately identifies each stage: structure preflight, monitor geometry, window style, GDI+ start, image loading, surface creation, tree creation, initial render, scheduler, input and subclass attachment. Use the last printed checkpoint to narrow a problem before changing code speculatively.

## 18. Scope, distribution and future work

WidgetWorks should remain a small, approachable desktop-widget engine. It is not an attempt to reproduce RichClient's full feature set. There is no general-purpose layout manager, native text/control library, automatic data binding, universal XML compatibility, keyboard/focus system or comprehensive accessibility implementation. The present host is a transparent layered form with one native subclass bridge, not a general multi-window framework. The image-list cache and compositing design are intentionally straightforward; optimise only if actual widgets demonstrate a need.

### Publishing the project

For a GitHub release, keep the README relatively short: purpose, screenshots or demonstrations, supported targets, quick start and links to this guide. The tutorial is a good first example because its artwork is self-contained and its application logic is small. Preserve the 8G5 working baseline; subsequent examples need not alter the engine. Retain third-party notices, in particular the MIT license and copyright in Cristian Buse's `Dictionary.cls`. Review original sample artwork and source provenance, and explicitly choose and publish a license for the project's own code before public distribution or packaging. Do not assume an existing copyright notice grants redistribution rights. The tutorial artwork was created for this example; review the complete distribution as part of release preparation.

A sensible repository arrangement (suggested, not imposed):

```text
README.md
LICENSE                       # choose and add after provenance review
src/                          # shared engine and native modules
examples/
  original-demo/              # original host, permitted artwork and XML
  tutorial/                   # simple self-contained example
  other-widgets/              # your future applications
docs/
  WidgetWorks-Developers-Guide.md
```

The current archives are flat Standard EXE projects, so do not move files into this layout without updating VBP membership and import paths. Avoid making separate VB6 and twinBASIC implementations of the engine merely to organise distribution.

### A possible twinBASIC package

Package publication is a separate engineering task, not a prerequisite for using WidgetWorks. First decide which classes constitute the supported public API and which belong to the example host. Define the WinDevLib dependency, how consumers supply an HWND, a drawing surface and a frame pump, and how native hooks are installed and removed. The current classes are project-local in the VBP (`VB_Exposed = False`); package visibility and consumer-facing type exposure need an explicit review. Preserve the VB6 source-distribution route even if a twinBASIC package is produced. Verify the current package authoring and publication procedure with the twinBASIC project before publishing.

It would be particularly satisfying for the first new widgets to require no changes to WidgetWorks itself. That is a much stronger demonstration of the design than adding increasingly elaborate features to the engine.

---

## Suggested learning sequence

Start the tutorial, drag the single face, then add the needle and button. Change the reading immediately and with animation. Rotate or scale the Canvas, compare inherited and composited opacity, then remove it and create it again. Finally, study `vbFormSetup`, `cWidgetEngine.CreateImage`, `clsVisualBase.LocalToHost`, `clsWidgetCanvas.RenderChildren` and `tmrWidgetFrame_Timer` in that order. You will have followed the life of a widget from an ordinary PNG file to the desktop and back to deterministic resource cleanup.

The point is not to memorise the Windows API. It is to understand which part of the framework owns each responsibility, so that the next widget can be built using ordinary BASIC application code.
