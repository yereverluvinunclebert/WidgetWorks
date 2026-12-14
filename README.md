# WidgetWorks A lightweight graphical widget engine for VB6 and twinBASIC

This program provides a replacement for some of Olaf Schmidt's RichClient graphic capability, namely adding the following functionality to 32bit VB6 and 64bit TwinBasic:

- PNG graphic support using GDI+
- a wrapper around a dictionary class to emulate a RichClient imageList as a partial drop-in replacement
- a graphic framework providing parent/child canvas and image objects that have the following capability:
    - transparency
    - hit testing
    - response to standard VB6 control events
    - dragging by mouse
    - animations, easeIn/out, fade &c

The project will be an improvement over what Richclient provides with regard to PNG and other graphic capabilities but also critically, documentation. The graphic functions will NOT be a drop-in replacement but will be similar in operation, self-explanatory and fully documented. If you want to discuss the use of this project further on Discord, join us on Discord here: https://discord.com/channels/1558418624748716153/1558418626032181270

This project uses non-VB6-traditional methods of painting PNGs to a transparent VB6 form using a wrapper around GDI+. It runs using 32bit VB6 and 64bit using TwinBasic with the WinDevLib package. The original concept was designed and created by myself and then chatGPT was utilised in 'chat' mode to create the graphics framework heirarchy, animation, scheduling and interpolation, event handling and compositing. This work could not have been completed in a meaningful timescale without the help of ChatGPT. It would have taken me two years. ChatGPT did the same in three days of co-operative work.

Credit is due to Olaf Schmidt for providing the inspiration. Also, I have to credit him for implementing the same level of capability in RichClient but using his own brain alone. Quite a feat. Unfortunately, the closed source nature of his delivery made it untenable for use with 64bit applications so, portions of functionality have had to be re-invented from scratch. This component is now fully open source for your usage, delectation and delight.


![cogs](https://github.com/yereverluvinunclebert/SteamyDock/assets/2788342/ba617c24-0c77-4577-b211-47e1c05a4a5e)

**Fig01. Showing Steamydock, images placed on a transparent form using GDI+.** 

The eventual idea is eventually to move away from low level Windows specific graphic frameworks (GDI+) and attempt the same using multi-platform capable graphics frameworks (cairo) - in order to be able to create layered transparent image apps with events, properties and controlled click-through transparencies - https://github.com/twinbasic/twinbasic/issues/2167 - This is a future task, see bottom.

<img width="1026" height="900" alt="cpu-XML-GDIP" src="https://github.com/user-attachments/assets/e089bdaa-f48a-4f25-b4a7-2c138339b8b6" />

**Fig02. This program displaying PNG images placed from an imagelist onto a transparent form using GDI+.** 


Image above shows good progress replicating an existing RichClient program in looks and functionality, success in placing multiple images onto the desktop using transparent PNGs, the size and location details read from a PSD file via an extracted XML descriptor, similarly extracted images are then read into a dictionary/imagelist, then placed lightning-fast onto the display using GDI+.

I am Working with GDI+ as a proof of concept to test the framework until the Cairo elements are working as efficiently as GDI+. The GDI+ graphics are perfect for Windows but the eventual aim is multi-platform.

<img width="1252" height="699" alt="trinket0001" src="https://github.com/user-attachments/assets/9be0e165-acee-4041-846a-504ae2bcabd4" />

**Fig03. This program showing a mouseDown on a layer with transparency, raising and handling events.** 

**Status:**

A working program - Puts multiple images on screen using GDI+ with a right click menu on an invisible VB6 form, the image objects and canvases using an interface class that encapsulates the properties of each canvas/image. 
Each layer image is now identified via hit-testing and a click through any transparent area is passed to the layer below. Event raising for each layer is enabled and events handled.

- Core widget framework — tested.
- Hierarchical transformations — tested.
- Animation and completion events — tested.
- Independent engine, scheduler, surface and input classes — tested.
- True Canvas compositing — tested.
- VB6 compatibility — established.
- TwinBASIC Win32 compatibility — established.
- TwinBasic 64bit compatibility — established.
- Create developers guide - Done.

Current tasks:

- Implement simplePSD parser as an option to the XML reader.
- Create user guide.
- Remove experimental code for Cairo and window creation using APIs.

Future tasks:

Eventually, the framework will use the Cairo wrapper DLL and TLB found here https://github.com/VBForumsCommunity/VbCairo. At the moment I am coding the program to operate with a combination of GDI+ functions, as per my older program, Steamydock - (https://github.com/yereverluvinunclebert/SteamyDock) The CAIRO.DLL used is still a 32bit DLL and so converting from RichClient to this new Cairo implementation will not help much with a 64bit implementation. The code to the Cairo wrapper is available though and in time should be compileable to a 64bit version using TwinBasic. 

