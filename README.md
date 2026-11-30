# Litchi PPT Tool

**English** | [简体中文](README.zh-CN.md)

*Export Selection for PowerPoint* — a small add-in for people who draw their figures in PowerPoint.
Select some objects on a slide, click one button, and get **just those objects** as a
**PDF**, **SVG**, **PNG** or **JPG** — cropped to the smallest rectangle around them,
with a transparent or solid-colour background.
It also has one-click **align and distribute** buttons (which can align to a chosen object and
leave connectors glued to their shapes), **rotate / flip**, **stacking order** and **boolean**
(merge shapes) buttons,
a **Style** group for the fill colour, outline colour, weight, dashes and cap type of the selected shapes,
**Match Corners** for rounded rectangles of different sizes, width and height and Same Size, font and font size controls,
**Matrix Layout**, which arranges the selected objects in rows and columns, and **Matrix Cut**,
which cuts one picture into rows and columns of pieces,
a **3D** group that turns objects about **their own** axes, sets their **thickness** and **height** and **stacks** them,
**Continuous Scroll**, which scrolls the slides one under the other like a PDF reader,
**Slide Size** in centimetres (what is on the slides is scaled to fit),
and **Slim Down**, which compresses the pictures into a smaller copy of the presentation.

![The add-in's "Litchi" tab in PowerPoint](docs/ribbon.jpg)

*(The interface is Chinese on a Chinese edition of Office and English on every other edition.)*

## Why

Getting one figure out of a slide for a paper, a thesis or a LaTeX document usually means
exporting the whole slide and cropping it by hand, or resizing the slide to fit the drawing.
This add-in does it in one click:

- **Tight crop.** The output is exactly the bounding box of what you selected — the same box
  PowerPoint uses for *Save as Picture*, so outlines, arrowheads and shadows are not cut in half.
- **Only what you selected.** Other objects, the slide background and the master artwork are left out.
- **Vector PDF and SVG.** Text stays text (fonts are embedded in the PDF); shapes stay shapes.
- **Pictures in SVG and PDF keep all of their pixels.** Large pictures such as micrographs go in as
  stored: JPEG as it is, TIFF, BMP and the like compressed without loss, grey pictures as grey.
  PowerPoint's own SVG holds a screen-sized JPEG of each, its PDF a JPEG of about 200 ppi.
- **PNG / JPG at 96 – 600 DPI**, with the DPI stored in the file so it has the right physical size.
- **Transparent or coloured background**, for all formats (JPG has no transparency; it uses white instead).
- **Leaves your document alone.** No changes to the presentation, the undo history or the clipboard.

## Install

Requirements: Windows, desktop PowerPoint from Microsoft 365 or Office 2019 / 2021 / 2024
(32- or 64-bit). No administrator rights needed.

1. Open the **[latest release](https://github.com/Avopears/litchi-ppt-tool/releases/latest)** and download
   the installer under *Assets*. Its name carries the version, for example `Litchi-Setup-1.10.0.exe`.
2. Close PowerPoint and run the installer. You can keep the suggested location or pick your own folder.
3. Start PowerPoint. The add-in's tab is called **Litchi** and sits right after **View**.

![The installer](docs/installer.png)

The installer is not code-signed, so Windows SmartScreen may show *"Windows protected your PC"*
the first time. Choose **More info → Run anyway**, or build the installer yourself from the
source (see below) if you prefer.

**Upgrading:** just run the new installer and click **Upgrade**. It first removes the installed
version completely (its files and its registration) and then installs the new one; your saved
settings are kept.

To remove it: Windows **Settings → Apps → Installed apps → Export Selection for PowerPoint → Uninstall**,
or run the installer again and choose **Uninstall**.

<details>
<summary>Other ways to install</summary>

- **Without the exe:** download this repository as a ZIP, unpack it, close PowerPoint and
  double-click `install.bat` (`uninstall.bat` removes it).
- **Silently:** `Litchi-Setup-<version>.exe /S` installs (add `/DIR="D:\Tools\Litchi"` to choose the folder),
  `Litchi-Setup-<version>.exe /uninstall /S` removes.

Everything is per user: the add-in is copied to `%LOCALAPPDATA%\Litchi Tool` or to the
folder you choose (if that folder already contains other things, a `Litchi Tool` folder is
created inside it) and registered under `HKEY_CURRENT_USER`.
Uninstalling removes only the add-in's own files, never anything else in that location.
</details>

## Use

1. Select the objects to export on a slide (Shift/Ctrl-click, or drag a selection box).
   You can also select individual objects inside a group.
2. In **Background** choose **Transparent** or **Color** (the arrow under *Color* offers presets and *More colors…*).
   *More colors…* opens a colour picker: drag around the hue ring and in the square inside it
   (white to the pure colour from left to right, darker towards the bottom), or type a hex
   or RGB value; below are common colours and the ones you used recently (double-click one to take it).
3. Click **Export PDF**, **Export SVG** or **Export Image** and choose where to save.
   *Export Image* lets you pick PNG or JPG in the save dialog; **Resolution** sets its DPI.

![The colour picker](docs/picker.png)

### Align

The nine buttons of the **Align** group (hover over one to see its name and what it does):

| | Buttons |
| --- | --- |
| Row 1 | Align Left · Align Center · Align Right |
| Row 2 | Align Top · Align Middle · Align Bottom |
| Row 3 | Distribute Horizontally · Distribute Vertically · Align to Object (on/off) |

- **Align**: with several objects selected, they line up within their overall bounds, like
  PowerPoint's own commands; a single object is aligned to the slide.
- **Distribute**: the two outermost objects stay put and the ones between are spaced evenly
  (select at least 3).
- **Align to Object**: when on, the **first object you select** is the reference and does not move.
  Click it first, Shift- or Ctrl-click the others, then click an align button. Distributing then
  spreads the other objects evenly inside the reference object (with the same gap at both ends),
  which is handy for placing items evenly in a box. The setting is remembered.
- **Connectors stay glued**: a selected connector that is glued to shapes is not aligned on its
  own; it follows the shapes it is glued to. (PowerPoint's own commands tear such connectors off.)
- Rotated objects are aligned and distributed by the space they actually take up.
- Each click is a single undo step: one Ctrl+Z takes it back.

### Rotate

**Rotate Left 90°**, **Rotate Right 90°**, **Flip Horizontal**, **Flip Vertical**: each selected
object turns or mirrors about its own centre and stays where it is.

### Order

For objects that overlap: **Bring to Front**, **Bring Forward** (top row) and **Send to Back**,
**Send Backward** (bottom row) — the same four commands as PowerPoint's *Arrange* menu, one click away.

- Several selected objects keep their order among themselves and move together.
- An object selected inside a group is reordered inside that group.
- Each click is a single undo step.

### Merge

**Union**, **Combine** (overlaps cut out), **Subtract** and **Fragment**: PowerPoint's *Merge Shapes*.

- The shape you click first is the primary one: the result keeps its fill and outline, and
  *Subtract* cuts the other shapes out of it.
- Select at least 2 shapes. Groups have to be ungrouped first.
- The result is selected afterwards; one Ctrl+Z takes it back.

### Style

Five drop-down lists change how the selected shapes look, without leaving the Litchi tab:

- **Fill**: click a swatch to fill the shapes with it. *No Fill* and *More Colors…* are below the grid.
- **Outline**: the outline colour; for lines and connectors that is the colour of the line itself.
  *No Outline* and *More Colors…* are below the grid.
- **Weight**: the outline weight in points, from 0.25 to 6; *More Weights…* takes any value from 0.05 to 100.
- **Dashes**: solid, round dot, square dot, dash, dash dot, long dash, long dash dot, long dash dot dot.
- **Cap**: the shape of a line's two ends (and of the ends of every dash) — square, round or flat,
  the *Cap type* setting under *Format Shape → Line*. Flat stops exactly at the end point, square
  reaches half the line weight past it, round ends in a half circle.

The colour grids hold the same palette as the colour picker, followed by the colours you used
recently; *More Colors…* opens that picker, where you can also type a hex or RGB value.

- Every shape inside a selected group is changed; you can also select single shapes inside a group.
- Lines have no fill and are skipped by *Fill*. Tables, charts and similar objects are skipped.
- Choosing a weight or a dash style gives a shape without an outline one, as PowerPoint does.
- Each choice is a single undo step.
- **Cap** works differently from the others: PowerPoint gives add-ins no way to change a cap type,
  so the add-in saves a temporary copy of the presentation, makes the change there and copies the
  format back. That is why it only works for objects on a slide (not on a master, a layout or a
  notes page) and takes a moment for very large files. Nothing else about the shapes changes,
  their text included.

### Shape and Font

![The Style and Shape & Font groups](docs/corners-font.png)

- **Corners**: select rounded rectangles and pick a radius in points by its preview, or choose **Custom Radius…** to type one. Rectangles of different sizes get corners of the same size; the radius can be at most half the shortest side in the selection. When only plain rectangles are selected, they become rounded rectangles.
- **Match**: click the rounded rectangle whose corners you like, Shift-click the other rounded rectangles, then click Match. Wide, narrow and rotated rectangles all get the same radius in points; after stretching one, click again.
- **Size** opens a small window for the width and height of the selected objects, in centimetres, previewed on the slide as you type: Enter keeps it, Esc puts everything back.
  With **Lock the proportions** on, the other side follows; a percentage such as 50% scales by itself, and 85 mm or 36 pt work too.
  With several objects selected, only the side you change goes to all of them (with the proportions locked, each object keeps its own). Up and Down step 0.1 cm, 1 cm with Shift.
- **Same**: click the object to match, Shift-click the others, and choose from the menu: **Same Width and Height** (proportions may change), **Same Width, Keep Proportions**,
  **Same Height, Keep Proportions**, **Same Width Only** or **Same Height Only**. A straight line, whose width or height is 0, stays as it is when it cannot be scaled by its proportions.
- Size and Same keep each object's top-left corner where it is (as PowerPoint's own size boxes do; a rotated object is measured by its unrotated frame), as one undo step.
- **Font** opens a searchable list of the installed fonts, each name shown in its own typeface, the ones used lately first. Search by the Chinese or English name; click a font or press Enter to apply it, press Esc or click elsewhere to close the list.
  As in PowerPoint's own font box, a Chinese font changes all of the text, while a Latin font changes only the letters and digits and leaves Chinese characters in their font: choose the Chinese font first, then the Latin one.
  **More Font Settings…** at the bottom opens PowerPoint's Font window (separate Latin and Asian fonts).
- **Size**: the sizes of PowerPoint's own size box; a click applies one and changes nothing but the size. **More Sizes…** takes a value such as 10.5.
- Font and size work on text, text boxes, shapes and whole tables, as one undo step; with a chart or SmartArt selected they open PowerPoint's Font window instead.

![The font list: recent fonts first, every name in its own typeface](docs/font-list.png)

### Matrix

**Matrix Layout** arranges the selected objects in rows and columns.

![The Matrix Layout window](docs/matrix.png)

- Type how many **across** (columns) and how many **down** (rows), and the **horizontal** and
  **vertical gap** in centimetres. The two counts are linked: change one and the other follows,
  so that all the objects fit. A gap may be negative, to let the objects overlap a little.
- **The slide follows while you change the values.** Click *OK* when it looks right; *Cancel*
  puts everything back. The ↑ and ↓ keys change the number in a field by one step.
- A column is as wide as its widest object and a row as high as its highest; each object sits
  in the middle of its cell, and the gaps are the space between columns and between rows.
  Objects of different sizes still line up.
- The matrix starts at the top left corner of the area the objects occupied. It is filled row
  by row in the **order you selected the objects**; tick *Fill by where they are now* to fill
  it by their current positions instead, top to bottom and left to right.
- A connector glued to shapes takes no cell and follows its shapes. A rotated object is
  measured by the area it really covers.
- The whole thing is a single undo step.

**Matrix Cut** cuts one picture or one closed shape into rows and columns of pieces. Each piece
is an object of its own, and together they look like the original.

![A picture cut into 3 × 2 pieces and spread apart with Matrix Layout](docs/matrix-cut.png)

- Each piece of a **picture** is still a picture, cropped the way PowerPoint crops: all pieces
  share one image, so the file does not grow, and the *Crop* tool can still change what each
  piece shows. Rotated, flipped and already cropped pictures can be cut too, and so can a
  picture that sits in a placeholder of the layout.
- A **shape** is cut with *Intersect*: fill and outline are kept (if the shape has an outline,
  it also runs along the cuts), cells the shape does not reach
  give no piece (the four corners of a diamond, say), and text on the shape cannot be cut and
  is left out (the window says so).
- Lines, groups, tables and charts are not supported. Up to 20 pieces in each direction.
- The pieces are selected afterwards, so Matrix Layout can spread them apart right away.
  One Ctrl+Z takes the cut back.

### 3D

The 3D group makes PowerPoint's own 3-D effects easier to use: it turns objects about **their own** axes,
sets their thickness, and stacks several 3-D objects one on top of the other.

![The 3D group, between Matrix and Slide](docs/threed.png)

- **Turn X / Y / Z**: each axis has a button for either way; each click turns the selected objects about their own axis
  by one **Step**. Pick the step in the Step list (1° to 90°, 15° at first; the one in use is marked), or choose
  **Other Angle…** to type any angle, such as 7.5. X turns an object about its own vertical axis (the face to the left or right),
  Y about its own horizontal axis (up or down), Z round in its own plane (anticlockwise or clockwise): for an object that
  faces you, what PowerPoint's X, Y and Z rotations do.
  The difference comes once it is turned. PowerPoint applies its three angles in a fixed order (X, then Y about the screen's
  horizontal axis, then Z about the axis into the screen), so after a turn, changing Y or Z no longer turns the object about
  its own axis, and the pose you want is hard to reach. The add-in combines the object's pose with the turn and works the
  three angles out again, so every step is about the object's own axis. A group turns as one piece, as PowerPoint turns a group:
  its shapes keep their thickness and heights, so a stack of layers turns as a whole (when the shapes in a group are each turned
  their own way, such as the faces of a box, each turns about its own axes instead). Several objects selected each turn about
  their own axes: group them to turn them as one. Each click is one undo step.
- **Thickness**: PowerPoint's Depth. Pick 0 to 100 pt in the list by its preview, or choose **More Thickness…** to type one
  (2 mm, 0.5 cm or 50% work too), previewed as you type. As in PowerPoint, the face stays and the object gets thicker behind it;
  with *Keep the bottom, raise the face* the bottom stays and the top rises (remembered, and used for the list as well).
- **Height**: PowerPoint's Distance from Ground, that is how far the **top** is from the ground; the thickness (and any
  bevel) is below it, so the bottom is at the height minus the thickness. It goes along the object's own normal and turns
  with it, so objects turned the same way stand above one another at different heights. The menu has:
  - **Set Height…**: type the height of the top in points, previewed as you type; beside the field the window shows where
    the top and the bottom will be (the Thickness window does the same). With several objects, the first one selected goes
    to this height and the others move as far, so their heights relative to each other stay.
  - **Stack**: one on top of the other. In the order of their tops from the bottom up (objects with their tops at the
    same height, such as new ones, in the order you selected them), each one's bottom sits on the top of the one below;
    the lowest stays, and bevels count as thickness. Click it again after changing a thickness and they touch again.
  - **Stack with Gaps…**: the same, with the gap you type between the layers: for exploded views.
  - **Same Height**: every object's top at the height of the first one selected.
  - **Order by Height**: PowerPoint draws 3-D objects one after the other in their stacking order, whichever is nearer
    to you, so a higher layer must be further forward to cover the lower ones. Stacking does this by itself; use this after
    changing heights by hand. Only the selected objects change places among themselves; other shapes keep theirs.
- An object that faces you straight on shows no thickness or height: turn it with Turn X or Turn Y first (the windows say so).

![Three layers stacked with 10 pt gaps: the higher ones in front, covering those below](docs/threed-stack.png)

### Slide Size

**Slide Size** in the **Slide** group sets the width and height of the slides in centimetres.
What is already on them is scaled to fit and stays centred, as with PowerPoint's *Ensure Fit*:
by the **smaller** of the two ratios (new width / old width, new height / old height), so that
nothing that was on the slide ends up off it.

![The Slide Size window](docs/size.png)

- Type a width and a height in centimetres, or pick a common size (Widescreen 16:9,
  Standard 4:3, A4 landscape). *Swap* exchanges the two; with *Lock the proportions* ticked,
  changing one changes the other. The window tells you what percentage the content will be scaled to.
- Scaled together: position, size, font sizes, text margins, paragraph spacing and indents.
  Tables, groups and connectors come along.
- **Line weights and effects such as shadows and glows keep their size**, as in PowerPoint.
- Masters and layouts are stretched with the slide. A placeholder that is where its layout puts
  it follows the layout; one that was moved by hand is scaled like any other shape.
- When the slide grows in both directions, the content grows by the smaller ratio as well.
- Each change is a single undo step.
- PowerPoint stores slide sizes in eighths of a point, so 16 cm is really 15.9985 cm (and is
  still shown as 16).

### Continuous Scroll

**Continuous Scroll** in the **Slide** group (click to turn it on or off) makes the mouse wheel in
Normal view scroll the slides as a PDF reader does: one under the other, moving smoothly with the
wheel, instead of jumping a whole slide at each notch.

- The slide across the middle of the pane is the current one, and the thumbnails follow. You can
  stop anywhere, also between two slides.
- Click a slide, or press any key, and PowerPoint's own slide is back, ready to edit. A click on an
  object selects it (on text, it puts the cursor there); the pointer stays where it is.
- Ctrl+wheel still zooms; the wheel over the thumbnails or the notes, and in a slide show, works as before.
- Zoomed in, the wheel goes through a slide and on into the next one.
- With windows on several screens, the wheel scrolls the window under the pointer.
- PowerPoint can show only one slide in its pane, so while you scroll the add-in lays a window of
  its own over the pane, drawn from pictures of the slides: the current one copied from the screen,
  the ones around it made in idle moments (quick drafts first, sharp ones once it stops). When it
  stops close to where PowerPoint would show a slide, or when you click or type, that window goes
  and the pane is PowerPoint's own again. The pictures take at most about 160 MB of memory.

### Slim Down

**Slim Down** in the **File** group makes the pictures of the presentation smaller and saves the
result as a new file. **The original is not changed.**

![The Slim Down window](docs/slim.png)

1. The top of the window shows how large the file is and how much of it is pictures, video and
   audio, and everything else.
2. Choose a **resolution limit** and a **picture quality**:
   - The resolution is for the size a picture has on its slide: 220 ppi is sharp in print and
     full-screen on a 4K display (the default), 150 ppi is enough for projectors and ordinary
     screens, 96 ppi is the smallest and good for e-mail. *Keep* leaves every pixel and only
     compresses again.
   - The quality is the JPEG quality, 80 % by default: above 85 the difference is hard to see,
     below 60 blocks appear.
3. Click **Compress** to see the size before and after. Change the settings and compress again
   if you like, then click **Save As…**. The dialog starts in the folder of the original file
   and suggests its name with `_compressed` added.

What happens to each picture:

- It is resampled for the size it is **actually shown at**. A picture used in several places is
  sized for the largest; a cropped picture keeps its hidden part in the same proportion, so the
  crop can still be changed later; a picture that has too few pixels already is never enlarged.
- A photo without transparency that is stored as PNG becomes a JPG (often ten times smaller);
  screenshots and charts, which gain little from that, stay PNG, and so does everything with
  transparency. Untick the option to keep all PNGs.
- A picture is only replaced when that makes it smaller. Vector images (EMF, SVG), animated
  GIFs, audio and video are left as they are; the window only tells you how much they take up.
- The compression is lossy and cannot be undone, which is why the result is always a new file:
  it cannot be saved over the presentation that is open.

## Good to know

- In Slim Down, a PNG with transparency can only get smaller by losing pixels: the Windows
  imaging component the add-in uses writes PNG without loss only.

- PDF export needs objects selected on a slide in the normal view. Objects on a master, a layout
  or a notes page can be exported as SVG or as an image.
- Shadows, glows and similar effects are bitmaps inside the PDF. That is how PowerPoint writes them.
- SVG keeps text as text and refers to fonts by name, so a font that is missing on another
  computer is substituted there. Use PDF when the exact look matters.
- A picture with recolouring, brightness, transparency or an artistic effect is not like that in
  its stored form, so the SVG and the PDF keep PowerPoint's copy (about screen size in the SVG,
  about 200 ppi in the PDF). Export a high-DPI PNG when it has to be sharp.
- Pictures with all of their pixels make bigger files: with a 6000 × 4000 photo, a PDF of about
  100 KB becomes about the size of the photo's JPEG.
- For PDF export, and SVG export with pictures, the add-in first saves a temporary copy of the
  presentation, so very large files (hundreds of MB) take a moment.
- A selection larger than 56 inches (PowerPoint's maximum slide size) is clipped in the PDF.

Tested on Microsoft 365 (64-bit, Chinese interface, build 16.0.20625) on Windows 11.
The English interface and other Office versions are expected to work but have not been
tested yet — [bug reports](https://github.com/Avopears/litchi-ppt-tool/issues) are welcome.

## Build from source

No Visual Studio needed — the C# compiler that ships with Windows (.NET Framework 4) is enough,
plus an installed copy of Office:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

This writes `dist\PptSelectionExport.dll` (the add-in) and `dist\Litchi-Setup-<version>.exe`
(the installer, with the DLL embedded).

```powershell
powershell -ExecutionPolicy Bypass -File .\tests\run.ps1
```

runs the tests against the PowerPoint on your machine: it builds throw-away presentations,
exports many kinds of selections in every format, and aligns and distributes many kinds of
objects, comparing the results with PowerPoint's own commands, and finally tests rotate, flip,
the stacking order, the boolean operations, the colour picker's colour maths, the style commands,
the cap types, matrix layout and matrix cut (the pieces of a cut, drawn together, are compared
pixel by pixel with the object before it was cut), turning in 3-D (after each turn the slide is
exported and a rectangle with four coloured quarters shows where the object's own axes point, compared
with the maths) and stacking (seen edge on, the layers must touch or keep their gaps), the slide size (after each of several new
sizes, the position, size and font sizes of every object are checked) and Slim Down (it slims a presentation full of oversized pictures, checks the pixels
of every picture and compares each slide before and after).
Add `align` to skip the export tests.

| File | What it does |
| --- | --- |
| `src/Connect.cs` | Add-in entry point; ribbon callbacks |
| `src/Ribbon.xml` | The ribbon tab |
| `src/Exporter.cs` | The SVG, PNG/JPG and PDF export pipelines |
| `src/PdfCropper.cs` | Crops PowerPoint's full-slide PDF to the selection (PDF incremental update) |
| `src/SvgTools.cs` | Reads the selection bounds; adds the SVG background |
| `src/PictureSources.cs` | Takes the stored pictures from the temporary copy and checks them before they go into an SVG |
| `src/PdfPictures.cs` | Tells which image in the PDF is which picture and puts the stored picture in its place (PDF incremental update) |
| `src/Aligner.cs` | Align and distribute |
| `src/ShapeTools.cs` | Rotate, flip, stacking order and the boolean operations |
| `src/StyleTools.cs` | Fill colour, outline colour, weight and dashes |
| `src/LineCaps.cs` | Cap type (set through a temporary copy of the presentation) |
| `src/CornerTools.cs` | Match corners and set a radius in points (plain rectangles on their own become rounded ones) |
| `src/ShapeSizeTools.cs`, `src/ShapeSizeDialog.cs` | Same Size in five ways; the Width and Height window (previewed while typing, put back on Cancel) |
| `src/TextFontTools.cs`, `src/TextSizeTools.cs`, `src/FontCatalog.cs` | Font and size: Chinese and Latin fonts handled as PowerPoint's font box does; the installed fonts |
| `src/RibbonPopup.cs`, `src/TypefacePicker.cs`, `src/ButtonHighlight.cs` | The font list that drops down from its ribbon button, looking and closing like the ribbon's own lists (pressed button, PowerPoint keeps its active look, a click elsewhere only closes it) |
| `src/MatrixTools.cs`, `src/MatrixDialog.cs` | Matrix Layout and Matrix Cut; the window they share |
| `src/ThreeDTools.cs`, `src/ThreeDDialog.cs` | 3D: PowerPoint's 3-D rotation as a matrix, turning about the object's own axes, thickness, height, stacking and the stacking order; the window for a thickness, height or gap |
| `src/SlideResizer.cs`, `src/SlideSizeDialog.cs` | Slide Size: changes the size and scales the content by one factor; its window |
| `src/ContinuousScroll.cs` | Continuous Scroll: takes the wheel over the slide pane and draws the slides one under the other in a window over it (smooth motion on a drawing thread, pictures made ahead, the pane handed back to PowerPoint, clicks passed on) |
| `src/Slimmer.cs`, `src/SlimDialog.cs` | Slim Down: measures how large each picture is shown, resamples and re-encodes it, rewrites the package; its window |
| `src/ColorPicker.cs`, `src/NumberDialog.cs` | The colour picker; the window that asks for one value in points (More Weights, Custom Radius, More Sizes) |
| `src/Strings.cs` | All interface text, Chinese and English |
| `src/Icons.cs`, `src/Settings.cs` | Ribbon icons drawn in code; remembered settings |
| `installer/Setup.cs` | The exe installer / uninstaller |
| `tests/TestHarness.cs`, `tests/PictureTests.cs`, `tests/AlignTests.cs`, `tests/ShapeToolsTests.cs`, `tests/StyleTests.cs`, `tests/CornerTests.cs`, `tests/ShapeSizeTests.cs`, `tests/ThreeDTests.cs`, `tests/TextSizeTests.cs`, `tests/TextFontTests.cs`, `tests/CapTests.cs`, `tests/MatrixTests.cs`, `tests/ResizeTests.cs`, `tests/SlimTests.cs` | Tests that drive PowerPoint directly |

### How it works

- **SVG and PNG/JPG** come from PowerPoint's own `ShapeRange.Export`, which already crops to the
  visual bounds and keeps transparency. The add-in adds the background, the `viewBox`, the
  requested resolution and the DPI tag.
- **Pictures in SVG**: PowerPoint's SVG holds each picture as a JPEG of about its size on screen,
  and when a picture whose file says it has fewer than 96 pixels per inch is exported on its own
  (microscope TIFFs often say 1, camera JPEGs 72), the whole SVG comes out at a wrong scale (a 1 dpi
  picture ends up 2 pt wide). With pictures in the selection the add-in exports from a temporary
  copy instead, with an invisible 1 pt square beside the selection (PowerPoint gets it wrong only
  for a lone picture). It exports again with one picture at a time shown, to tell which embedded
  picture belongs to which shape, and puts the picture stored in the copy in its place, after
  checking that it has the same proportions and content (both shrunk to 32 × 32); otherwise
  PowerPoint's copy stays. When measuring a selection with pictures, the EMF's bounds are read
  too and win when the SVG's disagree, so such pictures do not give a PDF the wrong page size.
- **Pictures in PDF**: PowerPoint stores the part of a picture its crop leaves and draws it by
  mapping the image's unit square onto the shape's frame; rotation and flips are in that mapping,
  not in the pixels. The add-in follows the page content (`q`, `Q`, `cm`, `Do`, into form XObjects
  too) to where and how large each image is drawn, and compares that with the frame of each picture
  in the selection. When place and size match and the content check (of the part left by the crop)
  passes, an incremental update at the end of the PDF puts the stored picture in place of that image
  (JPEG as it is, an 8-bit PNG with its own compressed data, anything else losslessly compressed,
  transparency as a soft mask). For a cropped picture a form XObject takes the image's place: it
  draws the whole stored picture so that the part left by the crop fills the unit square, clipped to
  it, so the stored picture is not encoded again. The crop comes from the copy's `a:srcRect`. Images
  that match nothing (a shadow bitmap, a recoloured picture) stay as they are.
- **PDF**: PowerPoint can only export whole slides. The add-in saves a temporary copy of the
  presentation, hides everything that is not selected, removes the slide background, exports
  that one slide, and then appends a PDF incremental update that sets the page box to the
  selection. Nothing is rasterised and the original bytes are not rewritten.
- **Cap type**: PowerPoint's object model has no property for it; it only exists in the file, as
  `<a:ln cap="sq|rnd|flat">`. The add-in saves a temporary copy, writes the cap into the copy's
  slide XML, opens the copy without a window and carries the format of the same shape back with
  `PickUp` / `Apply` (the format painter). The shape in the copy has its text removed first, since
  `Apply` would otherwise give all of the shape's text the format of its first run.
- **The live preview of Matrix Layout**: PowerPoint redraws a slide an add-in has changed when it
  next gets idle time, and while an add-in's window is open Office hands out idle time only
  through a timer that fires 0.9 seconds after things went quiet, so the preview would trail
  the typing by almost a second. The add-in notes that timer message when it goes by (a
  `WM_TIMER` for a window of the class `MsoStdCompMgr`) and posts it again 30 ms after each
  move, and the slide follows within a few hundredths of a second. When the message has not
  been seen (the first second of the window's first use after PowerPoint was started, or an
  Office version that works differently) nothing is posted and the preview is simply 0.9
  seconds late.
- **Matrix Cut**: each piece of a picture is a duplicate of the picture whose crop frame
  (`ShapeLeft/Top/Width/Height` of `PictureFormat.Crop`) is set to one cell while the image
  stays where it is, which is why flipped and already cropped pictures come out right and the
  file still holds a single image. Each piece of a shape is one `MergeShapes` intersection of a
  duplicate of the shape with a rectangle the size of the cell. A rotated object is cut upright
  and every piece is then turned back about the original centre. Finally the pieces are moved
  to the place the original had in the stacking order.
- **Turning in 3-D**: with x to the right, y down and z into the screen, PowerPoint draws an object
  turned by M = Rz(Z) · Rx(Y) · Ry(−X). This was fitted to what PowerPoint draws: a rectangle with four
  coloured quarters was exported at 55 random angles and the directions of its own axes measured (within 0.012).
  The 2-D rotation comes outside all of it, flips inside. So only X already turns about the object's own axis.
  A turn by θ about one of the object's own axes multiplies M by that axis's rotation on the right; the result is
  split into the three angles again, taking the one of the two equivalent sets nearer the old angles (at Y = ±90°,
  X is kept).
- **Thickness and height**: Distance from Ground moves the face out along the normal towards the viewer; the depth
  and the bevels grow backwards from the face, so an object takes up the heights from height − depth − bevels to
  height. A shape that never had a depth reads 36 pt that are not drawn (and a height of int.MinValue): the add-in
  takes 0. The stacking order is sorted by (height − thickness / 2) × cos X × cos Y, far to near, by swapping one
  place at a time, so the other shapes between them keep their places.
- **Slide Size**: PowerPoint's object model can only set the width and then the height, and at
  each step it scales the content on its own: by that step's ratio when the slide shrinks, not
  at all when it grows. A slide made smaller in both directions gets its content shrunk twice;
  one made larger keeps it small. The add-in remembers where every object is and the font
  sizes, margins and spacing of every piece of text, lets PowerPoint resize (which adapts the
  masters and layouts), and then sets every object and every text size to what one common
  factor gives. Text that takes its format from the master is corrected on the master only,
  not overridden on the slide.
- **Slim Down**: a .pptx is a zip package, and nearly all of its size is the pictures under
  `ppt/media`. The add-in saves a temporary copy, reads the XML and the relationships of every
  slide, layout and master to find where each picture file is used and how large it is shown
  (group scaling, cropping, picture fills and backgrounds included), resamples it with GDI+ to
  "size shown × ppi", encodes it again, and writes the whole package anew in its original order.
  A picture whose format changes (PNG to JPG) gets a new name; the relationships that point to
  it and `[Content_Types].xml` are brought in line. Everything else is copied as it is.

## License

[MIT](LICENSE)
