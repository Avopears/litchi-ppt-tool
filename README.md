# Litchi PPT Tool

**English** | [简体中文](README.zh-CN.md)

**A free, open-source PowerPoint add-in for figures in SCI papers and other scientific drawings.**

Draw a figure in PowerPoint, select it, and export it as the vector PDF / SVG or high-resolution image a journal asks for;
the things you do over and over while drawing (aligning, merging shapes, styles, laying out in rows and columns, 3-D effects,
standard circuit symbols) are on one tab. Its 3-D tools (turning about an object's own axes, thickness, height, stacking layers) are an open-source
alternative to paid 3-D add-ins such as ThreeD Tools for these tasks.

![The add-in's "Litchi" tab in PowerPoint](docs/ribbon.jpg)

## Features

| Group | What it does |
| --- | --- |
| Export | Exports the selected objects as **PDF / SVG** (vector; text stays text) or **PNG / JPG** (96 – 600 DPI, stored in the file), cropped to just the selection; transparent or solid background; pictures keep all of their pixels, the bitmaps inside SVG pictures too; in the PDF SVG pictures keep their thin lines as thin, their text in its place and its letter spacing; a lone SVG picture exported as SVG is its own file, at its size on the slide; your presentation is not changed |
| Align | Align and distribute; optionally relative to the first object selected; glued connectors stay glued |
| Rotate · Order · Merge | Rotate by 90°, flip; bring to front / send to back, forward / backward; union, combine, subtract, fragment |
| Style | Fill colour, outline colour (each with an eyedropper that takes a colour from anywhere on the screen), weight, dashes, cap type |
| Shape | Match corners, set a corner radius in points; width and height in centimetres (with several objects selected, one click gives the others the first one's width, height or both), same size |
| Text | A searchable font list; font size, one size larger or smaller at a click; text colour (with the eyedropper); All Fonts: one Latin and one Chinese font for a range of slides (for all of them, the theme and masters too) |
| Matrix | Matrix Layout: arrange objects in rows and columns; Matrix Cut: cut a picture into rows and columns |
| 3D | Turn X / Y / Z about the object's own axes and through its own middle (PowerPoint's own 3-D rotation stops turning about the object's axes once it is turned, and swings a thick object round its face); thickness; height (showing how far the top and the bottom are from the ground), centre on ground (then turning leaves the selection box still); stack, stack with gaps (exploded views), same height, order by height; a group turns as one piece |
| Symbols | A symbol library in a pane on the right: about 60 schematic symbols drawn the standard way (IEEE / IEC): resistors, capacitors, inductors, sources and meters, diodes, BJTs, MOSFETs, op-amps, logic gates, flip-flops, filters, mixers, antennas; searchable; a click puts one on the slide as editable PowerPoint shapes, with the line weight and size you choose |
| Slide | Slide size in centimetres, the content scaled to fit; Continuous Scroll: scroll the slides one under the other in Normal view, like a PDF reader (off at first) |
| File | Slim Down: compress the pictures into a smaller copy of the presentation |
| About | Version, author, home page, licence; Check for Updates: downloads the new version, checks it and installs it once PowerPoint is closed |

Every button's tooltip says more. The interface is Chinese on a Chinese edition of Office and English on every other edition.

## Install

Requires Windows and desktop PowerPoint (Microsoft 365 or Office 2019 / 2021 / 2024, 32- or 64-bit). No administrator rights needed.

1. Download `Litchi-Setup-<version>.exe` from the **[latest release](https://github.com/Avopears/litchi-ppt-tool/releases/latest)**.
2. Close PowerPoint and run the installer. It is not code-signed: if Windows SmartScreen stops it, click **More info → Run anyway**.
3. Open PowerPoint: the **Litchi** tab is after *View*.

Upgrade: click **About**, then **Check for Updates** (from version 1.12.0 on), or run the new installer and click *Upgrade*; your settings are kept.
Uninstall: Windows **Settings → Apps → Installed apps → Litchi PPT Tool → Uninstall**, or run the installer again and choose *Uninstall*.

## Build from source

No Visual Studio needed: the C# compiler that comes with Windows (.NET Framework 4) and an installed Office are enough:

```powershell
powershell -ExecutionPolicy Bypass -File .\build.ps1
```

This makes `dist\Litchi-Setup-<version>.exe`. `tests\run.ps1` runs all the tests in the PowerPoint on your machine.

## License

[MIT](LICENSE)
