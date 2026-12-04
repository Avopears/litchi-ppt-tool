using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal sealed class BackgroundOptions
    {
        /// <summary>True = no background at all (transparent).</summary>
        public bool Transparent = true;
        /// <summary>Background colour used when <see cref="Transparent"/> is false.</summary>
        public Color Color = Color.White;
    }

    /// <summary>
    /// Sets the physical resolution of a PNG file (its pHYs chunk) without touching the picture:
    /// the file is copied chunk by chunk, with the resolution put in front of the image data.
    /// </summary>
    internal static class PngResolution
    {
        private static readonly byte[] Signature = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        private static readonly uint[] CrcTable = MakeCrcTable();

        /// <summary>Copies <paramref name="source"/> to <paramref name="target"/> with the resolution set. InvalidDataException when it is not a PNG.</summary>
        public static void Copy(string source, string target, int dpi)
        {
            byte[] png = File.ReadAllBytes(source);
            if (png.Length < Signature.Length + 12) throw new InvalidDataException();
            for (int i = 0; i < Signature.Length; i++) if (png[i] != Signature[i]) throw new InvalidDataException();

            // pixels per metre, the same in both directions; unit 1 = metre
            uint perMetre = (uint)Math.Round(dpi / 0.0254);
            byte[] phys = new byte[4 + 4 + 9 + 4];
            WriteUInt(phys, 0, 9);
            phys[4] = (byte)'p'; phys[5] = (byte)'H'; phys[6] = (byte)'Y'; phys[7] = (byte)'s';
            WriteUInt(phys, 8, perMetre);
            WriteUInt(phys, 12, perMetre);
            phys[16] = 1;
            WriteUInt(phys, 17, Crc(phys, 4, 13));

            using (var result = new MemoryStream(png.Length + phys.Length))
            {
                result.Write(png, 0, Signature.Length);
                int pos = Signature.Length;
                bool stamped = false, ended = false;
                while (pos + 12 <= png.Length && !ended)
                {
                    long length = ((long)png[pos] << 24) | ((long)png[pos + 1] << 16) | ((long)png[pos + 2] << 8) | png[pos + 3];
                    if (length > png.Length - pos - 12) throw new InvalidDataException();
                    int total = 12 + (int)length;
                    bool isPhys = Is(png, pos + 4, "pHYs");
                    if (!stamped && Is(png, pos + 4, "IDAT"))       // the resolution has to come before the image data
                    {
                        result.Write(phys, 0, phys.Length);
                        stamped = true;
                    }
                    if (!isPhys) result.Write(png, pos, total);     // a resolution that was there is replaced by ours
                    ended = Is(png, pos + 4, "IEND");
                    pos += total;
                }
                if (!stamped || !ended) throw new InvalidDataException();
                File.WriteAllBytes(target, result.ToArray());
            }
        }

        private static bool Is(byte[] data, int offset, string type)
        {
            return data[offset] == type[0] && data[offset + 1] == type[1] && data[offset + 2] == type[2] && data[offset + 3] == type[3];
        }

        private static void WriteUInt(byte[] data, int offset, uint value)
        {
            data[offset] = (byte)(value >> 24); data[offset + 1] = (byte)(value >> 16); data[offset + 2] = (byte)(value >> 8); data[offset + 3] = (byte)value;
        }

        private static uint[] MakeCrcTable()
        {
            var table = new uint[256];
            for (uint n = 0; n < 256; n++)
            {
                uint c = n;
                for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
                table[n] = c;
            }
            return table;
        }

        private static uint Crc(byte[] data, int offset, int count)
        {
            uint c = 0xFFFFFFFFu;
            for (int i = 0; i < count; i++) c = CrcTable[(c ^ data[offset + i]) & 0xFF] ^ (c >> 8);
            return c ^ 0xFFFFFFFFu;
        }
    }

    /// <summary>
    /// Exports a range of shapes, cropped to the smallest rectangle that covers everything
    /// that is drawn for them (outlines, arrow heads and shadows included).
    /// </summary>
    internal static class Exporter
    {
        private const PowerPoint.PpShapeFormat SvgFormat = (PowerPoint.PpShapeFormat)6;   // ppShapeFormatSVG
        private const Office.MsoTriState True = Office.MsoTriState.msoTrue;
        private const Office.MsoTriState False = Office.MsoTriState.msoFalse;
        private const float MaxSlide = 4032f;   // PowerPoint's largest slide edge: 56 inches

        // ------------------------------------------------------------------ SVG

        /// <summary>
        /// Writes the shapes as an SVG file and returns its size in points. Pictures keep all of their
        /// pixels (see <see cref="SvgFromCopy"/>); without a slide, or when that fails, the SVG is
        /// PowerPoint's own.
        /// </summary>
        /// <param name="slide">The slide of the selection; null when it is not on a slide.</param>
        /// <param name="isChildRange">True when <paramref name="range"/> holds shapes selected inside a group.</param>
        public static SizeD ExportSvg(PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide,
                                      PowerPoint.ShapeRange range, bool isChildRange, string path, BackgroundOptions bg)
        {
            string dir = NewTempDir();
            try
            {
                string svg = null;
                LastSvgFallback = null;
                LastSvgBitmaps = 0;
                LastSvgAsStored = false;

                // A lone SVG picture PowerPoint writes as the stored file, at the size the file gives, without a turn, a
                // flip or an outline it has on the slide (an effect or a crop it draws itself). As stored it is the best
                // there is, at the size on the slide; turned, flipped or outlined PowerPoint has to draw it.
                PowerPoint.Shape lone = LoneSvgPicture(range);
                bool drawLone = false;
                if (lone != null)
                {
                    string own = SvgText(range, Path.Combine(dir, "lone.svg"));
                    RectD drawn;
                    if (Changed(lone) || Outlined(range, lone, Path.Combine(dir, "lone.emf")) || SvgTools.TryReadBounds(own, out drawn)) drawLone = true;
                    else
                    {
                        svg = SvgTools.FitTo(own, lone.Width, lone.Height);
                        LastSvgAsStored = svg != null;
                        drawLone = svg == null;
                    }
                }
                if (svg == null && slide != null && (drawLone || HasPictures(range) || HasSvgPictures(range)))
                {
                    try { svg = SvgFromCopy(app, pres, slide, range, isChildRange, dir, drawLone); }
                    catch (Exception ex) { LastSvgFallback = ex; svg = null; }      // PowerPoint's own SVG is still a picture of it
                }
                if (svg == null)
                {
                    string tmp = Path.Combine(dir, "export.svg");
                    range.Export(tmp, SvgFormat);
                    svg = File.ReadAllText(tmp, Encoding.UTF8);
                }

                RectD b;
                double sw, sh;
                SizeD size = SvgTools.TryReadBounds(svg, out b) ? new SizeD(b.W, b.H)
                           : SvgTools.TryReadSize(svg, out sw, out sh) ? new SizeD(sw, sh) : new SizeD(0, 0);
                svg = SvgTools.Finish(svg, bg.Transparent ? (Color?)null : bg.Color);
                File.WriteAllText(path, svg, new UTF8Encoding(false));
                return size;
            }
            finally { TryDeleteDir(dir); }
        }

        /// <summary>Why the last SVG with pictures is PowerPoint's own after all (null when it is not); for the tests.</summary>
        internal static Exception LastSvgFallback;

        /// <summary>How many bitmaps of SVG pictures the last SVG has given back all of their pixels; for the tests.</summary>
        internal static int LastSvgBitmaps;

        /// <summary>Whether the last SVG is a lone SVG picture's stored file, at its size on the slide; for the tests.</summary>
        internal static bool LastSvgAsStored;

        /// <summary>The range's one shape when it is an SVG picture (on the slide or chosen inside a group); null otherwise.</summary>
        private static PowerPoint.Shape LoneSvgPicture(PowerPoint.ShapeRange range)
        {
            try { return range.Count == 1 && range[1].Type == SvgGraphic ? range[1] : null; }
            catch { return null; }
        }

        /// <summary>
        /// What PowerPoint leaves out when it writes an SVG picture as stored: a turn, a flip (and an outline, see
        /// <see cref="Outlined"/>). An effect or a crop it draws; a recolouring and transparency it writes into the file.
        /// </summary>
        private static bool Changed(PowerPoint.Shape s)
        {
            try
            {
                double turn = s.Rotation % 360;
                return Math.Abs(turn) > 0.001 || s.HorizontalFlip == True || s.VerticalFlip == True;
            }
            catch { return true; }
        }

        /// <summary>
        /// Whether PowerPoint draws the SVG picture beyond its frame (an outline): its EMF picture of it reaches out
        /// further than the half point it always adds around a picture (a 3 pt outline: 3.5 pt). The object model does
        /// not tell: an SVG picture says its line is visible, with no weight, outline or not.
        /// </summary>
        private static bool Outlined(PowerPoint.ShapeRange range, PowerPoint.Shape s, string emf)
        {
            try
            {
                RectD e;
                if (!TryEmfBounds(range, emf, out e)) return true;
                const double tol = 0.6;
                return e.X < s.Left - tol || e.Y < s.Top - tol || e.Right > s.Left + s.Width + tol || e.Bottom > s.Top + s.Height + tol;
            }
            catch (System.Runtime.InteropServices.COMException) { return true; }
        }

        /// <summary>
        /// PowerPoint's SVG of the selection, made from a temporary copy of the presentation, with each
        /// picture shown as stored replaced by the stored picture (all of its pixels; see
        /// <see cref="PictureSources"/>). Null when no picture of the selection is found in the copy.
        ///
        /// In the copy an invisible 1 pt square goes with the selection: PowerPoint draws a lone picture
        /// whose file says it has fewer than 96 pixels per inch at a wrong scale in its SVG (a 1 dpi TIFF
        /// from an electron microscope comes out 2 pt wide, holding a 64 x 48 pixel copy), never a picture
        /// with something beside it. The square is inside the picture, so it changes nothing else.
        ///
        /// Which of PowerPoint's embedded pictures belongs to which shape is found by exporting again with
        /// all of the pictures hidden but that one: what is new is its. Each replacement is checked against
        /// PowerPoint's copy (proportions and content) before it is made.
        ///
        /// SVG pictures are drawn by PowerPoint into its SVG with their bitmaps as small JPEGs too (a
        /// 361 x 361 micrograph shown 26 pt wide becomes 46 x 46 pixels). Their copies are found the same
        /// way, and each is given back the bitmap of the SVG picture it is a copy of (see
        /// <see cref="PictureSources.SvgBitmaps"/>). The square also makes PowerPoint draw a lone SVG
        /// picture, which it would write as stored: <paramref name="drawLone"/> asks for that.
        /// </summary>
        private static string SvgFromCopy(PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide,
                                          PowerPoint.ShapeRange range, bool isChildRange, string dir, bool drawLone)
        {
            HashSet<int> ids = SelectionIds(range, isChildRange);
            int slideId = slide.SlideID;
            string copyPath = Path.Combine(dir, "copy.pptx");
            pres.SaveCopyAs(copyPath, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, False);
            Dictionary<int, PictureSource> sources = PictureSources.Read(copyPath, slideId);
            Dictionary<int, PictureSources.SvgPicture> inner = PictureSources.ReadSvgBitmaps(copyPath, slideId);

            PowerPoint.Presentation copy = null;
            try
            {
                copy = app.Presentations.Open(copyPath, True, True, False);
                PowerPoint.Slide cs = copy.Slides.FindBySlideID(slideId);
                PowerPoint.Shapes shapes = cs.Shapes;

                // A selection inside a group: the rest of the group goes, so that the group draws only the selection.
                if (isChildRange)
                {
                    for (int i = shapes.Count; i >= 1; i--)
                    {
                        PowerPoint.Shape sh = shapes[i];
                        if (ids.Contains(sh.Id) || sh.Type != Office.MsoShapeType.msoGroup) continue;
                        PowerPoint.GroupShapes items = sh.GroupItems;
                        bool hit = false;
                        for (int j = 1; j <= items.Count && !hit; j++) hit = ids.Contains(items[j].Id);
                        if (!hit) continue;
                        ids.Add(sh.Id);
                        for (int j = items.Count; j >= 1; j--) if (!ids.Contains(items[j].Id)) items[j].Delete();
                    }
                }

                // the selection (top-level shapes), and the pictures in it that are shown as stored
                var keep = new List<int>();
                var pictures = new List<KeyValuePair<PowerPoint.Shape, PictureSource>>();
                var svgPictures = new List<KeyValuePair<PowerPoint.Shape, PictureSources.SvgPicture>>();
                PowerPoint.Shape anchor = null;          // a picture of the selection, shown as stored or not
                for (int i = 1; i <= shapes.Count; i++)
                {
                    PowerPoint.Shape sh = shapes[i];
                    bool group = sh.Type == Office.MsoShapeType.msoGroup;
                    bool inGroup = false;
                    if (group)
                    {
                        PowerPoint.GroupShapes items = sh.GroupItems;
                        for (int j = 1; j <= items.Count; j++)
                        {
                            PowerPoint.Shape item = items[j];
                            if (!ids.Contains(sh.Id) && !ids.Contains(item.Id)) continue;
                            inGroup = true;
                            if (anchor == null && IsPicture(item)) anchor = item;
                            PictureSource src;
                            if (sources.TryGetValue(item.Id, out src)) pictures.Add(new KeyValuePair<PowerPoint.Shape, PictureSource>(item, src));
                            PictureSources.SvgPicture inside;
                            if (inner.TryGetValue(item.Id, out inside)) svgPictures.Add(new KeyValuePair<PowerPoint.Shape, PictureSources.SvgPicture>(item, inside));
                        }
                    }
                    if (!ids.Contains(sh.Id) && !inGroup) continue;
                    keep.Add(i);
                    if (anchor == null && !group && IsPicture(sh)) anchor = sh;
                    PictureSource own;
                    if (!group && sources.TryGetValue(sh.Id, out own)) pictures.Add(new KeyValuePair<PowerPoint.Shape, PictureSource>(sh, own));
                    PictureSources.SvgPicture ownSvg;
                    if (!group && inner.TryGetValue(sh.Id, out ownSvg)) svgPictures.Add(new KeyValuePair<PowerPoint.Shape, PictureSources.SvgPicture>(sh, ownSvg));
                }
                if (keep.Count == 0) throw new InvalidOperationException(Strings.T("err.notfound"));
                // then no SVG picture is drawn on its own (written as stored) when the others are hidden
                if (anchor == null && svgPictures.Count > 0) anchor = svgPictures[0].Key;
                if (anchor == null && drawLone)
                {
                    foreach (int i in keep)
                    {
                        PowerPoint.Shape sh = shapes[i];
                        if (sh.Type != Office.MsoShapeType.msoGroup) { if (ids.Contains(sh.Id)) anchor = sh; }
                        else
                        {
                            PowerPoint.GroupShapes items = sh.GroupItems;
                            for (int j = 1; j <= items.Count && anchor == null; j++) if (ids.Contains(items[j].Id)) anchor = items[j];
                        }
                        if (anchor != null) break;
                    }
                }
                if (anchor == null) return null;

                PowerPoint.Shape helper = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle,
                    anchor.Left + anchor.Width / 2 - 0.5f, anchor.Top + anchor.Height / 2 - 0.5f, 1, 1);
                helper.Fill.Visible = False;
                helper.Line.Visible = False;
                keep.Add(shapes.Count);
                PowerPoint.ShapeRange all = shapes.Range(keep.ToArray());

                string tmp = Path.Combine(dir, "copy.svg");
                string svg = SvgText(all, tmp);
                if (pictures.Count == 0 && svgPictures.Count == 0) return svg;

                // which embedded picture is whose
                foreach (var p in pictures) p.Key.Visible = False;
                foreach (var g in svgPictures) g.Key.Visible = False;
                HashSet<string> others;
                try { others = new HashSet<string>(EmbeddedPictures(SvgText(all, tmp))); }
                catch (System.Runtime.InteropServices.COMException) { others = new HashSet<string>(); }     // nothing left to draw
                var done = new HashSet<string>();
                foreach (var p in pictures)
                {
                    p.Key.Visible = True;
                    List<string> mine = EmbeddedPictures(SvgText(all, tmp));
                    p.Key.Visible = False;
                    foreach (string uri in mine)
                    {
                        // with its closing quote, so that a picture's data that starts like another's is not taken for it
                        string quoted = uri + "\"";
                        if (others.Contains(uri) || done.Contains(uri) || svg.IndexOf(quoted, StringComparison.Ordinal) < 0) continue;
                        int comma = uri.IndexOf(',');
                        string better = PictureSources.DataUri(p.Value, Convert.FromBase64String(uri.Substring(comma + 1)));
                        if (better == null) continue;
                        svg = svg.Replace(quoted, better + "\"");
                        done.Add(uri);
                    }
                }

                // the bitmaps of SVG pictures: PowerPoint writes them in the order the SVG holds them
                foreach (var g in svgPictures)
                {
                    g.Key.Visible = True;
                    List<string> mine = EmbeddedPictures(SvgText(all, tmp));
                    g.Key.Visible = False;
                    mine.RemoveAll(others.Contains);
                    var bitmaps = new PictureSources.SvgBitmaps(g.Value.Bitmaps, g.Value.Stretch(g.Key.Width, g.Key.Height));
                    int next = 0;
                    foreach (string uri in mine)
                    {
                        string quoted = uri + "\"";
                        if (done.Contains(uri) || svg.IndexOf(quoted, StringComparison.Ordinal) < 0) continue;
                        byte[] shown = Convert.FromBase64String(uri.Substring(uri.IndexOf(',') + 1));
                        string better = null;
                        try
                        {
                            using (var ms = new MemoryStream(shown))
                            using (Image img = Image.FromStream(ms))
                            {
                                int j = bitmaps.Pick(img, next);
                                if (j >= 0) { next = j + 1; better = PictureSources.DataUri(new PictureSource { Data = bitmaps[j] }, shown); }
                            }
                        }
                        catch (ArgumentException) { }                                      // not a picture GDI+ reads
                        catch (System.Runtime.InteropServices.ExternalException) { }
                        if (better == null) continue;
                        svg = svg.Replace(quoted, better + "\"");
                        done.Add(uri);
                        LastSvgBitmaps++;
                    }
                }
                return svg;
            }
            finally
            {
                if (copy != null)
                {
                    try { copy.Saved = True; copy.Close(); } catch { }
                }
            }
        }

        private static string SvgText(PowerPoint.ShapeRange r, string tmp)
        {
            r.Export(tmp, SvgFormat);
            return File.ReadAllText(tmp, Encoding.UTF8);
        }

        private static readonly System.Text.RegularExpressions.Regex DataUriRx = new System.Text.RegularExpressions.Regex(
            "data:image/[a-z+.-]+;base64,[A-Za-z0-9+/=]+", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        /// <summary>The data URIs of the pictures embedded in an SVG.</summary>
        private static List<string> EmbeddedPictures(string svg)
        {
            var list = new List<string>();
            foreach (System.Text.RegularExpressions.Match m in DataUriRx.Matches(svg)) list.Add(m.Value);
            return list;
        }

        /// <summary>Ids of the selected shapes; for a selection inside a group, of the shapes in selected subgroups too.</summary>
        private static HashSet<int> SelectionIds(PowerPoint.ShapeRange range, bool isChildRange)
        {
            var ids = new HashSet<int>();
            int selected = range.Count;
            for (int i = 1; i <= selected; i++)
            {
                PowerPoint.Shape s = range[i];
                ids.Add(s.Id);
                if (isChildRange && s.Type == Office.MsoShapeType.msoGroup)
                {
                    PowerPoint.GroupShapes items = s.GroupItems;
                    for (int j = 1; j <= items.Count; j++) ids.Add(items[j].Id);
                }
            }
            return ids;
        }

        /// <summary>A picture, a picture placeholder holding one, or a shape filled with a picture; inside groups too.</summary>
        internal static bool HasPictures(PowerPoint.ShapeRange range)
        {
            int n = range.Count;
            for (int i = 1; i <= n; i++)
            {
                PowerPoint.Shape s = range[i];
                if (IsPicture(s)) return true;
                bool group = false;
                try { group = s.Type == Office.MsoShapeType.msoGroup; } catch { }
                if (!group) continue;
                PowerPoint.GroupShapes items = s.GroupItems;
                for (int j = 1; j <= items.Count; j++) if (IsPicture(items[j])) return true;
            }
            return false;
        }

        private const Office.MsoShapeType SvgGraphic = (Office.MsoShapeType)28;     // msoGraphic: an SVG picture

        /// <summary>An SVG picture, on its own or inside a group.</summary>
        internal static bool HasSvgPictures(PowerPoint.ShapeRange range)
        {
            int n = range.Count;
            for (int i = 1; i <= n; i++)
            {
                PowerPoint.Shape s = range[i];
                Office.MsoShapeType t;
                try { t = s.Type; } catch { continue; }
                if (t == SvgGraphic) return true;
                if (t != Office.MsoShapeType.msoGroup) continue;
                PowerPoint.GroupShapes items = s.GroupItems;
                for (int j = 1; j <= items.Count; j++)
                {
                    try { if (items[j].Type == SvgGraphic) return true; } catch { }
                }
            }
            return false;
        }

        private static bool IsPicture(PowerPoint.Shape s)
        {
            try
            {
                Office.MsoShapeType t = s.Type;
                if (t == Office.MsoShapeType.msoPicture || t == Office.MsoShapeType.msoLinkedPicture) return true;
                if (t == Office.MsoShapeType.msoPlaceholder && s.PlaceholderFormat.ContainedType == Office.MsoShapeType.msoPicture) return true;
                if (t == Office.MsoShapeType.msoGroup) return false;
            }
            catch { }
            try { return s.Fill.Type == Office.MsoFillType.msoFillPicture; }
            catch { return false; }
        }

        // ------------------------------------------------------------------ PNG / JPG

        private const int MaxImageSide = 20000;
        private const long MaxImagePixels = 120L * 1000 * 1000;

        /// <summary>
        /// Writes the shapes as a PNG or JPEG picture at the given resolution and returns its size in pixels.
        /// JPEG has no transparency, so a transparent background becomes white there.
        /// </summary>
        /// <param name="slideW">Slide width in points.</param>
        /// <param name="slideH">Slide height in points.</param>
        public static Size ExportImage(PowerPoint.ShapeRange range, float slideW, float slideH, string path,
                                       BackgroundOptions bg, int dpi, bool jpeg)
        {
            string dir = NewTempDir();
            try
            {
                // PowerPoint's own picture of the shapes: transparent, 96 pixels per inch, cropped to the visual bounds.
                string natural = Path.Combine(dir, "natural.png");
                range.Export(natural, PowerPoint.PpShapeFormat.ppShapeFormatPNG);
                Size n = ReadImageSize(natural);

                double scale = dpi / 96.0;
                int tw = Math.Max(1, (int)Math.Round(n.Width * scale)), th = Math.Max(1, (int)Math.Round(n.Height * scale));
                if (tw > MaxImageSide || th > MaxImageSide || (long)tw * th > MaxImagePixels)
                    throw new InvalidOperationException(Strings.T("err.toolarge", tw, th));

                string raw = natural;
                if (tw != n.Width || th != n.Height)
                {
                    // With ppScaleXY the two size arguments say how large the whole slide would be
                    // (the slide's own size in points = the natural 96 dpi picture), and the shapes scale with it.
                    raw = Path.Combine(dir, "scaled.png");
                    double pw = slideW * scale, ph = slideH * scale;
                    range.Export(raw, PowerPoint.PpShapeFormat.ppShapeFormatPNG,
                        Math.Max(1, (int)Math.Round(pw)), Math.Max(1, (int)Math.Round(ph)), PowerPoint.PpExportMode.ppScaleXY);

                    // Safety net in case another PowerPoint build measures those arguments differently:
                    // if the picture is clearly not the size we asked for, correct the arguments once.
                    Size got = ReadImageSize(raw);
                    double fx = (double)tw / got.Width, fy = (double)th / got.Height;
                    if (Math.Abs(fx - 1) > 0.03 || Math.Abs(fy - 1) > 0.03)
                    {
                        if (tw > 200 && th > 200 || got.Width > 200 && got.Height > 200)
                        {
                            range.Export(raw, PowerPoint.PpShapeFormat.ppShapeFormatPNG,
                                Math.Max(1, (int)Math.Round(pw * fx)), Math.Max(1, (int)Math.Round(ph * fy)), PowerPoint.PpExportMode.ppScaleXY);
                        }
                    }
                }

                // A transparent PNG is the picture PowerPoint just wrote, as it is. Only the resolution has to
                // be stamped into the file; decoding, redrawing and encoding it again would take as long as
                // PowerPoint took to make it.
                if (!jpeg && bg.Transparent)
                {
                    try
                    {
                        Size written = ReadImageSize(raw);
                        PngResolution.Copy(raw, path, dpi);
                        return written;
                    }
                    catch (InvalidDataException) { }        // not laid out like a PNG: take the long way
                }

                using (var fs = new FileStream(raw, FileMode.Open, FileAccess.Read))
                using (Image src = Image.FromStream(fs))
                {
                    bool opaque = jpeg || !bg.Transparent;
                    Color fillColor = bg.Transparent ? Color.White : Color.FromArgb(255, bg.Color);
                    using (var bmp = new Bitmap(src.Width, src.Height,
                        opaque ? System.Drawing.Imaging.PixelFormat.Format24bppRgb : System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                    {
                        using (Graphics g = Graphics.FromImage(bmp))
                        {
                            if (opaque) g.Clear(fillColor);
                            else
                            {
                                g.Clear(Color.Transparent);
                                g.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy;
                            }
                            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.NearestNeighbor;
                            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.Half;
                            g.DrawImage(src, new Rectangle(0, 0, src.Width, src.Height), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel);
                        }
                        // so that other programs place the picture at its true physical size
                        bmp.SetResolution(dpi, dpi);

                        if (jpeg)
                        {
                            System.Drawing.Imaging.ImageCodecInfo codec = null;
                            foreach (System.Drawing.Imaging.ImageCodecInfo c in System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders())
                                if (c.FormatID == System.Drawing.Imaging.ImageFormat.Jpeg.Guid) codec = c;
                            using (var ep = new System.Drawing.Imaging.EncoderParameters(1))
                            {
                                ep.Param[0] = new System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 95L);
                                bmp.Save(path, codec, ep);
                            }
                        }
                        else bmp.Save(path, System.Drawing.Imaging.ImageFormat.Png);
                        return bmp.Size;
                    }
                }
            }
            finally { TryDeleteDir(dir); }
        }

        private static Size ReadImageSize(string file)
        {
            if (!File.Exists(file)) throw new InvalidDataException(Strings.T("err.image"));
            using (var fs = new FileStream(file, FileMode.Open, FileAccess.Read))
            using (Image img = Image.FromStream(fs, false, false))
                return img.Size;
        }

        // ------------------------------------------------------------------ PDF

        /// <summary>
        /// Writes the shapes as a one-page vector PDF and returns the page size in points.
        /// Works on a temporary copy of the presentation, so the open document, its undo
        /// history and the clipboard are left untouched.
        /// </summary>
        /// <param name="isChildRange">True when <paramref name="range"/> holds shapes selected inside a group.</param>
        public static SizeD ExportPdf(PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide,
                                      PowerPoint.ShapeRange range, bool isChildRange, string path, BackgroundOptions bg)
        {
            // Shape ids survive the round trip through the copy; that is how we find the selection again.
            HashSet<int> ids = SelectionIds(range, isChildRange);
            int slideIndex = slide.SlideIndex;
            LastPdfFallback = null;

            string dir = NewTempDir();
            PowerPoint.Presentation copy = null;
            try
            {
                string copyPath = Path.Combine(dir, "copy.pptx");
                pres.SaveCopyAs(copyPath, PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, False);

                // the lines, texts and letters of SVG pictures in their places (see SvgPdfFix); PowerPoint's when that fails
                LastPdfTexts = LastPdfEnlarged = 0;
                LastPdfTextFallback = null;
                if (FixSvgText)
                {
                    try { LastPdfTexts = SvgPdfFix.FixCopy(copyPath, slide.SlideID, out LastPdfEnlarged); }
                    catch (Exception ex) { LastPdfTextFallback = ex; }
                }

                Dictionary<int, PictureSource> sources = null;
                var crops = new Dictionary<int, double[]>();
                if (HasPictures(range))
                {
                    try { sources = PictureSources.Read(copyPath, slide.SlideID, crops); }
                    catch (Exception ex) { LastPdfFallback = ex; }                    // PowerPoint's pictures, then
                }
                Dictionary<int, PictureSources.SvgPicture> inner = null;
                if (HasSvgPictures(range) || HasPictures(range))         // a shape can be filled with an SVG picture
                {
                    try { inner = PictureSources.ReadSvgBitmaps(copyPath, slide.SlideID); }
                    catch (Exception ex) { LastPdfFallback = ex; }
                }
                // read-only, untitled (keeps it out of "recent files"), without a window
                copy = app.Presentations.Open(copyPath, True, True, False);
                PowerPoint.Slide cs = copy.Slides[slideIndex];

                // ---- hide everything that is not selected
                var keepTop = new List<object>();
                PowerPoint.Shape partialGroup = null;
                var keepLeaves = new List<object>();
                PowerPoint.Shapes shapes = cs.Shapes;
                int n = shapes.Count;
                for (int i = 1; i <= n; i++)
                {
                    PowerPoint.Shape sh = shapes[i];
                    if (ids.Contains(sh.Id)) { keepTop.Add(i); continue; }

                    if (isChildRange && partialGroup == null && sh.Type == Office.MsoShapeType.msoGroup)
                    {
                        PowerPoint.GroupShapes items = sh.GroupItems;
                        int cnt = items.Count;
                        var hit = new List<object>();
                        for (int j = 1; j <= cnt; j++) if (ids.Contains(items[j].Id)) hit.Add(j);
                        if (hit.Count > 0)
                        {
                            for (int j = 1; j <= cnt; j++) if (!ids.Contains(items[j].Id)) items[j].Visible = False;
                            partialGroup = sh;
                            keepLeaves = hit;
                            continue;
                        }
                    }
                    Hide(sh);
                }

                bool child = partialGroup != null;
                if (!child && keepTop.Count == 0)
                    throw new InvalidOperationException(Strings.T("err.notfound"));

                // ---- slide background and master artwork
                try { cs.DisplayMasterShapes = False; } catch { }
                cs.FollowMasterBackground = False;
                PowerPoint.FillFormat fill = cs.Background.Fill;
                if (bg.Transparent)
                {
                    fill.Visible = False;          // PowerPoint then paints no page background into the PDF
                }
                else
                {
                    fill.Visible = True;
                    fill.Solid();
                    fill.ForeColor.RGB = ColorTranslator.ToOle(bg.Color);
                    fill.Transparency = 0f;
                }

                // ---- where is the selection drawn?
                string measureSvg = Path.Combine(dir, "measure.svg");
                RectD box = Measure(cs, child, partialGroup, keepTop, keepLeaves, measureSvg);

                // PowerPoint clips the PDF to the slide. If the selection reaches outside the slide,
                // make room (enlarging a slide never rescales its content) and move it inside.
                float sw = copy.PageSetup.SlideWidth, sh2 = copy.PageSetup.SlideHeight;
                const double eps = 0.05;
                if (box.X < -eps || box.Y < -eps || box.Right > sw + eps || box.Bottom > sh2 + eps)
                {
                    float needW = Math.Min(MaxSlide, Math.Max(sw, (float)Math.Ceiling(box.W) + 4f));
                    float needH = Math.Min(MaxSlide, Math.Max(sh2, (float)Math.Ceiling(box.H) + 4f));
                    if (needW > sw) copy.PageSetup.SlideWidth = needW;
                    if (needH > sh2) copy.PageSetup.SlideHeight = needH;
                    if (needW > sw || needH > sh2)
                    {
                        sw = copy.PageSetup.SlideWidth; sh2 = copy.PageSetup.SlideHeight;
                        box = Measure(cs, child, partialGroup, keepTop, keepLeaves, measureSvg);   // content was re-centred
                    }

                    float dx = 0, dy = 0;
                    if (box.X < 0) dx = (float)(-box.X + 2);
                    else if (box.Right > sw) dx = (float)(sw - box.Right - 2);
                    if (box.Y < 0) dy = (float)(-box.Y + 2);
                    else if (box.Bottom > sh2) dy = (float)(sh2 - box.Bottom - 2);
                    if (dx != 0 || dy != 0)
                    {
                        if (child)
                        {
                            if (dx != 0) partialGroup.IncrementLeft(dx);
                            if (dy != 0) partialGroup.IncrementTop(dy);
                        }
                        else
                        {
                            PowerPoint.ShapeRange all = cs.Shapes.Range(keepTop.ToArray());
                            if (dx != 0) all.IncrementLeft(dx);
                            if (dy != 0) all.IncrementTop(dy);
                        }
                        box = Measure(cs, child, partialGroup, keepTop, keepLeaves, measureSvg);
                    }
                }

                // ---- where the pictures shown as stored are, to give them all of their pixels in the PDF
                var targets = new List<PdfPictures.Target>();
                var areas = new List<PdfPictures.SvgArea>();
                if ((sources != null && sources.Count > 0) || (inner != null && inner.Count > 0))
                {
                    var shown = new List<PowerPoint.Shape>();
                    if (child) foreach (object j in keepLeaves) shown.Add(partialGroup.GroupItems[(int)j]);
                    foreach (object i in keepTop)
                    {
                        PowerPoint.Shape top = cs.Shapes[(int)i];
                        if (top.Type != Office.MsoShapeType.msoGroup) { shown.Add(top); continue; }
                        PowerPoint.GroupShapes items = top.GroupItems;
                        for (int j = 1; j <= items.Count; j++) shown.Add(items[j]);
                    }
                    foreach (PowerPoint.Shape s in shown)
                    {
                        PictureSource src;
                        PdfPictures.Target t;
                        PictureSources.SvgPicture svgPicture;
                        PdfPictures.SvgArea area;
                        if (inner != null && inner.TryGetValue(s.Id, out svgPicture) && TrySvgArea(s, svgPicture, out area)) areas.Add(area);
                        if (sources == null || !sources.TryGetValue(s.Id, out src) || !TryDrawnPicture(s, src, out t)) continue;
                        double[] cut;
                        if (crops.TryGetValue(s.Id, out cut)) t.Crop = cut;
                        targets.Add(t);
                    }
                }

                // ---- export that one slide and crop the page to the selection
                string pdfTmp = Path.Combine(dir, "slide.pdf");
                PowerPoint.PrintRange pr = copy.PrintOptions.Ranges.Add(slideIndex, slideIndex);
                copy.ExportAsFixedFormat(pdfTmp,
                    PowerPoint.PpFixedFormatType.ppFixedFormatTypePDF,
                    PowerPoint.PpFixedFormatIntent.ppFixedFormatIntentPrint,
                    False,                                                  // FrameSlides
                    PowerPoint.PpPrintHandoutOrder.ppPrintHandoutVerticalFirst,
                    PowerPoint.PpPrintOutputType.ppPrintOutputSlides,
                    True,                                                   // PrintHiddenSlides (the slide itself may be hidden)
                    pr,
                    PowerPoint.PpPrintRangeType.ppPrintSlideRange,
                    "",
                    false,                                                  // IncludeDocProperties
                    false,                                                  // KeepIRMSettings
                    false,                                                  // DocStructureTags
                    true,                                                   // BitmapMissingFonts
                    false,                                                  // UseISO19005_1
                    Type.Missing);

                SizeD size;
                byte[] whole = File.ReadAllBytes(pdfTmp);
                LastPdfPictures = 0;
                LastPdfBitmaps = 0;
                if (targets.Count > 0 || areas.Count > 0)
                {
                    int replaced, bitmapsBack;
                    try
                    {
                        whole = PdfPictures.Replace(whole, targets, areas, out replaced, out bitmapsBack);
                        LastPdfPictures = replaced;
                        LastPdfBitmaps = bitmapsBack;
                    }
                    catch (Exception ex) { LastPdfFallback = ex; }                    // PowerPoint's pictures are still a picture of it
                }
                byte[] cropped = PdfCropper.Crop(whole, box, sw, sh2, out size);
                File.WriteAllBytes(path, cropped);
                return size;
            }
            finally
            {
                if (copy != null)
                {
                    try { copy.Saved = True; copy.Close(); } catch { }
                }
                TryDeleteDir(dir);
            }
        }

        /// <summary>Why the last PDF keeps PowerPoint's pictures (null when it does not); for the tests.</summary>
        internal static Exception LastPdfFallback;

        /// <summary>How many of PowerPoint's images the last PDF has replaced; for the tests.</summary>
        internal static int LastPdfPictures;

        /// <summary>How many bitmaps of SVG pictures the last PDF has given back all of their pixels; for the tests.</summary>
        internal static int LastPdfBitmaps;

        /// <summary>
        /// How many texts of SVG pictures the last PDF has drawn in finer units, how many SVG pictures it has drawn
        /// larger (see SvgPdfFix), and why none when that failed; for the tests.
        /// </summary>
        internal static int LastPdfTexts, LastPdfEnlarged;
        internal static Exception LastPdfTextFallback;

        /// <summary>False makes PDFs with PowerPoint's own drawing of SVG pictures (lines, texts, letters); for the tests, to compare.</summary>
        internal static bool FixSvgText = true;

        /// <summary>
        /// Where PowerPoint draws a picture in a PDF: over the shape's frame (turned and flipped with it),
        /// whether the picture is cropped (the image is then the part that is left) or not, and the same
        /// for a picture filling a shape.
        /// </summary>
        private static bool TryDrawnPicture(PowerPoint.Shape s, PictureSource src, out PdfPictures.Target t)
        {
            t = null;
            try
            {
                double w = s.Width, h = s.Height;
                if (w <= 0 || h <= 0) return false;
                t = new PdfPictures.Target { CX = s.Left + w / 2.0, CY = s.Top + h / 2.0, W = w, H = h, Source = src };
                return true;
            }
            catch (System.Runtime.InteropServices.COMException) { return false; }
            catch (ArgumentException) { return false; }
        }

        /// <summary>The rectangle an SVG picture covers on the slide, turned with it, and the bitmaps it holds.</summary>
        private static bool TrySvgArea(PowerPoint.Shape s, PictureSources.SvgPicture picture, out PdfPictures.SvgArea area)
        {
            area = null;
            try
            {
                double w = s.Width, h = s.Height, r = s.Rotation * Math.PI / 180;
                if (w <= 0 || h <= 0) return false;
                double c = Math.Abs(Math.Cos(r)), n = Math.Abs(Math.Sin(r));
                double bw = w * c + h * n, bh = w * n + h * c;
                double cx = s.Left + w / 2.0, cy = s.Top + h / 2.0;
                area = new PdfPictures.SvgArea { Bounds = new RectD(cx - bw / 2, cy - bh / 2, bw, bh), Bitmaps = picture.Bitmaps, Stretch = picture.Stretch(w, h) };
                return true;
            }
            catch (System.Runtime.InteropServices.COMException) { return false; }
            catch (ArgumentException) { return false; }
        }

        private static void Hide(PowerPoint.Shape sh)
        {
            try { sh.Visible = False; }
            catch
            {
                try { sh.Delete(); } catch { }
            }
        }

        /// <summary>Visual bounding box (slide points) of the kept shapes inside the temporary copy.</summary>
        private static RectD Measure(PowerPoint.Slide cs, bool child, PowerPoint.Shape partialGroup,
                                     List<object> keepTop, List<object> keepLeaves, string tmpSvg)
        {
            PowerPoint.ShapeRange r = child
                ? partialGroup.GroupItems.Range(keepLeaves.ToArray())
                : cs.Shapes.Range(keepTop.ToArray());
            return MeasureVisualBounds(r, tmpSvg);
        }

        /// <summary>
        /// The rectangle PowerPoint itself uses when it saves shapes as a picture.
        /// Read from the SVG it writes; an EMF header is the fallback.
        ///
        /// With pictures, the EMF's rectangle is read too: PowerPoint draws a lone picture whose file says
        /// it has fewer than 96 pixels per inch at a wrong scale in its SVG (a 1 dpi TIFF from an electron
        /// microscope comes out 2 pt wide), never in its EMF. Otherwise the two agree to a fraction of a
        /// point, effects included; when they do not, the EMF is right.
        /// </summary>
        public static RectD MeasureVisualBounds(PowerPoint.ShapeRange r, string tmpSvg)
        {
            r.Export(tmpSvg, SvgFormat);
            RectD b;
            bool fromSvg = SvgTools.TryReadBounds(File.ReadAllText(tmpSvg, Encoding.UTF8), out b);
            if (fromSvg && !HasPictures(r)) return b;

            RectD e;
            bool fromEmf = TryEmfBounds(r, Path.ChangeExtension(tmpSvg, ".emf"), out e);
            if (fromSvg && (!fromEmf || Agree(b, e))) return b;
            if (fromEmf) return e;
            throw new InvalidDataException(Strings.T("err.bounds"));
        }

        private static bool TryEmfBounds(PowerPoint.ShapeRange r, string emf, out RectD bounds)
        {
            bounds = new RectD();
            r.Export(emf, PowerPoint.PpShapeFormat.ppShapeFormatEMF);
            byte[] hdr = new byte[40];
            using (FileStream fs = File.OpenRead(emf))
            {
                if (fs.Read(hdr, 0, hdr.Length) < hdr.Length) return false;
            }
            // ENHMETAHEADER.rclFrame: picture frame in 0.01 mm, in slide coordinates
            const double k = 72.0 / 2540.0;
            double l = BitConverter.ToInt32(hdr, 24) * k, t = BitConverter.ToInt32(hdr, 28) * k;
            double rr = BitConverter.ToInt32(hdr, 32) * k, bb = BitConverter.ToInt32(hdr, 36) * k;
            if (rr <= l || bb <= t) return false;
            bounds = new RectD(l, t, rr - l, bb - t);
            return true;
        }

        /// <summary>The same rectangle, give or take the SVG's rounding to whole pixels.</summary>
        private static bool Agree(RectD a, RectD b)
        {
            double tol = 1.5 + 0.01 * Math.Max(b.W, b.H);
            return Math.Abs(a.X - b.X) <= tol && Math.Abs(a.Y - b.Y) <= tol
                && Math.Abs(a.Right - b.Right) <= tol && Math.Abs(a.Bottom - b.Bottom) <= tol;
        }

        // ------------------------------------------------------------------ temp files

        internal static string NewTempDir()
        {
            string dir = Path.Combine(Path.GetTempPath(), "PptSelectionExport", Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(dir);
            return dir;
        }

        internal static void TryDeleteDir(string dir)
        {
            try { Directory.Delete(dir, true); } catch { }
        }
    }
}
