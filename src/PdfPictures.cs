using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;

namespace PptSelectionExport
{
    /// <summary>
    /// Puts the stored pictures in place of PowerPoint's copies in the one-page PDF it wrote.
    ///
    /// PowerPoint writes every picture into a PDF as a JPEG (or, for grey ones, a compressed grey
    /// image), at most about 200 pixels per inch unless the presentation keeps pictures at high
    /// fidelity: a 6000 x 4000 micrograph shown 300 pt wide keeps 833 x 555 pixels. The image is the
    /// part of the picture its crop leaves, and it is drawn by mapping its unit square onto the shape's
    /// frame (rotation and flips are in that mapping, not in the pixels). So a stored picture can take
    /// its place as it is when it is not cropped; when it is, a form XObject takes the image's place and
    /// draws the whole stored picture so that the part left by the crop fills the unit square, clipped
    /// to it.
    ///
    /// Which image is which picture: the page's content is followed (q, Q, cm and Do, into form
    /// XObjects too) to where each image is drawn; an image drawn over the frame of a picture of the
    /// selection, at its size, is that picture's. It is then checked against the stored picture (the
    /// part left by the crop: proportions and content, as for the SVG). Images that match no picture
    /// (a shadow drawn as a bitmap, a recoloured picture) or more than one stay as PowerPoint wrote them.
    ///
    /// The new images are appended as a standard incremental update, as <see cref="PdfCropper"/> does:
    /// the original bytes are not changed. A stored JPEG goes in as it is, an 8-bit PNG with its own
    /// compressed data, anything else (TIFF, BMP, PNG with transparency...) as lossless compressed
    /// pixels, grey pictures as grey, transparency as a soft mask.
    /// </summary>
    internal static class PdfPictures
    {
        /// <summary>A picture of the selection: where it is drawn (its frame), in slide points (y down), and what is stored.</summary>
        internal sealed class Target
        {
            public double CX, CY, W, H;
            public PictureSource Source;
            /// <summary>Left, top, right, bottom cut off, as fractions of the stored picture; null when it is not cropped.</summary>
            public double[] Crop;
        }

        /// <summary>
        /// An SVG picture of the selection: the rectangle it covers (slide points, y down; turned with it) and the
        /// bitmaps it holds, in order. PowerPoint draws each of them as an image of about 200 pixels per inch.
        /// </summary>
        internal sealed class SvgArea
        {
            public RectD Bounds;
            public List<byte[]> Bitmaps;
            /// <summary>How much wider for its height the picture is drawn than its file is.</summary>
            public double Stretch = 1;
        }

        private static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

        /// <summary>
        /// The PDF with the pictures replaced (the same array when none is); <paramref name="replaced"/> counts them.
        /// The images drawn inside an SVG picture's rectangle, and inside no other's, are its bitmaps: in the
        /// order they are drawn, as the SVG holds them, each checked as for the SVG (see
        /// <see cref="PictureSources.SvgBitmaps"/>); <paramref name="bitmapsBack"/> counts those replaced.
        /// </summary>
        public static byte[] Replace(byte[] pdf, IList<Target> targets, IList<SvgArea> areas, out int replaced, out int bitmapsBack)
        {
            replaced = bitmapsBack = 0;
            if (targets.Count == 0 && areas.Count == 0) return pdf;
            var file = new PdfFile(pdf);
            int pageNum = file.FindPage();
            var page = file.Get(pageNum) as Dictionary<string, object>;
            if (page == null) throw new InvalidDataException("page");

            double x0 = 0, y1 = 0;
            var box = file.Resolve(Value(page, "MediaBox")) as List<object>;
            if (box == null || box.Count != 4) throw new InvalidDataException("MediaBox");
            x0 = Num(box[0]); y1 = Num(box[3]);

            // where each image is drawn
            var draws = new List<Draw>();
            var resources = file.Resolve(Value(page, "Resources")) as Dictionary<string, object>;
            object contents = file.Resolve(Value(page, "Contents"));
            var parts = contents is List<object> ? (List<object>)contents : new List<object> { Value(page, "Contents") };
            using (var all = new MemoryStream())
            {
                foreach (object part in parts)
                {
                    var r = part as PdfRef;
                    PdfStream s = r == null ? null : file.Get(r.Num) as PdfStream;
                    byte[] data = s == null ? null : file.Decode(s);
                    if (data == null) throw new InvalidDataException("content");
                    all.Write(data, 0, data.Length);
                    all.WriteByte((byte)'\n');
                }
                Run(file, all.ToArray(), resources, Identity, draws, 0);
            }

            // whose they are
            var chosen = new Dictionary<int, Target>();
            var conflict = new HashSet<int>();
            foreach (Draw d in draws)
            {
                double[] m = d.M;
                double cx = 0.5 * m[0] + 0.5 * m[2] + m[4] - x0, cy = y1 - (0.5 * m[1] + 0.5 * m[3] + m[5]);
                double w = Math.Sqrt(m[0] * m[0] + m[1] * m[1]), h = Math.Sqrt(m[2] * m[2] + m[3] * m[3]);
                foreach (Target t in targets)
                {
                    double tol = 1.5 + 0.01 * Math.Max(t.W, t.H);
                    if (Math.Abs(cx - t.CX) > tol || Math.Abs(cy - t.CY) > tol || Math.Abs(w - t.W) > tol || Math.Abs(h - t.H) > tol) continue;
                    Target had;
                    if (chosen.TryGetValue(d.Obj, out had) && (had.Source.Data != t.Source.Data || !SameCrop(had.Crop, t.Crop))) conflict.Add(d.Obj);
                    else chosen[d.Obj] = t;
                }
            }

            // the new images
            var objects = new SortedDictionary<int, byte[]>();
            int next = file.Size;
            foreach (KeyValuePair<int, Target> c in chosen)
            {
                if (conflict.Contains(c.Key)) continue;
                var shown = file.Get(c.Key) as PdfStream;
                if (shown == null) continue;
                Replacement rep = null;
                using (Bitmap seen = Shown(file, shown))
                {
                    if (seen == null) continue;
                    try
                    {
                        using (var ms = new MemoryStream(c.Value.Source.Data))
                        using (Image img = Image.FromStream(ms, false, false))
                        {
                            RotateFlipType turn;
                            if (PictureSources.Matches(img, seen, c.Value.Crop, out turn)) rep = Build(c.Value.Source.Data, img, turn);
                        }
                    }
                    catch (ArgumentException) { }               // GDI+ cannot read the stored picture
                    catch (System.Runtime.InteropServices.ExternalException) { }
                    catch (OutOfMemoryException) { }
                }
                if (rep == null) continue;

                string dict = rep.Dict;
                if (rep.Mask != null)
                {
                    int maskNum = next++;
                    objects[maskNum] = Obj(maskNum, 0, rep.Mask.Dict, rep.Mask.Data);
                    dict += "/SMask " + maskNum + " 0 R";
                }
                double[] cut = c.Value.Crop;
                if (cut == null) objects[c.Key] = Obj(c.Key, file.Gen(c.Key), dict, rep.Data);
                else
                {
                    // PowerPoint's image is the part left by the crop. In its place: a form that draws the whole
                    // stored picture so that this part fills the unit square, clipped to it (its bounding box)
                    int whole = next++;
                    objects[whole] = Obj(whole, 0, dict, rep.Data);
                    double sx = 1 / (1 - cut[0] - cut[2]), sy = 1 / (1 - cut[1] - cut[3]);
                    string draw = "q " + F(sx) + " 0 0 " + F(sy) + " " + F(-cut[0] * sx) + " " + F(-cut[3] * sy) + " cm /Im Do Q\n";
                    objects[c.Key] = Obj(c.Key, file.Gen(c.Key), "/Type/XObject/Subtype/Form/BBox[0 0 1 1]/Resources<</XObject<</Im " + whole + " 0 R>>>>", Latin1.GetBytes(draw));
                }
                replaced++;
            }

            // the bitmaps of SVG pictures
            var inside = new List<Draw>[areas.Count];
            for (int a = 0; a < areas.Count; a++) inside[a] = new List<Draw>();
            foreach (Draw d in draws)
            {
                if (chosen.ContainsKey(d.Obj)) continue;                            // a picture's
                double[] m = d.M;
                double cx = 0.5 * m[0] + 0.5 * m[2] + m[4] - x0, cy = y1 - (0.5 * m[1] + 0.5 * m[3] + m[5]);
                int hit = -1, hits = 0;
                for (int a = 0; a < areas.Count; a++)
                {
                    RectD r = areas[a].Bounds;
                    if (cx < r.X - 0.5 || cx > r.Right + 0.5 || cy < r.Y - 0.5 || cy > r.Bottom + 0.5) continue;
                    hit = a;
                    hits++;
                }
                if (hits == 1) inside[hit].Add(d);
            }
            var given = new Dictionary<int, byte[]>();
            var clash = new HashSet<int>();
            for (int a = 0; a < areas.Count; a++)
            {
                if (inside[a].Count == 0) continue;
                var bitmaps = new PictureSources.SvgBitmaps(areas[a].Bitmaps, areas[a].Stretch);
                int following = 0;                  // the bitmap after the one the last image was of
                foreach (Draw d in inside[a])
                {
                    int obj = d.Obj;
                    var shown = file.Get(obj) as PdfStream;
                    if (shown == null) continue;
                    int j;
                    using (Bitmap seen = Shown(file, shown))
                    {
                        if (seen == null) continue;
                        j = bitmaps.Pick(seen, following);
                    }
                    if (j < 0) continue;
                    following = j + 1;
                    // one image drawn twice (PowerPoint keeps a bitmap two SVG pictures hold once): the same bitmap both times
                    byte[] had;
                    if (given.TryGetValue(obj, out had) && !SameBytes(had, bitmaps[j])) clash.Add(obj);
                    else given[obj] = bitmaps[j];
                }
            }
            foreach (KeyValuePair<int, byte[]> g in given)
            {
                if (clash.Contains(g.Key) || objects.ContainsKey(g.Key)) continue;
                Replacement rep = null;
                try
                {
                    using (var ms = new MemoryStream(g.Value))
                    using (Image img = Image.FromStream(ms, false, false))
                        rep = Build(g.Value, img, RotateFlipType.RotateNoneFlipNone);
                }
                catch (ArgumentException) { }
                catch (System.Runtime.InteropServices.ExternalException) { }
                catch (OutOfMemoryException) { }
                if (rep == null) continue;
                string dict = rep.Dict;
                if (rep.Mask != null)
                {
                    int maskNum = next++;
                    objects[maskNum] = Obj(maskNum, 0, rep.Mask.Dict, rep.Mask.Data);
                    dict += "/SMask " + maskNum + " 0 R";
                }
                objects[g.Key] = Obj(g.Key, file.Gen(g.Key), dict, rep.Data);
                bitmapsBack++;
            }

            if (objects.Count == 0) return pdf;
            return Append(pdf, file, objects, next);
        }

        private static bool SameBytes(byte[] a, byte[] b)
        {
            if (a == b) return true;
            if (a.Length != b.Length) return false;
            for (int i = 0; i < a.Length; i++) if (a[i] != b[i]) return false;
            return true;
        }

        private static bool SameCrop(double[] a, double[] b)
        {
            if (a == null || b == null) return a == b;
            for (int i = 0; i < 4; i++) if (Math.Abs(a[i] - b[i]) > 1e-9) return false;
            return true;
        }

        private static string F(double v)
        {
            return v.ToString("0.########", CultureInfo.InvariantCulture);
        }

        // ------------------------------------------------------------------ following the content

        private sealed class Draw
        {
            public int Obj;
            public double[] M;
        }

        private static readonly double[] Identity = { 1, 0, 0, 1, 0, 0 };

        /// <summary>m × ctm: the matrix of "m cm" applied inside ctm.</summary>
        private static double[] Mul(double[] m, double[] c)
        {
            return new[]
            {
                m[0] * c[0] + m[1] * c[2], m[0] * c[1] + m[1] * c[3],
                m[2] * c[0] + m[3] * c[2], m[2] * c[1] + m[3] * c[3],
                m[4] * c[0] + m[5] * c[2] + c[4], m[4] * c[1] + m[5] * c[3] + c[5],
            };
        }

        private static void Run(PdfFile file, byte[] content, Dictionary<string, object> resources, double[] ctm, List<Draw> draws, int depth)
        {
            var lx = new Lexer(content, 0);
            var operands = new List<object>();
            var saved = new Stack<double[]>();
            while (true)
            {
                object t = lx.Value(true);
                if (t == null)
                {
                    if (lx.AtEnd) break;
                    operands.Add(null);                                         // null, or a stray closing bracket
                    continue;
                }
                var op = t as PdfOp;
                if (op == null) { operands.Add(t); continue; }
                switch (op.V)
                {
                    case "q": saved.Push(ctm); break;
                    case "Q": if (saved.Count > 0) ctm = saved.Pop(); break;
                    case "cm":
                        if (operands.Count >= 6)
                        {
                            var m = new double[6];
                            bool ok = true;
                            for (int i = 0; i < 6; i++)
                            {
                                object o = operands[operands.Count - 6 + i];
                                if (o is double) m[i] = (double)o; else ok = false;
                            }
                            if (ok) ctm = Mul(m, ctm);
                        }
                        break;
                    case "Do":
                        if (operands.Count >= 1 && operands[operands.Count - 1] is PdfName)
                            DrawObject(file, ((PdfName)operands[operands.Count - 1]).V, resources, ctm, draws, depth);
                        break;
                    case "BI": lx.SkipInlineImage(); break;
                }
                operands.Clear();
            }
        }

        private static void DrawObject(PdfFile file, string name, Dictionary<string, object> resources, double[] ctm, List<Draw> draws, int depth)
        {
            if (resources == null) return;
            var xobjects = file.Resolve(Value(resources, "XObject")) as Dictionary<string, object>;
            var r = xobjects == null ? null : Value(xobjects, name) as PdfRef;
            var s = r == null ? null : file.Get(r.Num) as PdfStream;
            if (s == null) return;
            var sub = file.Resolve(Value(s.Dict, "Subtype")) as PdfName;
            if (sub == null) return;
            if (sub.V == "Image") draws.Add(new Draw { Obj = r.Num, M = ctm });
            else if (sub.V == "Form" && depth < 8)
            {
                byte[] data = file.Decode(s);
                if (data == null) return;
                double[] m = Identity;
                var mat = file.Resolve(Value(s.Dict, "Matrix")) as List<object>;
                if (mat != null && mat.Count == 6) { m = new double[6]; for (int i = 0; i < 6; i++) m[i] = Num(file.Resolve(mat[i])); }
                var own = file.Resolve(Value(s.Dict, "Resources")) as Dictionary<string, object>;
                Run(file, data, own ?? resources, Mul(m, ctm), draws, depth + 1);
            }
        }

        // ------------------------------------------------------------------ PowerPoint's image, to compare

        /// <summary>PowerPoint's image over mid grey (as the stored picture is compared), or null when it is not one we read.</summary>
        private static Bitmap Shown(PdfFile file, PdfStream s)
        {
            int w = (int)Num(file.Resolve(Value(s.Dict, "Width"))), h = (int)Num(file.Resolve(Value(s.Dict, "Height")));
            if (w <= 0 || h <= 0 || (long)w * h > 50L * 1000 * 1000) return null;
            object filter = file.Resolve(Value(s.Dict, "Filter"));
            var fl = filter as List<object>;
            if (fl != null && fl.Count == 1) filter = fl[0];
            string f = filter is PdfName ? ((PdfName)filter).V : null;

            Bitmap bmp = null;
            try
            {
                if (f == "DCTDecode")
                {
                    using (var ms = new MemoryStream(file.Raw(s)))
                    using (Image img = Image.FromStream(ms))
                    {
                        bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
                        using (Graphics g = Graphics.FromImage(bmp)) g.DrawImage(img, new Rectangle(0, 0, w, h));
                    }
                }
                else
                {
                    byte[] px = file.Decode(s);
                    var cs = file.Resolve(Value(s.Dict, "ColorSpace")) as PdfName;
                    int bits = (int)Num(file.Resolve(Value(s.Dict, "BitsPerComponent")));
                    int n = cs == null ? 0 : cs.V == "DeviceGray" ? 1 : cs.V == "DeviceRGB" ? 3 : 0;
                    if (px == null || n == 0 || bits != 8 || px.Length < (long)w * h * n) return null;
                    bmp = FromRaw(px, w, h, n);
                }
            }
            catch (ArgumentException) { if (bmp != null) bmp.Dispose(); return null; }              // GDI+ cannot read it (CMYK, ...)
            catch (System.Runtime.InteropServices.ExternalException) { if (bmp != null) bmp.Dispose(); return null; }

            // over grey with its soft mask; with /Matte [0 0 0] the colours are already multiplied by the alpha
            var maskRef = Value(s.Dict, "SMask") as PdfRef;
            var mask = maskRef == null ? null : file.Get(maskRef.Num) as PdfStream;
            if (mask != null)
            {
                int mw = (int)Num(file.Resolve(Value(mask.Dict, "Width"))), mh = (int)Num(file.Resolve(Value(mask.Dict, "Height")));
                byte[] a = file.Decode(mask);
                if (a != null && mw == w && mh == h && a.Length >= (long)w * h)
                {
                    bool matte = Value(mask.Dict, "Matte") != null;
                    BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadWrite, PixelFormat.Format24bppRgb);
                    try
                    {
                        var row = new byte[w * 3];
                        for (int y = 0; y < h; y++)
                        {
                            IntPtr p = new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride);
                            System.Runtime.InteropServices.Marshal.Copy(p, row, 0, row.Length);
                            for (int x = 0; x < w; x++)
                            {
                                int al = a[y * w + x];
                                for (int c = 0; c < 3; c++)
                                {
                                    int v = row[x * 3 + c];
                                    row[x * 3 + c] = (byte)(matte ? Math.Min(255, v + (255 - al) * 128 / 255) : (v * al + 128 * (255 - al)) / 255);
                                }
                            }
                            System.Runtime.InteropServices.Marshal.Copy(row, 0, p, row.Length);
                        }
                    }
                    finally { bmp.UnlockBits(d); }
                }
            }
            return bmp;
        }

        private static Bitmap FromRaw(byte[] px, int w, int h, int n)
        {
            var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
            BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            try
            {
                var row = new byte[w * 3];
                for (int y = 0; y < h; y++)
                {
                    for (int x = 0; x < w; x++)
                    {
                        int i = (y * w + x) * n;
                        // GDI+ keeps blue first
                        if (n == 1) { row[x * 3] = row[x * 3 + 1] = row[x * 3 + 2] = px[i]; }
                        else { row[x * 3] = px[i + 2]; row[x * 3 + 1] = px[i + 1]; row[x * 3 + 2] = px[i]; }
                    }
                    System.Runtime.InteropServices.Marshal.Copy(row, 0, new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row.Length);
                }
            }
            finally { bmp.UnlockBits(d); }
            return bmp;
        }

        // ------------------------------------------------------------------ the stored picture, for the PDF

        private sealed class Replacement
        {
            public string Dict;           // without << >>, /Length, /SMask
            public byte[] Data;
            public Replacement Mask;
        }

        private static Replacement Build(byte[] data, Image img, RotateFlipType turn)
        {
            bool upright = turn == RotateFlipType.RotateNoneFlipNone;
            int w, h, comps, bits;
            if (upright && PictureSources.IsJpeg(data) && JpegInfo(data, out w, out h, out comps, out bits) && bits == 8 && (comps == 1 || comps == 3))
            {
                // a PDF reader does not turn a JPEG by its EXIF orientation: the pixels as stored, as PowerPoint's own
                return new Replacement
                {
                    Dict = ImageDict(w, h, comps == 1 ? "DeviceGray" : "DeviceRGB") + "/Filter/DCTDecode/Interpolate true",
                    Data = data,
                };
            }
            byte[] idat; int colors;
            if (upright && PictureSources.IsPng(data) && PngData(data, out w, out h, out colors, out idat))
            {
                return new Replacement
                {
                    Dict = ImageDict(w, h, colors == 1 ? "DeviceGray" : "DeviceRGB") + "/Filter/FlateDecode/Interpolate true"
                         + "/DecodeParms<</Predictor 15/Colors " + colors + "/BitsPerComponent 8/Columns " + w + ">>",
                    Data = idat,
                };
            }

            // the pixels: grey when the picture is grey, with a soft mask when it is transparent anywhere
            using (var bmp = new Bitmap(img.Width, img.Height, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.CompositingMode = System.Drawing.Drawing2D.CompositingMode.SourceCopy;
                    g.DrawImage(img, new Rectangle(0, 0, img.Width, img.Height), 0, 0, img.Width, img.Height, GraphicsUnit.Pixel);
                }
                if (!upright) bmp.RotateFlip(turn);
                w = bmp.Width; h = bmp.Height;
                BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                bool grey = true, opaque = true;
                byte[] color, alpha;
                try
                {
                    // row by row, twice: first what the picture is, then its pixels (a copy of them all would double the memory)
                    var row = new byte[w * 4];
                    for (int y = 0; y < h && (grey || opaque); y++)
                    {
                        System.Runtime.InteropServices.Marshal.Copy(new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row, 0, row.Length);
                        for (int i = 0; i < row.Length; i += 4)
                        {
                            if (row[i] != row[i + 1] || row[i + 1] != row[i + 2]) grey = false;
                            if (row[i + 3] != 255) opaque = false;
                        }
                    }
                    int n = grey ? 1 : 3;
                    color = new byte[(long)w * h * n];
                    alpha = opaque ? null : new byte[(long)w * h];
                    for (int y = 0, j = 0, k = 0; y < h; y++)
                    {
                        System.Runtime.InteropServices.Marshal.Copy(new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row, 0, row.Length);
                        for (int i = 0; i < row.Length; i += 4, k++)
                        {
                            if (grey) color[j++] = row[i];
                            else { color[j++] = row[i + 2]; color[j++] = row[i + 1]; color[j++] = row[i]; }
                            if (alpha != null) alpha[k] = row[i + 3];
                        }
                    }
                }
                finally { bmp.UnlockBits(d); }
                var rep = new Replacement
                {
                    Dict = ImageDict(w, h, grey ? "DeviceGray" : "DeviceRGB") + "/Filter/FlateDecode/Interpolate true",
                    Data = Zlib(color),
                };
                if (alpha != null) rep.Mask = new Replacement { Dict = ImageDict(w, h, "DeviceGray") + "/Filter/FlateDecode", Data = Zlib(alpha) };
                return rep;
            }
        }

        private static string ImageDict(int w, int h, string colorSpace)
        {
            return "/Type/XObject/Subtype/Image/Width " + w + "/Height " + h + "/ColorSpace/" + colorSpace + "/BitsPerComponent 8";
        }

        /// <summary>Size, components and precision from a JPEG's frame header (baseline, extended or progressive only).</summary>
        private static bool JpegInfo(byte[] j, out int w, out int h, out int comps, out int bits)
        {
            w = h = comps = bits = 0;
            int p = 2;
            while (p + 4 <= j.Length)
            {
                if (j[p] != 0xFF) return false;
                int m = j[p + 1];
                if (m == 0xFF) { p++; continue; }
                if (m == 0xD8 || (m >= 0xD0 && m <= 0xD7) || m == 0x01) { p += 2; continue; }
                int len = (j[p + 2] << 8) | j[p + 3];
                if (m == 0xC0 || m == 0xC1 || m == 0xC2)
                {
                    if (p + 10 > j.Length) return false;
                    bits = j[p + 4]; h = (j[p + 5] << 8) | j[p + 6]; w = (j[p + 7] << 8) | j[p + 8]; comps = j[p + 9];
                    return w > 0 && h > 0;
                }
                if ((m >= 0xC3 && m <= 0xCF && m != 0xC4 && m != 0xC8 && m != 0xCC) || m == 0xDA || m == 0xD9) return false;   // other codings, or no frame header first
                p += 2 + len;
            }
            return false;
        }

        /// <summary>
        /// An 8-bit grey or RGB PNG without interlacing or transparency: its size, colours and compressed data,
        /// which a PDF reads as it is (Flate with the PNG predictors).
        /// </summary>
        private static bool PngData(byte[] png, out int w, out int h, out int colors, out byte[] idat)
        {
            w = h = colors = 0; idat = null;
            if (png.Length < 33) return false;
            w = (png[16] << 24) | (png[17] << 16) | (png[18] << 8) | png[19];
            h = (png[20] << 24) | (png[21] << 16) | (png[22] << 8) | png[23];
            int depth = png[24], type = png[25], interlace = png[28];
            if (depth != 8 || interlace != 0 || (type != 0 && type != 2) || w <= 0 || h <= 0) return false;
            colors = type == 0 ? 1 : 3;
            using (var ms = new MemoryStream())
            {
                int p = 8;
                while (p + 12 <= png.Length)
                {
                    int len = (png[p] << 24) | (png[p + 1] << 16) | (png[p + 2] << 8) | png[p + 3];
                    if (len < 0 || p + 12L + len > png.Length) return false;
                    string kind = Latin1.GetString(png, p + 4, 4);
                    if (kind == "tRNS") return false;                       // a transparent colour: not a plain image in a PDF
                    if (kind == "IDAT") ms.Write(png, p + 8, len);
                    if (kind == "IEND") break;
                    p += 12 + len;
                }
                idat = ms.ToArray();
            }
            return idat.Length > 0;
        }

        /// <summary>zlib (RFC 1950) around .NET's raw deflate, as /FlateDecode wants it.</summary>
        private static byte[] Zlib(byte[] data)
        {
            using (var ms = new MemoryStream())
            {
                ms.WriteByte(0x78); ms.WriteByte(0x9C);
                using (var z = new DeflateStream(ms, CompressionMode.Compress, true)) z.Write(data, 0, data.Length);
                uint a = 1, b = 0;
                foreach (byte x in data) { a = (a + x) % 65521; b = (b + a) % 65521; }
                uint adler = (b << 16) | a;
                ms.WriteByte((byte)(adler >> 24)); ms.WriteByte((byte)(adler >> 16)); ms.WriteByte((byte)(adler >> 8)); ms.WriteByte((byte)adler);
                return ms.ToArray();
            }
        }

        // ------------------------------------------------------------------ writing

        private static byte[] Obj(int num, int gen, string dict, byte[] data)
        {
            using (var ms = new MemoryStream())
            {
                byte[] head = Latin1.GetBytes(num + " " + gen + " obj\r\n<<" + dict + "/Length " + data.Length + ">>\r\nstream\r\n");
                ms.Write(head, 0, head.Length);
                ms.Write(data, 0, data.Length);
                byte[] tail = Latin1.GetBytes("\r\nendstream\r\nendobj\r\n");
                ms.Write(tail, 0, tail.Length);
                return ms.ToArray();
            }
        }

        private static byte[] Append(byte[] pdf, PdfFile file, SortedDictionary<int, byte[]> objects, int next)
        {
            using (var ms = new MemoryStream(pdf.Length + 1024))
            {
                ms.Write(pdf, 0, pdf.Length);
                if (pdf[pdf.Length - 1] != '\n' && pdf[pdf.Length - 1] != '\r') { ms.WriteByte((byte)'\r'); ms.WriteByte((byte)'\n'); }
                var offsets = new SortedDictionary<int, long>();
                foreach (KeyValuePair<int, byte[]> o in objects)
                {
                    offsets[o.Key] = ms.Position;
                    ms.Write(o.Value, 0, o.Value.Length);
                }
                long xref = ms.Position;
                var sb = new StringBuilder("xref\r\n");
                foreach (KeyValuePair<int, long> o in offsets)
                    sb.Append(o.Key).Append(" 1\r\n").Append(o.Value.ToString("D10", CultureInfo.InvariantCulture)).Append(' ')
                      .Append(file.Gen(o.Key).ToString("D5", CultureInfo.InvariantCulture)).Append(" n\r\n");
                sb.Append("trailer\r\n<</Size ").Append(Math.Max(next, file.Size)).Append(file.TrailerRest)
                  .Append("/Prev ").Append(file.StartXref).Append(">>\r\nstartxref\r\n").Append(xref).Append("\r\n%%EOF\r\n");
                byte[] t = Latin1.GetBytes(sb.ToString());
                ms.Write(t, 0, t.Length);
                return ms.ToArray();
            }
        }

        // ------------------------------------------------------------------ reading a PDF (the tests read with it too)

        internal sealed class PdfRef { public int Num, Gen; }
        internal sealed class PdfName { public string V; }
        internal sealed class PdfOp { public string V; }
        internal sealed class PdfStr { }

        internal sealed class PdfStream
        {
            public Dictionary<string, object> Dict;
            public int Start, Length;
        }

        internal static object Value(Dictionary<string, object> d, string key)
        {
            object v;
            return d != null && d.TryGetValue(key, out v) ? v : null;
        }

        internal static double Num(object o) { return o is double ? (double)o : 0; }

        /// <summary>A PDF with classic cross-reference tables (as PowerPoint writes it): objects by number.</summary>
        internal sealed class PdfFile
        {
            private readonly byte[] b;
            private readonly Dictionary<int, long> offsets = new Dictionary<int, long>();
            private readonly Dictionary<int, int> gens = new Dictionary<int, int>();
            private readonly Dictionary<int, object> cache = new Dictionary<int, object>();
            public int Size;
            public long StartXref;
            /// <summary>The newest trailer's /Root, /Info and /ID, ready to be written again.</summary>
            public string TrailerRest = "";

            public PdfFile(byte[] bytes)
            {
                b = bytes;
                string tail = Latin1.GetString(b, Math.Max(0, b.Length - 1024), Math.Min(1024, b.Length));
                MatchCollection sx = Regex.Matches(tail, @"startxref\s+(\d+)");
                if (sx.Count == 0) throw new InvalidDataException("startxref");
                StartXref = long.Parse(sx[sx.Count - 1].Groups[1].Value, CultureInfo.InvariantCulture);
                long pos = StartXref;
                var seen = new HashSet<long>();
                bool newest = true;
                while (pos >= 0 && pos < b.Length && seen.Add(pos))
                {
                    var lx = new Lexer(b, (int)pos);
                    var kw = lx.Value(true) as PdfOp;
                    if (kw == null || kw.V != "xref") throw new NotSupportedException("cross-reference stream");
                    while (true)
                    {
                        object t = lx.Value(true);
                        if (t is PdfOp && ((PdfOp)t).V == "trailer") break;
                        if (!(t is double)) throw new InvalidDataException("xref");
                        int first = (int)(double)t, count = (int)Num(lx.Value(true));
                        for (int i = 0; i < count; i++)
                        {
                            long off = (long)Num(lx.Value(true));
                            int gen = (int)Num(lx.Value(true));
                            var kind = lx.Value(true) as PdfOp;
                            if (kind == null) throw new InvalidDataException("xref entry");
                            if (!offsets.ContainsKey(first + i) && !gens.ContainsKey(first + i))
                            {
                                if (kind.V == "n") offsets[first + i] = off;
                                gens[first + i] = gen;      // a free entry in a newer section hides older ones
                            }
                        }
                    }
                    var trailer = lx.Value(false) as Dictionary<string, object>;
                    if (trailer == null) throw new InvalidDataException("trailer");
                    if (newest)
                    {
                        Size = (int)Num(Value(trailer, "Size"));
                        int tStart = (int)pos;
                        string text = Latin1.GetString(b, tStart, Math.Min(b.Length - tStart, 64 * 1024));
                        int tr = text.IndexOf("trailer", StringComparison.Ordinal);
                        string tdict = tr < 0 ? "" : text.Substring(tr);
                        Match root = Regex.Match(tdict, @"/Root\s+(\d+\s+\d+\s+R)");
                        Match info = Regex.Match(tdict, @"/Info\s+(\d+\s+\d+\s+R)");
                        Match id = Regex.Match(tdict, @"/ID\s*(\[\s*<[0-9A-Fa-f]*>\s*<[0-9A-Fa-f]*>\s*\])");
                        if (!root.Success) throw new InvalidDataException("trailer /Root");
                        TrailerRest = "/Root " + root.Groups[1].Value + (info.Success ? "/Info " + info.Groups[1].Value : "") + (id.Success ? "/ID" + id.Groups[1].Value : "");
                        newest = false;
                    }
                    var prev = Value(trailer, "Prev");
                    pos = prev is double ? (long)(double)prev : -1;
                }
            }

            public int Gen(int num) { int g; return gens.TryGetValue(num, out g) ? g : 0; }

            /// <summary>The number of the only page object.</summary>
            public int FindPage()
            {
                int found = -1;
                foreach (int n in offsets.Keys)
                {
                    var d = Get(n) as Dictionary<string, object>;
                    var t = d == null ? null : Value(d, "Type") as PdfName;
                    if (t == null || t.V != "Page") continue;
                    if (found >= 0) throw new InvalidDataException("more than one page");
                    found = n;
                }
                if (found < 0) throw new InvalidDataException("page");
                return found;
            }

            public object Get(int num)
            {
                object o;
                if (cache.TryGetValue(num, out o)) return o;
                long off;
                if (!offsets.TryGetValue(num, out off)) return null;
                var lx = new Lexer(b, (int)off);
                lx.Value(true); lx.Value(true);                                 // "num gen"
                var kw = lx.Value(true) as PdfOp;
                if (kw == null || kw.V != "obj") throw new InvalidDataException("object " + num);
                o = lx.Value(false);
                var dict = o as Dictionary<string, object>;
                if (dict != null)
                {
                    int afterDict = lx.Pos;
                    var next = lx.Value(true) as PdfOp;
                    if (next != null && next.V == "stream")
                    {
                        int p = lx.Pos;
                        if (p < b.Length && b[p] == '\r') p++;
                        if (p < b.Length && b[p] == '\n') p++;
                        cache[num] = null;                                       // a /Length that points back here
                        object len = Resolve(Value(dict, "Length"));
                        if (!(len is double)) throw new InvalidDataException("stream length");
                        int n = (int)(double)len;
                        if (n < 0 || p + (long)n > b.Length) throw new InvalidDataException("stream length");
                        o = new PdfStream { Dict = dict, Start = p, Length = n };
                    }
                    else lx.Pos = afterDict;
                }
                cache[num] = o;
                return o;
            }

            public object Resolve(object o)
            {
                for (int i = 0; i < 16; i++)
                {
                    var r = o as PdfRef;
                    if (r == null) return o;
                    o = Get(r.Num);
                    var s = o as PdfStream;
                    if (s != null) return s;
                }
                return null;
            }

            public byte[] Raw(PdfStream s)
            {
                var d = new byte[s.Length];
                Buffer.BlockCopy(b, s.Start, d, 0, s.Length);
                return d;
            }

            /// <summary>The stream's data when it is not encoded or only Flate-encoded without predictors; otherwise null.</summary>
            public byte[] Decode(PdfStream s)
            {
                object f = Resolve(Value(s.Dict, "Filter"));
                var list = f as List<object>;
                if (list != null) f = list.Count == 0 ? null : list.Count == 1 ? Resolve(list[0]) : (object)"many";
                if (f == null) return Raw(s);
                var name = f as PdfName;
                if (name == null || name.V != "FlateDecode" || Value(s.Dict, "DecodeParms") != null) return null;
                try
                {
                    using (var ms = new MemoryStream(b, s.Start + 2, Math.Max(0, s.Length - 2)))     // past the zlib header
                    using (var z = new DeflateStream(ms, CompressionMode.Decompress))
                    using (var o = new MemoryStream())
                    {
                        z.CopyTo(o);
                        return o.ToArray();
                    }
                }
                catch (InvalidDataException) { return null; }
            }
        }

        /// <summary>PDF tokens and objects, for files and for content streams.</summary>
        internal sealed class Lexer
        {
            private readonly byte[] b;
            public int Pos;

            public Lexer(byte[] bytes, int pos) { b = bytes; Pos = pos; }

            public bool AtEnd { get { Skip(); return Pos >= b.Length; } }

            private static bool White(byte c) { return c == 0 || c == 9 || c == 10 || c == 12 || c == 13 || c == 32; }
            private static bool Delim(byte c) { return c == '(' || c == ')' || c == '<' || c == '>' || c == '[' || c == ']' || c == '{' || c == '}' || c == '/' || c == '%'; }

            private void Skip()
            {
                while (Pos < b.Length)
                {
                    if (White(b[Pos])) Pos++;
                    else if (b[Pos] == '%') { while (Pos < b.Length && b[Pos] != '\n' && b[Pos] != '\r') Pos++; }
                    else break;
                }
            }

            /// <summary>
            /// The next object (number, name, string, array, dictionary, reference) or, with
            /// <paramref name="ops"/>, also an operator or keyword; null at the end or at a closing bracket.
            /// </summary>
            public object Value(bool ops)
            {
                Skip();
                if (Pos >= b.Length) return null;
                byte c = b[Pos];
                if (c == '<' && Pos + 1 < b.Length && b[Pos + 1] == '<')
                {
                    Pos += 2;
                    var d = new Dictionary<string, object>();
                    while (true)
                    {
                        Skip();
                        if (Pos + 1 < b.Length && b[Pos] == '>' && b[Pos + 1] == '>') { Pos += 2; return d; }
                        var key = Value(false) as PdfName;
                        if (key == null) throw new InvalidDataException("dictionary");
                        d[key.V] = Value(false);
                    }
                }
                if (c == '>' || c == ']' || c == '}') { Pos++; return null; }
                if (c == '[')
                {
                    Pos++;
                    var list = new List<object>();
                    while (true)
                    {
                        Skip();
                        if (Pos >= b.Length) throw new InvalidDataException("array");
                        if (b[Pos] == ']') { Pos++; return list; }
                        list.Add(Value(ops));
                    }
                }
                if (c == '<')
                {
                    while (Pos < b.Length && b[Pos] != '>') Pos++;
                    Pos++;
                    return new PdfStr();
                }
                if (c == '(')
                {
                    int depth = 0;
                    while (Pos < b.Length)
                    {
                        byte x = b[Pos++];
                        if (x == '\\') Pos++;
                        else if (x == '(') depth++;
                        else if (x == ')' && --depth == 0) break;
                    }
                    return new PdfStr();
                }
                if (c == '/')
                {
                    int s = ++Pos;
                    while (Pos < b.Length && !White(b[Pos]) && !Delim(b[Pos])) Pos++;
                    string raw = Latin1.GetString(b, s, Pos - s);
                    if (raw.IndexOf('#') >= 0)
                        raw = Regex.Replace(raw, "#([0-9A-Fa-f]{2})", m => ((char)Convert.ToInt32(m.Groups[1].Value, 16)).ToString());
                    return new PdfName { V = raw };
                }
                if (c == '{') { Pos++; return ops ? new PdfOp { V = "{" } : null; }

                int start = Pos;
                while (Pos < b.Length && !White(b[Pos]) && !Delim(b[Pos])) Pos++;
                string tok = Latin1.GetString(b, start, Pos - start);
                double num;
                if (tok.Length > 0 && (char.IsDigit(tok[0]) || tok[0] == '-' || tok[0] == '+' || tok[0] == '.')
                    && double.TryParse(tok, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
                {
                    // "num gen R"
                    int save = Pos;
                    if (num >= 0 && num == Math.Floor(num))
                    {
                        Skip();
                        int s2 = Pos;
                        while (Pos < b.Length && b[Pos] >= '0' && b[Pos] <= '9') Pos++;
                        if (Pos > s2)
                        {
                            int gen = int.Parse(Latin1.GetString(b, s2, Pos - s2), CultureInfo.InvariantCulture);
                            Skip();
                            if (Pos < b.Length && b[Pos] == 'R' && (Pos + 1 >= b.Length || White(b[Pos + 1]) || Delim(b[Pos + 1])))
                            {
                                Pos++;
                                return new PdfRef { Num = (int)num, Gen = gen };
                            }
                        }
                    }
                    Pos = save;
                    return num;
                }
                if (tok == "true") return true;
                if (tok == "false") return false;
                if (tok == "null") return null;
                if (tok.Length == 0) { Pos++; return ops ? new PdfOp { V = "" } : null; }      // a stray delimiter
                return new PdfOp { V = tok };
            }

            /// <summary>Past an inline image: its dictionary, ID, the data and EI.</summary>
            public void SkipInlineImage()
            {
                while (true)
                {
                    object t = Value(true);
                    if (t == null && Pos >= b.Length) return;
                    var op = t as PdfOp;
                    if (op != null && op.V == "ID") break;
                }
                Pos++;                                                          // the single white-space after ID
                while (Pos + 2 < b.Length)
                {
                    if (White(b[Pos]) && b[Pos + 1] == 'E' && b[Pos + 2] == 'I' && (Pos + 3 >= b.Length || White(b[Pos + 3]) || Delim(b[Pos + 3])))
                    {
                        Pos += 3;
                        return;
                    }
                    Pos++;
                }
                Pos = b.Length;
            }
        }
    }
}
