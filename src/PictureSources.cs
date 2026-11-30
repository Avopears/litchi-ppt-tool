using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Xml;

namespace PptSelectionExport
{
    /// <summary>A picture as it is stored in the presentation file: the bytes PowerPoint was given.</summary>
    internal sealed class PictureSource
    {
        public byte[] Data;
    }

    /// <summary>
    /// The pictures of one slide as stored in a saved copy of the presentation, by the id of the shape
    /// that shows them, and what to put in an SVG in place of PowerPoint's own copy of one.
    ///
    /// PowerPoint's SVG holds every picture as a JPEG of roughly its size on screen (a 6000 x 4000
    /// micrograph shown 300 pt wide becomes 402 x 268 pixels), and a lone picture whose file says it
    /// has fewer than 96 pixels per inch at a wrong scale. The stored picture has all of its pixels.
    /// Only pictures shown as stored are taken: recolouring, brightness, transparency and artistic
    /// effects are in PowerPoint's copy and not in the stored one.
    /// </summary>
    internal static class PictureSources
    {
        private const string NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string NsRel = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string UseLocalDpi = "{28A0092B-C50C-407E-A947-70E740481C1C}";
        private const long MaxPixels = 150L * 1000 * 1000;

        /// <summary>
        /// The pictures shown as stored, by shape id: picture shapes and shapes filled with a stretched
        /// picture, inside groups too. Linked pictures, tiled fills and pictures with effects are left out.
        /// <paramref name="crops"/>, when given, gets the crop of each cropped one: the parts cut off at
        /// the left, top, right and bottom, as fractions of the stored picture (negative = room around it).
        /// </summary>
        public static Dictionary<int, PictureSource> Read(string pptx, int slideId, Dictionary<int, double[]> crops = null)
        {
            var result = new Dictionary<int, PictureSource>();
            using (var fs = new FileStream(pptx, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                ZipArchiveEntry slide = LineCaps.SlideEntry(zip, slideId);
                if (slide == null) return result;
                XmlDocument doc = LineCaps.LoadXml(slide);
                XmlNamespaceManager nm = LineCaps.Namespaces(doc);
                Dictionary<string, string> rels = Relationships(zip, slide.FullName);
                var media = new Dictionary<string, PictureSource>(StringComparer.OrdinalIgnoreCase);

                foreach (XmlNode node in doc.SelectNodes("//p:pic | //p:sp", nm))
                {
                    var shape = (XmlElement)node;
                    int id;
                    if (!LineCaps.TryGetId(shape, nm, out id)) continue;
                    var fill = shape.SelectSingleNode("p:blipFill | p:spPr/a:blipFill", nm) as XmlElement;
                    if (fill == null || fill.SelectSingleNode("a:tile", nm) != null) continue;
                    var blip = fill.SelectSingleNode("a:blip", nm) as XmlElement;
                    if (blip == null || !Plain(blip)) continue;
                    string part;
                    if (!rels.TryGetValue(blip.GetAttribute("embed", NsR), out part)) continue;

                    PictureSource src;
                    if (!media.TryGetValue(part, out src))
                    {
                        ZipArchiveEntry e = zip.GetEntry(part);
                        if (e == null) continue;
                        using (Stream s = e.Open())
                        using (var ms = new MemoryStream())
                        {
                            s.CopyTo(ms);
                            src = new PictureSource { Data = ms.ToArray() };
                        }
                        media[part] = src;
                    }
                    result[id] = src;
                    var rect = crops == null ? null : fill.SelectSingleNode("a:srcRect", nm) as XmlElement;
                    if (rect != null)
                    {
                        double[] c = { Fraction(rect, "l"), Fraction(rect, "t"), Fraction(rect, "r"), Fraction(rect, "b") };
                        if (c[0] != 0 || c[1] != 0 || c[2] != 0 || c[3] != 0) crops[id] = c;
                    }
                }
            }
            return result;
        }

        /// <summary>A srcRect side: thousandths of a percent of the picture.</summary>
        private static double Fraction(XmlElement rect, string side)
        {
            int v;
            return int.TryParse(rect.GetAttribute(side), out v) ? v / 100000.0 : 0;
        }

        /// <summary>No recolouring, brightness, transparency, artistic effects or other adjustments.</summary>
        private static bool Plain(XmlElement blip)
        {
            foreach (XmlNode c in blip.ChildNodes)
            {
                if (c.NodeType != XmlNodeType.Element) continue;
                if (c.LocalName != "extLst") return false;
                foreach (XmlNode ext in c.ChildNodes)
                    if (ext.NodeType == XmlNodeType.Element && ((XmlElement)ext).GetAttribute("uri") != UseLocalDpi) return false;
            }
            return true;
        }

        /// <summary>The slide's internal relationships: id → part name in the package.</summary>
        private static Dictionary<string, string> Relationships(ZipArchive zip, string slidePart)
        {
            var map = new Dictionary<string, string>();
            int slash = slidePart.LastIndexOf('/');
            string folder = slidePart.Substring(0, slash);
            ZipArchiveEntry e = zip.GetEntry(folder + "/_rels/" + slidePart.Substring(slash + 1) + ".rels");
            if (e == null) return map;
            XmlDocument rels = LineCaps.LoadXml(e);
            var nm = new XmlNamespaceManager(rels.NameTable);
            nm.AddNamespace("r", NsRel);
            foreach (XmlNode node in rels.SelectNodes("//r:Relationship", nm))
            {
                var rel = (XmlElement)node;
                if (rel.GetAttribute("TargetMode") == "External") continue;
                string target = rel.GetAttribute("Target");
                map[rel.GetAttribute("Id")] = target.StartsWith("/", StringComparison.Ordinal) ? target.TrimStart('/') : Resolve(folder, target);
            }
            return map;
        }

        private static string Resolve(string folder, string target)
        {
            var parts = new List<string>(folder.Split('/'));
            foreach (string p in target.Split('/'))
            {
                if (p == "..") { if (parts.Count > 0) parts.RemoveAt(parts.Count - 1); }
                else if (p != "." && p.Length > 0) parts.Add(p);
            }
            return string.Join("/", parts);
        }

        // ------------------------------------------------------------------ the picture for the SVG

        /// <summary>
        /// The data URI to put in the SVG instead of <paramref name="shown"/>, PowerPoint's copy of the
        /// picture: the stored bytes when they are JPEG or PNG, the picture as PNG for other formats
        /// (TIFF, BMP, GIF). Null when the stored picture is not clearly the one shown (other proportions
        /// or content, so another picture or one with an adjustment), has fewer pixels, or cannot be read.
        /// A stored JPEG that is turned by its EXIF orientation is turned the way PowerPoint shows it.
        /// </summary>
        public static string DataUri(PictureSource src, byte[] shown)
        {
            try
            {
                using (var shownStream = new MemoryStream(shown))
                using (Image shownImg = Image.FromStream(shownStream))
                using (var srcStream = new MemoryStream(src.Data))
                using (Image img = Image.FromStream(srcStream, false, false))
                {
                    RotateFlipType turn;
                    if (!Matches(img, shownImg, out turn)) return null;

                    byte[] data = src.Data;
                    string mime;
                    if (turn == RotateFlipType.RotateNoneFlipNone && IsJpeg(data)) { mime = "image/jpeg"; data = Upright(data); }
                    else if (turn == RotateFlipType.RotateNoneFlipNone && IsPng(data)) mime = "image/png";
                    else
                    {
                        bool jpeg = IsJpeg(data);
                        using (var ms = new MemoryStream())
                        {
                            if (turn == RotateFlipType.RotateNoneFlipNone) img.Save(ms, ImageFormat.Png);
                            else
                            {
                                using (var turned = new Bitmap(img))        // a fresh bitmap: no EXIF orientation left in it
                                {
                                    turned.RotateFlip(turn);
                                    if (jpeg) SaveJpeg(turned, ms);
                                    else turned.Save(ms, ImageFormat.Png);
                                }
                            }
                            data = ms.ToArray();
                        }
                        mime = jpeg ? "image/jpeg" : "image/png";
                    }
                    return "data:" + mime + ";base64," + Convert.ToBase64String(data);
                }
            }
            catch (ArgumentException) { return null; }               // GDI+ cannot read it (JPEG XR, WebP, ...)
            catch (ExternalException) { return null; }
            catch (OutOfMemoryException) { return null; }            // GDI+'s answer to many unreadable files
        }

        /// <summary>
        /// Whether <paramref name="img"/>, a stored picture, is the picture PowerPoint shows as
        /// <paramref name="shown"/>, with at least as many pixels: the same proportions and content (both shrunk to
        /// 32 x 32), as stored or turned by its EXIF orientation (<paramref name="turn"/> says which).
        /// </summary>
        internal static bool Matches(Image img, Image shown, out RotateFlipType turn)
        {
            return Matches(img, shown, null, out turn);
        }

        /// <summary>
        /// The same for the part of the stored picture that <paramref name="crop"/> leaves (left, top,
        /// right, bottom cut off, as fractions; null = all of it). A cropped picture is compared as stored only.
        /// </summary>
        internal static bool Matches(Image img, Image shown, double[] crop, out RotateFlipType turn)
        {
            turn = RotateFlipType.RotateNoneFlipNone;
            if (img is Metafile) return false;
            if ((long)img.Width * img.Height > MaxPixels) return false;
            RectangleF part = new RectangleF(0, 0, img.Width, img.Height);
            if (crop != null)
            {
                foreach (double c in crop) if (c < 0 || c >= 1) return false;          // room around the picture: not a part of it
                part = new RectangleF((float)(crop[0] * img.Width), (float)(crop[1] * img.Height),
                                      (float)((1 - crop[0] - crop[2]) * img.Width), (float)((1 - crop[1] - crop[3]) * img.Height));
                if (part.Width < 1 || part.Height < 1) return false;
            }
            // fewer pixels than PowerPoint's copy: no gain. As many: still the picture itself rather than a JPEG of it
            if ((long)part.Width * (long)part.Height < (long)shown.Width * shown.Height) return false;

            float[] want = Thumb(shown);
            float best = float.MaxValue;
            foreach (RotateFlipType t in Turns(img))
            {
                if (crop != null && t != RotateFlipType.RotateNoneFlipNone) continue;
                bool sideways = t == RotateFlipType.Rotate90FlipNone || t == RotateFlipType.Rotate270FlipNone
                             || t == RotateFlipType.Rotate90FlipX || t == RotateFlipType.Rotate270FlipX;
                double w = sideways ? part.Height : part.Width, h = sideways ? part.Width : part.Height;
                if (!SameShape(w, h, shown.Width, shown.Height)) continue;
                float d = Difference(want, Thumb(img, t, part));
                if (d < best) { best = d; turn = t; }
            }
            return best <= MaxDifference;
        }

        /// <summary>The largest mean difference (0..255 per channel) between the two pictures shrunk to 32 x 32.</summary>
        internal const float MaxDifference = 10f;

        /// <summary>Mean channel difference of the stored picture and PowerPoint's copy, both shrunk; for the tests.</summary>
        internal static float Compare(PictureSource src, byte[] shown)
        {
            using (var a = new MemoryStream(shown)) using (Image s = Image.FromStream(a))
            using (var b = new MemoryStream(src.Data)) using (Image img = Image.FromStream(b, false, false))
                return Difference(Thumb(s), Thumb(img));
        }

        private static IEnumerable<RotateFlipType> Turns(Image img)
        {
            yield return RotateFlipType.RotateNoneFlipNone;
            int o = 1;
            try
            {
                foreach (int pid in img.PropertyIdList)
                    if (pid == 0x0112) { PropertyItem p = img.GetPropertyItem(0x0112); o = BitConverter.ToUInt16(p.Value, 0); }
            }
            catch (ArgumentException) { }
            switch (o)
            {
                case 2: yield return RotateFlipType.RotateNoneFlipX; break;
                case 3: yield return RotateFlipType.Rotate180FlipNone; break;
                case 4: yield return RotateFlipType.Rotate180FlipX; break;
                case 5: yield return RotateFlipType.Rotate90FlipX; break;
                case 6: yield return RotateFlipType.Rotate90FlipNone; break;
                case 7: yield return RotateFlipType.Rotate270FlipX; break;
                case 8: yield return RotateFlipType.Rotate270FlipNone; break;
            }
        }

        /// <summary>The same proportions, allowing for PowerPoint rounding its copy to whole pixels.</summary>
        private static bool SameShape(double w, double h, int sw, int sh)
        {
            double a = (double)w / h, b = (double)sw / sh;
            return Math.Abs(a - b) <= b * (0.01 + 1.0 / sw + 1.0 / sh);
        }

        private const int ThumbSide = 32;

        private static float[] Thumb(Image img)
        {
            return Thumb(img, RotateFlipType.RotateNoneFlipNone, new RectangleF(0, 0, img.Width, img.Height));
        }

        /// <summary>The part of the picture, shrunk to 32 x 32 over mid grey (so transparent parts compare too), turned as asked.</summary>
        private static float[] Thumb(Image img, RotateFlipType turn, RectangleF part)
        {
            using (var t = new Bitmap(ThumbSide, ThumbSide, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(t))
                {
                    g.Clear(Color.FromArgb(255, 128, 128, 128));
                    g.InterpolationMode = InterpolationMode.HighQualityBilinear;      // prefiltered: an average, not a sample
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    using (var attr = new ImageAttributes())
                    {
                        attr.SetWrapMode(WrapMode.TileFlipXY);                         // no grey seeping in at the edges
                        g.DrawImage(img, new Rectangle(0, 0, ThumbSide, ThumbSide), part.X, part.Y, part.Width, part.Height, GraphicsUnit.Pixel, attr);
                    }
                }
                t.RotateFlip(turn);
                var v = new float[ThumbSide * ThumbSide * 3];
                BitmapData d = t.LockBits(new Rectangle(0, 0, ThumbSide, ThumbSide), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                try
                {
                    var row = new byte[ThumbSide * 4];
                    for (int y = 0; y < ThumbSide; y++)
                    {
                        System.Runtime.InteropServices.Marshal.Copy(new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row, 0, row.Length);
                        for (int x = 0; x < ThumbSide; x++)
                            for (int c = 0; c < 3; c++) v[(y * ThumbSide + x) * 3 + c] = row[x * 4 + c];
                    }
                }
                finally { t.UnlockBits(d); }
                return v;
            }
        }

        private static float Difference(float[] a, float[] b)
        {
            double sum = 0;
            for (int i = 0; i < a.Length; i++) sum += Math.Abs(a[i] - b[i]);
            return (float)(sum / a.Length);
        }

        /// <summary>
        /// The JPEG with its EXIF orientation set to "as stored" (a copy; the same bytes when it has none).
        /// PowerPoint shows a JPEG with an orientation by turning the shape, so the pixels go into the SVG
        /// as stored; browsers would turn them a second time by the orientation.
        /// </summary>
        internal static byte[] Upright(byte[] jpeg)
        {
            int p = 2;
            while (p + 4 <= jpeg.Length && jpeg[p] == 0xFF)
            {
                int marker = jpeg[p + 1];
                if (marker == 0xDA || marker == 0xD9) break;                 // image data: no metadata after it
                int len = (jpeg[p + 2] << 8) | jpeg[p + 3];
                if (len < 2 || p + 2 + len > jpeg.Length) break;
                int t = p + 10;                                                 // the TIFF header, after "Exif" and two zero bytes
                if (marker == 0xE1 && len >= 16 && jpeg[p + 4] == 'E' && jpeg[p + 5] == 'x' && jpeg[p + 6] == 'i' && jpeg[p + 7] == 'f')
                {
                    bool little = jpeg[t] == 'I';
                    Func<int, int> u16 = o => little ? jpeg[o] | (jpeg[o + 1] << 8) : (jpeg[o] << 8) | jpeg[o + 1];
                    Func<int, long> u32 = o => little ? ((long)jpeg[o + 3] << 24) | ((long)jpeg[o + 2] << 16) | ((long)jpeg[o + 1] << 8) | jpeg[o]
                                                      : ((long)jpeg[o] << 24) | ((long)jpeg[o + 1] << 16) | ((long)jpeg[o + 2] << 8) | jpeg[o + 3];
                    int end = p + 2 + len;
                    long ifd = t + u32(t + 4);
                    if (ifd + 2 > end) break;
                    int n = u16((int)ifd);
                    for (int i = 0; i < n; i++)
                    {
                        int e = (int)ifd + 2 + i * 12;
                        if (e + 12 > end) break;
                        if (u16(e) != 0x0112 || u16(e + 2) != 3) continue;
                        if (u16(e + 8) == 1) return jpeg;
                        byte[] copy = (byte[])jpeg.Clone();
                        copy[e + 8] = (byte)(little ? 1 : 0);
                        copy[e + 9] = (byte)(little ? 0 : 1);
                        return copy;
                    }
                    break;
                }
                p += 2 + len;
            }
            return jpeg;
        }

        internal static bool IsJpeg(byte[] d) { return d.Length > 3 && d[0] == 0xFF && d[1] == 0xD8 && d[2] == 0xFF; }
        internal static bool IsPng(byte[] d) { return d.Length > 8 && d[0] == 0x89 && d[1] == 0x50 && d[2] == 0x4E && d[3] == 0x47; }

        private static void SaveJpeg(Image img, Stream s)
        {
            ImageCodecInfo codec = null;
            foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders())
                if (c.FormatID == ImageFormat.Jpeg.Guid) codec = c;
            using (var ep = new EncoderParameters(1))
            {
                ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 95L);
                img.Save(s, codec, ep);
            }
        }
    }
}
