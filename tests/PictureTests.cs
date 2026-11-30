// Pictures in exports: an SVG must hold each picture shown as stored with all of its pixels, at the right
// place, and the SVG and the PDF must have the right size, also for a lone picture whose file says it has
// fewer than 96 pixels per inch (PowerPoint's own SVG draws those at a wrong scale).
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class PictureTests
    {
        private static readonly Office.MsoTriState T = Office.MsoTriState.msoTrue, F = Office.MsoTriState.msoFalse;

        /// <summary>A grey picture with 1-pixel lines and dots: detail only the full picture has.</summary>
        private static Bitmap Detail(int w, int h, PixelFormat pf, int seed)
        {
            var bmp = new Bitmap(w, h, pf);
            if (pf == PixelFormat.Format8bppIndexed)
            {
                ColorPalette pal = bmp.Palette;
                for (int i = 0; i < 256; i++) pal.Entries[i] = Color.FromArgb(i, i, i);
                bmp.Palette = pal;
            }
            int bpp = Image.GetPixelFormatSize(pf) / 8;
            BitmapData d = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, pf);
            var row = new byte[d.Stride];
            var rnd = new Random(seed);
            for (int y = 0; y < h; y++)
            {
                for (int x = 0; x < w; x++)
                {
                    int v = 70 + 120 * x / w + 40 * y / h;
                    if (x % 5 == 0 || y % 7 == 0) v = 25;
                    if (((x / 60) + (y / 60)) % 2 == 0 && x % 2 == 0) v = 235;
                    v = Math.Max(0, Math.Min(255, v + rnd.Next(-5, 6)));
                    if (bpp == 1) row[x] = (byte)v;
                    else
                    {
                        // a little colour, so that a grey copy of it would not pass for it
                        row[x * bpp] = (byte)v; row[x * bpp + 1] = (byte)(v * 3 / 4); row[x * bpp + 2] = (byte)Math.Min(255, v + 40 * (x * 4 / w));
                        if (bpp == 4) row[x * 4 + 3] = (byte)((x - w / 2) * (x - w / 2) * 4 / (w * w) + (y - h / 2) * (y - h / 2) * 4 / (h * h) < 1 ? 255 : 0);
                    }
                }
                System.Runtime.InteropServices.Marshal.Copy(row, 0, new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row.Length);
            }
            bmp.UnlockBits(d);
            return bmp;
        }

        private static string Save(string dir, string name, Bitmap bmp, float dpi, ImageFormat fmt, int exifOrientation = 0)
        {
            string file = Path.Combine(dir, name);
            bmp.SetResolution(dpi, dpi);
            if (exifOrientation > 0)
            {
                // a property item cannot be made, only borrowed: take one from the bitmap and repurpose it
                var item = (PropertyItem)System.Runtime.Serialization.FormatterServices.GetUninitializedObject(typeof(PropertyItem));
                item.Id = 0x0112; item.Type = 3; item.Len = 2; item.Value = BitConverter.GetBytes((ushort)exifOrientation);
                bmp.SetPropertyItem(item);
            }
            if (fmt.Guid == ImageFormat.Jpeg.Guid)
            {
                ImageCodecInfo codec = null;
                foreach (ImageCodecInfo c in ImageCodecInfo.GetImageEncoders()) if (c.FormatID == ImageFormat.Jpeg.Guid) codec = c;
                using (var ep = new EncoderParameters(1)) { ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 92L); bmp.Save(file, codec, ep); }
            }
            else bmp.Save(file, fmt);
            bmp.Dispose();
            return file;
        }

        private static List<string> Embedded(string svgFile)
        {
            var list = new List<string>();
            foreach (Match m in Regex.Matches(File.ReadAllText(svgFile, Encoding.UTF8), "data:image/([a-z]+);base64,([A-Za-z0-9+/=]+)"))
            {
                byte[] data = Convert.FromBase64String(m.Groups[2].Value);
                using (var ms = new MemoryStream(data)) using (Image img = Image.FromStream(ms))
                {
                    // an EXIF orientation other than "as stored" would make browsers turn the picture
                    string turn = "";
                    foreach (int id in img.PropertyIdList)
                        if (id == 0x0112) { int o = BitConverter.ToUInt16(img.GetPropertyItem(id).Value, 0); if (o != 1) turn = " turned " + o; }
                    list.Add(img.Width + "x" + img.Height + " " + m.Groups[1].Value + turn);
                }
            }
            return list;
        }

        private static RectD Emf(PowerPoint.ShapeRange r, string file)
        {
            r.Export(file, PowerPoint.PpShapeFormat.ppShapeFormatEMF);
            byte[] hdr = new byte[40];
            using (FileStream fs = File.OpenRead(file)) fs.Read(hdr, 0, 40);
            const double k = 72.0 / 2540.0;
            double l = BitConverter.ToInt32(hdr, 24) * k, t = BitConverter.ToInt32(hdr, 28) * k;
            double rr = BitConverter.ToInt32(hdr, 32) * k, bb = BitConverter.ToInt32(hdr, 36) * k;
            return new RectD(l, t, rr - l, bb - t);
        }

        private static int failures;

        /// <summary>
        /// One export as SVG and PDF; <paramref name="expect"/> is a pattern for the pictures in the SVG,
        /// <paramref name="pdfPictures"/> how many of PowerPoint's images in the PDF are replaced.
        /// </summary>
        private static void Case(string name, PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide,
                                 PowerPoint.ShapeRange range, bool child, string outDir, string expect, int pdfPictures)
        {
            try
            {
                var bg = new BackgroundOptions();
                string svg = Path.Combine(outDir, name + ".svg"), pdf = Path.Combine(outDir, name + ".pdf");
                var sw = System.Diagnostics.Stopwatch.StartNew();
                SizeD s = Exporter.ExportSvg(app, pres, slide, range, child, svg, bg);
                long ms = sw.ElapsedMilliseconds;
                Exception fallback = Exporter.LastSvgFallback;
                sw.Restart();
                SizeD p = Exporter.ExportPdf(app, pres, slide, range, child, pdf, bg);
                long pdfMs = sw.ElapsedMilliseconds;
                Exception pdfFallback = Exporter.LastPdfFallback;
                int inPdf = Exporter.LastPdfPictures;
                // PowerPoint's own picture of it at three times the size, to hold a rendering of the SVG against
                Exporter.ExportImage(range, pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight, Path.Combine(outDir, name + "-288dpi.png"), bg, 288, false);
                RectD truth = Emf(range, Path.Combine(outDir, "_truth.emf"));
                File.Delete(Path.Combine(outDir, "_truth.emf"));
                string got = string.Join(", ", Embedded(svg).ToArray());
                bool sized = Math.Abs(s.W - truth.W) < 2 && Math.Abs(s.H - truth.H) < 2 && Math.Abs(p.W - truth.W) < 2 && Math.Abs(p.H - truth.H) < 2;
                bool matches = Regex.IsMatch(got, "^" + expect + "$");
                bool ok = fallback == null && sized && matches && pdfFallback == null && inPdf == pdfPictures;
                if (!ok) failures++;
                Console.WriteLine("{0,-24} {1}  svg {2:0.#} x {3:0.#} pt, pdf {4:0.#} x {5:0.#} pt (true {6:0.#} x {7:0.#})  pictures: {8}{9}  {10} ms; in the pdf {11} replaced{12}  {13} ms{14}{15}",
                    name, ok ? "OK      " : "MISMATCH", s.W, s.H, p.W, p.H, truth.W, truth.H, got.Length == 0 ? "none" : got,
                    matches ? "" : "  (expected " + expect + ")", ms, inPdf, inPdf == pdfPictures ? "" : " (expected " + pdfPictures + ")", pdfMs,
                    fallback == null ? "" : "  SVG FELL BACK: " + fallback.Message, pdfFallback == null ? "" : "  PDF FELL BACK: " + pdfFallback);
            }
            catch (Exception ex) { failures++; Console.WriteLine("{0,-24} FAILED: {1}", name, ex); }
        }

        public static void Run(PowerPoint.Application app, string outDir)
        {
            failures = 0;
            string dir = Path.Combine(outDir, "pictures");
            Directory.CreateDirectory(dir);
            // like a microscope's TIFF: 8-bit grey, and 1 pixel per inch in the file
            string tif = Save(dir, "sem.tif", Detail(1024, 768, PixelFormat.Format8bppIndexed, 1), 1, ImageFormat.Tiff);
            string tif2 = Save(dir, "sem2.tif", Detail(1024, 768, PixelFormat.Format8bppIndexed, 2), 1, ImageFormat.Tiff);
            string jpg = Save(dir, "photo.jpg", Detail(3000, 2000, PixelFormat.Format24bppRgb, 3), 72, ImageFormat.Jpeg);
            string png = Save(dir, "alpha.png", Detail(1200, 800, PixelFormat.Format32bppArgb, 4), 96, ImageFormat.Png);
            string turned = Save(dir, "turned.jpg", Detail(1200, 800, PixelFormat.Format24bppRgb, 5), 96, ImageFormat.Jpeg, 6);
            string bmp = Save(dir, "plain.bmp", Detail(900, 600, PixelFormat.Format24bppRgb, 6), 300, ImageFormat.Bmp);
            int jpgBytes = (int)new FileInfo(jpg).Length;

            PowerPoint.Presentation pres = app.Presentations.Add(F);
            try
            {
                PowerPoint.Slide slide = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);
                PowerPoint.Shapes sh = slide.Shapes;
                Func<PowerPoint.Shape[], PowerPoint.ShapeRange> R = shapes =>
                {
                    var names = new object[shapes.Length];
                    for (int i = 0; i < shapes.Length; i++) names[i] = shapes[i].Name;
                    return sh.Range(names);
                };

                PowerPoint.Shape a = sh.AddPicture(tif, F, T, 20, 20, 230, 172.5f);
                Case("p1_lone_1dpi_tiff", app, pres, slide, R(new[] { a }), false, outDir, "1024x768 png", 1);

                PowerPoint.Shape b = sh.AddPicture(jpg, F, T, 280, 20, 300, 200);
                Case("p2_lone_72dpi_jpeg", app, pres, slide, R(new[] { b }), false, outDir, "3000x2000 jpeg", 1);
                Case("p3_two_pictures", app, pres, slide, R(new[] { a, b }), false, outDir, "1024x768 png, 3000x2000 jpeg", 2);

                PowerPoint.Shape c = sh.AddPicture(png, F, T, 600, 20, 240, 160);
                c.Line.Visible = T; c.Line.Weight = 4; c.Shadow.Visible = T; c.Shadow.OffsetX = 6; c.Shadow.OffsetY = 6;
                // the shadow is drawn from the same picture
                Case("p4_alpha_outline_shadow", app, pres, slide, R(new[] { c }), false, outDir, "1200x800 png, 1200x800 png", 1);

                PowerPoint.Shape d = sh.AddPicture(jpg, F, T, 20, 230, 300, 200);
                Office.Crop dc = d.PictureFormat.Crop;            // in slide points: a fifth off the left, a fifteenth off the right, a sixth off the top
                dc.ShapeLeft = dc.ShapeLeft + 60; dc.ShapeWidth = dc.ShapeWidth - 80; dc.ShapeTop = dc.ShapeTop + 33; dc.ShapeHeight = dc.ShapeHeight - 33;
                d.Rotation = 12; d.Flip(Office.MsoFlipCmd.msoFlipHorizontal);
                Case("p5_cropped_turned", app, pres, slide, R(new[] { d }), false, outDir, "3000x2000 jpeg", 1);

                PowerPoint.Shape e = sh.AddPicture(jpg, F, T, 360, 260, 150, 100);
                e.PictureFormat.ColorType = Office.MsoPictureColorType.msoPictureGrayscale;
                // PowerPoint's grey copy stays: the stored picture has colour
                Case("p6_recoloured_kept", app, pres, slide, R(new[] { e }), false, outDir, @"\d{2,3}x\d{2,3} jpeg", 0);

                PowerPoint.Shape f = sh.AddShape(Office.MsoAutoShapeType.msoShapeRoundedRectangle, 540, 230, 180, 120);
                f.Fill.UserPicture(png);
                Case("p7_picture_fill", app, pres, slide, R(new[] { f }), false, outDir, "1200x800 png", 1);

                PowerPoint.Shape g1 = sh.AddPicture(tif2, F, T, 20, 470, 160, 120);
                PowerPoint.Shape g2 = sh.AddShape(Office.MsoAutoShapeType.msoShapeOval, 200, 480, 80, 60);
                PowerPoint.Shape g3 = sh.AddPicture(tif2, F, T, 300, 470, 80, 60);
                PowerPoint.Shape grp = R(new[] { g1, g2, g3 }).Group();
                Case("p8_group_same_media", app, pres, slide, R(new[] { grp }), false, outDir, "1024x768 png, 1024x768 png", 1);
                Case("p9_child_lone_tiff", app, pres, slide, grp.GroupItems.Range(new object[] { 1 }), true, outDir, "1024x768 png", 1);

                PowerPoint.Shape h = sh.AddPicture(turned, F, T, 740, 380, -1, -1);       // its own proportions: turned or not, as PowerPoint sees it
                h.LockAspectRatio = T; h.Width = 120;
                Case("p10_exif_turned_jpeg", app, pres, slide, R(new[] { h }), false, outDir, h.Width > h.Height ? "1200x800 jpeg" : "800x1200 jpeg", 1);

                PowerPoint.Shape k = sh.AddPicture(bmp, F, T, 420, 470, 150, 100);
                PowerPoint.Shape txt = sh.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 420, 575, 200, 30);
                txt.TextFrame.TextRange.Text = "Scale bar 100 µm";
                Case("p11_bmp_with_text", app, pres, slide, R(new[] { k, txt }), false, outDir, "900x600 png", 1);

                PowerPoint.Shape m = sh.AddPicture(tif, F, T, 600, 380, 200, 150);
                Office.Crop mc = m.PictureFormat.Crop;            // in slide points: a quarter off the left, a tenth off the top, a fifth off the bottom
                mc.ShapeLeft = mc.ShapeLeft + 50; mc.ShapeWidth = mc.ShapeWidth - 50; mc.ShapeTop = mc.ShapeTop + 15; mc.ShapeHeight = mc.ShapeHeight - 45;
                Case("p12_cropped_tiff", app, pres, slide, R(new[] { m }), false, outDir, "1024x768 png", 1);

                Console.WriteLine("{0,-24} {1}", "pictures", failures == 0 ? "all OK" : failures + " MISMATCH");
            }
            finally { pres.Saved = T; pres.Close(); }
        }
    }
}
