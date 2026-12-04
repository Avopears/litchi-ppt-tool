// SVG pictures in exports. In a PDF, PowerPoint puts each letter of an SVG text on a whole unit of the text's
// own coordinate system, so 6-unit text from plotting programs comes out with letters crowded and gapped:
// the PDF's letters must keep their spacing, their places and sizes. And PowerPoint writes the bitmaps inside
// SVG pictures as small copies, in an SVG (JPEGs of about their size on screen) and in a PDF (about
// 200 pixels per inch): both must hold the bitmaps themselves, each in its own place, also when many of them
// look alike.
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class SvgPictureTests
    {
        private static readonly Office.MsoTriState T = Office.MsoTriState.msoTrue, F = Office.MsoTriState.msoFalse;
        private static int failures;

        private static void Check(string name, bool ok, string detail)
        {
            if (!ok) failures++;
            Console.WriteLine("{0,-30} {1}  {2}", name, ok ? "OK      " : "MISMATCH", detail);
        }

        // ------------------------------------------------------------------ the text rewriting on its own

        private const string Svg = "<svg xmlns=\"http://www.w3.org/2000/svg\">";

        private static void Rewrite(string name, string svg, int texts, params string[] expect)
        {
            int n = 0;
            string text = null;
            try
            {
                byte[] r = SvgPdfFix.Rescale(Encoding.UTF8.GetBytes(svg), out n);
                text = r == null ? null : Encoding.UTF8.GetString(r);
            }
            catch (Exception ex) { Check(name, false, "FAILED: " + ex.Message); return; }
            var missing = new List<string>();
            if (text != null) foreach (string e in expect) if (text.IndexOf(e, StringComparison.Ordinal) < 0) missing.Add(e);
            bool ok = (texts == 0 ? text == null : text != null && n == texts) && missing.Count == 0;
            string shown = text == null ? "left as it is" : Regex.Replace(text, @"\s+", " ");
            if (shown.Length > 400) shown = shown.Substring(0, 400) + "...";
            Check(name, ok, (text == null ? "" : n + " text(s): ") + (missing.Count > 0 ? "missing " + string.Join(" | ", missing.ToArray()) + " in " : "") + shown);
        }

        private static void RewriteTests()
        {
            Rewrite("fix_attribute", Svg + "<text x=\"10\" y=\"20\" font-size=\"6\">Test</text></svg>", 1,
                "font-size=\"100\"", "style=\"font-size:100\"", "x=\"166.6666667\"", "y=\"333.3333333\"", "transform=\"scale(0.06)\"");
            // matplotlib: the size in a "font" shorthand, which PowerPoint does not read (it draws 12 units), the text turned about a point
            Rewrite("fix_font_shorthand", Svg + "<text style=\"font: 6px 'Arial'; text-anchor: middle\" x=\"10\" y=\"20\" transform=\"rotate(-90 10 20)\">Wrong design</text></svg>", 1,
                "style=\"font:6px 'Arial';text-anchor:middle;font-size:100\"", "x=\"83.3333333\"", "transform=\"rotate(-90 10 20) scale(0.12)\"");
            Rewrite("fix_shorthand_then_size", Svg + "<text style=\"font: 6px 'Arial'; font-size: 9px\">x</text></svg>", 1, "style=\"font:6px 'Arial';font-size:100px\"");
            // Illustrator: a document type with entities, the size in a class, the place in a matrix, a declared encoding
            Rewrite("fix_illustrator_classes", "<?xml version=\"1.0\" encoding=\"iso-8859-1\"?>\n<!DOCTYPE svg PUBLIC \"-//W3C//DTD SVG 1.1//EN\" \"http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd\" [\n\t<!ENTITY ns_flows \"http://ns.adobe.com/Flows/1.0/\">\n]>\n" +
                "<svg version=\"1.1\" xmlns=\"http://www.w3.org/2000/svg\" xmlns:a=\"&ns_flows;\"><style type=\"text/css\">.st0{font-family:'ArialMT';}\n.st1{font-size:6px;}</style>" +
                "<text transform=\"matrix(1 0 0 1 10 20)\" class=\"st0 st1\">Other class</text></svg>", 1,
                "style=\"font-size:100px\"", "transform=\"matrix(1 0 0 1 10 20) scale(0.06)\"", "encoding=\"UTF-8\"", "xmlns:a=\"http://ns.adobe.com/Flows/1.0/\"");
            Rewrite("fix_descendant_rule", Svg + "<style>g.lab text{font-size:7px}</style><g class=\"lab\"><text>x</text></g></svg>", 1,
                "style=\"font-size:100px\"", "scale(0.07)");
            Rewrite("fix_inherited_from_group", Svg + "<g font-size=\"8\"><text x=\"1\" y=\"2\">Inherited</text></g></svg>", 1,
                "style=\"font-size:100\"", "x=\"12.5\"", "y=\"25\"", "scale(0.08)");
            Rewrite("fix_subscripts", Svg + "<text x=\"0\" y=\"10\" font-size=\"6\"><tspan font-size=\"4.5\" dy=\"1.5\">1</tspan><tspan font-size=\"50%\">x</tspan></text></svg>", 1,
                "<tspan font-size=\"75\" dy=\"25\" style=\"font-size:75\">", "<tspan font-size=\"50%\">");
            Rewrite("fix_points_keep_unit", Svg + "<text font-size=\"6pt\">pt</text></svg>", 1, "font-size=\"75pt\"", "scale(0.08)");
            Rewrite("fix_no_size_anywhere", Svg + "<text x=\"1\" y=\"2\">default</text></svg>", 1, "style=\"font-size:100\"", "x=\"8.3333333\"");
            Rewrite("fix_spacing", Svg + "<text font-size=\"6\" letter-spacing=\"0.5\">ab</text><text font-size=\"6\" letter-spacing=\"0.1em\">cd</text></svg>", 2,
                "letter-spacing=\"8.3333333\"", "letter-spacing=\"0.1em\"");
            Rewrite("fix_position_lists", Svg + "<text font-size=\"6\" x=\"1 2,3\" y=\"4\">abc</text></svg>", 1, "x=\"16.6666667 33.3333333 50\"", "y=\"66.6666667\"");
            Rewrite("fix_one_of_two", Svg + "<text font-size=\"6\">a</text><text font-size=\"6\" stroke=\"red\">b</text></svg>", 1, "stroke=\"red\">b</text>");

            Rewrite("keep_outlined_text", Svg + "<g stroke=\"#000\"><text font-size=\"6\">x</text></g></svg>", 0);
            Rewrite("keep_text_on_path", Svg + "<text font-size=\"6\"><textPath href=\"#p\">x</textPath></text></svg>", 0);
            Rewrite("keep_size_keyword", Svg + "<text font-size=\"large\">x</text></svg>", 0);
            Rewrite("keep_large_text", Svg + "<text font-size=\"80\">x</text></svg>", 0);
            Rewrite("keep_gradient_fill", Svg + "<text font-size=\"6\" fill=\"url(#g)\">x</text></svg>", 0);
            Rewrite("keep_css_transform", Svg + "<text font-size=\"6\" style=\"transform: rotate(5deg)\">x</text></svg>", 0);
            Rewrite("keep_unknown_selector", Svg + "<style>text:first-child{font-size:6px}</style><text font-size=\"6\">x</text></svg>", 0);
            Rewrite("keep_media_rule", Svg + "<style>@media print{text{font-size:3px}}</style><text font-size=\"6\">x</text></svg>", 0);
            Rewrite("keep_important_rule", Svg + "<style>.a{font-size:6px !important}</style><text class=\"a\">x</text></svg>", 0);
        }

        // ------------------------------------------------------------------ figures made here

        /// <summary>A "map" like a micrograph of one field: the same soft background in all, a dark spot where <paramref name="seed"/> puts it.</summary>
        private static byte[] Map(int seed, int size)
        {
            var rnd = new Random(seed);
            double sx = size * (0.25 + 0.5 * rnd.NextDouble()), sy = size * (0.25 + 0.5 * rnd.NextDouble()), r = size * 0.12;
            using (var bmp = new Bitmap(size, size, PixelFormat.Format32bppArgb))
            {
                BitmapData d = bmp.LockBits(new Rectangle(0, 0, size, size), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                var row = new byte[size * 4];
                for (int y = 0; y < size; y++)
                {
                    for (int x = 0; x < size; x++)
                    {
                        double bg = 0.5 + 0.2 * Math.Sin(x * 0.07) * Math.Cos(y * 0.05);
                        double spot = Math.Exp(-((x - sx) * (x - sx) + (y - sy) * (y - sy)) / (2 * r * r));
                        double v = Math.Max(0, Math.Min(1, bg - 0.55 * spot + 0.03 * (rnd.NextDouble() - 0.5)));
                        row[x * 4] = (byte)(150 + 90 * v); row[x * 4 + 1] = (byte)(120 + 110 * v); row[x * 4 + 2] = (byte)(140 + 110 * v); row[x * 4 + 3] = 255;
                    }
                    System.Runtime.InteropServices.Marshal.Copy(row, 0, new IntPtr(d.Scan0.ToInt64() + (long)y * d.Stride), row.Length);
                }
                bmp.UnlockBits(d);
                using (var ms = new MemoryStream()) { bmp.Save(ms, ImageFormat.Png); return ms.ToArray(); }
            }
        }

        /// <summary>
        /// A figure as plotting programs write it, 200 x 150 units (a unit is a point on the slide): twelve maps
        /// that look alike, half of them drawn upside down as matplotlib does (one twice: the same bitmap in two
        /// places), and its texts written in the ways such programs write them, 6 and 7 units high.
        /// </summary>
        private static string Figure(int seed, out List<byte[]> bitmaps)
        {
            bitmaps = new List<byte[]>();
            var sb = new StringBuilder();
            sb.Append("<svg xmlns=\"http://www.w3.org/2000/svg\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" width=\"266.667\" height=\"200\" viewBox=\"0 0 200 150\">");
            sb.Append("<style type=\"text/css\">.lbl{font-size:6px;font-family:Arial}</style>");
            for (int i = 0; i < 12; i++)
            {
                byte[] png = i == 7 ? bitmaps[2] : Map(seed * 100 + i, 150);
                bitmaps.Add(png);
                double x = 60 + (i % 4) * 32, y = 20 + (i / 4) * 32;
                string uri = "data:image/png;base64," + Convert.ToBase64String(png);
                if (i % 2 == 0)
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<image x=\"{0}\" y=\"{1}\" width=\"30\" height=\"30\" xlink:href=\"{2}\"/>", x, y, uri);
                else
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<image x=\"{0}\" y=\"{1}\" width=\"30\" height=\"30\" transform=\"matrix(1 0 0 -1 0 {2})\" xlink:href=\"{3}\"/>", x, -y - 30, 0, uri);
            }
            sb.Append("<text x=\"124\" y=\"12\" font-size=\"7\" font-family=\"Arial\" text-anchor=\"middle\">Focal-plane intensity</text>");
            sb.Append("<text style=\"font: 6px 'Arial'; text-anchor: end\" x=\"56\" y=\"38\">Reference</text>");
            sb.Append("<text class=\"lbl\" transform=\"matrix(1 0 0 1 20 70)\">Other class</text>");
            sb.Append("<g font-size=\"6\" font-family=\"Arial\"><text x=\"20\" y=\"102\">Missing segment</text></g>");
            sb.Append("<text x=\"20\" y=\"125\" font-family=\"Arial\"><tspan font-size=\"6\" font-style=\"italic\">f</tspan> <tspan font-size=\"4.5\" dy=\"1.5\">1</tspan></text>");
            sb.Append("<text transform=\"rotate(-90 8 120)\" x=\"8\" y=\"120\" font-size=\"6\" font-family=\"Arial\">Wrong design</text>");
            sb.Append("<text x=\"60\" y=\"140\" font-size=\"6\" font-family=\"Arial\" letter-spacing=\"0.3\">Integrity not judged</text>");
            sb.Append("</svg>");
            return sb.ToString();
        }

        // ------------------------------------------------------------------ reading the PDF

        private sealed class TextRun { public double X, Y, Size; public List<double> Gaps = new List<double>(); }
        private sealed class Drawn { public int Obj; public double[] M; }

        private static readonly double[] Identity = { 1, 0, 0, 1, 0, 0 };

        private static double[] Mul(double[] m, double[] c)
        {
            return new[]
            {
                m[0] * c[0] + m[1] * c[2], m[0] * c[1] + m[1] * c[3],
                m[2] * c[0] + m[3] * c[2], m[2] * c[1] + m[3] * c[3],
                m[4] * c[0] + m[5] * c[2] + c[4], m[4] * c[1] + m[5] * c[3] + c[5],
            };
        }

        private static double[] Last(List<object> ops, int n)
        {
            var v = new double[n];
            for (int i = 0; i < n; i++) v[i] = PdfPictures.Num(ops[ops.Count - n + i]);
            return v;
        }

        /// <summary>
        /// The PDF's text runs (where each starts, how large), images (in the order drawn) and, when asked, the widths of
        /// the lines it strokes (in page points), into form XObjects too.
        /// </summary>
        private static void Read(byte[] pdf, List<TextRun> runs, List<Drawn> images, out PdfPictures.PdfFile file, List<double> strokes = null)
        {
            file = new PdfPictures.PdfFile(pdf);
            var page = file.Get(file.FindPage()) as Dictionary<string, object>;
            var res = file.Resolve(PdfPictures.Value(page, "Resources")) as Dictionary<string, object>;
            object contents = file.Resolve(PdfPictures.Value(page, "Contents"));
            var parts = contents is List<object> ? (List<object>)contents : new List<object> { PdfPictures.Value(page, "Contents") };
            using (var all = new MemoryStream())
            {
                foreach (object part in parts)
                {
                    byte[] data = file.Decode(file.Get(((PdfPictures.PdfRef)part).Num) as PdfPictures.PdfStream);
                    all.Write(data, 0, data.Length);
                    all.WriteByte((byte)'\n');
                }
                Walk(file, all.ToArray(), res, Identity, runs, images, strokes ?? new List<double>(), 0);
            }
        }

        private static void Walk(PdfPictures.PdfFile file, byte[] content, Dictionary<string, object> res, double[] ctm, List<TextRun> runs, List<Drawn> images, List<double> strokes, int depth)
        {
            var lx = new PdfPictures.Lexer(content, 0);
            var ops = new List<object>();
            var saved = new Stack<double[]>();
            var savedWidth = new Stack<double>();
            double width = 1;
            double[] tm = null;
            double size = 0;
            while (true)
            {
                object t = lx.Value(true);
                if (t == null) { if (lx.AtEnd) break; ops.Add(null); continue; }
                var op = t as PdfPictures.PdfOp;
                if (op == null) { ops.Add(t); continue; }
                switch (op.V)
                {
                    case "q": saved.Push(ctm); savedWidth.Push(width); break;
                    case "Q": if (saved.Count > 0) { ctm = saved.Pop(); width = savedWidth.Pop(); } break;
                    case "w": if (ops.Count >= 1) width = PdfPictures.Num(ops[ops.Count - 1]); break;
                    case "S": case "s": case "B": case "b": case "B*": case "b*":
                        strokes.Add(width * Math.Sqrt(Math.Abs(ctm[0] * ctm[3] - ctm[1] * ctm[2])));
                        break;
                    case "cm": if (ops.Count >= 6) ctm = Mul(Last(ops, 6), ctm); break;
                    case "BT": tm = Identity; break;
                    case "Tf": if (ops.Count >= 1) size = PdfPictures.Num(ops[ops.Count - 1]); break;
                    case "Tm": if (ops.Count >= 6) tm = Last(ops, 6); break;
                    case "Td": case "TD": if (ops.Count >= 2 && tm != null) { double[] d = Last(ops, 2); tm = Mul(new[] { 1, 0, 0, 1, d[0], d[1] }, tm); } break;
                    case "TJ": case "Tj":
                        if (tm == null) break;
                        double[] m = Mul(tm, ctm);
                        var run = new TextRun { X = m[4], Y = m[5], Size = size * Math.Sqrt(Math.Abs(m[0] * m[3] - m[1] * m[2])) };
                        var arr = ops.Count > 0 ? ops[ops.Count - 1] as List<object> : null;
                        if (op.V == "TJ" && arr != null) foreach (object o in arr) if (o is double) run.Gaps.Add((double)o);
                        runs.Add(run);
                        break;
                    case "Do":
                        if (ops.Count == 0 || !(ops[ops.Count - 1] is PdfPictures.PdfName)) break;
                        var xo = file.Resolve(PdfPictures.Value(res, "XObject")) as Dictionary<string, object>;
                        var r = xo == null ? null : PdfPictures.Value(xo, ((PdfPictures.PdfName)ops[ops.Count - 1]).V) as PdfPictures.PdfRef;
                        var s = r == null ? null : file.Get(r.Num) as PdfPictures.PdfStream;
                        var sub = s == null ? null : file.Resolve(PdfPictures.Value(s.Dict, "Subtype")) as PdfPictures.PdfName;
                        if (sub == null) break;
                        if (sub.V == "Image") images.Add(new Drawn { Obj = r.Num, M = ctm });
                        else if (sub.V == "Form" && depth < 8)
                        {
                            double[] fm = Identity;
                            var mat = file.Resolve(PdfPictures.Value(s.Dict, "Matrix")) as List<object>;
                            if (mat != null && mat.Count == 6) { fm = new double[6]; for (int i = 0; i < 6; i++) fm[i] = PdfPictures.Num(file.Resolve(mat[i])); }
                            var own = file.Resolve(PdfPictures.Value(s.Dict, "Resources")) as Dictionary<string, object>;
                            byte[] data = file.Decode(s);
                            if (data != null) Walk(file, data, own ?? res, Mul(fm, ctm), runs, images, strokes, depth + 1);
                        }
                        break;
                    case "BI": lx.SkipInlineImage(); break;
                }
                ops.Clear();
            }
        }

        /// <summary>
        /// The middle size of the shifts between letters, in thousandths of the font size (the middle: a letter spacing
        /// the text asks for is a shift too).
        /// </summary>
        private static double MiddleGap(List<TextRun> runs)
        {
            var all = new List<double>();
            foreach (TextRun r in runs) foreach (double g in r.Gaps) all.Add(Math.Abs(g));
            if (all.Count == 0) return 0;
            all.Sort();
            return all[all.Count / 2];
        }

        /// <summary>The image's pixels equal the bitmap's (as RGB or grey, and its transparency as a soft mask).</summary>
        private static bool SamePixels(PdfPictures.PdfFile file, int obj, byte[] png, out string why)
        {
            why = "";
            var s = file.Get(obj) as PdfPictures.PdfStream;
            int w = (int)PdfPictures.Num(file.Resolve(PdfPictures.Value(s.Dict, "Width"))), h = (int)PdfPictures.Num(file.Resolve(PdfPictures.Value(s.Dict, "Height")));
            using (var ms = new MemoryStream(png))
            using (var bmp = new Bitmap(ms))
            {
                if (w != bmp.Width || h != bmp.Height) { why = w + "x" + h + " instead of " + bmp.Width + "x" + bmp.Height; return false; }
                byte[] px = file.Decode(s);
                var cs = file.Resolve(PdfPictures.Value(s.Dict, "ColorSpace")) as PdfPictures.PdfName;
                int n = cs != null && cs.V == "DeviceGray" ? 1 : 3;
                if (px == null || px.Length < w * h * n) { why = "pixels not readable here"; return false; }
                for (int y = 0; y < h; y++)
                    for (int x = 0; x < w; x++)
                    {
                        Color c = bmp.GetPixel(x, y);
                        int i = (y * w + x) * n;
                        bool same = n == 1 ? px[i] == c.R : px[i] == c.R && px[i + 1] == c.G && px[i + 2] == c.B;
                        if (!same) { why = "pixel " + x + "," + y + " differs"; return false; }
                    }
            }
            return true;
        }

        // ------------------------------------------------------------------ the cases

        private static string Hex(byte[] b) { return Convert.ToBase64String(b); }

        /// <summary>Where PowerPoint draws the shapes, with outlines and effects: the frame of its EMF picture of them.</summary>
        private static RectD Emf(PowerPoint.ShapeRange r, string file)
        {
            r.Export(file, PowerPoint.PpShapeFormat.ppShapeFormatEMF);
            byte[] hdr = new byte[40];
            using (FileStream fs = File.OpenRead(file)) fs.Read(hdr, 0, 40);
            File.Delete(file);
            const double k = 72.0 / 2540.0;
            double l = BitConverter.ToInt32(hdr, 24) * k, t = BitConverter.ToInt32(hdr, 28) * k;
            double rr = BitConverter.ToInt32(hdr, 32) * k, bb = BitConverter.ToInt32(hdr, 36) * k;
            return new RectD(l, t, rr - l, bb - t);
        }

        /// <summary>
        /// One selection: its SVG must hold <paramref name="svgBitmaps"/> in this order (null: a lone SVG picture's
        /// stored file, written as it is, at its size on the slide), and <paramref name="svgMust"/> when given; its
        /// PDF must draw <paramref name="pdfBitmaps"/> in this order, pixel for pixel (null for a picture that is not
        /// an SVG's: its size only), with the letters of <paramref name="texts"/> texts in finer units, spaced as the
        /// font says, where PowerPoint's own PDF has them crowded and gapped, at the same places and sizes. Both have
        /// the size PowerPoint's own picture of the selection has.
        /// </summary>
        private static void Case(string name, PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide,
                                 PowerPoint.ShapeRange range, bool child, string outDir, List<byte[]> svgBitmaps, List<byte[]> pdfBitmaps, int texts,
                                 string svgMust = null)
        {
            try
            {
                var bg = new BackgroundOptions();
                string svg = Path.Combine(outDir, name + ".svg"), pdf = Path.Combine(outDir, name + ".pdf"), before = Path.Combine(outDir, name + "-powerpoint.pdf");
                SizeD svgSize = Exporter.ExportSvg(app, pres, slide, range, child, svg, bg);
                Exception svgFallback = Exporter.LastSvgFallback;
                int svgBack = Exporter.LastSvgBitmaps;
                bool asStored = Exporter.LastSvgAsStored;
                Exporter.FixSvgText = false;
                try { Exporter.ExportPdf(app, pres, slide, range, child, before, bg); }
                finally { Exporter.FixSvgText = true; }
                SizeD pdfSize = Exporter.ExportPdf(app, pres, slide, range, child, pdf, bg);
                Exception pdfFallback = Exporter.LastPdfFallback ?? Exporter.LastPdfTextFallback;
                int fixedTexts = Exporter.LastPdfTexts, pdfBack = Exporter.LastPdfBitmaps;
                RectD truth = Emf(range, Path.Combine(outDir, "_truth.emf"));
                bool sized = Math.Abs(svgSize.W - truth.W) < 2 && Math.Abs(svgSize.H - truth.H) < 2 && Math.Abs(pdfSize.W - truth.W) < 2 && Math.Abs(pdfSize.H - truth.H) < 2;

                // the SVG's bitmaps
                string svgText = File.ReadAllText(svg, Encoding.UTF8);
                var inSvg = new List<string>();
                foreach (Match m in Regex.Matches(svgText, "data:image/[a-z]+;base64,([A-Za-z0-9+/=]+)")) inSvg.Add(m.Groups[1].Value);
                bool svgOk = svgFallback == null && asStored == (svgBitmaps == null) && sized && (svgMust == null || svgText.Contains(svgMust));
                string svgNote;
                if (svgBitmaps == null)
                {
                    // a lone SVG picture: PowerPoint writes the stored file, every bitmap where it is
                    int same = 0;
                    for (int i = 0; i < Math.Min(inSvg.Count, pdfBitmaps.Count); i++) if (pdfBitmaps[i] != null && inSvg[i] == Hex(pdfBitmaps[i])) same++;
                    svgOk &= inSvg.Count == pdfBitmaps.Count && same == pdfBitmaps.Count && svgBack == 0;
                    svgNote = same + " of " + pdfBitmaps.Count + " bitmaps as stored";
                }
                else
                {
                    // PowerPoint's SVG holds a bitmap shown in two places once, where it is first drawn, or (a turned
                    // picture) once for each place
                    var all = new List<string>();
                    var want = new List<string>();
                    foreach (byte[] b in svgBitmaps) { all.Add(Hex(b)); if (!want.Contains(Hex(b))) want.Add(Hex(b)); }
                    if (inSvg.Count == all.Count) want = all;
                    int same = 0;
                    for (int i = 0; i < Math.Min(inSvg.Count, want.Count); i++) if (inSvg[i] == want[i]) same++;
                    svgOk &= inSvg.Count == want.Count && same == want.Count;
                    svgNote = same + " of " + want.Count + " bitmaps themselves in their places (" + svgBack + " given back)";
                }

                // the PDF's bitmaps
                var runs = new List<TextRun>(); var images = new List<Drawn>();
                PdfPictures.PdfFile file;
                Read(File.ReadAllBytes(pdf), runs, images, out file);
                int right = 0;
                string why = "";
                for (int i = 0; i < Math.Min(images.Count, pdfBitmaps.Count); i++)
                {
                    string w;
                    if (pdfBitmaps[i] == null) { right++; continue; }
                    if (SamePixels(file, images[i].Obj, pdfBitmaps[i], out w)) right++;
                    else if (why.Length == 0) why = "  image " + i + ": " + w;
                }
                bool pdfOk = pdfFallback == null && images.Count == pdfBitmaps.Count && right == pdfBitmaps.Count;

                // the PDF's letters, against PowerPoint's own
                var old = new List<TextRun>(); var oldImages = new List<Drawn>();
                PdfPictures.PdfFile oldFile;
                Read(File.ReadAllBytes(before), old, oldImages, out oldFile);
                double moved = 0, resized = 0;
                for (int i = 0; i < Math.Min(runs.Count, old.Count); i++)
                {
                    moved = Math.Max(moved, Math.Max(Math.Abs(runs[i].X - old[i].X), Math.Abs(runs[i].Y - old[i].Y)));
                    resized = Math.Max(resized, Math.Abs(runs[i].Size / old[i].Size - 1));
                }
                double gapNow = MiddleGap(runs), gapBefore = MiddleGap(old);
                // PowerPoint's own places are up to a couple of points off (s11 holds the places against the SVG), and its
                // sizes rounded (a 4.5-unit subscript drawn 5 units high): the sizes only as near as that
                bool textOk = fixedTexts == texts && runs.Count == old.Count && moved < 3 && resized < 0.2 && (texts == 0 || (gapBefore > 30 && gapNow < 15));

                Check(name, svgOk && pdfOk && textOk, string.Format(CultureInfo.InvariantCulture,
                    "svg: {0}{1}{16}; pdf: {2} of {3} images right ({4} given back){5}{6}; text: {7} of {8} texts finer, {9} runs (PowerPoint {10}), letters off {11:0.#} (PowerPoint {12:0.#}), moved {13:0.###} pt, size {14:0.#}%{15}; svg {17:0.#} x {18:0.#}, pdf {19:0.#} x {20:0.#} pt (true {21:0.#} x {22:0.#})",
                    svgNote, svgFallback == null ? "" : " SVG FELL BACK: " + svgFallback.Message, right, pdfBitmaps.Count, pdfBack, why,
                    pdfFallback == null ? "" : " PDF FELL BACK: " + pdfFallback.Message, fixedTexts, texts, runs.Count, old.Count, gapNow, gapBefore, moved, resized * 100,
                    images.Count == pdfBitmaps.Count ? "" : "  (" + images.Count + " images drawn, " + pdfBitmaps.Count + " expected)",
                    (asStored ? ", as stored" : ", drawn by PowerPoint") + (svgMust != null && !svgText.Contains(svgMust) ? ", WITHOUT " + svgMust : ""),
                    svgSize.W, svgSize.H, pdfSize.W, pdfSize.H, truth.W, truth.H));
            }
            catch (Exception ex) { failures++; Console.WriteLine("{0,-30} FAILED: {1}", name, ex); }
        }

        private static readonly double[] LineWidths = { 0.25, 0.3, 0.5, 0.8, 1.0, 1.5 };
        private static readonly double[,] TextPlaces = { { 130, 20 }, { 130, 50 }, { 160, 80 }, { 130, 110 } };

        /// <summary>200 x 120 units, a unit a point at its own size: lines of <see cref="LineWidths"/>, words at <see cref="TextPlaces"/>.</summary>
        private static string LinesFigure()
        {
            var sb = new StringBuilder("<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"266.667\" height=\"160\" viewBox=\"0 0 200 120\">");
            for (int i = 0; i < LineWidths.Length; i++)
                sb.AppendFormat(CultureInfo.InvariantCulture, "<path d=\"M10 {0}L120 {0}\" stroke=\"#000\" stroke-width=\"{1}\" fill=\"none\"/>", 10 + 15 * i, LineWidths[i]);
            string[] words = { "Alpha", "Beta", "Gamma", "Delta" };
            for (int i = 0; i < words.Length; i++)
                sb.AppendFormat(CultureInfo.InvariantCulture, "<text x=\"{0}\" y=\"{1}\" font-size=\"6\" font-family=\"Arial\">{2}</text>", TextPlaces[i, 0], TextPlaces[i, 1], words[i]);
            return sb.Append("</svg>").ToString();
        }

        /// <summary>
        /// Thin lines and the places of words in the PDF, held against the SVG: PowerPoint's own PDF draws lines thinner
        /// than 0.88 pt (at the SVG's own size) 0.88 pt wide and puts words up to a couple of points off.
        /// </summary>
        private static void LinesCase(string name, PowerPoint.Application app, PowerPoint.Presentation pres, PowerPoint.Slide slide, PowerPoint.ShapeRange range, string outDir)
        {
            try
            {
                var bg = new BackgroundOptions();
                string pdf = Path.Combine(outDir, name + ".pdf"), before = Path.Combine(outDir, name + "-powerpoint.pdf");
                Exporter.FixSvgText = false;
                try { Exporter.ExportPdf(app, pres, slide, range, false, before, bg); }
                finally { Exporter.FixSvgText = true; }
                Exporter.ExportPdf(app, pres, slide, range, false, pdf, bg);
                int enlarged = Exporter.LastPdfEnlarged;

                Func<string, string> report = file =>
                {
                    var runs = new List<TextRun>(); var images = new List<Drawn>(); var strokes = new List<double>();
                    PdfPictures.PdfFile f;
                    Read(File.ReadAllBytes(file), runs, images, out f, strokes);
                    strokes.Sort();
                    double scale = strokes.Count > 0 ? strokes[strokes.Count - 1] / LineWidths[LineWidths.Length - 1] : 1;   // the 1.5 line
                    double widthOff = 0;
                    var got = new List<string>();
                    foreach (double w in LineWidths)
                    {
                        double near = double.MaxValue;
                        foreach (double s in strokes) if (Math.Abs(s - w * scale) < Math.Abs(near - w * scale)) near = s;
                        widthOff = Math.Max(widthOff, Math.Abs(near / (w * scale) - 1));
                        got.Add(near.ToString("0.###", CultureInfo.InvariantCulture));
                    }
                    double placeOff = runs.Count == 4 ? 0 : double.MaxValue;
                    for (int i = 1; i < 4 && runs.Count == 4; i++)
                    {
                        double dx = runs[i].X - runs[0].X, dy = runs[i].Y - runs[0].Y;
                        double ex = (TextPlaces[i, 0] - TextPlaces[0, 0]) * scale, ey = -(TextPlaces[i, 1] - TextPlaces[0, 1]) * scale;
                        placeOff = Math.Max(placeOff, Math.Max(Math.Abs(dx - ex), Math.Abs(dy - ey)));
                    }
                    return string.Format(CultureInfo.InvariantCulture, "{0:0.000}|{1:0.000}|{2} lines {3} pt", widthOff, placeOff, strokes.Count, string.Join(", ", got.ToArray()));
                };
                string[] now = report(pdf).Split('|'), old = report(before).Split('|');
                double wOff = double.Parse(now[0], CultureInfo.InvariantCulture), pOff = double.Parse(now[1], CultureInfo.InvariantCulture);
                bool ok = enlarged == 1 && wOff < 0.02 && pOff < 0.15
                       && double.Parse(old[0], CultureInfo.InvariantCulture) > 0.5;         // PowerPoint's own: the thin lines far too wide
                Check(name, ok, string.Format(CultureInfo.InvariantCulture,
                    "{0} svg made larger; widths off {1:0.#}% ({2}), words off {3:0.###} pt; PowerPoint's own: widths off {4:0.#}% ({5}), words off {6} pt",
                    enlarged, wOff * 100, now[2], pOff, double.Parse(old[0], CultureInfo.InvariantCulture) * 100, old[2], old[1]));
            }
            catch (Exception ex) { failures++; Console.WriteLine("{0,-30} FAILED: {1}", name, ex); }
        }

        /// <summary>
        /// A presentation saved with one SVG picture on its slide, its file then changed as a script would change it
        /// (the SVG replaced by <paramref name="svg"/> as written; a 3 pt red outline when <paramref name="outline"/>), and
        /// opened again.
        /// </summary>
        private static PowerPoint.Presentation Written(PowerPoint.Application app, string file, string figure, string svg, bool outline)
        {
            PowerPoint.Presentation p = app.Presentations.Add(F);
            p.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes.AddPicture(figure, F, T, 20, 20, 200, 150);
            p.SaveAs(file);
            p.Close();
            using (var zip = new System.IO.Compression.ZipArchive(new FileStream(file, FileMode.Open), System.IO.Compression.ZipArchiveMode.Update))
                foreach (System.IO.Compression.ZipArchiveEntry e in zip.Entries)
                {
                    string text = null;
                    if (svg != null && e.FullName.EndsWith(".svg", StringComparison.OrdinalIgnoreCase)) text = svg;
                    else if (outline && e.FullName == "ppt/slides/slide1.xml")
                    {
                        using (var r = new StreamReader(e.Open())) text = r.ReadToEnd();
                        text = new Regex("(<p:pic>.*?<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>)", RegexOptions.Singleline)
                            .Replace(text, "$1<a:ln w=\"38100\"><a:solidFill><a:srgbClr val=\"C02020\"/></a:solidFill></a:ln>", 1);
                    }
                    if (text == null) continue;
                    using (Stream s = e.Open()) { s.SetLength(0); byte[] bytes = new UTF8Encoding(false).GetBytes(text); s.Write(bytes, 0, bytes.Length); }
                }
            return app.Presentations.Open(file, F, F, F);
        }

        public static void Run(PowerPoint.Application app, string outDir)
        {
            failures = 0;
            RewriteTests();

            string dir = Path.Combine(outDir, "svgpictures");
            Directory.CreateDirectory(dir);
            List<byte[]> mapsA, mapsB;
            string figA = Path.Combine(dir, "figure-a.svg"), figB = Path.Combine(dir, "figure-b.svg");
            File.WriteAllText(figA, Figure(1, out mapsA), new UTF8Encoding(false));
            string textB = Figure(2, out mapsB);
            // the second figure holds one bitmap of the first too: PowerPoint keeps it once in a PDF
            textB = textB.Replace(Convert.ToBase64String(mapsB[4]), Convert.ToBase64String(mapsA[4]));
            mapsB[4] = mapsA[4];
            File.WriteAllText(figB, textB, new UTF8Encoding(false));
            int textsPerFigure;
            SvgPdfFix.Rescale(File.ReadAllBytes(figA), out textsPerFigure);
            string photo = Path.Combine(dir, "photo.png");
            using (var bmp = new Bitmap(600, 400, PixelFormat.Format24bppRgb))
            {
                using (Graphics g = Graphics.FromImage(bmp)) { g.Clear(Color.SteelBlue); g.FillEllipse(Brushes.Gold, 100, 80, 300, 200); }
                bmp.Save(photo, ImageFormat.Png);
            }

            PowerPoint.Presentation pres = app.Presentations.Add(F);
            try
            {
                PowerPoint.Slide slide = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);
                PowerPoint.Shapes sh = slide.Shapes;
                PowerPoint.Shape a = sh.AddPicture(figA, F, T, 20, 20, 200, 150);
                PowerPoint.Shape b = sh.AddPicture(figB, F, T, 240, 20, 200, 150);
                PowerPoint.Shape label = sh.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 20, 180, 300, 24);
                label.TextFrame.TextRange.Text = "Figure 4 | Validation of the four checks";
                PowerPoint.Shape p = sh.AddPicture(photo, F, T, 460, 20, 120, 80);
                Console.WriteLine("{0,-30} {1}", "svg pictures", "type " + (int)a.Type + ", " + textsPerFigure + " texts the rewriting changes per figure");

                var both = new List<byte[]>(mapsA); both.AddRange(mapsB);
                Case("s1_lone_svg_picture", app, pres, slide, sh.Range(new object[] { a.Name }), false, dir, null, mapsA, 2 * textsPerFigure);
                var withPhoto = new List<byte[]>(both); withPhoto.Add(null);
                var svgWithPhoto = new List<byte[]>(both); svgWithPhoto.Add(File.ReadAllBytes(photo));
                Case("s2_two_figures_text_photo", app, pres, slide, sh.Range(new object[] { a.Name, b.Name, label.Name, p.Name }), false, dir, svgWithPhoto, withPhoto, 2 * textsPerFigure);

                b.Rotation = 90;
                Case("s3_turned_figure", app, pres, slide, sh.Range(new object[] { a.Name, b.Name }), false, dir, both, both, 2 * textsPerFigure);
                b.Rotation = 0;

                PowerPoint.Shape box = sh.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 20, 220, 60, 40);
                PowerPoint.Shape grp = sh.Range(new object[] { a.Name, box.Name }).Group();
                Case("s4_figure_in_group", app, pres, slide, sh.Range(new object[] { grp.Name }), false, dir, mapsA, mapsA, 2 * textsPerFigure);
                Case("s5_figure_chosen_in_group", app, pres, slide, grp.GroupItems.Range(new object[] { 1 }), true, dir, null, mapsA, 2 * textsPerFigure);

                // A lone SVG picture PowerPoint writes as stored, at the size the file gives and without a turn, a flip
                // or an outline: made smaller and stretched it stays the stored file, at its size on the slide; turned,
                // flipped or outlined it has to be drawn, its bitmaps given back
                PowerPoint.Slide alone = pres.Slides.Add(2, PowerPoint.PpSlideLayout.ppLayoutBlank);
                PowerPoint.Shape l = alone.Shapes.AddPicture(figA, F, T, 60, 60, 120, 70);
                Func<PowerPoint.ShapeRange> L = () => alone.Shapes.Range(new object[] { l.Name });
                Case("s6_lone_smaller_stretched", app, pres, alone, L(), false, dir, null, mapsA, textsPerFigure, "preserveAspectRatio=\"none\"");
                l.LockAspectRatio = F; l.Width = 200; l.Height = 150;
                l.Rotation = 30;
                Case("s7_lone_turned", app, pres, alone, L(), false, dir, mapsA, mapsA, textsPerFigure);
                l.Rotation = 0;
                l.Flip(Office.MsoFlipCmd.msoFlipHorizontal);
                Case("s8_lone_flipped", app, pres, alone, L(), false, dir, mapsA, mapsA, textsPerFigure);
            }
            finally { pres.Saved = T; pres.Close(); }

            // An outline (PowerPoint's Graphics Outline; the object model cannot give an SVG picture one): PowerPoint
            // draws the picture itself, outline and all
            pres = Written(app, Path.Combine(dir, "outlined.pptx"), figA, null, true);
            try { Case("s9_lone_outlined", app, pres, pres.Slides[1], pres.Slides[1].Shapes.Range(new object[] { 1 }), false, dir, mapsA, mapsA, textsPerFigure); }
            finally { pres.Saved = T; pres.Close(); }

            // An SVG put into the file as written, as scripts such as python-pptx do (PowerPoint cleans the SVGs it
            // inserts itself: it drops the "font" shorthand, which it does not read). Its drawing starts at (-20, -15).
            List<byte[]> mapsC;
            string written = Figure(3, out mapsC).Replace("viewBox=\"0 0 200 150\"", "viewBox=\"-20 -15 220 165\"");
            int textsWritten;
            SvgPdfFix.Rescale(Encoding.UTF8.GetBytes(written), out textsWritten);
            pres = Written(app, Path.Combine(dir, "as-written.pptx"), figA, written, false);
            try
            {
                PowerPoint.Slide slide = pres.Slides[1];
                PowerPoint.ShapeRange w = slide.Shapes.Range(new object[] { 1 });
                Case("s10_written_by_a_script", app, pres, slide, w, false, dir, null, mapsC, textsWritten);
                // a background covers the drawing where it is, not from (0, 0)
                string back = Path.Combine(dir, "s10_written_by_a_script-white.svg");
                Exporter.ExportSvg(app, pres, slide, w, false, back, new BackgroundOptions { Transparent = false, Color = Color.White });
                string rect = "<rect x=\"-20\" y=\"-15\" width=\"220\" height=\"165\" fill=\"#FFFFFF\"/>";
                Check("s10_background", File.ReadAllText(back, Encoding.UTF8).Contains(rect), rect);
            }
            finally { pres.Saved = T; pres.Close(); }

            // thin lines, and the places of words
            string linesFile = Path.Combine(dir, "lines.svg");
            File.WriteAllText(linesFile, LinesFigure(), new UTF8Encoding(false));
            pres = app.Presentations.Add(F);
            try
            {
                PowerPoint.Slide slide = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);
                PowerPoint.Shape pic = slide.Shapes.AddPicture(linesFile, F, T, 40, 40, 200, 120);
                LinesCase("s11_thin_lines_and_places", app, pres, slide, slide.Shapes.Range(new object[] { pic.Name }), dir);
            }
            finally { pres.Saved = T; pres.Close(); }

            Console.WriteLine("{0,-30} {1}", "svg pictures", failures == 0 ? "all OK" : failures + " MISMATCH");
        }
    }
}
