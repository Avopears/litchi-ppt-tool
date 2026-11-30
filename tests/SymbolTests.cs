using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// The symbol library: the catalogue, and every symbol put on a slide: what it is made of, its size, lines and
    /// colours, where it goes, and that PowerPoint draws it as the thumbnail does (the exported slide against the same
    /// symbols drawn with GDI+).
    /// </summary>
    internal static class SymbolTests
    {
        private static int passed, failed;
        private static readonly Office.MsoTriState F = Office.MsoTriState.msoFalse;
        private const int Cols = 10;
        private const float CellW = 96, CellH = 84, Px = 2;    // a 960 x 540 pt slide in cells; pixels a point when exported

        public static void Run(PowerPoint.Application app, string outDir)
        {
            passed = failed = 0;
            string dir = Path.Combine(outDir, "symbols");
            Directory.CreateDirectory(dir);
            Catalogue();
            PowerPoint.Presentation pres = app.Presentations.Add(F);
            try
            {
                pres.PageSetup.SlideWidth = 960;
                pres.PageSetup.SlideHeight = 540;
                PowerPoint.Slide slide = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);
                AllOnASlide(slide, dir);
                foreach (PowerPoint.Shape s in Shapes(slide)) s.Delete();
                Placing(slide);
            }
            finally { pres.Close(); }
            Console.WriteLine("Symbol tests: {0} passed, {1} failed", passed, failed);
        }

        private static void Catalogue()
        {
            var ids = new HashSet<string>();
            string bad = "";
            foreach (Symbol s in SymbolCatalog.All)
            {
                RectangleF b;
                try { b = s.Bounds; }
                catch (Exception ex) { bad += s.Id + " (" + ex.Message + ") "; continue; }
                if (!ids.Add(s.Id) || string.IsNullOrEmpty(s.Zh) || string.IsNullOrEmpty(s.En) || b.Width <= 0 || b.Height <= 0 || b.Width > CellW - 8 || b.Height > CellH - 4)
                    bad += s.Id + " ";
            }
            Check("catalogue: every symbol reads, has names, fits a cell", bad == "" && SymbolCatalog.All.Length >= 55, SymbolCatalog.All.Length + " symbols " + bad);
            string empty = "";
            foreach (SymbolCategory c in SymbolCatalog.Categories)
            {
                int n = 0;
                foreach (Symbol s in SymbolCatalog.All) if (s.Category == c) n++;
                if (n == 0) empty += c + " ";
            }
            Check("catalogue: no empty category", empty == "", empty);
            Check("search: by Chinese name, English name, keyword, several words",
                SymbolCatalog.Find("nmos").Matches("NMOS") && SymbolCatalog.Find("resistor-iec").Matches("电阻") && SymbolCatalog.Find("capacitor").Matches("cap")
                && SymbolCatalog.Find("filter-lowpass").Matches("低通 滤波") && !SymbolCatalog.Find("filter-lowpass").Matches("低通 电阻"), null);
            // the path language: arcs make quarter-turn curves through the right points
            List<Figure> arc = PathData.Parse("M0 0 A10 10 0 0 1 20 0");
            PointF mid = PathData.On(arc[0].Start, arc[0].Segments[0], 1f);
            Check("path: a half circle is two quarter curves, over the top (y down, sweep 1)", arc[0].Segments.Count == 2 && Math.Abs(mid.X - 10) < 0.01 && Math.Abs(mid.Y + 10) < 0.01,
                arc[0].Segments.Count + " curves, middle " + mid);
            List<Figure> rel = PathData.Parse("m5 5 h10 v10 l-10 0 z M30 0 Q40 10 50 0");
            Check("path: relative moves, h, v, close; a new figure at each M", rel.Count == 2 && rel[0].Closed && rel[0].Segments.Count == 4 && rel[0].End == new PointF(5, 5)
                && rel[1].Segments[0].Curve && Math.Abs(PathData.On(rel[1].Start, rel[1].Segments[0], 0.5f).Y - 5) < 0.01, null);
        }

        /// <summary>Every symbol on one slide, each in its own cell, then checked shape by shape and pixel by pixel.</summary>
        private static void AllOnASlide(PowerPoint.Slide slide, string dir)
        {
            Symbol[] all = SymbolCatalog.All;
            var placed = new Dictionary<string, PowerPoint.Shape>();
            var corner = new Dictionary<string, PointF>();
            string failedToDraw = "";
            for (int i = 0; i < all.Length; i++)
            {
                RectangleF b = all[i].Bounds;
                var at = new PointF(i % Cols * CellW + (CellW - b.Width) / 2, i / Cols * CellH + (CellH - b.Height) / 2);
                try { placed[all[i].Id] = SymbolInserter.Draw(slide, all[i], at.X, at.Y, 1f, 1.5f, 0); corner[all[i].Id] = at; }
                catch (Exception ex) { failedToDraw += all[i].Id + " (" + ex.Message + ") "; }
            }
            Check("every symbol goes on the slide", failedToDraw == "", failedToDraw);

            string wrongParts = "", wrongTag = "", wrongLines = "";
            double worstBox = 0; string worstBoxAt = "";
            foreach (Symbol s in all)
            {
                PowerPoint.Shape g;
                if (!placed.TryGetValue(s.Id, out g)) continue;
                List<PowerPoint.Shape> items = Items(g);
                if (items.Count != Expected(s)) wrongParts += s.Id + " " + items.Count + "/" + Expected(s) + " ";
                if (g.Tags[SymbolInserter.Tag] != s.Id || g.Name != s.Name) wrongTag += s.Id + " ";
                foreach (PowerPoint.Shape it in items)
                {
                    if (it.HasTextFrame == Office.MsoTriState.msoTrue && it.TextFrame.HasText == Office.MsoTriState.msoTrue)
                    {
                        if (it.TextFrame.TextRange.Font.Color.RGB != 0 || it.TextFrame.TextRange.Font.Name != SymbolArt.TextFont) wrongLines += s.Id + "(text) ";
                        continue;
                    }
                    bool filled = it.Fill.Visible == Office.MsoTriState.msoTrue;
                    bool lined = it.Line.Visible == Office.MsoTriState.msoTrue;
                    if (lined && (it.Line.ForeColor.RGB != 0 || Math.Abs(it.Line.Weight - (filled ? 0.75f : 1.5f)) > 0.01)) wrongLines += s.Id + " ";
                    if (filled && it.Fill.ForeColor.RGB != 0) wrongLines += s.Id + "(fill) ";
                }
                // the group covers what the symbol does (text boxes as worked out, lines without their width)
                RectangleF b = s.Bounds;
                PointF c = corner[s.Id];
                double d = Math.Max(Math.Max(Math.Abs(g.Left - c.X), Math.Abs(g.Top - c.Y)), Math.Max(Math.Abs(g.Width - b.Width), Math.Abs(g.Height - b.Height)));
                if (d > worstBox) { worstBox = d; worstBoxAt = s.Id; }
            }
            Check("made of the parts it is described with", wrongParts == "", wrongParts);
            Check("named and tagged as the symbol", wrongTag == "", wrongTag);
            Check("black lines 1.5 pt (fills 0.75 pt), text in Arial", wrongLines == "", wrongLines);
            Check("where it was put and as large as described (within 1 pt)", worstBox <= 1.0, string.Format("worst {0:0.00} pt ({1})", worstBox, worstBoxAt));

            // what PowerPoint draws against the thumbnail drawing of the same layout
            string png = Path.Combine(dir, "all.png");
            slide.Export(png, "PNG", (int)(960 * Px), (int)(540 * Px));
            string reference = Path.Combine(dir, "reference.png");
            using (var bmp = new Bitmap((int)(960 * Px), (int)(540 * Px)))
            {
                using (Graphics gr = Graphics.FromImage(bmp))
                {
                    gr.Clear(Color.White);
                    foreach (Symbol s in all)
                    {
                        PointF c;
                        if (!corner.TryGetValue(s.Id, out c)) continue;
                        RectangleF b = s.Bounds;
                        SymbolArt.Draw(gr, s, (c.X - b.X) * Px, (c.Y - b.Y) * Px, Px, Color.Black, 1.5f * Px);
                    }
                }
                bmp.Save(reference, ImageFormat.Png);
            }
            double worst = 1; string worstAt = "", low = "";
            using (var a = new Bitmap(png))
            using (var r = new Bitmap(reference))
            {
                bool[,] ma = Dark(a), mr = Dark(r);
                for (int i = 0; i < all.Length; i++)
                {
                    var cell = new Rectangle((int)(i % Cols * CellW * Px), (int)(i / Cols * CellH * Px), (int)(CellW * Px), (int)(CellH * Px));
                    double ab = Covered(ma, mr, cell, 3), ba = Covered(mr, ma, cell, 3), m = Math.Min(ab, ba);
                    if (m < worst) { worst = m; worstAt = all[i].Id; }
                    if (m < 0.92) low += string.Format("{0} {1:0.00}/{2:0.00} ", all[i].Id, ab, ba);
                }
            }
            Check("PowerPoint draws each symbol as the thumbnail does (92 % of the ink within 1.5 pt, both ways)", low == "",
                string.Format("worst {0:0.000} ({1}) {2}", worst, worstAt, low));
        }

        /// <summary>A second symbol of the same kind goes a little lower right, not on top of the first.</summary>
        private static void Placing(PowerPoint.Slide slide)
        {
            Symbol r = SymbolCatalog.Find("resistor-iec");
            PointF p1 = SymbolInserter.Place(slide, r, 1f);
            SymbolInserter.Draw(slide, r, p1.X, p1.Y, 1f, 1.5f, 0);
            PointF p2 = SymbolInserter.Place(slide, r, 1f);
            PowerPoint.Shape second = SymbolInserter.Draw(slide, r, p2.X, p2.Y, 1.5f, 2f, 0x0000C0);
            RectangleF b = r.Bounds;
            Check("the first in the middle of the slide, the next 14 pt lower right",
                Math.Abs(p1.X + b.Width / 2 - 480) < 0.01 && Math.Abs(p1.Y + b.Height / 2 - 270) < 0.01 && Math.Abs(p2.X - p1.X - 14) < 0.01 && Math.Abs(p2.Y - p1.Y - 14) < 0.01,
                p1 + " " + p2);
            List<PowerPoint.Shape> items = Items(second);
            bool ok = Math.Abs(second.Width - b.Width * 1.5f) < 0.5 && Math.Abs(second.Height - b.Height * 1.5f) < 0.5;
            foreach (PowerPoint.Shape it in items) ok &= Math.Abs(it.Line.Weight - 2f) < 0.01 && it.Line.ForeColor.RGB == 0x0000C0;
            Check("size and line weight and colour as asked (1.5 times, 2 pt, red)", ok, second.Width + " x " + second.Height);
        }

        /// <summary>How many shapes a symbol is made of: one per figure of a path, circle, dot, arrow or text.</summary>
        private static int Expected(Symbol s)
        {
            int n = 0;
            foreach (SymbolPart p in s.Parts) n += p.Figures != null ? p.Figures.Count : 1;
            return n;
        }

        private static List<PowerPoint.Shape> Items(PowerPoint.Shape g)
        {
            var list = new List<PowerPoint.Shape>();
            if (g.Type == Office.MsoShapeType.msoGroup) foreach (PowerPoint.Shape s in g.GroupItems) list.Add(s);
            else list.Add(g);
            return list;
        }

        private static List<PowerPoint.Shape> Shapes(PowerPoint.Slide slide)
        {
            var list = new List<PowerPoint.Shape>();
            foreach (PowerPoint.Shape s in slide.Shapes) list.Add(s);
            return list;
        }

        private static bool[,] Dark(Bitmap b)
        {
            var m = new bool[b.Width, b.Height];
            BitmapData data = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            var px = new int[b.Width * b.Height];
            Marshal.Copy(data.Scan0, px, 0, px.Length);
            b.UnlockBits(data);
            for (int y = 0; y < b.Height; y++)
                for (int x = 0; x < b.Width; x++)
                {
                    int c = px[y * b.Width + x];
                    int lum = (((c >> 16) & 255) * 3 + ((c >> 8) & 255) * 6 + (c & 255)) / 10;
                    m[x, y] = lum < 128;
                }
            return m;
        }

        /// <summary>The share of the dark pixels of <paramref name="a"/> in the cell that have a dark pixel of <paramref name="b"/> within <paramref name="r"/> pixels.</summary>
        private static double Covered(bool[,] a, bool[,] b, Rectangle cell, int r)
        {
            int total = 0, near = 0, w = a.GetLength(0), h = a.GetLength(1);
            for (int y = cell.Top; y < cell.Bottom && y < h; y++)
                for (int x = cell.Left; x < cell.Right && x < w; x++)
                {
                    if (!a[x, y]) continue;
                    total++;
                    bool found = false;
                    for (int dy = -r; dy <= r && !found; dy++)
                        for (int dx = -r; dx <= r && !found; dx++)
                        {
                            int xx = x + dx, yy = y + dy;
                            if (xx >= 0 && yy >= 0 && xx < w && yy < h && b[xx, yy]) found = true;
                        }
                    if (found) near++;
                }
            return total == 0 ? 0 : (double)near / total;
        }

        private static void Check(string name, bool ok, string detail)
        {
            if (ok) passed++; else failed++;
            Console.WriteLine("{0,-48} {1,-8} {2}", name, ok ? "OK" : "MISMATCH", detail);
        }
    }
}
