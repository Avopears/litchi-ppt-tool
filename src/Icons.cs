using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>The glyphs of the size commands.</summary>
    internal enum SizeIcon { Resize, Same, Width, WidthRatio, Height, HeightRatio }

    /// <summary>The glyphs of the 3-D group.</summary>
    internal enum ThreeDIcon { SpinXLeft, SpinXRight, SpinYUp, SpinYDown, SpinZAnticlockwise, SpinZClockwise, Step, Depth, Height, Stack, StackGap, SameHeight, Order, Centre }

    /// <summary>Ribbon icons, drawn in code so the add-in is a single DLL.</summary>
    internal static class Icons
    {
        private static float _scale;

        private static float Scale
        {
            get
            {
                if (_scale <= 0)
                {
                    try
                    {
                        using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) _scale = Math.Max(1f, Math.Min(4f, g.DpiX / 96f));
                    }
                    catch { _scale = 1f; }
                }
                return _scale;
            }
        }

        private static Bitmap Canvas(int logical, out Graphics g, out float s)
        {
            s = Scale;
            int px = (int)Math.Round(logical * s);
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.ScaleTransform(s, s);
            return bmp;
        }

        /// <summary>A sheet of paper with a coloured label ("PDF" / "SVG"), 32 logical pixels.</summary>
        public static Bitmap Document(string label, Color accent)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            {
                // page with a folded corner
                using (var page = new GraphicsPath())
                {
                    page.AddPolygon(new[] { new PointF(6.5f, 1.5f), new PointF(19.5f, 1.5f), new PointF(26.5f, 8.5f), new PointF(26.5f, 30.5f), new PointF(6.5f, 30.5f) });
                    g.FillPath(Brushes.White, page);
                    using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawPath(pen, page);
                }
                using (var fold = new GraphicsPath())
                {
                    fold.AddPolygon(new[] { new PointF(19.5f, 1.5f), new PointF(19.5f, 8.5f), new PointF(26.5f, 8.5f) });
                    using (var b = new SolidBrush(Color.FromArgb(215, 215, 215))) g.FillPath(b, fold);
                    using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawPath(pen, fold);
                }
                // selection marquee hint
                using (var pen = new Pen(Color.FromArgb(150, 150, 150), 1f) { DashPattern = new[] { 2f, 1.5f } })
                    g.DrawRectangle(pen, 10.5f, 6.5f, 7f, 5f);
                // label
                using (var b = new SolidBrush(accent))
                using (var band = RoundRect(new RectangleF(1.5f, 14.5f, 25f, 12f), 2.2f))
                    g.FillPath(b, band);
                using (var font = new Font("Segoe UI", 7.6f, FontStyle.Bold, GraphicsUnit.Pixel))
                using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
                    g.DrawString(label, font, Brushes.White, new RectangleF(1.5f, 14.5f, 25f, 12.6f), fmt);
            }
            return bmp;
        }

        /// <summary>A slide with a measuring arrow along its width and one along its height: "slide size", 32 logical pixels.</summary>
        public static Bitmap SlideSize()
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            {
                var slide = new RectangleF(2.5f, 3.5f, 20f, 15f);
                g.FillRectangle(Brushes.White, slide);
                using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawRectangle(pen, slide.X, slide.Y, slide.Width, slide.Height);
                using (var b = new SolidBrush(Color.FromArgb(215, 215, 215))) g.FillRectangle(b, 5.5f, 6.5f, 14f, 3f);        // a title on it
                using (var b = new SolidBrush(Color.FromArgb(40, 110, 200)))
                {
                    // along the width, below the slide
                    g.FillRectangle(b, 5.5f, 24.75f, 14f, 1.5f);
                    g.FillPolygon(b, new[] { new PointF(2.5f, 25.5f), new PointF(6.5f, 22.5f), new PointF(6.5f, 28.5f) });
                    g.FillPolygon(b, new[] { new PointF(22.5f, 25.5f), new PointF(18.5f, 22.5f), new PointF(18.5f, 28.5f) });
                    // along the height, to the right of it
                    g.FillRectangle(b, 26.75f, 6.5f, 1.5f, 9f);
                    g.FillPolygon(b, new[] { new PointF(27.5f, 3.5f), new PointF(24.5f, 7.5f), new PointF(30.5f, 7.5f) });
                    g.FillPolygon(b, new[] { new PointF(27.5f, 18.5f), new PointF(24.5f, 14.5f), new PointF(30.5f, 14.5f) });
                }
            }
            return bmp;
        }

        /// <summary>A sheet of paper being pressed together from above and below: "slim down", 32 logical pixels.</summary>
        /// <summary>Large icon of Continuous Scroll: the bottom of one page and the top of the next, an arrow beside them.</summary>
        public static Bitmap ContinuousPages()
        {
            Graphics g;
            float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            using (var page = new SolidBrush(Color.White))
            using (var edge = new Pen(Color.FromArgb(120, 120, 120), 1.2f))
            using (var red = new SolidBrush(AlignRed))
            using (var redPen = new Pen(AlignRed, 2.2f) { StartCap = System.Drawing.Drawing2D.LineCap.Round })
            using (var tint = new SolidBrush(Color.FromArgb(60, AlignRed)))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.None;
                // the end of one page, the gap, the start of the next
                g.FillRectangle(page, 4, 2, 18, 11); g.DrawLines(edge, new[] { new PointF(4, 2), new PointF(4, 13), new PointF(22, 13), new PointF(22, 2) });
                g.FillRectangle(tint, 7, 6, 12, 3);
                g.FillRectangle(page, 4, 17, 18, 13); g.DrawLines(edge, new[] { new PointF(4, 30), new PointF(4, 17), new PointF(22, 17), new PointF(22, 30) });
                g.FillRectangle(tint, 7, 21, 12, 3);
                g.FillRectangle(tint, 7, 26, 8, 2);
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.DrawLine(redPen, 27, 4, 27, 23);
                g.FillPolygon(red, new[] { new PointF(23.4f, 21.5f), new PointF(30.6f, 21.5f), new PointF(27, 28.5f) });
            }
            return bmp;
        }

        /// <summary>"Presentation Fonts": two slides, one behind the other, the front one with a red A and a dark 中 drawn in strokes.</summary>
        public static Bitmap GlobalFonts()
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            {
                using (var edge = new Pen(Color.FromArgb(120, 120, 120), 1f))
                {
                    g.FillRectangle(Brushes.White, 6.5f, 3.5f, 24f, 17f);
                    g.DrawRectangle(edge, 6.5f, 3.5f, 24f, 17f);
                    g.FillRectangle(Brushes.White, 1.5f, 9.5f, 24f, 18f);
                    g.DrawRectangle(edge, 1.5f, 9.5f, 24f, 18f);
                }
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var red = new Pen(AlignRed, 2f) { LineJoin = LineJoin.Miter })
                {
                    g.DrawLines(red, new[] { new PointF(4.5f, 24.5f), new PointF(8.75f, 13f), new PointF(13f, 24.5f) });
                    g.DrawLine(red, 6.4f, 20.6f, 11.1f, 20.6f);
                }
                g.SmoothingMode = SmoothingMode.None;
                using (var dark = new Pen(Color.FromArgb(68, 68, 68), 2f))
                {
                    g.DrawRectangle(dark, 15.5f, 15.5f, 7f, 5f);       // 中: the box
                    g.DrawLine(dark, 19f, 12.5f, 19f, 25.5f);          // and the stroke through it
                }
            }
            return bmp;
        }

        public static Bitmap Slim()
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            {
                using (var page = new GraphicsPath())
                {
                    page.AddPolygon(new[] { new PointF(6.5f, 1.5f), new PointF(19.5f, 1.5f), new PointF(26.5f, 8.5f), new PointF(26.5f, 30.5f), new PointF(6.5f, 30.5f) });
                    g.FillPath(Brushes.White, page);
                    using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawPath(pen, page);
                }
                using (var fold = new GraphicsPath())
                {
                    fold.AddPolygon(new[] { new PointF(19.5f, 1.5f), new PointF(19.5f, 8.5f), new PointF(26.5f, 8.5f) });
                    using (var b = new SolidBrush(Color.FromArgb(215, 215, 215))) g.FillPath(b, fold);
                    using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawPath(pen, fold);
                }
                // two arrows pressing against a line in the middle
                using (var b = new SolidBrush(Color.FromArgb(40, 110, 200)))
                {
                    g.FillRectangle(b, 15f, 9.5f, 3f, 3.5f);
                    g.FillPolygon(b, new[] { new PointF(12f, 12.5f), new PointF(21f, 12.5f), new PointF(16.5f, 17.5f) });
                    g.FillRectangle(b, 10f, 18.75f, 13f, 1.5f);
                    g.FillPolygon(b, new[] { new PointF(12f, 26.5f), new PointF(21f, 26.5f), new PointF(16.5f, 21.5f) });
                    g.FillRectangle(b, 15f, 26f, 3f, 3f);
                }
            }
            return bmp;
        }

        /// <summary>About: an avocado cut in half (the author is Avopears), 32 logical pixels.</summary>
        public static Bitmap About()
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g) Avocado.Draw(g, new RectangleF(0.5f, 0.5f, 31f, 31f), false);
            return bmp;
        }

        /// <summary>Symbol library: a card with a resistor and a diode on it, 32 logical pixels.</summary>
        public static Bitmap Library()
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(32, out g, out s);
            using (g)
            {
                using (GraphicsPath card = RoundRect(new RectangleF(1.5f, 3.5f, 29f, 25f), 3f))
                {
                    using (var b = new SolidBrush(Color.FromArgb(232, 241, 251))) g.FillPath(b, card);
                    using (var pen = new Pen(Color.FromArgb(40, 110, 200), 1f)) g.DrawPath(pen, card);
                }
                Color ink = Color.FromArgb(30, 30, 30);
                SymbolArt.Draw(g, SymbolCatalog.Find("resistor-us"), new RectangleF(3f, 5.5f, 26f, 10f), ink, 1.3f, 1f);
                SymbolArt.Draw(g, SymbolCatalog.Find("diode"), new RectangleF(3f, 16f, 26f, 11f), ink, 1.3f, 1f);
            }
            return bmp;
        }

        /// <summary>Checkerboard = "no background".</summary>
        public static Bitmap Checker(int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            {
                float m = logical >= 32 ? 4f : 1.5f, size = logical - 2 * m;
                var box = new RectangleF(m, m, size, size);
                using (GraphicsPath clip = RoundRect(box, logical >= 32 ? 3f : 2f))
                {
                    g.SetClip(clip);
                    g.FillRectangle(Brushes.White, box);
                    int cells = logical >= 32 ? 4 : 3;
                    float c = size / cells;
                    using (var b = new SolidBrush(Color.FromArgb(176, 176, 176)))
                        for (int y = 0; y < cells; y++)
                            for (int x = 0; x < cells; x++)
                                if (((x + y) & 1) == 0) g.FillRectangle(b, m + x * c, m + y * c, c, c);
                    g.ResetClip();
                    using (var pen = new Pen(Color.FromArgb(110, 110, 110), 1f)) g.DrawPath(pen, clip);
                }
            }
            return bmp;
        }

        /// <summary>A swatch filled with the given colour.</summary>
        public static Bitmap Swatch(Color color, int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            {
                float m = logical >= 32 ? 4f : 1.5f, size = logical - 2 * m;
                using (GraphicsPath p = RoundRect(new RectangleF(m, m, size, size), logical >= 32 ? 3f : 2f))
                {
                    using (var b = new SolidBrush(Color.FromArgb(255, color))) g.FillPath(b, p);
                    using (var pen = new Pen(Color.FromArgb(110, 110, 110), 1f)) g.DrawPath(pen, p);
                }
            }
            return bmp;
        }

        /// <summary>Colour wheel for "more colours".</summary>
        public static Bitmap Palette(int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            {
                var box = new RectangleF(1.5f, 1.5f, logical - 3f, logical - 3f);
                Color[] cs = { Color.FromArgb(232, 65, 53), Color.FromArgb(251, 188, 5), Color.FromArgb(52, 168, 83), Color.FromArgb(66, 133, 244), Color.FromArgb(156, 39, 176), Color.FromArgb(255, 112, 67) };
                float sweep = 360f / cs.Length;
                for (int i = 0; i < cs.Length; i++)
                    using (var b = new SolidBrush(cs[i])) g.FillPie(b, box.X, box.Y, box.Width, box.Height, -90 + i * sweep, sweep + 0.5f);
                using (var pen = new Pen(Color.FromArgb(110, 110, 110), 1f)) g.DrawEllipse(pen, box);
            }
            return bmp;
        }

        // ------------------------------------------------------------ alignment glyphs

        private static readonly Color AlignRed = Color.FromArgb(247, 52, 52);

        /// <summary>Glyph of an align or distribute button.</summary>
        public static Bitmap Align(AlignCommand cmd, int logical)
        {
            switch (cmd)
            {
                case AlignCommand.Left: return Glyph(logical, R(1, 1, 1, 14), R(3, 3, 11, 4), R(3, 9, 7, 4));
                case AlignCommand.Center: return Glyph(logical, R(7, 1, 1, 14), R(2, 3, 11, 4), R(4, 9, 7, 4));
                case AlignCommand.Right: return Glyph(logical, R(14, 1, 1, 14), R(2, 3, 11, 4), R(6, 9, 7, 4));
                case AlignCommand.Top: return Glyph(logical, R(1, 1, 14, 1), R(3, 3, 4, 7), R(9, 3, 4, 11));
                case AlignCommand.Middle: return Glyph(logical, R(1, 7, 14, 1), R(3, 2, 4, 11), R(9, 4, 4, 7));
                case AlignCommand.Bottom: return Glyph(logical, R(1, 14, 14, 1), R(3, 2, 4, 11), R(9, 6, 4, 7));
                case AlignCommand.DistributeHorizontally: return Glyph(logical, R(1, 1, 1, 14), R(14, 1, 1, 14), R(6, 3, 4, 10));
                default: return Glyph(logical, R(1, 1, 14, 1), R(1, 14, 14, 1), R(3, 6, 10, 4));   // distribute vertically
            }
        }

        /// <summary>Glyph of "align to object": small squares stepping towards a bigger one.</summary>
        public static Bitmap AlignToObject(int logical)
        {
            return Glyph(logical, R(1, 1, 4, 4), R(5, 5, 4, 4), R(9, 9, 6, 6));
        }

        /// <summary>Glyph of a rotate or flip button (after iSlide's: a frame with a turning arrow, mirrored triangles).</summary>
        public static Bitmap Transform(TransformCommand cmd, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var b = new SolidBrush(AlignRed))
            using (var pen = new Pen(AlignRed, Math.Max(1f, 1.35f * u)) { LineJoin = LineJoin.Miter })
            {
                if (cmd == TransformCommand.RotateRight)
                {
                    g.TranslateTransform(px, 0);       // the same picture, mirrored
                    g.ScaleTransform(-1, 1);
                }
                switch (cmd)
                {
                    case TransformCommand.RotateLeft:
                    case TransformCommand.RotateRight:
                        g.SmoothingMode = SmoothingMode.None;
                        OutlineUnits(g, b, R(1, 7, 11, 7), u);
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        float rad = 6.3f * u;
                        g.DrawArc(pen, 8.2f * u - rad, 10.2f * u - rad, 2 * rad, 2 * rad, 0, -84);
                        g.FillPolygon(b, new[] { P(4.6f, 3.9f, u), P(8.9f, 1.2f, u), P(8.9f, 6.6f, u) });
                        break;
                    case TransformCommand.FlipHorizontal:
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.FillPolygon(b, new[] { P(7, 1, u), P(7, 15, u), P(1, 15, u) });
                        g.DrawPolygon(pen, new[] { P(9.6f, 2.8f, u), P(9.6f, 14.4f, u), P(14.3f, 14.4f, u) });
                        break;
                    default:   // flip vertical
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.FillPolygon(b, new[] { P(1, 1, u), P(15, 7, u), P(1, 7, u) });
                        g.DrawPolygon(pen, new[] { P(1.6f, 9.6f, u), P(13.2f, 9.6f, u), P(1.6f, 14.3f, u) });
                        break;
                }
            }
            return bmp;
        }

        /// <summary>
        /// Glyph of a boolean button: two overlapping squares, drawn as the result looks
        /// (merged, overlap cut out, front square cut away, or split into pieces).
        /// </summary>
        public static Bitmap Merge(MergeCommand cmd, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var b = new SolidBrush(AlignRed))
            using (var light = new SolidBrush(Color.FromArgb(250, 168, 168)))
            using (var clear = new SolidBrush(Color.Transparent))
            {
                g.SmoothingMode = SmoothingMode.None;
                float[] back = R(1, 1, 9, 9), front = R(6, 6, 9, 9), overlap = R(6, 6, 4, 4);
                switch (cmd)
                {
                    case MergeCommand.Union:
                        FillUnits(g, b, back, u); FillUnits(g, b, front, u);
                        break;
                    case MergeCommand.Combine:
                        FillUnits(g, b, back, u); FillUnits(g, b, front, u);
                        g.CompositingMode = CompositingMode.SourceCopy;
                        FillUnits(g, clear, overlap, u);
                        break;
                    case MergeCommand.Subtract:
                        OutlineUnits(g, light, front, u);    // the cutter, faint
                        FillUnits(g, b, back, u);
                        g.CompositingMode = CompositingMode.SourceCopy;
                        FillUnits(g, clear, overlap, u);
                        break;
                    default:   // fragment: three separate pieces
                        foreach (float[] r in new[] { R(1, 1, 9, 4), R(1, 5, 4, 5), R(6, 6, 4, 4), R(11, 6, 4, 9), R(6, 11, 5, 4) })
                            FillUnits(g, b, r, u);
                        break;
                }
            }
            return bmp;
        }

        // ------------------------------------------------------------ stacking order

        /// <summary>
        /// Glyph of a stacking-order button: overlapping squares with the one that moves in full red.
        /// Three squares for "to front / to back" (all the way), two for "forward / backward" (one step).
        /// </summary>
        public static Bitmap Order(OrderCommand cmd, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            using (var light = new SolidBrush(Color.FromArgb(250, 168, 168)))
            {
                g.SmoothingMode = SmoothingMode.None;
                switch (cmd)      // drawn back to front; the square drawn last is on top
                {
                    case OrderCommand.BringToFront:
                        Layer(g, light, R(1, 1, 8, 8), u); Layer(g, light, R(4, 4, 8, 8), u); Layer(g, red, R(7, 7, 8, 8), u);
                        break;
                    case OrderCommand.SendToBack:
                        Layer(g, red, R(1, 1, 8, 8), u); Layer(g, light, R(4, 4, 8, 8), u); Layer(g, light, R(7, 7, 8, 8), u);
                        break;
                    case OrderCommand.BringForward:
                        Layer(g, light, R(1, 1, 9, 9), u); Layer(g, red, R(6, 6, 9, 9), u);
                        break;
                    default:
                        Layer(g, red, R(1, 1, 9, 9), u); Layer(g, light, R(6, 6, 9, 9), u);
                        break;
                }
            }
            return bmp;
        }

        /// <summary>A square that lies on top of what was drawn before: a thin gap is cut around it first.</summary>
        private static void Layer(Graphics g, Brush b, float[] r, float unit)
        {
            g.CompositingMode = CompositingMode.SourceCopy;
            using (var clear = new SolidBrush(Color.Transparent)) FillUnits(g, clear, R(r[0] - 1, r[1] - 1, r[2] + 2, r[3] + 2), unit);
            g.CompositingMode = CompositingMode.SourceOver;
            FillUnits(g, b, r, unit);
        }

        // ------------------------------------------------------------ shape style

        /// <summary>
        /// "Fill" (a solid square) or "outline" (a frame) above a bar in the colour that is
        /// current for it; the bar is empty with a red stroke for "none".
        /// </summary>
        public static Bitmap StyleColor(bool outline, Color? color, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            {
                g.SmoothingMode = SmoothingMode.None;
                float[] glyph = R(3, 0, 10, 10);
                if (outline)
                {
                    FillUnits(g, red, glyph, u);
                    g.CompositingMode = CompositingMode.SourceCopy;
                    using (var clear = new SolidBrush(Color.Transparent)) FillUnits(g, clear, R(5, 2, 6, 6), u);
                    g.CompositingMode = CompositingMode.SourceOver;
                }
                else FillUnits(g, red, glyph, u);

                // the colour bar; pale colours and "none" get a hairline so that they still show
                int x0, x1, y0, y1;
                SnapSpan(1, 14, u, out x0, out x1);
                SnapSpan(11.5f, 4.5f, u, out y0, out y1);
                var bar = new Rectangle(x0, y0, x1 - x0, y1 - y0);
                Color fill = color.HasValue ? Color.FromArgb(255, color.Value) : Color.White;
                using (var b = new SolidBrush(fill)) g.FillRectangle(b, bar);
                if (fill.GetBrightness() > 0.8f)
                    using (var pen = new Pen(Color.FromArgb(140, 140, 140), 1f)) g.DrawRectangle(pen, bar.X, bar.Y, bar.Width - 1, bar.Height - 1);
                if (!color.HasValue)
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    using (var pen = new Pen(AlignRed, Math.Max(1f, u))) g.DrawLine(pen, bar.Left + 1, bar.Bottom - 1, bar.Right - 1, bar.Top);
                }
            }
            return bmp;
        }

        /// <summary>"Text colour": a letter A above a bar in the colour that is current for it, as the other two.</summary>
        public static Bitmap TextColor(Color color, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(AlignRed, 2f * u) { LineJoin = LineJoin.Miter, StartCap = LineCap.Flat, EndCap = LineCap.Flat })
                {
                    g.DrawLines(pen, new[] { new PointF(3.6f * u, 10f * u), new PointF(8f * u, 0.8f * u), new PointF(12.4f * u, 10f * u) });
                    g.DrawLine(pen, 5.4f * u, 6.6f * u, 10.6f * u, 6.6f * u);
                }
                g.SmoothingMode = SmoothingMode.None;
                int x0, x1, y0, y1;
                SnapSpan(1, 14, u, out x0, out x1);
                SnapSpan(11.5f, 4.5f, u, out y0, out y1);
                var bar = new Rectangle(x0, y0, x1 - x0, y1 - y0);
                Color fill = Color.FromArgb(255, color);
                using (var b = new SolidBrush(fill)) g.FillRectangle(b, bar);
                if (fill.GetBrightness() > 0.8f)
                    using (var pen = new Pen(Color.FromArgb(140, 140, 140), 1f)) g.DrawRectangle(pen, bar.X, bar.Y, bar.Width - 1, bar.Height - 1);
            }
            return bmp;
        }

        /// <summary>Increase / Decrease Font Size: the same dark A, with a red arrowhead up or down at its top right.</summary>
        public static Bitmap FontStep(bool up, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                // the A, its feet on the bottom line: the same for both, only the arrowhead tells them apart
                const float left = 0.8f, right = 10.6f, top = 2.2f, bottom = 15f;
                float bar = top + (bottom - top) * 0.62f, mid = (left + right) / 2;
                float lean = (mid - left) / (bottom - top);
                using (var pen = new Pen(Color.FromArgb(68, 68, 68), 2f * u) { LineJoin = LineJoin.Miter, StartCap = LineCap.Flat, EndCap = LineCap.Flat })
                {
                    g.DrawLines(pen, new[] { new PointF(left * u, bottom * u), new PointF(mid * u, top * u), new PointF(right * u, bottom * u) });
                    float inset = (bar - top) * lean;
                    g.DrawLine(pen, (mid - inset) * u, bar * u, (mid + inset) * u, bar * u);
                }
                // the arrowhead
                PointF[] head = up
                    ? new[] { new PointF(10.6f * u, 6.2f * u), new PointF(15.6f * u, 6.2f * u), new PointF(13.1f * u, 2.2f * u) }
                    : new[] { new PointF(10.6f * u, 2.6f * u), new PointF(15.6f * u, 2.6f * u), new PointF(13.1f * u, 6.6f * u) };
                using (var red = new SolidBrush(AlignRed)) g.FillPolygon(red, head);
            }
            return bmp;
        }

        /// <summary>"Eyedropper": a pipette, its bulb at the top right and its tip at the bottom left.</summary>
        public static Bitmap Eyedropper(int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TranslateTransform(8f * u, 8f * u);
                g.RotateTransform(45f);                                  // drawn upright, turned to point down to the left
                using (var dark = new SolidBrush(Color.FromArgb(80, 80, 80)))
                using (var red = new SolidBrush(AlignRed))
                using (var glass = new Pen(Color.FromArgb(80, 80, 80), 1.2f * u))
                {
                    using (GraphicsPath bulb = RoundRect(new RectangleF(-2.6f * u, -8.6f * u, 5.2f * u, 4.6f * u), 2f * u)) g.FillPath(dark, bulb);
                    g.FillRectangle(dark, -3.8f * u, -4.4f * u, 7.6f * u, 1.8f * u);                         // the collar
                    g.DrawRectangle(glass, -1.6f * u, -2.6f * u, 3.2f * u, 7.4f * u);                       // the glass tube
                    g.FillRectangle(red, -1.0f * u, 0.8f * u, 2.0f * u, 3.6f * u);                         // the colour taken up
                    g.FillPolygon(dark, new[] { new PointF(-1.6f * u, 4.8f * u), new PointF(1.6f * u, 4.8f * u), new PointF(0.25f * u, 8.4f * u), new PointF(-0.25f * u, 8.4f * u) });
                }
            }
            return bmp;
        }

        /// <summary>Glyph of "weight": three lines, thin to thick.</summary>
        public static Bitmap Weight(int logical)
        {
            return Glyph(logical, R(1, 2, 14, 1), R(1, 6, 14, 2), R(1, 11, 14, 3));
        }

        /// <summary>Glyph of "dashes": a solid, a dashed and a dotted line.</summary>
        public static Bitmap Dashes(int logical)
        {
            return Glyph(logical, R(1, 2, 14, 2),
                R(1, 7, 4, 2), R(6, 7, 4, 2), R(11, 7, 4, 2),
                R(1, 12, 2, 2), R(5, 12, 2, 2), R(9, 12, 2, 2), R(13, 12, 2, 2));
        }

        // Cap types are drawn the way drawing programs show them: the stroke in a pale tone, and on
        // top of it the line itself with a dot on its end point. A flat cap stops at the dot, a
        // square or a round one reaches half the stroke's thickness past it.
        private static readonly Color CapStroke = Color.FromArgb(105, AlignRed);

        /// <summary>Glyph of "cap type": the end of a thick line with a round cap.</summary>
        public static Bitmap Cap(int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            using (var pale = new SolidBrush(CapStroke))
            {
                int x0, x1, y0, y1;
                SnapSpan(0, 9, u, out x0, out x1);           // the line itself ends at x = 9
                SnapSpan(3, 10, u, out y0, out y1);
                FillCapShape(g, pale, x0, x1, y0, y1 - y0, CapKind.Round, false);
                g.SmoothingMode = SmoothingMode.None;
                g.PixelOffsetMode = PixelOffsetMode.Default;
                FillUnits(g, red, R(0, 7, 9, 2), u);
                FillUnits(g, red, R(7, 6, 4, 4), u);
            }
            return bmp;
        }

        /// <summary>A thick line with the given cap at both ends, for the cap list.</summary>
        public static Bitmap CapPreview(int logicalWidth, int logicalHeight, CapKind cap)
        {
            int w = (int)Math.Round(logicalWidth * Scale), h = (int)Math.Round(logicalHeight * Scale);
            var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            using (var pale = new SolidBrush(CapStroke))
            {
                int half = Math.Max(3, (int)Math.Round(5 * Scale)), t = 2 * half;      // an even thickness: half of it is whole pixels
                int y = (h - t) / 2;
                int x0 = (int)Math.Round(24 * Scale), x1 = w - x0;                     // where the line itself starts and ends
                FillCapShape(g, pale, x0, x1, y, t, cap, true);

                g.SmoothingMode = SmoothingMode.None;
                g.PixelOffsetMode = PixelOffsetMode.Default;
                int core = 2 * Math.Max(1, (int)Math.Round(Scale)), dot = 2 * core;    // the line itself, and its end points
                g.FillRectangle(red, x0, y + half - core / 2, x1 - x0, core);
                g.FillRectangle(red, x0 - dot / 2, y + half - dot / 2, dot, dot);
                g.FillRectangle(red, x1 - dot / 2, y + half - dot / 2, dot, dot);
            }
            return bmp;
        }

        /// <summary>A stroke from x0 to x1, <paramref name="t"/> thick, with the cap at its right end and, if wanted, at its left end.</summary>
        private static void FillCapShape(Graphics g, Brush b, int x0, int x1, int y, int t, CapKind cap, bool bothEnds)
        {
            int half = t / 2;
            if (cap != CapKind.Round)
            {
                int extra = cap == CapKind.Square ? half : 0;
                g.SmoothingMode = SmoothingMode.None;
                g.FillRectangle(b, x0 - (bothEnds ? extra : 0), y, x1 - x0 + (bothEnds ? 2 : 1) * extra, t);
                return;
            }
            // one outline, so that the pale tone is not laid on twice where the parts would overlap
            using (var path = new GraphicsPath())
            {
                if (bothEnds) path.AddArc(x0 - half, y, t, t, 90, 180);
                else path.AddLine(x0, y + t, x0, y);
                path.AddArc(x1 - half, y, t, t, -90, 180);
                path.CloseFigure();
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.Half;
                g.FillPath(b, path);
            }
        }

        /// <summary>Two unequal rectangles with the same corner radius, aligned at the left edge.</summary>
        public static Bitmap MatchCorners(int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            using (var pen = new Pen(AlignRed, 1.4f))
            using (var wide = RoundRect(new RectangleF(1.5f, 1.5f, 13f, 6.5f), 2.5f))
            using (var narrow = RoundRect(new RectangleF(1.5f, 10f, 8.5f, 5f), 2.5f))
            {
                g.ScaleTransform(logical / 16f, logical / 16f);
                g.DrawPath(pen, wide);
                g.DrawPath(pen, narrow);
            }
            return bmp;
        }

        /// <summary>An enlarged corner with a dimension arrow from its centre to the curve.</summary>
        public static Bitmap CornerRadius(int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            using (var outline = new Pen(AlignRed, 1.6f))
            using (var dimension = new Pen(AlignRed, 1f))
            using (var red = new SolidBrush(AlignRed))
            using (var corner = new GraphicsPath())
            {
                g.ScaleTransform(logical / 16f, logical / 16f);
                corner.AddLine(2f, 15f, 2f, 10f);
                corner.AddArc(2f, 2f, 16f, 16f, 180f, 90f);
                corner.AddLine(10f, 2f, 15f, 2f);
                g.DrawPath(outline, corner);
                g.DrawLine(dimension, 10f, 10f, 5.3f, 5.3f);
                g.FillPolygon(red, new[] { new PointF(4.4f, 4.4f), new PointF(8f, 5.8f), new PointF(5.8f, 8f) });
                g.FillEllipse(red, 8.7f, 8.7f, 2.6f, 2.6f);
            }
            return bmp;
        }

        /// <summary>Aa for the typeface menu, or a capital with a vertical dimension arrow for the size menu.</summary>
        public static Bitmap FontGlyph(bool size, int logical)
        {
            Graphics g; float s;
            Bitmap bmp = Canvas(logical, out g, out s);
            using (g)
            using (var letter = new Pen(AlignRed, 1.65f) { LineJoin = LineJoin.Bevel })
            {
                g.ScaleTransform(logical / 16f, logical / 16f);
                g.DrawLines(letter, new[] { new PointF(1f, 13.5f), new PointF(4.85f, 2.75f), new PointF(8.7f, 13.5f) });
                g.DrawLine(letter, 2.35f, 9.7f, 7.35f, 9.7f);
                if (size)
                {
                    using (var red = new SolidBrush(AlignRed))
                        g.FillPolygon(red, new[] {
                            new PointF(13f, 2f), new PointF(15.4f, 5.6f), new PointF(13.65f, 5.6f),
                            new PointF(13.65f, 10.2f), new PointF(15.4f, 10.2f), new PointF(13f, 13.8f),
                            new PointF(10.6f, 10.2f), new PointF(12.35f, 10.2f), new PointF(12.35f, 5.6f),
                            new PointF(10.6f, 5.6f) });
                }
                else
                {
                    g.DrawEllipse(letter, 10f, 7.7f, 4.7f, 5.4f);
                    g.DrawLine(letter, 14.7f, 7.3f, 14.7f, 13.5f);
                }
            }
            return bmp;
        }

        /// <summary>The top of a common-size rectangle, cropped to show the two corners at a larger scale.</summary>
        public static Bitmap RadiusSample(float points)
        {
            const int width = 66, height = 18;
            int w = (int)Math.Round(width * Scale), h = (int)Math.Round(height * Scale);
            var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            var rect = new RectangleF(3.5f, 2.5f, width - 7f, 32f);
            float radius = Math.Max(0f, Math.Min(16f, points));
            using (Graphics g = Graphics.FromImage(bmp))
            using (var outline = new Pen(AlignRed, 1.5f))
            using (var tint = new SolidBrush(Color.FromArgb(30, AlignRed)))
            using (var path = radius > 0f ? RoundRect(rect, radius) : new GraphicsPath())
            {
                if (radius == 0f) path.AddRectangle(rect);
                g.ScaleTransform(w / (float)width, h / (float)height);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.SetClip(new RectangleF(0f, 0f, width, height - 2f));
                g.FillPath(tint, path);
                g.DrawPath(outline, path);
            }
            return bmp;
        }

        /// <summary>Glyph of "matrix layout": three by three squares.</summary>
        public static Bitmap MatrixLayoutGlyph(int logical)
        {
            var cells = new float[9][];
            for (int r = 0; r < 3; r++)
                for (int c = 0; c < 3; c++) cells[r * 3 + c] = R(c * 6, r * 6, 4, 4);
            return Glyph(logical, cells);
        }

        /// <summary>
        /// Glyphs of the size commands: a frame with a dimension line above it (width) and/or beside it
        /// (height); a smaller copy in its corner for "keep the proportions"; two equal frames for
        /// "same size".
        /// </summary>
        public static Bitmap SizeGlyph(SizeIcon icon, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            using (var light = new SolidBrush(Color.FromArgb(80, AlignRed)))
            {
                g.SmoothingMode = SmoothingMode.None;
                Action<float, float> across = (x0, x1) =>
                {
                    FillUnits(g, red, R(x0, 0, 1, 4), u);
                    FillUnits(g, red, R(x1 - 1, 0, 1, 4), u);
                    FillUnits(g, red, R(x0, 1.5f, x1 - x0, 1), u);
                };
                Action<float, float> down = (y0, y1) =>
                {
                    FillUnits(g, red, R(0, y0, 4, 1), u);
                    FillUnits(g, red, R(0, y1 - 1, 4, 1), u);
                    FillUnits(g, red, R(1.5f, y0, 1, y1 - y0), u);
                };
                switch (icon)
                {
                    case SizeIcon.Resize:
                        OutlineUnits(g, red, R(5, 5, 11, 11), u);
                        across(5, 16);
                        down(5, 16);
                        break;
                    case SizeIcon.Same:
                        FillUnits(g, light, R(0, 3, 7, 10), u);
                        OutlineUnits(g, red, R(0, 3, 7, 10), u);
                        OutlineUnits(g, red, R(9, 3, 7, 10), u);
                        break;
                    case SizeIcon.Width:
                    case SizeIcon.WidthRatio:
                        if (icon == SizeIcon.WidthRatio) FillUnits(g, light, R(1, 6, 7, 5), u);
                        OutlineUnits(g, red, R(1, 6, 14, 10), u);
                        across(1, 15);
                        break;
                    case SizeIcon.Height:
                    case SizeIcon.HeightRatio:
                        if (icon == SizeIcon.HeightRatio) FillUnits(g, light, R(6, 1, 5, 7), u);
                        OutlineUnits(g, red, R(6, 1, 10, 14), u);
                        down(1, 15);
                        break;
                }
            }
            return bmp;
        }

        // ------------------------------------------------------------ 3-D

        /// <summary>
        /// Glyphs of the 3-D group. The turning ones show the axis and a ring around it, the part of
        /// the ring behind the axis faint and the front part an arrow the way the front of the object
        /// goes; the others show flat slabs seen from above.
        /// </summary>
        public static Bitmap ThreeD(ThreeDIcon icon, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            using (var mid = new SolidBrush(Color.FromArgb(160, AlignRed)))
            using (var light = new SolidBrush(Color.FromArgb(70, AlignRed)))
            using (var pen = new Pen(AlignRed, Math.Max(1f, 1.4f * u)))
            using (var faint = new Pen(Color.FromArgb(95, AlignRed), Math.Max(1f, 1.2f * u)))
            using (var thin = new Pen(AlignRed, Math.Max(1f, 1f * u)))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                switch (icon)
                {
                    case ThreeDIcon.SpinXLeft:
                    case ThreeDIcon.SpinXRight:
                    case ThreeDIcon.SpinYUp:
                    case ThreeDIcon.SpinYDown:
                        // drawn as "X left": the axis upright, the front of the ring an arrow going left.
                        // Right is that mirrored; up and down are left and right turned a quarter clockwise.
                        if (icon == ThreeDIcon.SpinYUp || icon == ThreeDIcon.SpinYDown)
                        {
                            g.TranslateTransform(px / 2f, px / 2f);
                            g.RotateTransform(90);
                            g.TranslateTransform(-px / 2f, -px / 2f);
                        }
                        if (icon == ThreeDIcon.SpinXRight || icon == ThreeDIcon.SpinYDown)
                        {
                            g.TranslateTransform(px, 0);
                            g.ScaleTransform(-1, 1);
                        }
                        ArcArrow(g, faint, null, u, 8, 8, 6.3f, 3.6f, 180, 180);                  // behind the axis
                        using (var axisPen = new Pen(Color.FromArgb(210, AlignRed), Math.Max(1f, 1.1f * u)))
                            g.DrawLine(axisPen, 8 * u, 0.6f * u, 8 * u, 15.4f * u);
                        using (var front = new Pen(AlignRed, Math.Max(1.5f, 1.8f * u)) { StartCap = LineCap.Round })
                            ArcArrow(g, front, red, u, 8, 8, 6.3f, 3.6f, 15, 140);              // in front: right to left
                        break;
                    case ThreeDIcon.SpinZAnticlockwise:
                    case ThreeDIcon.SpinZClockwise:
                        if (icon == ThreeDIcon.SpinZAnticlockwise)
                        {
                            g.TranslateTransform(px, 0);
                            g.ScaleTransform(-1, 1);
                        }
                        g.FillEllipse(red, 6.3f * u, 6.3f * u, 3.4f * u, 3.4f * u);   // the axis, seen end on
                        using (var ringPen = new Pen(AlignRed, Math.Max(1.5f, 1.6f * u)) { StartCap = LineCap.Round })
                            ArcArrow(g, ringPen, red, u, 8, 8, 6f, 6f, -40, 255);       // clockwise, into the gap at the top
                        break;
                    case ThreeDIcon.Step:
                        g.DrawLine(pen, 1.5f * u, 14f * u, 15f * u, 14f * u);
                        g.DrawLine(pen, 1.5f * u, 14f * u, 12.5f * u, 3f * u);
                        g.DrawArc(thin, -5.5f * u, 7f * u, 14f * u, 14f * u, -45, 45);
                        break;
                    case ThreeDIcon.Depth:
                        Slab(g, red, mid, light, u, 8, 2.5f, 6.5f, 3f, 6.5f);
                        break;
                    case ThreeDIcon.Height:
                        g.DrawLine(faint, 0.5f * u, 15f * u, 15.5f * u, 15f * u);              // the ground
                        Slab(g, red, mid, light, u, 8, 1f, 6.5f, 2.5f, 1.8f);
                        g.DrawLine(thin, 8 * u, 14.6f * u, 8 * u, 9f * u);
                        g.FillPolygon(red, new[] { P(5.8f, 9.6f, u), P(8f, 6.9f, u), P(10.2f, 9.6f, u) });
                        break;
                    case ThreeDIcon.Stack:
                        Slab(g, red, mid, light, u, 8, 9.2f, 6.5f, 2.5f, 2.3f);
                        Slab(g, red, mid, light, u, 8, 5.6f, 6.5f, 2.5f, 2.3f);
                        Slab(g, red, mid, light, u, 8, 2.0f, 6.5f, 2.5f, 2.3f);
                        break;
                    case ThreeDIcon.StackGap:
                        Slab(g, red, mid, light, u, 8, 10.6f, 6.5f, 2.5f, 1.4f);
                        Slab(g, red, mid, light, u, 8, 5.8f, 6.5f, 2.5f, 1.4f);
                        Slab(g, red, mid, light, u, 8, 1.0f, 6.5f, 2.5f, 1.4f);
                        break;
                    case ThreeDIcon.SameHeight:
                        Slab(g, red, mid, light, u, 4.2f, 5.5f, 3.6f, 1.6f, 3f);
                        Slab(g, red, mid, light, u, 11.8f, 5.5f, 3.6f, 1.6f, 3f);
                        using (var dash = new Pen(AlignRed, Math.Max(1f, 1f * u)) { DashPattern = new[] { 2f, 1.5f } })
                            g.DrawLine(dash, 0.3f * u, 7.1f * u, 15.7f * u, 7.1f * u);
                        break;
                    case ThreeDIcon.Centre:
                        // a thick block (front edge from 6.3 down to 13.7) with the ground, dashed, through the middle of its
                        // thickness, and that middle marked on the front edge
                        Slab(g, red, mid, light, u, 8, 1.5f, 6f, 2.4f, 7.4f);
                        using (var ground = new Pen(Color.FromArgb(235, AlignRed), Math.Max(1f, 1f * u)) { DashPattern = new[] { 2f, 1.5f } })
                            g.DrawLine(ground, 0.3f * u, 10f * u, 15.7f * u, 10f * u);
                        using (var dot = new SolidBrush(Color.White))
                            g.FillEllipse(dot, 6.4f * u, 8.4f * u, 3.2f * u, 3.2f * u);
                        g.FillEllipse(red, 7.1f * u, 9.1f * u, 1.8f * u, 1.8f * u);
                        break;
                    default:   // order by height: a high slab in front of a low one
                        Slab(g, light, light, light, u, 6.5f, 7.5f, 5.5f, 2.2f, 2.5f);
                        Slab(g, red, mid, light, u, 9.5f, 3.5f, 5.5f, 2.2f, 2.5f);
                        break;
                }
            }
            return bmp;
        }

        /// <summary>
        /// An arc of the ellipse round (cx, cy) with half-axes rx, ry, from <paramref name="start"/>
        /// degrees on (clockwise on screen) over <paramref name="sweep"/> degrees, in units of a 16 × 16
        /// grid; with a brush, it ends in an arrowhead pointing the way it goes.
        /// </summary>
        private static void ArcArrow(Graphics g, Pen pen, Brush head, float u, float cx, float cy, float rx, float ry, float start, float sweep)
        {
            const int steps = 24;
            var pts = new PointF[steps + 1];
            for (int i = 0; i <= steps; i++)
            {
                double t = (start + sweep * i / steps) * Math.PI / 180;
                pts[i] = P(cx + rx * (float)Math.Cos(t), cy + ry * (float)Math.Sin(t), u);
            }
            g.DrawLines(pen, pts);
            if (head == null) return;
            double e = (start + sweep) * Math.PI / 180;
            float dx = -rx * (float)Math.Sin(e) * Math.Sign(sweep), dy = ry * (float)Math.Cos(e) * Math.Sign(sweep);
            float len = (float)Math.Sqrt(dx * dx + dy * dy);
            dx /= len; dy /= len;
            PointF end = pts[steps];
            float h = 4.4f * u, w = 2.8f * u;
            g.FillPolygon(head, new[]
            {
                new PointF(end.X + dx * h * 0.75f, end.Y + dy * h * 0.75f),
                new PointF(end.X - dx * h * 0.25f - dy * w, end.Y - dy * h * 0.25f + dx * w),
                new PointF(end.X - dx * h * 0.25f + dy * w, end.Y - dy * h * 0.25f - dx * w),
            });
        }

        /// <summary>A flat slab seen from above: a diamond for the top (centre cx, top at y), half-sizes hx and hy, and its sides below.</summary>
        private static void Slab(Graphics g, Brush front, Brush side, Brush top, float u, float cx, float y, float hx, float hy, float thick)
        {
            PointF n = P(cx, y, u), e = P(cx + hx, y + hy, u), s = P(cx, y + 2 * hy, u), w = P(cx - hx, y + hy, u);
            PointF s2 = P(cx, y + 2 * hy + thick, u), e2 = P(cx + hx, y + hy + thick, u), w2 = P(cx - hx, y + hy + thick, u);
            g.FillPolygon(front, new[] { w, s, s2, w2 });
            g.FillPolygon(side, new[] { s, e, e2, s2 });
            g.FillPolygon(top, new[] { n, e, s, w });
            using (var edge = new Pen(Color.FromArgb(200, AlignRed), Math.Max(1f, 0.8f * u)) { LineJoin = LineJoin.Round })
                g.DrawPolygon(edge, new[] { n, e, s, w });
        }

        /// <summary>A sample in the Thickness list: a bar seen from a little above, as thick as the depth (on a log scale).</summary>
        public static Bitmap DepthSample(float points)
        {
            const int width = 66, height = 18;
            int w = (int)Math.Round(width * Scale), h = (int)Math.Round(height * Scale);
            var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            float t = points <= 0 ? 0 : (float)Math.Min(9.5, 9.5 * Math.Log(1 + points) / Math.Log(101));
            float top = (height - 4.5f - t) / 2f;
            using (Graphics g = Graphics.FromImage(bmp))
            using (var front = new SolidBrush(Color.FromArgb(210, AlignRed)))
            using (var side = new SolidBrush(Color.FromArgb(130, AlignRed)))
            using (var face = new SolidBrush(Color.FromArgb(40, AlignRed)))
            using (var outline = new Pen(AlignRed, 1.2f) { LineJoin = LineJoin.Round })
            {
                g.ScaleTransform(w / (float)width, h / (float)height);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                PointF a = new PointF(9, top), b = new PointF(62, top), c = new PointF(57, top + 4.5f), d = new PointF(4, top + 4.5f);
                if (t > 0)
                {
                    g.FillPolygon(front, new[] { d, c, new PointF(c.X, c.Y + t), new PointF(d.X, d.Y + t) });
                    g.FillPolygon(side, new[] { c, b, new PointF(b.X, b.Y + t), new PointF(c.X, c.Y + t) });
                }
                g.FillPolygon(face, new[] { a, b, c, d });
                g.DrawPolygon(outline, new[] { a, b, c, d });
            }
            return bmp;
        }

        /// <summary>Glyph of "matrix cut": one square with a dashed cut across and one down.</summary>
        public static Bitmap MatrixCutGlyph(int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            float u = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var red = new SolidBrush(AlignRed))
            {
                g.SmoothingMode = SmoothingMode.None;
                OutlineUnits(g, red, R(1, 1, 14, 14), u);
                foreach (float at in new[] { 3.5f, 7f, 10.5f })
                {
                    FillUnits(g, red, R(7.5f, at, 1, 2), u);       // the cut running down
                    FillUnits(g, red, R(at, 7.5f, 2, 1), u);       // the cut running across
                }
            }
            return bmp;
        }

        /// <summary>One cell of a colour grid.</summary>
        public static Bitmap ColorCell(Color color, int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                using (var b = new SolidBrush(Color.FromArgb(255, color))) g.FillRectangle(b, 0, 0, px, px);
                using (var pen = new Pen(Color.FromArgb(70, 0, 0, 0), 1f)) g.DrawRectangle(pen, 0, 0, px - 1, px - 1);
            }
            return bmp;
        }

        /// <summary>"No colour": an empty cell struck through in red.</summary>
        public static Bitmap NoColor(int logical)
        {
            int px = (int)Math.Round(logical * Scale);
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                int m = Math.Max(1, (int)Math.Round(1.5f * Scale));
                var box = new Rectangle(m, m, px - 2 * m - 1, px - 2 * m - 1);
                g.FillRectangle(Brushes.White, box);
                using (var pen = new Pen(Color.FromArgb(120, 120, 120), 1f)) g.DrawRectangle(pen, box);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                using (var pen = new Pen(AlignRed, Math.Max(1f, 1.3f * Scale))) g.DrawLine(pen, box.Left + 1, box.Bottom - 1, box.Right - 1, box.Top + 1);
            }
            return bmp;
        }

        /// <summary>A horizontal line of the given weight (in points) and dash style, for the weight and dash lists.</summary>
        public static Bitmap LinePreview(int logicalWidth, int logicalHeight, float weightPoints, DashKind dash)
        {
            int w = (int)Math.Round(logicalWidth * Scale), h = (int)Math.Round(logicalHeight * Scale);
            var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                // whole pixels, so the lines are crisp; weights under one pixel are drawn fainter instead of thinner
                float exact = weightPoints * 96f / 72f * Scale;
                int t = Math.Max(1, (int)Math.Round(exact));
                int alpha = exact >= 1f ? 255 : (int)Math.Round(255 * Math.Max(0.35f, exact));
                int pad = (int)Math.Round(3 * Scale), y = (h - t) / 2, x = pad, right = w - pad;
                using (var b = new SolidBrush(Color.FromArgb(alpha, AlignRed)))
                {
                    float[] pattern = DashPattern(dash);
                    if (pattern == null) g.FillRectangle(b, x, y, right - x, t);
                    else
                    {
                        if (dash == DashKind.RoundDot)
                        {
                            g.SmoothingMode = SmoothingMode.AntiAlias;
                            g.PixelOffsetMode = PixelOffsetMode.Half;
                        }
                        for (int i = 0; x < right; i++)
                        {
                            int len = Math.Max(1, (int)Math.Round(pattern[i % pattern.Length] * t));
                            if (i % 2 == 0)      // even entries are dashes, odd ones gaps
                            {
                                if (dash == DashKind.RoundDot) g.FillEllipse(b, x, y, len, t);
                                else g.FillRectangle(b, x, y, Math.Min(len, right - x), t);
                            }
                            x += len;
                        }
                    }
                }
            }
            return bmp;
        }

        /// <summary>
        /// Dash and gap lengths in multiples of the line weight, as PowerPoint draws what its Dashes menu sets (Round Dot
        /// sysDot 1:1, Square Dot sysDash 3:1); null = solid.
        /// </summary>
        private static float[] DashPattern(DashKind dash)
        {
            switch (dash)
            {
                case DashKind.RoundDot: return new[] { 1f, 1f };
                case DashKind.SquareDot: return new[] { 3f, 1f };
                case DashKind.Dash: return new[] { 4f, 3f };
                case DashKind.DashDot: return new[] { 4f, 3f, 1f, 3f };
                case DashKind.LongDash: return new[] { 8f, 3f };
                case DashKind.LongDashDot: return new[] { 8f, 3f, 1f, 3f };
                case DashKind.LongDashDotDot: return new[] { 8f, 3f, 1f, 3f, 1f, 3f };
                default: return null;
            }
        }

        private static PointF P(float x, float y, float u) { return new PointF(x * u, y * u); }

        private static void FillUnits(Graphics g, Brush b, float[] r, float unit)
        {
            int x0, x1, y0, y1;
            SnapSpan(r[0], r[2], unit, out x0, out x1);
            SnapSpan(r[1], r[3], unit, out y0, out y1);
            g.FillRectangle(b, x0, y0, x1 - x0, y1 - y0);
        }

        /// <summary>A rectangle's frame with whole-pixel edges of one guide-line thickness, so the corners meet cleanly.</summary>
        private static void OutlineUnits(Graphics g, Brush b, float[] r, float unit)
        {
            int x0, x1, y0, y1;
            SnapSpan(r[0], r[2], unit, out x0, out x1);
            SnapSpan(r[1], r[3], unit, out y0, out y1);
            int t = Math.Max(1, (int)Math.Floor(unit + 0.25f));
            g.FillRectangle(b, x0, y0, x1 - x0, t);
            g.FillRectangle(b, x0, y1 - t, x1 - x0, t);
            g.FillRectangle(b, x0, y0, t, y1 - y0);
            g.FillRectangle(b, x1 - t, y0, t, y1 - y0);
        }

        private static float[] R(float x, float y, float w, float h) { return new[] { x, y, w, h }; }

        /// <summary>
        /// Filled rectangles {x, y, width, height} on a 16 × 16 grid, snapped to whole device pixels
        /// so that the glyphs stay sharp at every display scaling.
        /// </summary>
        private static Bitmap Glyph(int logical, params float[][] rects)
        {
            int px = (int)Math.Round(logical * Scale);
            float unit = px / 16f;
            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using (Graphics g = Graphics.FromImage(bmp))
            using (var b = new SolidBrush(AlignRed))
            {
                g.SmoothingMode = SmoothingMode.None;
                foreach (float[] r in rects) FillUnits(g, b, r, unit);
            }
            return bmp;
        }

        /// <summary>
        /// Device pixels covered by one grid span. One-unit guide lines get the same whole-pixel
        /// thickness everywhere (at 150 % some would be 1 pixel and some 2 otherwise).
        /// </summary>
        private static void SnapSpan(float pos, float size, float unit, out int start, out int end)
        {
            if (size <= 1f)
            {
                int t = Math.Max(1, (int)Math.Floor(unit + 0.25f));
                start = Snap((pos + size / 2) * unit - t / 2f);
                end = start + t;
            }
            else
            {
                start = Snap(pos * unit);
                end = Math.Max(start + 1, Snap((pos + size) * unit));
            }
        }

        private static int Snap(float v) { return (int)Math.Floor(v + 0.5f); }

        private static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            float d = radius * 2;
            var p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }

        /// <summary>Office wants an IPictureDisp from getImage callbacks.</summary>
        public static object ToPictureDisp(Image image)
        {
            return PictureHost.Convert(image);
        }

        private sealed class PictureHost : AxHost
        {
            private PictureHost() : base("") { }
            public static object Convert(Image image) { return GetIPictureDispFromPicture(image); }
        }
    }
}
