using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace PptSelectionExport
{
    /// <summary>
    /// The emblem: half an avocado with a little face (the author is Avopears), leaning a little to the right, with its
    /// stalk and a leaf. Drawn in code on a 32-unit square: the ribbon's About button, the About window and the
    /// installer's window, which compiles this file too. installer\setup.ico is drawn from it as well.
    /// </summary>
    internal static class Avocado
    {
        private static RectangleF _bounds;

        /// <summary>
        /// Draws the avocado as large as fits in <paramref name="box"/>, centred in it, or with what it covers starting
        /// right at the box's left edge (<paramref name="alignLeft"/>), so that it lines up with text beside or below it.
        /// </summary>
        public static void Draw(Graphics g, RectangleF box, bool alignLeft)
        {
            RectangleF b = Bounds;
            float k = Math.Min(box.Width / b.Width, box.Height / b.Height);
            float x = alignLeft ? box.X : box.X + (box.Width - b.Width * k) / 2, y = box.Y + (box.Height - b.Height * k) / 2;
            GraphicsState state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TranslateTransform(x - b.X * k, y - b.Y * k);
            g.ScaleTransform(k, k);
            Paint(g);
            g.Restore(state);
        }

        /// <summary>What the drawing covers in its 32-unit square, outlines included.</summary>
        public static RectangleF Bounds
        {
            get
            {
                if (_bounds.IsEmpty)
                {
                    RectangleF r = RectangleF.Empty;
                    using (Matrix lean = Lean())
                    using (GraphicsPath body = Body(), leaf = Leaf(), stalk = new GraphicsPath())
                    {
                        stalk.AddEllipse(StalkBox);
                        foreach (GraphicsPath p in new[] { body, leaf, stalk })
                        {
                            RectangleF pb = p.GetBounds(lean);
                            r = r.IsEmpty ? pb : RectangleF.Union(r, pb);
                        }
                    }
                    r.Inflate(0.45f, 0.45f);
                    _bounds = r;
                }
                return _bounds;
            }
        }

        private static readonly RectangleF StalkBox = new RectangleF(14.6f, 1.9f, 3.4f, 2.6f);

        /// <summary>10° clockwise about the middle, a little smaller, so that the leaf stays inside the square.</summary>
        private static Matrix Lean()
        {
            var m = new Matrix();
            m.Translate(16f, 17.5f);
            m.Rotate(10f);
            m.Scale(0.95f, 0.95f);
            m.Translate(-16f, -17.5f);
            return m;
        }

        private static GraphicsPath Body()
        {
            var body = new GraphicsPath();
            body.AddBezier(16f, 3.4f, 20.6f, 3.4f, 22.8f, 7.1f, 24.0f, 10.8f);
            body.AddBezier(24.0f, 10.8f, 25.2f, 14.4f, 29.0f, 17.3f, 29.0f, 22.3f);
            body.AddBezier(29.0f, 22.3f, 29.0f, 28.0f, 23.2f, 31.0f, 16f, 31.0f);
            body.AddBezier(16f, 31.0f, 8.8f, 31.0f, 3.0f, 28.0f, 3.0f, 22.3f);
            body.AddBezier(3.0f, 22.3f, 3.0f, 17.3f, 6.8f, 14.4f, 8.0f, 10.8f);
            body.AddBezier(8.0f, 10.8f, 9.2f, 7.1f, 11.4f, 3.4f, 16f, 3.4f);
            body.CloseFigure();
            return body;
        }

        private static GraphicsPath Leaf()
        {
            var leaf = new GraphicsPath();
            leaf.AddBezier(17.2f, 3.8f, 19.4f, 1.0f, 23.2f, 0.2f, 26.6f, 1.2f);
            leaf.AddBezier(26.6f, 1.2f, 24.2f, 3.6f, 21f, 4.8f, 17.2f, 3.8f);
            leaf.CloseFigure();
            return leaf;
        }

        /// <summary>The drawing in its own 32-unit square.</summary>
        private static void Paint(Graphics g)
        {
            using (Matrix lean = Lean()) g.MultiplyTransform(lean);
            Color outline = Color.FromArgb(128, 142, 70);

            // the leaf and the stalk, behind the top of the fruit
            using (GraphicsPath leaf = Leaf())
            {
                using (var b = new SolidBrush(Color.FromArgb(166, 194, 98))) g.FillPath(b, leaf);
                using (var pen = new Pen(outline, 0.6f)) g.DrawPath(pen, leaf);
                using (var pen = new Pen(Color.FromArgb(205, 222, 150), 0.45f)) g.DrawBezier(pen, 18.4f, 3.5f, 20.6f, 2.6f, 22.8f, 2.0f, 25.2f, 1.6f);
            }
            using (var b = new SolidBrush(Color.FromArgb(150, 100, 46)))
            using (var pen = new Pen(Color.FromArgb(112, 72, 30), 0.5f))
            {
                g.FillEllipse(b, StalkBox);
                g.DrawEllipse(pen, StalkBox.X, StalkBox.Y, StalkBox.Width, StalkBox.Height);
            }

            using (GraphicsPath body = Body())
            {
                // the rind: lighter on the left, in shade on the right
                using (var b = new LinearGradientBrush(new RectangleF(4f, 0f, 24f, 32f), Color.FromArgb(184, 202, 114), Color.FromArgb(150, 172, 82), 0f)) g.FillPath(b, body);
                // a pale band inside the rind, then the cream flesh; both off centre to the left, so the rind is wider on the right
                Inset(g, body, 0.87f, 15.2f, 18.6f, Color.FromArgb(226, 229, 154));
                Inset(g, body, 0.81f, 15.1f, 18.8f, Color.FromArgb(249, 247, 182));
                using (var pen = new Pen(outline, 0.75f)) g.DrawPath(pen, body);
            }

            // the stone: an egg leaning left, lit from the top left, with two short highlights
            GraphicsState inner = g.Save();
            g.TranslateTransform(14.5f, 21.9f);
            g.RotateTransform(-14f);
            var stone = new RectangleF(-5.3f, -5.7f, 10.6f, 11.4f);
            using (var b = new LinearGradientBrush(stone, Color.FromArgb(196, 146, 80), Color.FromArgb(166, 116, 52), 60f)) g.FillEllipse(b, stone);
            using (var pen = new Pen(Color.FromArgb(146, 98, 38), 0.6f)) g.DrawEllipse(pen, stone);
            using (var pen = new Pen(Color.FromArgb(250, 230, 176), 0.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawArc(pen, -3.4f, -4.0f, 4.6f, 5.6f, 195, 55);
                g.DrawLine(pen, -2.9f, -0.3f, -2.6f, 1.3f);
            }
            g.Restore(inner);

            // the face, above the stone
            using (var eye = new SolidBrush(Color.FromArgb(40, 34, 28)))
            {
                g.FillEllipse(eye, 12.2f, 11.6f, 1.5f, 1.6f);
                g.FillEllipse(eye, 17.0f, 11.6f, 1.5f, 1.6f);
            }
            using (var pen = new Pen(Color.FromArgb(40, 34, 28), 0.42f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawArc(pen, 14.0f, 12.3f, 1.1f, 1.1f, 0, 180);
                g.DrawArc(pen, 15.1f, 12.3f, 1.1f, 1.1f, 0, 180);
            }
            using (var cheek = new SolidBrush(Color.FromArgb(120, 150, 140, 110)))
            {
                g.FillEllipse(cheek, 10.7f, 12.9f, 0.6f, 0.6f);
                g.FillEllipse(cheek, 19.4f, 12.9f, 0.6f, 0.6f);
            }
        }

        /// <summary>Fills <paramref name="path"/> made <paramref name="k"/> times as large about (cx, cy).</summary>
        private static void Inset(Graphics g, GraphicsPath path, float k, float cx, float cy, Color color)
        {
            using (var p = (GraphicsPath)path.Clone())
            using (var m = new Matrix())
            using (var b = new SolidBrush(color))
            {
                m.Translate(cx, cy);
                m.Scale(k, k);
                m.Translate(-cx, -cy);
                p.Transform(m);
                g.FillPath(b, p);
            }
        }
    }
}
