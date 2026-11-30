using System;
using System.Collections.Generic;
using System.Globalization;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>How "Same Size" makes the selected shapes as large as the first one.</summary>
    internal enum UnifyMode
    {
        /// <summary>Width and height both (proportions may change).</summary>
        Both,
        /// <summary>The width, the height following each shape's own proportions.</summary>
        WidthKeepRatio,
        /// <summary>The height, the width following each shape's own proportions.</summary>
        HeightKeepRatio,
        /// <summary>The width only; heights stay.</summary>
        WidthOnly,
        /// <summary>The height only; widths stay.</summary>
        HeightOnly,
    }

    /// <summary>One side of a size typed in the Width and Height window: nothing, a length in points, or a percentage.</summary>
    internal struct SizeEntry
    {
        public static readonly SizeEntry None = new SizeEntry();
        public bool Given;
        public bool Percent;
        /// <summary>Points, or a factor (0.5 for 50%) when <see cref="Percent"/>.</summary>
        public double Value;

        public static SizeEntry Points(double points) { return new SizeEntry { Given = true, Value = points }; }
        public static SizeEntry Factor(double factor) { return new SizeEntry { Given = true, Percent = true, Value = factor }; }

        /// <summary>The new length of a side that is <paramref name="old"/> points long now.</summary>
        public double Of(double old) { return !Given ? old : Percent ? old * Value : Value; }
    }

    /// <summary>
    /// The shapes of a size command (the selected ones as a whole: a group is resized as a group),
    /// with their frames as they were, so that a window can show sizes on the slide while the user
    /// types and put everything back on Cancel. Every size is worked out from those first frames,
    /// so typing and retyping never drifts. The top-left corner of each frame stays where it is, as
    /// with PowerPoint's own size boxes; widths and heights are those of the unrotated frame.
    /// </summary>
    internal sealed class ShapeSizeSelection
    {
        /// <summary>PowerPoint's own size boxes take up to 1422.4 cm (560 inches).</summary>
        public const double MaxPoints = 560 * 72;
        public const double MinPoints = 72 / 2.54 * 0.01;      // 0.01 cm

        private sealed class Frame
        {
            public PowerPoint.Shape Shape;
            public float Left, Top, Width, Height;
            public Office.MsoTriState Lock;
        }

        private readonly List<Frame> _frames = new List<Frame>();
        private bool _changed;

        public ShapeSizeSelection(PowerPoint.ShapeRange range)
        {
            int n = range.Count;
            for (int i = 1; i <= n; i++)
            {
                PowerPoint.Shape s = range[i];
                var f = new Frame { Shape = s, Left = s.Left, Top = s.Top, Width = s.Width, Height = s.Height };
                try { f.Lock = s.LockAspectRatio; } catch { f.Lock = Office.MsoTriState.msoFalse; }
                _frames.Add(f);
            }
        }

        public int Count { get { return _frames.Count; } }

        /// <summary>{left, top, width, height} in slide points around all of the shapes as they were.</summary>
        public double[] Extent()
        {
            if (_frames.Count == 0) return null;
            double l = double.MaxValue, t = double.MaxValue, r = double.MinValue, b = double.MinValue;
            foreach (Frame f in _frames)
            {
                l = Math.Min(l, f.Left); t = Math.Min(t, f.Top);
                r = Math.Max(r, f.Left + f.Width); b = Math.Max(b, f.Top + f.Height);
            }
            return new[] { l, t, r - l, b - t };
        }

        /// <summary>Width and height of the first shape selected, as it was, in points.</summary>
        public float FirstWidth { get { return _frames.Count == 0 ? 0 : _frames[0].Width; } }
        public float FirstHeight { get { return _frames.Count == 0 ? 0 : _frames[0].Height; } }

        /// <summary>
        /// Makes the other shapes as large as the first one. Returns how many were left as they were
        /// because a side they would be scaled by is zero (a straight line), or -1 when the first one
        /// has no length on a side the mode takes from it (nothing is changed then).
        /// </summary>
        public int Unify(UnifyMode mode, Action startUndo)
        {
            if (_frames.Count < 2) return 0;
            Frame first = _frames[0];
            bool needWidth = mode != UnifyMode.HeightKeepRatio && mode != UnifyMode.HeightOnly;
            bool needHeight = mode != UnifyMode.WidthKeepRatio && mode != UnifyMode.WidthOnly;
            if ((needWidth && first.Width <= 0) || (needHeight && first.Height <= 0)) return -1;

            var targets = new List<KeyValuePair<Frame, double[]>>();
            int skipped = 0;
            for (int i = 1; i < _frames.Count; i++)
            {
                Frame f = _frames[i];
                double w = f.Width, h = f.Height;
                switch (mode)
                {
                    case UnifyMode.Both: w = first.Width; h = first.Height; break;
                    case UnifyMode.WidthOnly: w = first.Width; break;
                    case UnifyMode.HeightOnly: h = first.Height; break;
                    case UnifyMode.WidthKeepRatio:
                        if (f.Width <= 0) { skipped++; continue; }
                        h = f.Height * first.Width / f.Width; w = first.Width; break;
                    case UnifyMode.HeightKeepRatio:
                        if (f.Height <= 0) { skipped++; continue; }
                        w = f.Width * first.Height / f.Height; h = first.Height; break;
                }
                targets.Add(new KeyValuePair<Frame, double[]>(f, new[] { w, h }));
            }
            SetAll(targets, startUndo);
            return skipped;
        }

        /// <summary>
        /// Gives every shape the size typed in the window. With <paramref name="keepRatio"/> only the
        /// side in <paramref name="lead"/> is taken (true = the width) and the other one follows each
        /// shape's own proportions; without, each side given is set and the other stays. Returns how
        /// many shapes were left as they were (a line whose leading side is zero).
        /// </summary>
        public int Resize(SizeEntry width, SizeEntry height, bool keepRatio, bool lead, Action startUndo)
        {
            var targets = new List<KeyValuePair<Frame, double[]>>();
            int skipped = 0;
            foreach (Frame f in _frames)
            {
                double w, h;
                if (keepRatio)
                {
                    SizeEntry e = lead ? width : height;
                    double side = lead ? f.Width : f.Height;
                    if (!e.Given) { w = f.Width; h = f.Height; }
                    else if (side <= 0) { skipped++; w = f.Width; h = f.Height; }
                    else
                    {
                        double k = e.Of(side) / side;
                        w = f.Width * k; h = f.Height * k;
                    }
                }
                else { w = width.Of(f.Width); h = height.Of(f.Height); }
                targets.Add(new KeyValuePair<Frame, double[]>(f, new[] { w, h }));
            }
            SetAll(targets, startUndo);
            return skipped;
        }

        /// <summary>The size the first shape gets from <see cref="Resize"/>, to show in the other field.</summary>
        public double[] FirstAfter(SizeEntry width, SizeEntry height, bool keepRatio, bool lead)
        {
            if (_frames.Count == 0) return new double[] { 0, 0 };
            Frame f = _frames[0];
            if (!keepRatio) return new[] { width.Of(f.Width), height.Of(f.Height) };
            SizeEntry e = lead ? width : height;
            double side = lead ? f.Width : f.Height;
            if (!e.Given || side <= 0) return new double[] { f.Width, f.Height };
            double k = e.Of(side) / side;
            return new[] { f.Width * k, f.Height * k };
        }

        /// <summary>Whether a shape has been changed (and so an undo step started).</summary>
        public bool Changed { get { return _changed; } }

        /// <summary>Whether every shape has its frame (and locked proportions) as it was.</summary>
        public bool AsBefore()
        {
            foreach (Frame f in _frames)
            {
                try
                {
                    PowerPoint.Shape s = f.Shape;
                    if (Math.Abs(s.Left - f.Left) > 0.01 || Math.Abs(s.Top - f.Top) > 0.01 || Math.Abs(s.Width - f.Width) > 0.01
                        || Math.Abs(s.Height - f.Height) > 0.01 || s.LockAspectRatio != f.Lock) return false;
                }
                catch { return false; }
            }
            return true;
        }

        /// <summary>Every shape back to its frame as it was (those that are not already).</summary>
        public void Restore()
        {
            if (!_changed) return;
            foreach (Frame f in _frames)
            {
                try
                {
                    PowerPoint.Shape s = f.Shape;
                    if (Math.Abs(s.Left - f.Left) <= 0.01 && Math.Abs(s.Top - f.Top) <= 0.01 && Math.Abs(s.Width - f.Width) <= 0.01
                        && Math.Abs(s.Height - f.Height) <= 0.01) continue;
                    Set(f, f.Width, f.Height);
                }
                catch { }                       // the others still go back
            }
            _changed = false;
        }

        private void SetAll(List<KeyValuePair<Frame, double[]>> targets, Action startUndo)
        {
            foreach (KeyValuePair<Frame, double[]> t in targets)
            {
                double w = Clamp(t.Value[0], t.Key.Width), h = Clamp(t.Value[1], t.Key.Height);
                PowerPoint.Shape s = t.Key.Shape;
                // already this size (and where it was): nothing to do, and no undo step for nothing
                if (Math.Abs(s.Width - w) < 0.005 && Math.Abs(s.Height - h) < 0.005
                    && Math.Abs(s.Left - t.Key.Left) < 0.005 && Math.Abs(s.Top - t.Key.Top) < 0.005) continue;
                if (!_changed && startUndo != null) startUndo();
                _changed = true;
                Set(t.Key, w, h);
            }
        }

        /// <summary>A side within PowerPoint's limits; a side that is zero (a line) stays zero.</summary>
        private static double Clamp(double v, double old)
        {
            if (old <= 0 && v <= 0) return 0;
            if (double.IsNaN(v) || double.IsInfinity(v)) return old;
            return Math.Max(MinPoints, Math.Min(MaxPoints, v));
        }

        private static void Set(Frame f, double w, double h)
        {
            PowerPoint.Shape s = f.Shape;
            // a locked shape would change its other side as soon as one is set
            bool unlocked = false;
            try
            {
                if (s.LockAspectRatio != Office.MsoTriState.msoFalse) { s.LockAspectRatio = Office.MsoTriState.msoFalse; unlocked = true; }
            }
            catch { }
            try
            {
                s.Width = (float)w;
                s.Height = (float)h;
                // the top-left corner stays: some shapes (tables, groups) move a little when resized
                if (Math.Abs(s.Left - f.Left) > 0.005) s.Left = f.Left;
                if (Math.Abs(s.Top - f.Top) > 0.005) s.Top = f.Top;
            }
            finally
            {
                if (unlocked) try { s.LockAspectRatio = f.Lock; } catch { }
            }
        }

        // ------------------------------------------------------------ typing a size

        /// <summary>
        /// A side as typed: "8.5" or "8.5 厘米" / "cm" (centimetres, as PowerPoint's size boxes show
        /// them here), "85 mm" / "毫米", "36 pt" / "磅", "2 in" / "英寸", or "50%" (of the side as it
        /// was). An empty text is "not given". False when it is none of these, or out of range.
        /// </summary>
        public static bool TryParse(string text, out SizeEntry entry)
        {
            entry = SizeEntry.None;
            string t = (text ?? "").Trim().ToLowerInvariant().Replace(',', '.').Replace('％', '%');
            if (t.Length == 0) return true;
            double unit = 72 / 2.54;            // centimetres
            bool percent = false;
            string[][] units =
            {
                new[] { "%" }, new[] { "厘米", "cm" }, new[] { "毫米", "mm" }, new[] { "磅", "pt" }, new[] { "英寸", "inch", "in", "\"" },
            };
            double[] factors = { 0, 72 / 2.54, 72 / 25.4, 1, 72 };
            for (int i = 0; i < units.Length; i++)
            {
                foreach (string u in units[i])
                {
                    if (!t.EndsWith(u, StringComparison.Ordinal)) continue;
                    t = t.Substring(0, t.Length - u.Length).Trim();
                    if (i == 0) percent = true; else unit = factors[i];
                    i = units.Length;
                    break;
                }
            }
            double v;
            if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v) || double.IsNaN(v) || double.IsInfinity(v)) return false;
            if (percent)
            {
                if (v <= 0 || v > 100000) return false;
                entry = SizeEntry.Factor(v / 100);
                return true;
            }
            double points = v * unit;
            if (points < MinPoints - 1e-9 || points > MaxPoints + 1e-6) return false;
            entry = SizeEntry.Points(points);
            return true;
        }

        /// <summary>Points as centimetres the way the window shows them: up to two decimals.</summary>
        public static string Cm(double points)
        {
            return (points * 2.54 / 72).ToString("0.##", CultureInfo.InvariantCulture);
        }
    }
}
