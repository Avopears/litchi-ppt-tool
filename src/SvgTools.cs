using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace PptSelectionExport
{
    /// <summary>A rectangle in slide points (origin = top-left corner of the slide).</summary>
    internal struct RectD
    {
        public double X, Y, W, H;
        public RectD(double x, double y, double w, double h) { X = x; Y = y; W = w; H = h; }
        public double Right { get { return X + W; } }
        public double Bottom { get { return Y + H; } }
        public override string ToString()
        {
            return string.Format(CultureInfo.InvariantCulture, "[x={0:0.###} y={1:0.###} w={2:0.###} h={3:0.###}]", X, Y, W, H);
        }
    }

    /// <summary>
    /// Helpers around the SVG that PowerPoint writes for ShapeRange.Export.
    /// That SVG is in CSS pixels (96 per inch) and looks like
    ///   &lt;svg width="495" height="273" ...&gt;&lt;defs&gt;...&lt;/defs&gt;&lt;g transform="translate(-132 -132)"&gt;...
    /// i.e. the drawing keeps slide coordinates and the root group shifts the
    /// visual bounding box of the exported shapes to the origin.
    /// </summary>
    internal static class SvgTools
    {
        private const double PxToPt = 72.0 / 96.0;

        private static readonly Regex TranslateRx = new Regex(
            @"^\s*translate\(\s*(-?[0-9.eE+-]+)(?:[\s,]+(-?[0-9.eE+-]+))?\s*\)\s*$", RegexOptions.CultureInvariant);

        /// <summary>An attribute of a start tag, in double or single quotes; null when the tag has none.</summary>
        private static string Attr(string tag, string name)
        {
            Match m = AttrRx(name).Match(tag);
            return m.Success ? (m.Groups[2].Success ? m.Groups[2].Value : m.Groups[3].Value) : null;
        }

        private static Regex AttrRx(string name)
        {
            return new Regex(@"(\s)" + Regex.Escape(name) + "\\s*=\\s*(?:\"([^\"]*)\"|'([^']*)')", RegexOptions.CultureInvariant);
        }

        /// <summary>The start tag with the attribute set (in place when it has one, else added at its end).</summary>
        private static string SetAttr(string tag, string name, string value)
        {
            string attr = name + "=\"" + value + "\"";
            Regex rx = AttrRx(name);
            if (rx.IsMatch(tag)) return rx.Replace(tag, m => m.Groups[1].Value + attr, 1);
            int end = tag.EndsWith("/>", StringComparison.Ordinal) ? tag.Length - 2 : tag.Length - 1;
            return tag.Substring(0, end) + " " + attr + tag.Substring(end);
        }

        /// <summary>A length in CSS pixels: a plain number or px, pt, pc, mm, cm, in. False for percentages and anything else.</summary>
        private static bool Pixels(string s, out double v)
        {
            v = 0;
            if (s == null) return false;
            Match m = Regex.Match(s.Trim(), @"^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)\s*(px|pt|pc|mm|cm|in)?$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
            if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return false;
            switch (m.Groups[2].Value.ToLowerInvariant())
            {
                case "pt": v *= 96.0 / 72; break;
                case "pc": v *= 16; break;
                case "mm": v *= 96 / 25.4; break;
                case "cm": v *= 96 / 2.54; break;
                case "in": v *= 96; break;
            }
            return true;
        }

        /// <summary>The four numbers of a viewBox; false when it is not one.</summary>
        private static bool ViewBox(string s, out double[] box)
        {
            box = null;
            if (s == null) return false;
            string[] parts = s.Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length != 4) return false;
            var v = new double[4];
            for (int i = 0; i < 4; i++)
                if (!double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out v[i])) return false;
            if (v[2] <= 0 || v[3] <= 0) return false;
            box = v;
            return true;
        }

        /// <summary>The root start tag and where it ends; false when there is none.</summary>
        private static bool Root(string svg, out int start, out int end)
        {
            start = svg.IndexOf("<svg", StringComparison.Ordinal);
            end = start < 0 ? -1 : svg.IndexOf('>', start);
            return start >= 0 && end > start;
        }

        /// <summary>
        /// A lone SVG picture as PowerPoint writes it (the stored file, at the size the file gives) at the size it has
        /// on the slide: the root's width and height set to the picture's, in CSS pixels, its drawing fitted to them
        /// through its viewBox, and stretched as on the slide when the proportions are not the file's. Null when the
        /// file says too little for that (no viewBox, and no width and height in absolute units).
        /// </summary>
        public static string FitTo(string svg, double widthPt, double heightPt)
        {
            int start, end;
            if (!Root(svg, out start, out end) || widthPt <= 0 || heightPt <= 0) return null;
            string root = svg.Substring(start, end - start + 1);
            double pw = widthPt / PxToPt, ph = heightPt / PxToPt;
            string fitted = SetAttr(SetAttr(root, "width", F(pw)), "height", F(ph));
            double[] box;
            if (!ViewBox(Attr(root, "viewBox"), out box))
            {
                // without a viewBox the drawing is in pixels from the top-left corner, as many as width and height say
                double w, h;
                if (!Pixels(Attr(root, "width"), out w) || !Pixels(Attr(root, "height"), out h) || w <= 0 || h <= 0) return null;
                box = new[] { 0, 0, w, h };
                fitted = SetAttr(fitted, "viewBox", "0 0 " + Fine(w) + " " + Fine(h));
            }
            if (Math.Abs(box[2] / box[3] - pw / ph) > 0.005 * (pw / ph)) fitted = SetAttr(fitted, "preserveAspectRatio", "none");
            return svg.Substring(0, start) + fitted + svg.Substring(end + 1);
        }

        /// <summary>Width over height of the SVG's drawing: its viewBox, or its width and height; false when it says neither.</summary>
        public static bool TryReadAspect(string svg, out double aspect)
        {
            aspect = 0;
            int start, end;
            if (!Root(svg, out start, out end)) return false;
            string root = svg.Substring(start, end - start + 1);
            double[] box;
            double w, h;
            if (ViewBox(Attr(root, "viewBox"), out box)) aspect = box[2] / box[3];
            else if (Pixels(Attr(root, "width"), out w) && Pixels(Attr(root, "height"), out h) && w > 0 && h > 0) aspect = w / h;
            return aspect > 0;
        }

        /// <summary>The root's width and height in points; false when they are not given in absolute units.</summary>
        public static bool TryReadSize(string svg, out double widthPt, out double heightPt)
        {
            widthPt = heightPt = 0;
            int start, end;
            if (!Root(svg, out start, out end)) return false;
            string root = svg.Substring(start, end - start + 1);
            double w, h;
            if (!Pixels(Attr(root, "width"), out w) || !Pixels(Attr(root, "height"), out h)) return false;
            widthPt = w * PxToPt;
            heightPt = h * PxToPt;
            return true;
        }

        private static bool Num(string s, out double v)
        {
            v = 0;
            if (s == null) return false;
            s = s.Trim();
            if (s.EndsWith("px", StringComparison.OrdinalIgnoreCase)) s = s.Substring(0, s.Length - 2);
            return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v);
        }

        private static int SkipWs(string s, int p)
        {
            while (p < s.Length && char.IsWhiteSpace(s[p])) p++;
            return p;
        }

        /// <summary>
        /// Reads the visual bounding box (in slide points) from an SVG produced by ShapeRange.Export.
        /// Returns false when the file does not have the expected structure.
        /// </summary>
        public static bool TryReadBounds(string svg, out RectD bounds)
        {
            bounds = new RectD();
            int i = svg.IndexOf("<svg", StringComparison.Ordinal);
            if (i < 0) return false;
            int rootEnd = svg.IndexOf('>', i);
            if (rootEnd < 0) return false;
            string root = svg.Substring(i, rootEnd - i + 1);

            double w, h;
            if (!Num(Attr(root, "width"), out w) || !Num(Attr(root, "height"), out h)) return false;
            if (w <= 0 || h <= 0) return false;

            int p = SkipWs(svg, rootEnd + 1);
            if (string.CompareOrdinal(svg, p, "<defs", 0, 5) == 0)
            {
                int tagEnd = svg.IndexOf('>', p);
                if (tagEnd < 0) return false;
                if (svg[tagEnd - 1] == '/') p = tagEnd + 1;
                else
                {
                    int e = svg.IndexOf("</defs>", tagEnd, StringComparison.Ordinal);
                    if (e < 0) return false;
                    p = e + "</defs>".Length;
                }
                p = SkipWs(svg, p);
            }

            if (string.CompareOrdinal(svg, p, "<g", 0, 2) != 0) return false;
            int gEnd = svg.IndexOf('>', p);
            if (gEnd < 0) return false;
            string g = svg.Substring(p, gEnd - p + 1);

            double tx = 0, ty = 0;
            string tr = Attr(g, "transform");
            if (tr != null)
            {
                Match m = TranslateRx.Match(tr);
                if (!m.Success) return false;
                if (!Num(m.Groups[1].Value, out tx)) return false;
                if (m.Groups[2].Success && !Num(m.Groups[2].Value, out ty)) return false;
            }

            bounds = new RectD(-tx * PxToPt, -ty * PxToPt, w * PxToPt, h * PxToPt);
            return true;
        }

        /// <summary>
        /// Post-processes PowerPoint's SVG: adds a viewBox (so the picture scales cleanly)
        /// and, when a background colour is requested, a full-size rectangle behind everything.
        /// A null colour keeps the background transparent.
        /// </summary>
        public static string Finish(string svg, Color? background)
        {
            int i = svg.IndexOf("<svg", StringComparison.Ordinal);
            if (i < 0) throw new InvalidDataException(Strings.T("err.svg"));
            int rootEnd = svg.IndexOf('>', i);
            if (rootEnd < 0) throw new InvalidDataException(Strings.T("err.svg"));
            string root = svg.Substring(i, rootEnd - i + 1);

            string ws = Attr(root, "width"), hs = Attr(root, "height");
            double w = 0, h = 0;
            bool sized = Num(ws, out w) & Num(hs, out h);

            var sb = new StringBuilder(svg.Length + 200);
            sb.Append(svg, 0, rootEnd);
            if (sized && Attr(root, "viewBox") == null)
            {
                sb.AppendFormat(CultureInfo.InvariantCulture, " viewBox=\"0 0 {0} {1}\"", F(w), F(h));
            }
            sb.Append('>');
            if (background.HasValue)
            {
                Color c = background.Value;
                string fill = string.Format(CultureInfo.InvariantCulture, "#{0:X2}{1:X2}{2:X2}", c.R, c.G, c.B);
                double[] box;
                // the drawing's own coordinates: an SVG written as stored can start anywhere and have other units
                if (ViewBox(Attr(root, "viewBox"), out box))
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<rect x=\"{0}\" y=\"{1}\" width=\"{2}\" height=\"{3}\" fill=\"{4}\"/>", Fine(box[0]), Fine(box[1]), Fine(box[2]), Fine(box[3]), fill);
                else if (sized)
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<rect x=\"0\" y=\"0\" width=\"{0}\" height=\"{1}\" fill=\"{2}\"/>", F(w), F(h), fill);
                else
                    sb.AppendFormat(CultureInfo.InvariantCulture, "<rect x=\"0\" y=\"0\" width=\"100%\" height=\"100%\" fill=\"{0}\"/>", fill);
            }
            sb.Append(svg, rootEnd + 1, svg.Length - rootEnd - 1);
            return sb.ToString();
        }

        private static string F(double v)
        {
            return v.ToString("0.####", CultureInfo.InvariantCulture);
        }

        /// <summary>For the drawing's own units, which can be very small or very large.</summary>
        private static string Fine(double v)
        {
            return v.ToString("0.##########", CultureInfo.InvariantCulture);
        }
    }
}
