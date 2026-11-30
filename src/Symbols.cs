using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Text.RegularExpressions;

namespace PptSelectionExport
{
    internal enum SymbolCategory { Passive, Sources, Semiconductors, Logic, Signal }

    /// <summary>What one piece of a symbol is drawn as.</summary>
    internal enum PartKind
    {
        /// <summary>Lines and curves (SVG path data), drawn with the line colour, not filled.</summary>
        Stroke,
        /// <summary>A closed outline filled with the line colour (the triangle of a diode, the head on an emitter).</summary>
        Fill,
        /// <summary>A circle, not filled (a source, the bubble of NOT).</summary>
        Circle,
        /// <summary>A filled dot (a junction, a switch contact).</summary>
        Dot,
        /// <summary>A straight arrow (light, a wiper, current): a line with an arrowhead at its end.</summary>
        Arrow,
        /// <summary>A short text, centred on a point (VDD, D, Q).</summary>
        Text
    }

    internal struct Segment
    {
        public bool Curve;
        /// <summary>The two control points of a curve (cubic Bézier).</summary>
        public PointF C1, C2;
        public PointF To;
    }

    /// <summary>One connected run of lines and curves: what a "moveto" starts.</summary>
    internal sealed class Figure
    {
        public PointF Start;
        public readonly List<Segment> Segments = new List<Segment>();
        public bool Closed;
        public PointF End { get { return Segments.Count == 0 ? Start : Segments[Segments.Count - 1].To; } }
        public bool IsStraightLine { get { return !Closed && Segments.Count == 1 && !Segments[0].Curve; } }
    }

    internal sealed class SymbolPart
    {
        public PartKind Kind;
        public List<Figure> Figures;
        /// <summary>Circle, dot, text: the centre. Arrow: from A to B.</summary>
        public PointF A, B;
        /// <summary>Circle, dot: the radius. Text: the size in points.</summary>
        public float R;
        public string Text;
    }

    /// <summary>
    /// A schematic symbol, drawn the standard way (IEEE 315 / IEC 60617 / GB/T 4728), in points: a two-terminal part
    /// is 60 pt long with its leads, as a 1.5 pt line suits it. Described in a small language whose pieces are separated
    /// by ";": SVG path data (stroked), and "F:" path (filled), "O:x,y,r" circle, "D:x,y,r" dot, "A:x1,y1,x2,y2" arrow,
    /// "T:x,y,size,text" text. The same description draws the thumbnails and the shapes put on the slide.
    /// </summary>
    internal sealed class Symbol
    {
        public readonly SymbolCategory Category;
        public readonly string Id, Zh, En, Keywords, Spec;
        private List<SymbolPart> _parts;
        private RectangleF _bounds;

        public Symbol(SymbolCategory category, string id, string zh, string en, string keywords, string spec)
        {
            Category = category; Id = id; Zh = zh; En = en; Keywords = keywords ?? ""; Spec = spec;
        }

        public string Name { get { return Strings.Chinese ? Zh : En; } }

        public IList<SymbolPart> Parts { get { if (_parts == null) Parse(); return _parts; } }

        /// <summary>What the symbol covers, in points, line width not counted.</summary>
        public RectangleF Bounds { get { if (_parts == null) Parse(); return _bounds; } }

        /// <summary>True when every word of the query is in a name or keyword ("NMOS", "电阻", "res").</summary>
        public bool Matches(string query)
        {
            if (string.IsNullOrEmpty(query)) return true;
            string hay = (Zh + " " + En + " " + Id + " " + Keywords).ToLowerInvariant();
            foreach (string word in query.ToLowerInvariant().Split(new[] { ' ', '　', ',', '，' }, StringSplitOptions.RemoveEmptyEntries))
                if (hay.IndexOf(word, StringComparison.Ordinal) < 0) return false;
            return true;
        }

        private void Parse()
        {
            var parts = new List<SymbolPart>();
            foreach (string raw in Spec.Split(';'))
            {
                string s = raw.Trim();
                if (s.Length == 0) continue;
                char kind = s.Length > 2 && s[1] == ':' ? s[0] : ' ';
                string body = kind == ' ' ? s : s.Substring(2);
                switch (kind)
                {
                    case ' ': parts.Add(new SymbolPart { Kind = PartKind.Stroke, Figures = PathData.Parse(body) }); break;
                    case 'F': parts.Add(new SymbolPart { Kind = PartKind.Fill, Figures = PathData.Parse(body) }); break;
                    case 'O':
                    case 'D':
                    {
                        float[] n = Numbers(body, 3);
                        parts.Add(new SymbolPart { Kind = kind == 'O' ? PartKind.Circle : PartKind.Dot, A = new PointF(n[0], n[1]), R = n[2] });
                        break;
                    }
                    case 'A':
                    {
                        float[] n = Numbers(body, 4);
                        parts.Add(new SymbolPart { Kind = PartKind.Arrow, A = new PointF(n[0], n[1]), B = new PointF(n[2], n[3]) });
                        break;
                    }
                    case 'T':
                    {
                        string[] t = body.Split(new[] { ',' }, 4);
                        if (t.Length != 4) throw new FormatException("Text needs x,y,size,text: " + s);
                        float[] n = Numbers(t[0] + "," + t[1] + "," + t[2], 3);
                        parts.Add(new SymbolPart { Kind = PartKind.Text, A = new PointF(n[0], n[1]), R = n[2], Text = t[3] });
                        break;
                    }
                    default: throw new FormatException("Unknown part " + s);
                }
            }
            _parts = parts;
            _bounds = Measure(parts);
        }

        private static float[] Numbers(string s, int count)
        {
            string[] t = s.Split(',');
            if (t.Length != count) throw new FormatException("Expected " + count + " numbers: " + s);
            var n = new float[count];
            for (int i = 0; i < count; i++) n[i] = float.Parse(t[i].Trim(), NumberStyles.Float, CultureInfo.InvariantCulture);
            return n;
        }

        private static RectangleF Measure(List<SymbolPart> parts)
        {
            float x0 = float.MaxValue, y0 = float.MaxValue, x1 = float.MinValue, y1 = float.MinValue;
            Action<float, float> add = delegate (float x, float y)
            {
                x0 = Math.Min(x0, x); y0 = Math.Min(y0, y); x1 = Math.Max(x1, x); y1 = Math.Max(y1, y);
            };
            foreach (SymbolPart p in parts)
            {
                switch (p.Kind)
                {
                    case PartKind.Stroke:
                    case PartKind.Fill:
                        foreach (Figure f in p.Figures)
                        {
                            PointF at = f.Start;
                            add(at.X, at.Y);
                            foreach (Segment s in f.Segments)
                            {
                                if (s.Curve)
                                    for (int i = 1; i <= 16; i++)
                                    {
                                        PointF q = PathData.On(at, s, i / 16f);
                                        add(q.X, q.Y);
                                    }
                                add(s.To.X, s.To.Y);
                                at = s.To;
                            }
                        }
                        break;
                    case PartKind.Circle:
                    case PartKind.Dot:
                        add(p.A.X - p.R, p.A.Y - p.R); add(p.A.X + p.R, p.A.Y + p.R);
                        break;
                    case PartKind.Arrow:
                        add(p.A.X, p.A.Y); add(p.B.X, p.B.Y);
                        break;
                    case PartKind.Text:
                        SizeF size = TextSize(p);
                        add(p.A.X - size.Width / 2, p.A.Y - size.Height / 2); add(p.A.X + size.Width / 2, p.A.Y + size.Height / 2);
                        break;
                }
            }
            return x0 > x1 ? RectangleF.Empty : RectangleF.FromLTRB(x0, y0, x1, y1);
        }

        /// <summary>The box a text is placed in, in points: roomy enough not to wrap.</summary>
        public static SizeF TextSize(SymbolPart p)
        {
            return new SizeF(Math.Max(1, p.Text.Length) * p.R * 0.72f + 4, p.R * 1.25f);
        }
    }

    /// <summary>SVG path data ("M0 10 H15 L17.5 4 …", with C, S, Q, T, A and Z as well) as figures of lines and cubic curves.</summary>
    internal static class PathData
    {
        private static readonly Regex Token = new Regex(@"[A-Za-z]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?", RegexOptions.Compiled);

        public static List<Figure> Parse(string d)
        {
            var tokens = new List<string>();
            foreach (Match m in Token.Matches(d)) tokens.Add(m.Value);
            var figures = new List<Figure>();
            Figure cur = null;
            PointF p = PointF.Empty, start = PointF.Empty, lastC2 = PointF.Empty, lastQ = PointF.Empty;
            char cmd = ' ', prev = ' ';
            int i = 0;
            Func<float> num = delegate
            {
                if (i >= tokens.Count || char.IsLetter(tokens[i][0])) throw new FormatException("A number is missing in: " + d);
                return float.Parse(tokens[i++], NumberStyles.Float, CultureInfo.InvariantCulture);
            };
            Action<Segment> add = delegate (Segment s)
            {
                if (cur == null || cur.Closed) { cur = new Figure { Start = p }; figures.Add(cur); }
                cur.Segments.Add(s);
                p = s.To;
            };
            while (i < tokens.Count)
            {
                if (char.IsLetter(tokens[i][0])) cmd = tokens[i++][0];
                else if (cmd == ' ') throw new FormatException("Path data must start with a command: " + d);
                bool rel = char.IsLower(cmd);
                float ox = rel ? p.X : 0, oy = rel ? p.Y : 0;
                switch (char.ToUpperInvariant(cmd))
                {
                    case 'M':
                    {
                        float x = num() + ox, y = num() + oy;
                        p = start = new PointF(x, y);
                        cur = new Figure { Start = p };
                        figures.Add(cur);
                        cmd = rel ? 'l' : 'L';          // more pairs after a moveto are lines
                        prev = 'M';
                        continue;
                    }
                    case 'Z':
                        if (cur != null && !cur.Closed)
                        {
                            if (cur.End != cur.Start) cur.Segments.Add(new Segment { To = cur.Start });
                            cur.Closed = true;
                        }
                        p = start;
                        prev = 'Z';
                        continue;
                    case 'L': { float x = num() + ox, y = num() + oy; add(new Segment { To = new PointF(x, y) }); break; }
                    case 'H': { float x = num() + ox; add(new Segment { To = new PointF(x, p.Y) }); break; }
                    case 'V': { float y = num() + oy; add(new Segment { To = new PointF(p.X, y) }); break; }
                    case 'C':
                    case 'S':
                    {
                        PointF c1;
                        if (char.ToUpperInvariant(cmd) == 'C') { float x = num() + ox, y = num() + oy; c1 = new PointF(x, y); }
                        else c1 = prev == 'C' || prev == 'S' ? new PointF(2 * p.X - lastC2.X, 2 * p.Y - lastC2.Y) : p;
                        float x2 = num() + ox, y2 = num() + oy, x3 = num() + ox, y3 = num() + oy;
                        lastC2 = new PointF(x2, y2);
                        add(new Segment { Curve = true, C1 = c1, C2 = lastC2, To = new PointF(x3, y3) });
                        break;
                    }
                    case 'Q':
                    case 'T':
                    {
                        PointF q;
                        if (char.ToUpperInvariant(cmd) == 'Q') { float x = num() + ox, y = num() + oy; q = new PointF(x, y); }
                        else q = prev == 'Q' || prev == 'T' ? new PointF(2 * p.X - lastQ.X, 2 * p.Y - lastQ.Y) : p;
                        float x3 = num() + ox, y3 = num() + oy;
                        var to = new PointF(x3, y3);
                        lastQ = q;
                        // the same curve as a cubic: control points two thirds of the way to the quadratic one
                        add(new Segment
                        {
                            Curve = true,
                            C1 = new PointF(p.X + 2f / 3 * (q.X - p.X), p.Y + 2f / 3 * (q.Y - p.Y)),
                            C2 = new PointF(to.X + 2f / 3 * (q.X - to.X), to.Y + 2f / 3 * (q.Y - to.Y)),
                            To = to
                        });
                        break;
                    }
                    case 'A':
                    {
                        float rx = num(), ry = num(), angle = num();
                        bool large = num() != 0, sweep = num() != 0;
                        float x = num() + ox, y = num() + oy;
                        foreach (Segment s in Arc(p, rx, ry, angle, large, sweep, new PointF(x, y))) add(s);
                        break;
                    }
                    default: throw new FormatException("Unknown path command " + cmd + " in: " + d);
                }
                prev = char.ToUpperInvariant(cmd);
            }
            return figures;
        }

        /// <summary>A point on a curve segment that starts at <paramref name="from"/>.</summary>
        public static PointF On(PointF from, Segment s, float t)
        {
            float u = 1 - t;
            float a = u * u * u, b = 3 * u * u * t, c = 3 * u * t * t, e = t * t * t;
            return new PointF(a * from.X + b * s.C1.X + c * s.C2.X + e * s.To.X, a * from.Y + b * s.C1.Y + c * s.C2.Y + e * s.To.Y);
        }

        /// <summary>An SVG elliptical arc as cubic curves of at most a quarter turn each (SVG 1.1, appendix F.6).</summary>
        public static List<Segment> Arc(PointF p0, float rx, float ry, float angleDeg, bool large, bool sweep, PointF p1)
        {
            var result = new List<Segment>();
            if (p0 == p1) return result;
            rx = Math.Abs(rx); ry = Math.Abs(ry);
            if (rx < 1e-6 || ry < 1e-6) { result.Add(new Segment { To = p1 }); return result; }
            double phi = angleDeg * Math.PI / 180, cos = Math.Cos(phi), sin = Math.Sin(phi);
            double dx2 = (p0.X - p1.X) / 2.0, dy2 = (p0.Y - p1.Y) / 2.0;
            double x1p = cos * dx2 + sin * dy2, y1p = -sin * dx2 + cos * dy2;
            double lambda = x1p * x1p / (rx * rx) + y1p * y1p / (ry * ry);
            double Rx = rx, Ry = ry;
            if (lambda > 1) { Rx *= Math.Sqrt(lambda); Ry *= Math.Sqrt(lambda); }
            double num = Rx * Rx * Ry * Ry - Rx * Rx * y1p * y1p - Ry * Ry * x1p * x1p;
            double den = Rx * Rx * y1p * y1p + Ry * Ry * x1p * x1p;
            double coef = Math.Sqrt(Math.Max(0, num / den)) * (large == sweep ? -1 : 1);
            double cxp = coef * Rx * y1p / Ry, cyp = -coef * Ry * x1p / Rx;
            double cx = cos * cxp - sin * cyp + (p0.X + p1.X) / 2.0, cy = sin * cxp + cos * cyp + (p0.Y + p1.Y) / 2.0;
            double ux = (x1p - cxp) / Rx, uy = (y1p - cyp) / Ry, vx = (-x1p - cxp) / Rx, vy = (-y1p - cyp) / Ry;
            double theta = Math.Atan2(uy, ux);
            double delta = Math.Atan2(ux * vy - uy * vx, ux * vx + uy * vy);
            if (!sweep && delta > 0) delta -= 2 * Math.PI;
            else if (sweep && delta < 0) delta += 2 * Math.PI;
            int n = Math.Max(1, (int)Math.Ceiling(Math.Abs(delta) / (Math.PI / 2) - 1e-9));
            double step = delta / n, k = 4.0 / 3 * Math.Tan(step / 4);
            for (int i = 0; i < n; i++)
            {
                double t1 = theta + i * step, t2 = t1 + step;
                PointF a = Ellipse(cx, cy, Rx, Ry, cos, sin, t1), b = Ellipse(cx, cy, Rx, Ry, cos, sin, t2);
                PointF da = Tangent(Rx, Ry, cos, sin, t1), db = Tangent(Rx, Ry, cos, sin, t2);
                result.Add(new Segment
                {
                    Curve = true,
                    C1 = new PointF((float)(a.X + k * da.X), (float)(a.Y + k * da.Y)),
                    C2 = new PointF((float)(b.X - k * db.X), (float)(b.Y - k * db.Y)),
                    To = i == n - 1 ? p1 : b
                });
            }
            return result;
        }

        private static PointF Ellipse(double cx, double cy, double rx, double ry, double cos, double sin, double t)
        {
            return new PointF((float)(cx + rx * Math.Cos(t) * cos - ry * Math.Sin(t) * sin), (float)(cy + rx * Math.Cos(t) * sin + ry * Math.Sin(t) * cos));
        }

        private static PointF Tangent(double rx, double ry, double cos, double sin, double t)
        {
            return new PointF((float)(-rx * Math.Sin(t) * cos - ry * Math.Cos(t) * sin), (float)(-rx * Math.Sin(t) * sin + ry * Math.Cos(t) * cos));
        }
    }

    /// <summary>Draws a symbol with GDI+: the thumbnails in the library pane.</summary>
    internal static class SymbolArt
    {
        public const string TextFont = "Arial";

        /// <summary>
        /// Draws <paramref name="s"/> centred in <paramref name="box"/>, as large as fits but at most <paramref name="maxScale"/>
        /// pixels a point, with lines <paramref name="pen"/> pixels wide.
        /// </summary>
        public static void Draw(Graphics g, Symbol s, RectangleF box, Color color, float pen, float maxScale)
        {
            RectangleF b = s.Bounds;
            float pad = pen * 1.5f;
            float k = Math.Min(maxScale, Math.Min((box.Width - 2 * pad) / Math.Max(1f, b.Width), (box.Height - 2 * pad) / Math.Max(1f, b.Height)));
            float ox = box.X + (box.Width - b.Width * k) / 2 - b.X * k, oy = box.Y + (box.Height - b.Height * k) / 2 - b.Y * k;
            Draw(g, s, ox, oy, k, color, pen);
        }

        /// <summary>Draws <paramref name="s"/> with its point (x, y) at (ox + k x, oy + k y).</summary>
        public static void Draw(Graphics g, Symbol s, float ox, float oy, float k, Color color, float pen)
        {
            GraphicsState state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
            using (var line = new Pen(color, pen) { LineJoin = LineJoin.Miter, MiterLimit = 4 })
            using (var thin = new Pen(color, pen * 0.5f) { LineJoin = LineJoin.Miter })
            using (var fill = new SolidBrush(color))
            {
                Func<PointF, PointF> at = delegate (PointF p) { return new PointF(ox + p.X * k, oy + p.Y * k); };
                foreach (SymbolPart p in s.Parts)
                {
                    switch (p.Kind)
                    {
                        case PartKind.Stroke:
                        case PartKind.Fill:
                            using (GraphicsPath path = ToPath(p.Figures, at))
                            {
                                if (p.Kind == PartKind.Fill) { g.FillPath(fill, path); g.DrawPath(thin, path); }
                                else g.DrawPath(line, path);
                            }
                            break;
                        case PartKind.Circle:
                        case PartKind.Dot:
                        {
                            PointF c = at(p.A);
                            float r = p.R * k;
                            if (p.Kind == PartKind.Dot) g.FillEllipse(fill, c.X - r, c.Y - r, 2 * r, 2 * r);
                            else g.DrawEllipse(line, c.X - r, c.Y - r, 2 * r, 2 * r);
                            break;
                        }
                        case PartKind.Arrow:
                        {
                            PointF a = at(p.A), b = at(p.B);
                            float dx = b.X - a.X, dy = b.Y - a.Y, len = (float)Math.Sqrt(dx * dx + dy * dy);
                            if (len < 0.01f) break;
                            dx /= len; dy /= len;
                            // as PowerPoint's medium triangle arrowhead: three line widths long and wide
                            float hl = 3 * pen, hw = 1.5f * pen;
                            var bse = new PointF(b.X - dx * hl, b.Y - dy * hl);
                            g.DrawLine(line, a, bse);
                            g.FillPolygon(fill, new[] { b, new PointF(bse.X - dy * hw, bse.Y + dx * hw), new PointF(bse.X + dy * hw, bse.Y - dx * hw) });
                            break;
                        }
                        case PartKind.Text:
                        {
                            PointF c = at(p.A);
                            SizeF size = Symbol.TextSize(p);
                            using (var font = new Font(TextFont, Math.Max(1f, p.R * k), GraphicsUnit.Pixel))
                            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center, FormatFlags = StringFormatFlags.NoWrap | StringFormatFlags.NoClip })
                                g.DrawString(p.Text, font, fill, new RectangleF(c.X - size.Width * k / 2, c.Y - size.Height * k / 2, size.Width * k, size.Height * k), fmt);
                            break;
                        }
                    }
                }
            }
            g.Restore(state);
        }

        private static GraphicsPath ToPath(List<Figure> figures, Func<PointF, PointF> at)
        {
            var path = new GraphicsPath();
            foreach (Figure f in figures)
            {
                path.StartFigure();
                PointF from = at(f.Start);
                foreach (Segment s in f.Segments)
                {
                    PointF to = at(s.To);
                    if (s.Curve) path.AddBezier(from, at(s.C1), at(s.C2), to);
                    else path.AddLine(from, to);
                    from = to;
                }
                if (f.Closed) path.CloseFigure();
            }
            return path;
        }
    }
}
