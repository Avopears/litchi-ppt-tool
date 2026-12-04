using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace PptSelectionExport
{
    /// <summary>
    /// Makes PowerPoint draw SVG pictures properly in a PDF: lines as thin as they are, text where it is,
    /// letters spaced as the font says. Two things are done to the SVGs in the temporary copy the PDF is
    /// made from: the SVG is made to say it is larger (see <see cref="Enlarge"/>), and each text gets a
    /// finer coordinate system of its own, as follows.
    ///
    /// For a PDF, PowerPoint puts each letter of an SVG text on a whole unit of the text's own
    /// coordinate system. Plotting programs write 6 pt text as a font 6 units high (a unit being a
    /// point), so every letter lands up to half a unit, a twelfth of the font size, off its place,
    /// and words come out crowded in some places and gapped in others ("Te st"). On the slide, in
    /// PowerPoint's own SVG and in pictures the same text is right.
    ///
    /// So in the temporary copy the PDF is made from, every SVG text gets a finer coordinate system
    /// of its own: the text element is scaled down K times (a scale(1/K) after its own transform) and
    /// each length inside it up K times (font sizes, letter and word spacing, kerning, baseline shifts,
    /// x, y, dx, dy, textLength), which draws the same letters at the same places. K brings the
    /// largest font of the text to 100 units: from about 250 units PowerPoint draws the letters as
    /// outlines, and an SVG with 10000 units it does not save at all.
    ///
    /// Font sizes are followed as PowerPoint follows them (measured, on SVGs it stored as written):
    /// through style sheets (class, type, id and descendant rules), style attributes, presentation
    /// attributes and inheritance, in user units, pt, em and %; a text with no size anywhere is 12
    /// units. The "font" shorthand (matplotlib writes "font: 6px 'Arial'") PowerPoint does not read:
    /// such text it draws at the size it would have without it, and drops the shorthand when it inserts
    /// an SVG itself; so does this reading. A text whose size cannot be told for certain (a size keyword,
    /// a unit of the window or of the letter x, a style rule this reading does not follow) is left as it
    /// is, and so is a text with an outline, a gradient or pattern fill, a clip, mask or filter, a text
    /// on a path or a CSS transform, which the scaling would change.
    ///
    /// The scaling also mends the size: PowerPoint's PDF rounds the font size to whole units too (a
    /// 5.84-unit font comes out 6, and in an SVG whose unit is 10 pt a 0.6-unit, 6 pt font comes out
    /// 20 pt), where the slide shows it right.
    /// </summary>
    internal static class SvgPdfFix
    {
        /// <summary>The font size, in the text's own units, the largest font of each text is brought to.</summary>
        internal const double Target = 100;

        /// <summary>The size PowerPoint gives SVG text that has no font size anywhere.</summary>
        internal const double DefaultSize = 12;

        /// <summary>Texts whose largest font is this many units or more are left as they are (half a unit is little).</summary>
        private const double LargeEnough = Target / 1.5;

        private const string NsR = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        /// <summary>
        /// Rewrites, in the saved copy, the SVG pictures the slide shows (inside groups and shape fills too), see
        /// <see cref="ForPdf"/>. Returns how many texts were given a finer coordinate system; <paramref name="enlarged"/>
        /// counts the SVGs made larger. The copy is left as it was when this fails.
        /// </summary>
        public static int FixCopy(string pptx, int slideId, out int enlarged)
        {
            var changed = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            int texts = 0;
            enlarged = 0;
            using (var fs = new FileStream(pptx, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                ZipArchiveEntry slide = LineCaps.SlideEntry(zip, slideId);
                if (slide == null) return 0;
                XmlDocument doc = LineCaps.LoadXml(slide);
                Dictionary<string, string> rels = PictureSources.Relationships(zip, slide.FullName);
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (XmlNode node in doc.GetElementsByTagName("*"))
                {
                    var blip = node as XmlElement;
                    if (blip == null || blip.LocalName != "svgBlip") continue;
                    string part;
                    if (!rels.TryGetValue(blip.GetAttribute("embed", NsR), out part) || !seen.Add(part)) continue;
                    ZipArchiveEntry e = zip.GetEntry(part);
                    if (e == null) continue;
                    byte[] svg;
                    using (Stream s = e.Open())
                    using (var ms = new MemoryStream())
                    {
                        s.CopyTo(ms);
                        svg = ms.ToArray();
                    }
                    int n;
                    double factor;
                    byte[] fixedSvg;
                    try { fixedSvg = ForPdf(svg, out n, out factor); }
                    catch (XmlException) { continue; }                      // not XML as .NET reads it (an HTML entity...): as it is
                    if (fixedSvg == null) continue;
                    changed[part] = fixedSvg;
                    texts += n;
                    if (factor > 1) enlarged++;
                }
            }
            if (changed.Count == 0) return 0;

            string backup = pptx + ".before";
            File.Copy(pptx, backup, true);
            try
            {
                using (var fs = new FileStream(pptx, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Update))
                {
                    foreach (KeyValuePair<string, byte[]> c in changed)
                        using (Stream s = zip.GetEntry(c.Key).Open())
                        {
                            s.SetLength(0);
                            s.Write(c.Value, 0, c.Value.Length);
                        }
                }
            }
            catch
            {
                File.Copy(backup, pptx, true);
                throw;
            }
            finally { try { File.Delete(backup); } catch { } }
            return texts;
        }

        /// <summary>
        /// The SVG as the PDF wants it (UTF-8): its texts in finer coordinate systems of their own (see the class
        /// summary) and its own size made larger (see <see cref="Enlarge"/>). Null when it needs neither.
        /// <paramref name="texts"/> counts the texts changed, <paramref name="factor"/> is how much larger it is (1: not).
        /// </summary>
        public static byte[] ForPdf(byte[] svg, out int texts, out double factor)
        {
            XmlDocument doc = Load(svg);
            texts = RescaleTexts(doc);
            factor = Enlarge(doc);
            return texts == 0 && factor == 1 ? null : Save(doc);
        }

        /// <summary>
        /// The SVG with each of its texts in a finer coordinate system of its own (UTF-8), or null when no text
        /// needs it or can have it. <paramref name="texts"/> counts the texts changed.
        /// </summary>
        public static byte[] Rescale(byte[] svg, out int texts)
        {
            XmlDocument doc = Load(svg);
            texts = RescaleTexts(doc);
            return texts == 0 ? null : Save(doc);
        }

        private static XmlDocument Load(byte[] svg)
        {
            var doc = new XmlDocument { PreserveWhitespace = true, XmlResolver = null };
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Parse,                // Illustrator declares its namespaces as entities
                XmlResolver = null,
                MaxCharactersFromEntities = 10 * 1000 * 1000,
            };
            using (var ms = new MemoryStream(svg))
            using (XmlReader reader = XmlReader.Create(ms, settings))
                doc.Load(reader);
            return doc;
        }

        private static byte[] Save(XmlDocument doc)
        {
            XmlDeclaration decl = doc.FirstChild as XmlDeclaration;
            if (decl != null) decl.Encoding = "UTF-8";
            return new UTF8Encoding(false).GetBytes(doc.OuterXml);
        }

        /// <summary>Gives the texts the scaling can follow their finer coordinate systems; how many.</summary>
        private static int RescaleTexts(XmlDocument doc)
        {
            var reading = new Reading(doc);
            if (!reading.Known) return 0;
            var list = new List<XmlElement>();
            foreach (XmlNode node in doc.GetElementsByTagName("*"))
            {
                var e = node as XmlElement;
                if (e != null && IsSvg(e, "text")) list.Add(e);
            }
            var plans = new List<Plan>();
            foreach (XmlElement t in list)
            {
                Plan p = reading.PlanFor(t);
                if (p != null) plans.Add(p);
            }
            foreach (Plan p in plans) p.Apply();
            return plans.Count;
        }

        // ------------------------------------------------------------------ the SVG's own size

        /// <summary>
        /// The thinnest line PowerPoint's PDF draws, in points at the SVG's own size (its width and height): thinner
        /// ones it draws this wide (measured: 0.1 to 0.8 pt lines all 0.877 pt, at any unit; twice as wide with the
        /// picture twice as large on the slide).
        /// </summary>
        internal const double ThinnestLine = 0.877;

        /// <summary>How much larger an SVG is made at least: positions and letters become exact enough with it.</summary>
        internal const double LeastFactor = 4;

        private const double MostFactor = 20, LargestSide = 16384;

        /// <summary>
        /// Makes the SVG say it is larger (its width and height, its viewBox kept or made from them) and returns how
        /// much (1: left as it is). The picture keeps its size on the slide: its frame decides that.
        ///
        /// PowerPoint draws an SVG into a PDF at the SVG's own size and rounds what it draws to that: lines thinner
        /// than <see cref="ThinnestLine"/> come out that wide (0.5 pt axes nearly twice as thick), text lands up to a
        /// couple of points off, letters a little off. Made 4 times larger the same SVG comes out right; more when it
        /// has lines thinner than 0.22 pt (as much larger as its thinnest line needs, up to 20 times and 16384 pixels a
        /// side). Lines then wider than about 7 pt at that size (1.75 pt at 4 times) PowerPoint draws as filled
        /// outlines, which look the same. An SVG without a width and height in absolute units is left as it is.
        /// </summary>
        private static double Enlarge(XmlDocument doc)
        {
            XmlElement root = doc.DocumentElement;
            if (root == null || !IsSvg(root, "svg")) return 1;
            Len w, h;
            if (Parse(root.GetAttribute("width"), out w) != Kind.Absolute || Parse(root.GetAttribute("height"), out h) != Kind.Absolute) return 1;
            if (w.Px <= 0 || h.Px <= 0) return 1;
            double[] box = ViewBox(root.GetAttribute("viewBox"));
            double unitPt = (box == null ? 1 : w.Px / box[2]) * 0.75;           // a user unit at the SVG's own size

            double thinnest = Thinnest(doc) * unitPt;
            double f = Math.Max(LeastFactor, 1.1 * ThinnestLine / thinnest);
            f = Math.Min(Math.Min(f, MostFactor), LargestSide / Math.Max(w.Px, h.Px));
            if (f < 1.5) return 1;

            if (box == null) root.SetAttribute("viewBox", "0 0 " + Num(w.Px) + " " + Num(h.Px));
            root.SetAttribute("width", new Len(w.V * f, w.Unit).Text);
            root.SetAttribute("height", new Len(h.V * f, h.Unit).Text);
            return f;
        }

        private static double[] ViewBox(string s)
        {
            string[] parts = (s ?? "").Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length != 4) return null;
            var v = new double[4];
            for (int i = 0; i < 4; i++)
                if (!double.TryParse(parts[i], NumberStyles.Float, CultureInfo.InvariantCulture, out v[i])) return null;
            return v[2] > 0 && v[3] > 0 ? v : null;
        }

        private static readonly Regex StrokeWidthRx = new Regex(@"stroke-width\s*:\s*([^;}""']+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        /// <summary>
        /// The thinnest line width the SVG sets anywhere (attributes, style attributes, style sheets), in user units;
        /// 1, the default, when it sets none. Transforms are not followed: a guess, which only decides how much larger.
        /// </summary>
        private static double Thinnest(XmlDocument doc)
        {
            double thinnest = double.MaxValue;
            Action<string> take = v =>
            {
                Len len;
                if (Parse(v, out len) == Kind.Absolute && len.Px > 0) thinnest = Math.Min(thinnest, len.Px);
            };
            foreach (XmlNode node in doc.GetElementsByTagName("*"))
            {
                var e = node as XmlElement;
                if (e == null) continue;
                if (e.HasAttribute("stroke-width")) take(e.GetAttribute("stroke-width"));
                string style = e.GetAttribute("style");
                if (style.IndexOf("stroke-width", StringComparison.OrdinalIgnoreCase) >= 0)
                    foreach (Decl d in ParseDecls(style)) if (d.Prop == "stroke-width") take(d.Value);
                if (IsSvg(e, "style"))
                    foreach (Match m in StrokeWidthRx.Matches(e.InnerText)) take(Regex.Replace(m.Groups[1].Value, @"!\s*important", "").Trim());
            }
            return thinnest == double.MaxValue ? 1 : thinnest;
        }

        private static bool IsSvg(XmlElement e, string name)
        {
            return e.LocalName == name && (e.NamespaceURI == "http://www.w3.org/2000/svg" || e.NamespaceURI.Length == 0);
        }

        // ------------------------------------------------------------------ lengths

        /// <summary>A length as written: a number and its unit ("" for user units).</summary>
        private struct Len
        {
            public double V;
            public string Unit;
            public Len(double v, string unit) { V = v; Unit = unit; }

            public double Px
            {
                get
                {
                    switch (Unit)
                    {
                        case "pt": return V * 4 / 3;
                        case "pc": return V * 16;
                        case "mm": return V * 96 / 25.4;
                        case "cm": return V * 96 / 2.54;
                        case "in": return V * 96;
                        case "q": return V * 96 / 101.6;
                        default: return V;
                    }
                }
            }

            public string Text { get { return Num(V) + Unit; } }
        }

        private static readonly Regex LengthRx = new Regex(@"^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)([a-zA-Z%]*)$", RegexOptions.CultureInvariant);

        /// <summary>What kind of length a value is.</summary>
        private enum Kind { Absolute, Relative, Unknown }

        /// <summary>Absolute (user units, px, pt, pc, mm, cm, in, q), relative (em, % as a factor) or unknown (anything else).</summary>
        private static Kind Parse(string value, out Len len)
        {
            len = new Len();
            Match m = LengthRx.Match(value == null ? "" : value.Trim());
            double v;
            if (!m.Success || !double.TryParse(m.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return Kind.Unknown;
            string unit = m.Groups[2].Value.ToLowerInvariant();
            switch (unit)
            {
                case "": case "px": case "pt": case "pc": case "mm": case "cm": case "in": case "q":
                    len = new Len(v, unit);
                    return Kind.Absolute;
                case "em": len = new Len(v, ""); return Kind.Relative;
                case "%": len = new Len(v / 100, ""); return Kind.Relative;
                default: return Kind.Unknown;
            }
        }

        private static string Num(double v)
        {
            return v.ToString("0.#######", CultureInfo.InvariantCulture);
        }

        // ------------------------------------------------------------------ styles

        private sealed class Decl
        {
            public string Prop, Value;
            public bool Important;
        }

        /// <summary>"a: b; c: d !important" -> declarations, in order (semicolons inside quotes or brackets kept).</summary>
        private static List<Decl> ParseDecls(string text)
        {
            var list = new List<Decl>();
            if (string.IsNullOrEmpty(text)) return list;
            var parts = new List<string>();
            var sb = new StringBuilder();
            char quote = '\0';
            int depth = 0;
            foreach (char c in text)
            {
                if (quote != '\0') { if (c == quote) quote = '\0'; }
                else if (c == '"' || c == '\'') quote = c;
                else if (c == '(') depth++;
                else if (c == ')') depth = Math.Max(0, depth - 1);
                else if (c == ';' && depth == 0) { parts.Add(sb.ToString()); sb.Clear(); continue; }
                sb.Append(c);
            }
            parts.Add(sb.ToString());
            foreach (string part in parts)
            {
                int colon = part.IndexOf(':');
                if (colon <= 0) continue;
                string prop = part.Substring(0, colon).Trim().ToLowerInvariant();
                string value = part.Substring(colon + 1).Trim();
                bool important = false;
                Match imp = Regex.Match(value, @"!\s*important\s*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
                if (imp.Success) { important = true; value = value.Substring(0, imp.Index).Trim(); }
                if (prop.Length > 0) list.Add(new Decl { Prop = prop, Value = value, Important = important });
            }
            return list;
        }

        private static string Serialize(List<Decl> decls)
        {
            var sb = new StringBuilder();
            foreach (Decl d in decls)
            {
                if (sb.Length > 0) sb.Append(';');
                sb.Append(d.Prop).Append(':').Append(d.Value);
                if (d.Important) sb.Append(" !important");
            }
            return sb.ToString();
        }

        /// <summary>
        /// Properties the scaling has to know about: a style rule that sets one and cannot be followed leaves the SVG
        /// alone. Not the "font" shorthand: PowerPoint does not read it (see the class summary).
        /// </summary>
        private static readonly HashSet<string> Relevant = new HashSet<string>(StringComparer.Ordinal)
        {
            "font-size", "letter-spacing", "word-spacing", "kerning", "baseline-shift",
            "stroke", "fill", "clip-path", "mask", "filter", "transform",
        };

        // ------------------------------------------------------------------ selectors

        private sealed class Part
        {
            public string Type;                 // null or "*" = any
            public List<string> Classes = new List<string>();
            public string Id;
            public bool Child;                  // ">" before this part (to the one on its left)
        }

        private sealed class Rule
        {
            public List<Part> Selector;
            public int Specificity, Order;
            public List<Decl> Decls;
        }

        private static readonly Regex CompoundRx = new Regex(@"^(\*|[A-Za-z_][\w-]*)?((?:[.#][A-Za-z_-][\w-]*)*)$", RegexOptions.CultureInvariant);

        /// <summary>Type, class, id, universal, descendant and child selectors; null for anything else.</summary>
        private static List<Part> ParseSelector(string text, out int specificity)
        {
            specificity = 0;
            string s = Regex.Replace(text.Trim(), @"\s*>\s*", " > ");
            if (s.Length == 0) return null;
            var parts = new List<Part>();
            bool child = false;
            foreach (string tok in s.Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (tok == ">") { if (parts.Count == 0 || child) return null; child = true; continue; }
                Match m = CompoundRx.Match(tok);
                if (!m.Success) return null;
                var p = new Part { Child = child };
                child = false;
                if (m.Groups[1].Success && m.Groups[1].Value != "*") { p.Type = m.Groups[1].Value; specificity += 1; }
                foreach (Match x in Regex.Matches(m.Groups[2].Value, @"([.#])([A-Za-z_-][\w-]*)"))
                {
                    if (x.Groups[1].Value == ".") { p.Classes.Add(x.Groups[2].Value); specificity += 100; }
                    else { if (p.Id != null) return null; p.Id = x.Groups[2].Value; specificity += 10000; }
                }
                parts.Add(p);
            }
            return child || parts.Count == 0 ? null : parts;
        }

        private static bool MatchesPart(XmlElement e, Part p)
        {
            if (p.Type != null && p.Type != e.LocalName) return false;
            if (p.Id != null && e.GetAttribute("id") != p.Id) return false;
            if (p.Classes.Count > 0)
            {
                string[] have = e.GetAttribute("class").Split(new[] { ' ', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string c in p.Classes) if (Array.IndexOf(have, c) < 0) return false;
            }
            return true;
        }

        private static bool MatchesFrom(XmlElement e, List<Part> sel, int i)
        {
            if (!MatchesPart(e, sel[i])) return false;
            if (i == 0) return true;
            XmlElement up = e.ParentNode as XmlElement;
            if (sel[i].Child) return up != null && MatchesFrom(up, sel, i - 1);
            for (; up != null; up = up.ParentNode as XmlElement)
                if (MatchesFrom(up, sel, i - 1)) return true;
            return false;
        }

        // ------------------------------------------------------------------ the cascade

        /// <summary>Where an element's value of a property comes from.</summary>
        private enum Source { None, Attribute, Rule, Inline }

        private sealed class Reading
        {
            private readonly List<Rule> rules = new List<Rule>();
            public readonly bool Known = true;

            public Reading(XmlDocument doc)
            {
                var css = new StringBuilder();
                foreach (XmlNode node in doc.GetElementsByTagName("*"))
                {
                    var e = node as XmlElement;
                    if (e == null || !IsSvg(e, "style")) continue;
                    string type = e.GetAttribute("type");
                    if (type.Length > 0 && !type.Trim().Equals("text/css", StringComparison.OrdinalIgnoreCase)) continue;
                    css.Append(e.InnerText).Append('\n');
                }
                Known = ParseSheet(Regex.Replace(css.ToString(), @"/\*.*?\*/", " ", RegexOptions.Singleline));
            }

            private bool ParseSheet(string css)
            {
                int i = 0, order = 0;
                while (i < css.Length)
                {
                    int open = css.IndexOf('{', i);
                    if (open < 0) return true;
                    int close = open, depth = 0;
                    for (; close < css.Length; close++)
                    {
                        if (css[close] == '{') depth++;
                        else if (css[close] == '}' && --depth == 0) break;
                    }
                    if (close >= css.Length) return false;
                    string prelude = css.Substring(i, open - i);
                    int semi = prelude.LastIndexOf(';');                        // "@import ...;" or "@charset ...;" before a rule
                    if (semi >= 0) prelude = prelude.Substring(semi + 1);
                    prelude = prelude.Trim();
                    string body = css.Substring(open + 1, close - open - 1);
                    i = close + 1;

                    if (prelude.StartsWith("@", StringComparison.Ordinal))
                    {
                        if (prelude.StartsWith("@font-face", StringComparison.OrdinalIgnoreCase)) continue;
                        if (Touches(body)) return false;                       // @media and the like, setting what matters here
                        continue;
                    }
                    List<Decl> decls = ParseDecls(body);
                    bool relevant = false;
                    foreach (Decl d in decls)
                    {
                        if (!Relevant.Contains(d.Prop)) continue;
                        relevant = true;
                        if (d.Important) return false;
                    }
                    if (!relevant) continue;
                    foreach (string one in prelude.Split(','))
                    {
                        int spec;
                        List<Part> sel = ParseSelector(one, out spec);
                        if (sel == null) return false;
                        rules.Add(new Rule { Selector = sel, Specificity = spec, Order = order++, Decls = decls });
                    }
                }
                return true;
            }

            private static bool Touches(string body)
            {
                foreach (string p in Relevant)
                    if (Regex.IsMatch(body, @"(^|[;{\s])" + Regex.Escape(p) + @"\s*:", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) return true;
                return false;
            }

            /// <summary>
            /// The value an element itself sets for a property, and where: its style attribute, then the style
            /// rules by specificity and order, then its attribute.
            /// </summary>
            public string Specified(XmlElement e, string prop, out Source source)
            {
                source = Source.None;
                string value = null;
                foreach (Decl d in ParseDecls(e.GetAttribute("style")))
                    if (d.Prop == prop) { value = d.Value; source = Source.Inline; }
                if (value != null) return value;

                Rule best = null;
                string bestValue = null;
                foreach (Rule r in rules)
                {
                    string v = null;
                    foreach (Decl d in r.Decls) if (d.Prop == prop) v = d.Value;
                    if (v == null || !MatchesFrom(e, r.Selector, r.Selector.Count - 1)) continue;
                    if (best == null || r.Specificity > best.Specificity || (r.Specificity == best.Specificity && r.Order > best.Order)) { best = r; bestValue = v; }
                }
                if (best != null) { source = Source.Rule; return bestValue; }

                if (e.HasAttribute(prop)) { source = Source.Attribute; return e.GetAttribute(prop).Trim(); }
                return null;
            }

            private readonly Dictionary<XmlElement, Len?> sizes = new Dictionary<XmlElement, Len?>();

            /// <summary>The element's font size as an absolute length (in the unit it was given in), or null when it cannot be told.</summary>
            public Len? FontSize(XmlElement e)
            {
                Len? known;
                if (sizes.TryGetValue(e, out known)) return known;
                XmlElement up = e.ParentNode as XmlElement;
                Source src;
                string v = Specified(e, "font-size", out src);
                Len? result;
                if (v == null || v == "inherit") result = up == null ? new Len(DefaultSize, "") : FontSize(up);
                else
                {
                    Len len;
                    Kind k = Parse(v, out len);
                    if (k == Kind.Absolute) result = len;
                    else if (k == Kind.Relative)
                    {
                        Len? p = up == null ? new Len(DefaultSize, "") : FontSize(up);
                        result = p.HasValue ? new Len(p.Value.V * len.V, p.Value.Unit) : (Len?)null;
                    }
                    else result = null;
                }
                sizes[e] = result;
                return result;
            }

            /// <summary>
            /// An inherited spacing (letter-spacing, word-spacing, kerning) as an absolute length: zero for
            /// "normal" or "auto", null when it cannot be told.
            /// </summary>
            public Len? Spacing(XmlElement e, string prop)
            {
                Source src;
                string v = Specified(e, prop, out src);
                XmlElement up = e.ParentNode as XmlElement;
                if (v == null || v == "inherit") return up == null ? new Len(0, "") : Spacing(up, prop);
                string low = v.ToLowerInvariant();
                if (low == "normal" || low == "auto" || low == "initial") return new Len(0, "");
                Len len;
                Kind k = Parse(v, out len);
                if (k == Kind.Absolute) return len;
                if (k == Kind.Relative && v.Trim().EndsWith("em", StringComparison.OrdinalIgnoreCase))
                {
                    Len? f = FontSize(e);
                    return f.HasValue ? new Len(f.Value.V * len.V, f.Value.Unit) : (Len?)null;
                }
                return null;
            }

            /// <summary>An inherited paint (fill, stroke): the value in force, or the default when none is set.</summary>
            public string Paint(XmlElement e, string prop, string initial)
            {
                for (XmlElement x = e; x != null; x = x.ParentNode as XmlElement)
                {
                    Source src;
                    string v = Specified(x, prop, out src);
                    if (v != null && v != "inherit") return v;
                }
                return initial;
            }

            // ---------------------------------------------------------- one text

            /// <summary>What to change in one text, or null when it is to be left as it is.</summary>
            public Plan PlanFor(XmlElement text)
            {
                var all = new List<XmlElement> { text };
                foreach (XmlNode n in text.GetElementsByTagName("*")) if (n is XmlElement) all.Add((XmlElement)n);

                double largest = 0;
                foreach (XmlElement e in all)
                {
                    string name = e.LocalName;
                    if (name == "textPath" || name == "tref" || name == "altGlyph" || name == "glyphRef") return null;
                    Source src;
                    foreach (string p in new[] { "clip-path", "mask", "filter" })
                    {
                        string v = Specified(e, p, out src);
                        if (v != null && v.Trim() != "none") return null;
                    }
                    string css = Specified(e, "transform", out src);
                    if (css != null && (src != Source.Attribute || e != text)) return null;     // a CSS transform would come after ours; one inside is in the text's units
                    string stroke = Paint(e, "stroke", "none").Trim();
                    if (stroke != "none" && stroke != "transparent") return null;
                    if (Paint(e, "fill", "black").IndexOf("url(", StringComparison.OrdinalIgnoreCase) >= 0) return null;
                    Len? f = FontSize(e);
                    if (!f.HasValue || f.Value.V <= 0) return null;
                    largest = Math.Max(largest, f.Value.Px);
                    foreach (string a in new[] { "x", "y", "dx", "dy", "textLength" })
                        if (e.HasAttribute(a) && !ScalableList(e.GetAttribute(a))) return null;
                }
                if (largest >= LargeEnough) return null;
                double k = Target / largest;

                var plan = new Plan { Text = text, K = k };
                // the text's own font size and spacings, as they are in force there, made explicit
                Len size = FontSize(text).Value;
                plan.Set(text, "font-size", new Len(size.V * k, size.Unit).Text);
                foreach (string p in new[] { "letter-spacing", "word-spacing", "kerning" })
                {
                    Source src;
                    string own = Specified(text, p, out src);
                    Len dummy;
                    if (own != null && Parse(own, out dummy) == Kind.Relative) continue;      // em of its own font: scales with it
                    Len? s = Spacing(text, p);
                    if (!s.HasValue) return null;
                    if (s.Value.V != 0) plan.Set(text, p, new Len(s.Value.V * k, s.Value.Unit).Text);
                }
                // inside it, what is set there in absolute units; relative ones follow the text's
                for (int i = 0; i < all.Count; i++)
                {
                    XmlElement e = all[i];
                    foreach (string p in new[] { "font-size", "letter-spacing", "word-spacing", "kerning", "baseline-shift" })
                    {
                        if (i == 0 && p != "baseline-shift") continue;
                        Source src;
                        string own = Specified(e, p, out src);
                        if (own == null) continue;
                        Len len;
                        Kind kind = Parse(own, out len);
                        if (kind == Kind.Absolute) { if (len.V != 0) plan.Set(e, p, new Len(len.V * k, len.Unit).Text); }
                        else if (kind == Kind.Unknown)
                        {
                            string low = own.Trim().ToLowerInvariant();
                            bool harmless = low == "inherit" || low == "normal" || low == "auto" || low == "baseline" || low == "sub" || low == "super";
                            if (!harmless) return null;
                        }
                    }
                    foreach (string a in new[] { "x", "y", "dx", "dy", "textLength" })
                        if (e.HasAttribute(a)) plan.Attrs.Add(new KeyValuePair<XmlElement, string>(e, a));
                }
                return plan;
            }
        }

        /// <summary>A list of lengths the scaling can follow: no percentages (of the window) or units of the letter x.</summary>
        private static bool ScalableList(string value)
        {
            foreach (string t in value.Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                Len len;
                Kind k = Parse(t, out len);
                if (k == Kind.Unknown || t.EndsWith("%", StringComparison.Ordinal)) return false;
            }
            return true;
        }

        private static string ScaleList(string value, double k)
        {
            var sb = new StringBuilder();
            foreach (string t in value.Split(new[] { ' ', ',', '\t', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                if (sb.Length > 0) sb.Append(' ');
                Len len;
                sb.Append(Parse(t, out len) == Kind.Absolute ? new Len(len.V * k, len.Unit).Text : t);      // em: of the font, which scales
            }
            return sb.ToString();
        }

        /// <summary>The changes to one text, made only once the whole text is known to be one the scaling can follow.</summary>
        private sealed class Plan
        {
            public XmlElement Text;
            public double K;
            public readonly List<KeyValuePair<XmlElement, string>> Attrs = new List<KeyValuePair<XmlElement, string>>();
            private readonly List<Tuple<XmlElement, string, string>> props = new List<Tuple<XmlElement, string, string>>();

            public void Set(XmlElement e, string prop, string value) { props.Add(Tuple.Create(e, prop, value)); }

            public void Apply()
            {
                foreach (Tuple<XmlElement, string, string> p in props) Write(p.Item1, p.Item2, p.Item3);
                foreach (KeyValuePair<XmlElement, string> a in Attrs) a.Key.SetAttribute(a.Value, ScaleList(a.Key.GetAttribute(a.Value), K));
                string t = Text.GetAttribute("transform").Trim();
                Text.SetAttribute("transform", (t.Length > 0 ? t + " " : "") + "scale(" + (1 / K).ToString("0.############", CultureInfo.InvariantCulture) + ")");
            }

            /// <summary>
            /// The property set on the element itself, overriding whatever set it before: the attribute rewritten,
            /// the style attribute's declarations of it taken out and the value put last there, where it wins over
            /// style rules.
            /// </summary>
            private static void Write(XmlElement e, string prop, string value)
            {
                if (e.HasAttribute(prop)) e.SetAttribute(prop, value);
                List<Decl> decls = ParseDecls(e.GetAttribute("style"));
                bool important = false;
                for (int i = decls.Count - 1; i >= 0; i--)
                    if (decls[i].Prop == prop) { important |= decls[i].Important; decls.RemoveAt(i); }
                decls.Add(new Decl { Prop = prop, Value = value, Important = important });
                e.SetAttribute("style", Serialize(decls));
            }
        }
    }
}
