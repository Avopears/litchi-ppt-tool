using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.IO;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// "Presentation Fonts": one Latin font and one Chinese font for the text of a presentation, or of
    /// some of its slides (a report's title and closing slides often have fonts of their own).
    /// For all of the slides the theme's heading and body fonts become them, so that text which takes
    /// its font from the theme (PowerPoint's "+Body", "+中文正文"...) follows, new text included; text
    /// given a font of its own, on the slides, their notes, the masters and the layouts, in groups,
    /// tables and SmartArt, is given these instead. For some of the slides the theme and the masters
    /// stay (the theme is every slide's), and all the text on those slides and their notes is given
    /// these fonts. Symbol fonts (bullets, Wingdings) and maths fonts stay, or their characters would
    /// turn into letters. Charts keep their own fonts.
    /// </summary>
    internal static class GlobalFonts
    {
        /// <summary>
        /// The theme's body fonts of the presentation's first master: what the window shows at first. The
        /// Chinese one is the font for script Hans when the theme has one (PowerPoint's Chinese themes leave
        /// their East Asian font empty and name it there), else the East Asian font.
        /// </summary>
        public static void Current(PowerPoint.Presentation pres, out string latin, out string eastAsian)
        {
            latin = eastAsian = "";
            Office.ThemeFontScheme scheme;
            try
            {
                scheme = pres.SlideMaster.Theme.ThemeFontScheme;
                Office.ThemeFonts body = scheme.MinorFont;
                latin = body.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name ?? "";
                eastAsian = body.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name ?? "";
            }
            catch (COMException) { return; }
            string file = Path.Combine(Path.GetTempPath(), "Litchi-fonts-" + Guid.NewGuid().ToString("N") + ".xml");
            try
            {
                scheme.Save(file);
                Match minor = Regex.Match(File.ReadAllText(file), "<a:minorFont>.*?</a:minorFont>", RegexOptions.Singleline);
                Match hans = Regex.Match(minor.Value, "<a:font script=\"Hans\" typeface=\"([^\"]+)\"");
                if (hans.Success) eastAsian = Unescape(hans.Groups[1].Value);
            }
            catch (Exception) { }           // the East Asian font then
            finally
            {
                try { File.Delete(file); } catch (Exception) { }
            }
        }

        private static string Unescape(string xml)
        {
            return xml.Replace("&lt;", "<").Replace("&gt;", ">").Replace("&quot;", "\"").Replace("&apos;", "'").Replace("&amp;", "&");
        }

        /// <summary>
        /// The fonts that are never replaced: symbol fonts (from the installed fonts, and the usual
        /// ones in case they are not installed) and maths fonts.
        /// </summary>
        public static Func<string, bool> KeepFor(IEnumerable<TypefaceName> installed)
        {
            var keep = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings", "Marlett", "MT Extra", "Segoe MDL2 Assets", "Segoe Fluent Icons",
            };
            if (installed != null)
                foreach (TypefaceName face in installed)
                    if (face.Symbol)
                    {
                        keep.Add(face.Name);
                        if (face.AlternateName.Length > 0) keep.Add(face.AlternateName);
                    }
            return name => keep.Contains(name) || name.IndexOf("Math", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        /// <summary>Whether slides <paramref name="first"/> to <paramref name="last"/> are all of the presentation's.</summary>
        public static bool AllSlides(int count, int first, int last) { return count == 0 || (first <= 1 && last >= count); }

        /// <summary>
        /// Gives slides <paramref name="first"/> to <paramref name="last"/> (from 1) these fonts, as one
        /// undo step; all of the slides take the theme, masters and layouts along. An empty name leaves
        /// that kind of font as it is. Returns how many pieces of text were given a font of their own.
        /// </summary>
        public static int Apply(PowerPoint.Presentation pres, string latin, string eastAsian, int first, int last, Func<string, bool> keep, Action startUndo)
        {
            latin = (latin ?? "").Trim();
            eastAsian = (eastAsian ?? "").Trim();
            if (latin.Length == 0 && eastAsian.Length == 0) return 0;
            int count = pres.Slides.Count;
            first = Math.Max(1, first);
            last = Math.Min(count, last);
            bool all = AllSlides(count, first, last);
            if (!all && first > last) return 0;
            if (keep == null) keep = KeepFor(null);
            if (startUndo != null) startUndo();

            // the theme first, headings and body, of every master: the object model reads text in the theme's fonts
            // as the fonts they stand for, so that text then reads as the new fonts and is left following the theme
            if (all)
                foreach (PowerPoint.Design design in pres.Designs) SetTheme(design, latin, eastAsian);

            // the text: first found, then changed, as changing may merge runs
            var texts = new List<Office.TextRange2>();
            for (int i = first; i <= last; i++)
            {
                PowerPoint.Slide slide = pres.Slides[i];
                Collect(slide.Shapes, texts);
                bool notes = false;
                try { notes = slide.HasNotesPage == Office.MsoTriState.msoTrue; } catch (COMException) { }
                if (notes) Collect(slide.NotesPage.Shapes, texts);     // only when there is one: asking for it would make one
            }
            if (all)
                foreach (PowerPoint.Design design in pres.Designs)
                {
                    PowerPoint.Master master = design.SlideMaster;
                    Collect(master.Shapes, texts);
                    foreach (PowerPoint.CustomLayout layout in master.CustomLayouts) Collect(layout.Shapes, texts);
                }
            var pieces = new List<Office.TextRange2>();
            foreach (Office.TextRange2 text in texts) Pieces(text, pieces);
            int changed = 0;
            foreach (Office.TextRange2 piece in pieces)
            {
                Office.Font2 font = piece.Font;
                bool any = false;
                if (latin.Length > 0 && Other(font.NameAscii, latin, keep, all)) { font.NameAscii = latin; any = true; }
                if (eastAsian.Length > 0 && Other(font.NameFarEast, eastAsian, keep, all)) { font.NameFarEast = eastAsian; any = true; }
                if (any) changed++;
            }
            return changed;
        }

        /// <summary>
        /// The theme's heading and body fonts. Chinese text that follows the theme takes the font the theme
        /// gives its script ("Hans", "Hant"), whatever its East Asian font says (measured: PowerPoint's own
        /// Chinese themes leave that one empty, and setting it through the object model changed nothing that
        /// was drawn); the object model reaches only the latter. So the font scheme goes out to a file, has its
        /// Latin, East Asian and Chinese fonts replaced, and comes back: one undo step with the rest. Should
        /// that fail, the object model sets what it can.
        /// </summary>
        internal static void SetTheme(PowerPoint.Design design, string latin, string eastAsian)
        {
            Office.ThemeFontScheme scheme = design.SlideMaster.Theme.ThemeFontScheme;
            string file = Path.Combine(Path.GetTempPath(), "Litchi-fonts-" + Guid.NewGuid().ToString("N") + ".xml");
            try
            {
                scheme.Save(file);
                string xml = File.ReadAllText(file);
                if (latin.Length > 0) xml = Element(xml, "<a:latin\\b[^>]*/>", "<a:latin typeface=\"" + SecurityElement.Escape(latin) + "\"/>");
                if (eastAsian.Length > 0)
                {
                    string face = SecurityElement.Escape(eastAsian);
                    xml = Element(xml, "<a:ea\\b[^>]*/>", "<a:ea typeface=\"" + face + "\"/>");
                    foreach (string script in new[] { "Hans", "Hant" })
                        xml = Element(xml, "<a:font script=\"" + script + "\"[^>]*/>", "<a:font script=\"" + script + "\" typeface=\"" + face + "\"/>");
                }
                File.WriteAllText(file, xml, new UTF8Encoding(false));
                scheme.Load(file);
                return;
            }
            catch (Exception) { }           // a file that could not be written or read back: the object model's own way
            finally
            {
                try { File.Delete(file); } catch (Exception) { }
            }
            foreach (Office.ThemeFonts fonts in new[] { scheme.MajorFont, scheme.MinorFont })
            {
                if (latin.Length > 0) fonts.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name = latin;
                if (eastAsian.Length > 0) fonts.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name = eastAsian;
            }
        }

        /// <summary>Every element matching <paramref name="pattern"/> replaced by <paramref name="element"/> (no $ substitutions in it).</summary>
        private static string Element(string xml, string pattern, string element)
        {
            return Regex.Replace(xml, pattern, delegate { return element; });
        }

        /// <summary>
        /// A font to replace: another than the new one and not one to keep. With the theme changed, text in
        /// the theme's fonts reads as the new one by now and keeps following the theme; a theme font read as
        /// such ("+mn-lt") follows it too then, and without the theme changed is replaced like any other.
        /// </summary>
        private static bool Other(string name, string replacement, Func<string, bool> keep, bool themeChanged)
        {
            if (string.IsNullOrEmpty(name) || name[0] == '+') return !themeChanged;
            return !string.Equals(name, replacement, StringComparison.OrdinalIgnoreCase) && !keep(name);
        }

        /// <summary>The text of every shape, in groups (nested ones too), tables and SmartArt; charts are left alone.</summary>
        private static void Collect(PowerPoint.Shapes shapes, List<Office.TextRange2> texts)
        {
            int n = shapes.Count;
            for (int i = 1; i <= n; i++)
            {
                PowerPoint.Shape shape = shapes[i];
                bool group = false;
                try { group = shape.Type == Office.MsoShapeType.msoGroup; } catch (COMException) { }
                if (group)
                {
                    PowerPoint.GroupShapes items = shape.GroupItems;      // already flat: nested groups are expanded
                    for (int j = 1; j <= items.Count; j++) Leaf(items[j], texts);
                }
                else Leaf(shape, texts);
            }
        }

        private static void Leaf(PowerPoint.Shape shape, List<Office.TextRange2> texts)
        {
            try
            {
                if (shape.HasChart == Office.MsoTriState.msoTrue) return;
                if (shape.HasSmartArt == Office.MsoTriState.msoTrue)
                {
                    Office.SmartArtNodes nodes = shape.SmartArt.AllNodes;
                    for (int i = 1; i <= nodes.Count; i++) texts.Add(nodes[i].TextFrame2.TextRange);
                    return;
                }
                if (shape.HasTable == Office.MsoTriState.msoTrue)
                {
                    PowerPoint.Table table = shape.Table;
                    for (int row = 1; row <= table.Rows.Count; row++)
                        for (int column = 1; column <= table.Columns.Count; column++)
                            texts.Add(table.Cell(row, column).Shape.TextFrame2.TextRange);
                    return;
                }
                if (shape.HasTextFrame == Office.MsoTriState.msoTrue) texts.Add(shape.TextFrame2.TextRange);
            }
            catch (COMException) { }        // a shape the object model cannot reach into: the theme still applies to it
        }

        /// <summary>The runs of a text, as ranges of characters (which stay put when neighbouring runs merge).</summary>
        private static void Pieces(Office.TextRange2 text, List<Office.TextRange2> pieces)
        {
            try
            {
                int length = text.Length;
                if (length == 0) return;
                int count = text.get_Runs(-1, -1).Count;
                if (count <= 1) { pieces.Add(text); return; }
                int first = text.Start;
                for (int i = 1; i <= count; i++)
                {
                    Office.TextRange2 run = text.get_Runs(i, 1);
                    int start = Math.Max(first, run.Start), end = Math.Min(first + length, run.Start + run.Length);
                    if (end > start) pieces.Add(text.get_Characters(start - first + 1, end - start));
                }
            }
            catch (COMException) { }
        }
    }

    /// <summary>
    /// The "Presentation Fonts" window: a Latin font, a Chinese font, and from which slide to which
    /// (at first all of them, as many as the presentation has when the window opens). The font fields
    /// are plain text fields (Chinese typed through an input method goes in as it should) with a list
    /// under them that follows what is typed. Only the OK button applies: Enter in a field takes the
    /// font picked in its list, or moves on to the next field.
    /// </summary>
    internal sealed class GlobalFontForm : LitchiForm
    {
        private const int W = 420, H = 380, Field = 34, Number = 76, Between = 40;
        private const int LatinTop = 84, AsianTop = 160, RangeTop = 236, HintTop = 288;

        private readonly FieldBox _latin = new FieldBox(), _asian = new FieldBox();
        private readonly FontChooser _latinList, _asianList;
        private readonly FieldBox _from = new FieldBox(), _to = new FieldBox();
        private readonly FlatButton _ok = new FlatButton(), _cancel = new FlatButton();
        private readonly int _count;
        private Font _labelFont, _fieldFont, _smallFont;
        private bool _invalid;

        public GlobalFontForm(TypefaceName[] installed, string latin, string eastAsian, int slideCount, IWin32Window owner)
            : base(Strings.T("globalfont.title"), owner)
        {
            var all = new List<TypefaceName>();
            var asian = new List<TypefaceName>();
            if (installed != null)
                foreach (TypefaceName face in installed)
                {
                    if (face.Symbol) continue;
                    all.Add(face);
                    if (face.EastAsian) asian.Add(face);
                }
            _latin.Box.AccessibleName = Strings.T("globalfont.latin");
            _asian.Box.AccessibleName = Strings.T("globalfont.asian");
            _latinList = new FontChooser(_latin, all.ToArray(), this);
            _asianList = new FontChooser(_asian, (asian.Count > 0 ? asian : all).ToArray(), this);
            _latinList.Text = latin ?? "";
            _asianList.Text = eastAsian ?? "";

            _count = Math.Max(0, slideCount);
            Last = _count;
            First = Math.Min(1, _count);
            _from.Box.Text = First.ToString(CultureInfo.InvariantCulture);
            _to.Box.Text = Last.ToString(CultureInfo.InvariantCulture);
            _from.Box.AccessibleName = Strings.T("globalfont.first");
            _to.Box.AccessibleName = Strings.T("globalfont.last");
            foreach (FieldBox field in new[] { _from, _to })
            {
                FieldBox f = field;
                f.Box.MaxLength = 5;
                f.Box.TextChanged += delegate { _invalid = false; Invalidate(); };       // the line under the fields says what will change
                f.Box.KeyDown += delegate(object sender, KeyEventArgs e) { Step(f, e); };
                f.Enabled = _count > 0;
            }

            _ok.Primary = true;
            _ok.Text = Strings.T("picker.ok");
            _ok.Click += delegate { Accept(); };
            _cancel.Text = Strings.T("picker.cancel");
            _cancel.Click += delegate { DialogResult = DialogResult.Cancel; };
            Controls.AddRange(new Control[] { _latin, _asian, _from, _to, _ok, _cancel });       // Tab: the fields, then OK
        }

        /// <summary>The Latin font chosen; empty leaves it.</summary>
        public string Latin { get { return _latin.Box.Text.Trim(); } }

        /// <summary>The Chinese font chosen; empty leaves it.</summary>
        public string EastAsian { get { return _asian.Box.Text.Trim(); } }

        /// <summary>The slides chosen, from 1, once the window has been closed with OK.</summary>
        public int First { get; private set; }
        public int Last { get; private set; }

        // ------------------------------------------------------------ for the tests: what the user would do

        internal void Choose(string latin, string eastAsian) { _latinList.Text = latin; _asianList.Text = eastAsian; }
        internal void ChooseSlides(string from, string to) { _from.Box.Text = from; _to.Box.Text = to; }
        internal void FocusField(int which) { new[] { _latin.Box, _asian.Box, _from.Box, _to.Box, (Control)_ok }[which].Focus(); }
        internal void TypeInto(bool latin, string text) { (latin ? _latin : _asian).Box.Text = text; }
        internal void Press(Keys key) { OnKeyDown(new KeyEventArgs(key)); }
        internal bool ListOpen(bool latin) { return (latin ? _latinList : _asianList).Open; }
        internal string[] Suggestions(bool latin, string query) { return (latin ? _latinList : _asianList).Matches(query); }

        // ------------------------------------------------------------ the slides

        /// <summary>The slides typed; false unless both are slides of the presentation, the first not after the last.</summary>
        internal bool TryRange(out int first, out int last)
        {
            first = Math.Min(1, _count);
            last = _count;
            if (_count == 0) return true;
            int a, b;
            if (!int.TryParse(_from.Box.Text.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out a)
                || !int.TryParse(_to.Box.Text.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out b)) return false;
            if (a < 1 || b > _count || a > b) return false;
            first = a;
            last = b;
            return true;
        }

        private void Accept()
        {
            int first, last;
            if (!TryRange(out first, out last))
            {
                _invalid = true;
                Invalidate();
                int a;
                FieldBox wrong = int.TryParse(_from.Box.Text.Trim(), out a) && a >= 1 && a <= _count ? _to : _from;
                wrong.Box.Focus();
                wrong.Box.SelectAll();
                return;
            }
            First = first;
            Last = last;
            DialogResult = DialogResult.OK;
        }

        /// <summary>Up and Down: the next or previous slide, within the presentation.</summary>
        private void Step(FieldBox field, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
            e.Handled = e.SuppressKeyPress = true;
            int n;
            if (!int.TryParse(field.Box.Text.Trim(), out n)) n = field == _from ? 1 : _count;
            else n += e.KeyCode == Keys.Up ? 1 : -1;
            n = Math.Max(1, Math.Min(_count, n));
            field.Box.Text = n.ToString(CultureInfo.InvariantCulture);
            field.Box.SelectAll();
        }

        // ------------------------------------------------------------ window

        protected override Size LogicalSize { get { return new Size(W, H); } }

        protected override void LayoutControls()
        {
            _labelFont = Look.Font(12.5f, FontStyle.Regular);
            _fieldFont = Look.Font(13.5f, FontStyle.Regular);
            _smallFont = Look.Font(12, FontStyle.Regular);
            foreach (FieldBox f in new[] { _latin, _asian, _from, _to }) f.Font = _fieldFont;
            _latin.SetBounds(Look.S(Pad), Look.S(LatinTop), Look.S(W - 2 * Pad), Look.S(Field));
            _asian.SetBounds(Look.S(Pad), Look.S(AsianTop), Look.S(W - 2 * Pad), Look.S(Field));
            _from.SetBounds(Look.S(Pad), Look.S(RangeTop), Look.S(Number), Look.S(Field));
            _to.SetBounds(Look.S(Pad + Number + Between), Look.S(RangeTop), Look.S(Number), Look.S(Field));
            PlaceBarButtons(_cancel, _ok, _fieldFont);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            ActiveControl = _latin.Box;
            _latin.Box.SelectAll();
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            // the open list's keys first: Up, Down, Enter to take a font, Esc to close it
            if (_latinList.Key(e) || _asianList.Key(e)) { e.Handled = e.SuppressKeyPress = true; return; }
            if (DialogKeys.Handle(this, e, _cancel)) return;
            if (e.KeyCode == Keys.Enter && e.Modifiers == Keys.None)
            {
                // only OK applies: Enter in a field goes on to the next one, and from the last one to OK
                if (ActiveControl == _ok) Accept();
                else if (ActiveControl == _to.Box || !_from.Enabled && ActiveControl == _asian.Box) _ok.Focus();
                else SelectNextControl(ActiveControl, true, true, true, false);
                e.Handled = e.SuppressKeyPress = true;
            }
            else if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; e.Handled = e.SuppressKeyPress = true; }
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            PaintChrome(g);
            Draw(g, Strings.T("globalfont.latin"), _labelFont, Pad, LatinTop - 24, Look.TextSoft);
            Draw(g, Strings.T("globalfont.asian"), _labelFont, Pad, AsianTop - 24, Look.TextSoft);
            Draw(g, Strings.T("globalfont.range"), _labelFont, Pad, RangeTop - 24, Look.TextSoft);
            TextRenderer.DrawText(g, Strings.T("globalfont.to"), _fieldFont,
                new Rectangle(Look.S(Pad + Number), Look.S(RangeTop), Look.S(Between), Look.S(Field)), Look.TextSoft,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | Plain);
            TextRenderer.DrawText(g, Strings.T("globalfont.count", _count), _fieldFont,
                new Rectangle(Look.S(Pad + 2 * Number + Between + 10), Look.S(RangeTop), Look.S(W - Pad - (Pad + 2 * Number + Between + 10)), Look.S(Field)),
                Look.TextSoft, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | Plain);

            int first, last;
            bool valid = TryRange(out first, out last);
            string hint;
            Color color = Look.TextSoft;
            if (!valid)
            {
                hint = Strings.T("globalfont.invalid", _count);
                color = _invalid ? Look.Danger : Color.FromArgb(150, 150, 150);
            }
            else if (GlobalFonts.AllSlides(_count, first, last)) hint = Strings.T("globalfont.hint.all");
            else hint = first == last ? Strings.T("globalfont.hint.one", first) : Strings.T("globalfont.hint.some", first, last);
            Draw(g, hint, _smallFont, Pad, HintTop, color);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _latinList.Dispose();
                _asianList.Dispose();
                foreach (Font f in new[] { _labelFont, _fieldFont, _smallFont }) if (f != null) f.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// The list of fonts under a font field: all of them when it opens from the ▾ (or Down), the ones whose
    /// name contains what was typed as the user types. It never takes the focus, so the field keeps it,
    /// input method included; the window passes it Up, Down, Page Up, Page Down, Enter and Esc.
    /// </summary>
    internal sealed class FontChooser : IDisposable
    {
        private const int MaxRows = 9;

        private readonly FieldBox _field;
        private readonly TypefaceName[] _names;
        private readonly Form _owner;
        private FontDrop _drop;
        private Font _rowFont, _smallFont;
        private bool _filling;

        public FontChooser(FieldBox field, TypefaceName[] names, Form owner)
        {
            _field = field;
            _names = names ?? new TypefaceName[0];
            _owner = owner;
            field.DropArrow = true;
            ((SelectAllTextBox)field.Box).Cue = Strings.T("globalfont.cue");
            field.ArrowClick += delegate { if (Open) Close(); else Show(""); };
            // what the user types (an input method's text arrives once it is chosen); not what the window puts there
            field.Box.TextChanged += delegate { if (!_filling && field.Box.Focused) Show(field.Box.Text.Trim()); };
            field.Box.LostFocus += delegate { Close(); };
            field.Box.MouseWheel += delegate(object s, MouseEventArgs e) { if (Open) _drop.List.ScrollBy(-e.Delta); };
            owner.Move += delegate { Close(); };
            owner.Deactivate += delegate { Close(); };
        }

        public bool Open { get { return _drop != null && _drop.Visible; } }

        /// <summary>Puts a name in the field without opening the list.</summary>
        public string Text
        {
            set
            {
                _filling = true;
                _field.Box.Text = value;
                _filling = false;
            }
        }

        /// <summary>The names the list shows for a query: all of them when it is empty.</summary>
        internal string[] Matches(string query)
        {
            List<TypefaceName> faces = Faces(query ?? "");
            var names = new string[faces.Count];
            for (int i = 0; i < names.Length; i++) names[i] = faces[i].Name;
            return names;
        }

        private List<TypefaceName> Faces(string query)
        {
            return query.Length == 0 ? new List<TypefaceName>(_names) : TypefacePicker.Filter(_names, query);
        }

        /// <param name="query">What was typed; empty shows all the fonts, the field's own marked.</param>
        private void Show(string query)
        {
            List<TypefaceName> faces = Faces(query);
            if (_drop == null)
            {
                _drop = new FontDrop();
                _rowFont = Look.Font(15f, FontStyle.Regular);
                _smallFont = Look.Font(12f, FontStyle.Regular);
                _drop.List.SetFonts(_rowFont, _smallFont, Look.S(32), Look.S(26));
                _drop.List.EmptyText = Strings.T("globalfont.nomatch");
                _drop.List.Chosen += Pick;
            }
            string current = _field.Box.Text.Trim();
            var rows = new FontList.Row[faces.Count];
            int select = -1;
            for (int i = 0; i < rows.Length; i++)
            {
                rows[i] = new FontList.Row(faces[i]);
                if (select < 0 && (Same(faces[i].Name, current) || Same(faces[i].AlternateName, current))) select = i;
            }
            if (select < 0 && query.Length > 0 && rows.Length > 0) select = 0;        // the best match, for Enter
            _drop.List.Current = current;
            _drop.List.SetRows(rows, select);
            int height = Math.Max(1, Math.Min(MaxRows, rows.Length)) * Look.S(32) + 2;
            Point at = _field.PointToScreen(new Point(0, _field.Height + Look.S(2)));
            _drop.Bounds = new Rectangle(at.X, at.Y, _field.Width, height);
            if (!_drop.Visible) _drop.Show(_owner);
        }

        private static bool Same(string a, string b) { return a.Length > 0 && string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

        private void Pick(TypefaceName face)
        {
            if (face == null) return;
            Text = face.Name;
            _field.Box.Focus();
            _field.Box.SelectionStart = _field.Box.TextLength;
            Close();
        }

        public void Close() { if (Open) _drop.Hide(); }

        /// <summary>A key pressed while the field has the focus; true when the list has used it.</summary>
        public bool Key(KeyEventArgs e)
        {
            if (!_field.Box.Focused) return false;
            if (!Open)
            {
                bool opens = (e.KeyCode == Keys.Down && (e.Modifiers == Keys.None || e.Modifiers == Keys.Alt)) || (e.KeyCode == Keys.F4 && e.Modifiers == Keys.None);
                if (opens) Show("");
                return opens;
            }
            switch (e.KeyCode)
            {
                case Keys.Down: _drop.List.MoveSelection(1); return true;
                case Keys.Up: _drop.List.MoveSelection(-1); return true;
                case Keys.PageDown: _drop.List.MoveSelection(_drop.List.PageRows); return true;
                case Keys.PageUp: _drop.List.MoveSelection(-_drop.List.PageRows); return true;
                case Keys.Enter:
                    if (_drop.List.SelectedFace != null) Pick(_drop.List.SelectedFace); else Close();
                    return true;
                case Keys.Escape:
                case Keys.F4:
                    Close();
                    return true;
                case Keys.Tab:
                    Close();
                    return false;
            }
            return false;
        }

        public void Dispose()
        {
            if (_drop != null) _drop.Dispose();
            if (_rowFont != null) _rowFont.Dispose();
            if (_smallFont != null) _smallFont.Dispose();
        }
    }

    /// <summary>A borderless window under a field holding a font list; it is never activated, so the field keeps the focus.</summary>
    internal sealed class FontDrop : Form
    {
        public readonly FontList List = new FontList();

        public FontDrop()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            AutoScaleMode = AutoScaleMode.None;
            Padding = new Padding(1);
            List.Dock = DockStyle.Fill;
            Controls.Add(List);
        }

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x08000000 /* WS_EX_NOACTIVATE */ | 0x00000080 /* WS_EX_TOOLWINDOW */;
                cp.ClassStyle |= 0x00020000;   // CS_DROPSHADOW
                return cp;
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0021 /* WM_MOUSEACTIVATE */) { m.Result = new IntPtr(3) /* MA_NOACTIVATE */; return; }
            base.WndProc(ref m);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            using (var pen = new Pen(Look.Border, 1f)) e.Graphics.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
        }
    }
}
