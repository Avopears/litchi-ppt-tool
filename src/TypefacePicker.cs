using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// The "Font" drop-down: a search field over the installed fonts, each shown in its own
    /// typeface, the ones used lately first. A click (or Enter) applies a font and closes the list.
    /// The focus stays in the search field; Up / Down / Page Up / Page Down move through the list.
    /// </summary>
    internal sealed class TypefacePicker : RibbonPopup
    {
        private const int MaxRecent = 6;

        private readonly Task<TypefaceName[]> _catalog;
        private readonly Action<TypefaceName> _apply;
        private readonly Action _more;
        private readonly string _currentName;
        private readonly List<string> _recent;
        private readonly FieldBox _search = new FieldBox();
        private readonly FontList _list = new FontList();
        private readonly MenuLine _moreLine = new MenuLine();
        private TypefaceName[] _names = new TypefaceName[0];
        private bool _loading = true;
        private Font _searchFont, _rowFont, _smallFont;

        /// <param name="apply">Applies the font to the selection (after the list has closed).</param>
        /// <param name="more">Opens PowerPoint's own Font window.</param>
        public TypefacePicker(Task<TypefaceName[]> names, string currentName, IEnumerable<string> recent,
                              Action<TypefaceName> apply, Action more)
        {
            _catalog = names;
            _currentName = currentName;
            _recent = new List<string>(recent);
            _apply = apply;
            _more = more;
            Text = AccessibleName = Strings.T("font.label");

            _search.SearchGlyph = true;
            _search.Box.AccessibleName = Strings.T("font.search");
            ((SelectAllTextBox)_search.Box).Cue = Strings.T("font.search");
            _search.Box.TextChanged += delegate { UpdateRows(null); };
            _search.Box.MouseWheel += delegate(object s, MouseEventArgs e) { _list.ScrollBy(-e.Delta); };

            _list.Current = currentName;
            _list.Chosen += Choose;
            _moreLine.Text = Strings.T("font.more");
            _moreLine.Click += delegate { Finish(_more); };
            Controls.AddRange(new Control[] { _search, _list, _moreLine });
            ActiveControl = _search.Box;
        }

        protected override void SizeForDpi()
        {
            _searchFont = Look.Font(13.5f, FontStyle.Regular);
            _rowFont = Look.Font(15f, FontStyle.Regular);
            _smallFont = Look.Font(12f, FontStyle.Regular);
            int w = Pixels(320), h = Pixels(404), pad = Pixels(8), more = Pixels(36);
            ClientSize = new Size(w, h);
            _search.Font = _searchFont;
            _search.SetBounds(pad, pad, w - 2 * pad, Pixels(34));
            int listTop = pad + Pixels(34) + Pixels(6);
            _list.SetFonts(_rowFont, _smallFont, Pixels(32), Pixels(26));
            _list.SetBounds(1, listTop, w - 2, h - listTop - more - 3);       // leaves room for the line above "More font settings…"
            _moreLine.Font = _searchFont;
            _moreLine.SetBounds(1, h - more - 1, w - 2, more);
            // the fonts were read when the ribbon loaded: show them from the first frame, not after a "Loading" one
            if (_catalog.Status == TaskStatus.RanToCompletion && _catalog.Result != null)
            {
                _names = _catalog.Result;
                _loading = false;
            }
            UpdateRows(_currentName);
        }

        protected override async void OnShown(EventArgs e)
        {
            base.OnShown(e);
            _search.Box.Focus();
            TypefaceName[] loaded;
            try { loaded = await _catalog; }
            catch (Exception) { loaded = null; }        // "More font settings…" still works
            if (IsDisposed || !Visible) return;
            _loading = false;
            if (loaded != null) _names = loaded;
            // a query typed before the fonts were read selects its best match
            UpdateRows(_search.Box.Text.Trim().Length == 0 ? _currentName : null);
        }

        private void UpdateRows(string preferred)
        {
            string query = _search.Box.Text.Trim();
            var rows = new List<FontList.Row>();
            if (query.Length > 0) foreach (TypefaceName face in Filter(_names, query)) rows.Add(new FontList.Row(face));
            else
            {
                var recent = new List<TypefaceName>();
                foreach (string name in _recent)
                {
                    TypefaceName face = Find(name);
                    if (face != null && recent.Count < MaxRecent) recent.Add(face);
                }
                if (recent.Count > 0)
                {
                    rows.Add(new FontList.Row(Strings.T("font.recent")));
                    foreach (TypefaceName face in recent) rows.Add(new FontList.Row(face));
                    rows.Add(new FontList.Row(Strings.T("font.all")));
                }
                foreach (TypefaceName face in _names) rows.Add(new FontList.Row(face));
            }
            _list.EmptyText = Strings.T(_loading ? "font.loading" : _names.Length == 0 ? "font.unavailable" : "font.empty");

            int select = -1;
            if (!string.IsNullOrEmpty(preferred))
                select = rows.FindIndex(r => r.Face != null && (Same(r.Face.Name, preferred) || Same(r.Face.AlternateName, preferred)));
            _list.SetRows(rows.ToArray(), select);
        }

        private TypefaceName Find(string name)
        {
            foreach (TypefaceName face in _names)
                if (Same(face.Name, name) || Same(face.AlternateName, name)) return face;
            return null;
        }

        private static bool Same(string a, string b) { return a.Length > 0 && string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }

        /// <summary>The fonts whose name (in either language) contains the query: exact matches first, then those starting with it.</summary>
        internal static List<TypefaceName> Filter(TypefaceName[] names, string query)
        {
            var exact = new List<TypefaceName>();
            var prefixes = new List<TypefaceName>();
            var others = new List<TypefaceName>();
            string squeezed = query.Replace(" ", "");
            foreach (TypefaceName face in names)
            {
                int rank = Math.Min(Math.Min(Rank(face.Name, query), Rank(face.AlternateName, query)),
                                    Math.Min(Rank(face.Name.Replace(" ", ""), squeezed), Rank(face.AlternateName.Replace(" ", ""), squeezed)));
                if (rank == 0) exact.Add(face);
                else if (rank == 1) prefixes.Add(face);
                else if (rank == 2) others.Add(face);
            }
            exact.AddRange(prefixes);
            exact.AddRange(others);
            return exact;
        }

        private static int Rank(string name, string query)
        {
            if (string.IsNullOrEmpty(name) || query.Length == 0) return 3;
            int at = name.IndexOf(query, StringComparison.OrdinalIgnoreCase);
            if (at < 0) return 3;
            if (at > 0) return 2;
            return name.Length == query.Length ? 0 : 1;
        }

        private void Choose(TypefaceName face)
        {
            if (face != null) Finish(delegate { _apply(face); });
        }

        /// <summary>Hides the list, then (once the click or key that chose it is over) does what was chosen and closes it.</summary>
        private void Finish(Action action)
        {
            if (!Visible) return;
            ReturnActivation();     // first, or hiding the active list would bring some other program's window forward
            HideAnimated();
            BeginInvoke(new MethodInvoker(delegate
            {
                try { action(); }
                finally { Close(); }
            }));
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.Modifiers == Keys.None || e.Modifiers == Keys.Shift)
            {
                switch (e.KeyCode)
                {
                    case Keys.Down: _list.MoveSelection(1); break;
                    case Keys.Up: _list.MoveSelection(-1); break;
                    case Keys.PageDown: _list.MoveSelection(_list.PageRows); break;
                    case Keys.PageUp: _list.MoveSelection(-_list.PageRows); break;
                    case Keys.Enter:
                        if (_moreLine.Focused) Finish(_more);
                        else Choose(_list.SelectedFace);
                        break;
                    case Keys.Tab:
                        // between the search field and "More font settings…"
                        if (_moreLine.Focused) _search.Box.Focus(); else _moreLine.Focus();
                        break;
                    default: base.OnKeyDown(e); return;
                }
                e.Handled = e.SuppressKeyPress = true;
                return;
            }
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (var pen = new Pen(Look.Line, 1f))
                e.Graphics.DrawLine(pen, 1, _moreLine.Top - 1, ClientSize.Width - 2, _moreLine.Top - 1);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                foreach (Font f in new[] { _searchFont, _rowFont, _smallFont }) if (f != null) f.Dispose();
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// A scrolling list of font names, each drawn in its own typeface, with captions between groups.
    /// It never takes the focus: the window's search field keeps it and moves the selection here.
    /// </summary>
    internal sealed class FontList : Control
    {
        public sealed class Row
        {
            public readonly TypefaceName Face;      // null for a caption
            public readonly string Caption;
            public Row(TypefaceName face) { Face = face; }
            public Row(string caption) { Caption = caption; }
        }

        private static readonly Color Selected = Color.FromArgb(252, 232, 226), Hover = Color.FromArgb(243, 243, 243);

        private Row[] _rows = new Row[0];
        private int[] _tops = new int[1];           // where each row starts; the last entry is the total height
        private int _scroll, _selected = -1, _hover = -1, _pressed = -1;
        private int _rowHeight = 32, _captionHeight = 26;
        private Font _rowFont, _smallFont;
        private readonly Dictionary<string, Font> _previews = new Dictionary<string, Font>(StringComparer.OrdinalIgnoreCase);
        private bool _dragging;
        private int _dragOffset;

        /// <summary>The font of the selection, marked with a tick.</summary>
        public string Current;
        public string EmptyText = "";
        public event Action<TypefaceName> Chosen;

        public FontList()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            SetStyle(ControlStyles.Selectable, false);
            TabStop = false;
            BackColor = Color.White;
        }

        public void SetFonts(Font row, Font small, int rowHeight, int captionHeight)
        {
            _rowFont = row;
            _smallFont = small;
            _rowHeight = rowHeight;
            _captionHeight = captionHeight;
            SetRows(_rows, _selected);
        }

        public void SetRows(Row[] rows, int select)
        {
            foreach (Font f in _previews.Values) f.Dispose();
            _previews.Clear();
            _rows = rows;
            _tops = new int[rows.Length + 1];
            for (int i = 0; i < rows.Length; i++) _tops[i + 1] = _tops[i] + (rows[i].Face == null ? _captionHeight : _rowHeight);
            _hover = _pressed = -1;
            _scroll = 0;
            _selected = -1;
            if (select < 0) select = Next(-1, 1);
            SelectRow(select, true);
            Invalidate();
        }

        public TypefaceName SelectedFace { get { return _selected >= 0 && _selected < _rows.Length ? _rows[_selected].Face : null; } }

        public int PageRows { get { return Math.Max(1, Height / Math.Max(1, _rowHeight) - 1); } }

        private int MaxScroll { get { return Math.Max(0, _tops[_rows.Length] - Height); } }

        /// <summary>The next font row from index in the direction given, or -1.</summary>
        private int Next(int index, int direction)
        {
            for (int i = index + direction; i >= 0 && i < _rows.Length; i += direction)
                if (_rows[i].Face != null) return i;
            return -1;
        }

        public void MoveSelection(int by)
        {
            if (_rows.Length == 0) return;
            int target = _selected < 0 ? Next(-1, 1) : _selected;
            int direction = by < 0 ? -1 : 1;
            for (int n = Math.Abs(by); n > 0; n--)
            {
                int next = Next(target, direction);
                if (next < 0) break;
                target = next;
            }
            SelectRow(target, false);
        }

        private void SelectRow(int index, bool center)
        {
            if (index < 0 || index >= _rows.Length || _rows[index].Face == null) { _selected = -1; return; }
            _selected = index;
            int top = _tops[index], bottom = _tops[index + 1];
            // keep a caption just above the first font of its group in view
            if (index > 0 && _rows[index - 1].Face == null) top = _tops[index - 1];
            if (center) _scroll = top - (Height - _rowHeight) / 2;
            else if (top < _scroll) _scroll = top;
            else if (bottom > _scroll + Height) _scroll = bottom - Height;
            _scroll = Math.Max(0, Math.Min(MaxScroll, _scroll));
            Invalidate();
        }

        public void ScrollBy(int pixels)
        {
            int lines = SystemInformation.MouseWheelScrollLines;
            int step = pixels * Math.Max(1, lines) * _rowHeight / 120;
            _scroll = Math.Max(0, Math.Min(MaxScroll, _scroll + step));
            UpdateHover(PointToClient(Cursor.Position));
            Invalidate();
        }

        private int RowAt(int y)
        {
            int at = y + _scroll;
            if (y < 0 || y >= Height || at >= _tops[_rows.Length]) return -1;
            int i = Array.BinarySearch(_tops, at);
            if (i < 0) i = ~i - 1;
            return i >= 0 && i < _rows.Length ? i : -1;
        }

        // ------------------------------------------------------------ the scroll bar: a thin thumb at the right edge

        private Rectangle Thumb
        {
            get
            {
                int total = _tops[_rows.Length];
                if (total <= Height || Height <= 0) return Rectangle.Empty;
                int h = Math.Max(Look.S(28), Height * Height / total);
                int y = (int)((Height - h) * (long)_scroll / Math.Max(1, MaxScroll));
                return new Rectangle(Width - Look.S(9), y, Look.S(6), h);
            }
        }

        private Rectangle ThumbTrack { get { Rectangle t = Thumb; return t.IsEmpty ? t : new Rectangle(Width - Look.S(12), 0, Look.S(12), Height); } }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            Rectangle thumb = Thumb;
            if (!thumb.IsEmpty && ThumbTrack.Contains(e.Location))
            {
                _dragging = true;
                _dragOffset = thumb.Contains(e.Location) ? e.Y - thumb.Y : thumb.Height / 2;
                Capture = true;
                DragTo(e.Y);
                return;
            }
            _pressed = RowAt(e.Y);
        }

        private void DragTo(int y)
        {
            Rectangle thumb = Thumb;
            int room = Height - thumb.Height;
            if (room <= 0) return;
            _scroll = Math.Max(0, Math.Min(MaxScroll, (int)((y - _dragOffset) * (long)MaxScroll / room)));
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_dragging) DragTo(e.Y);
            else UpdateHover(e.Location);
        }

        private void UpdateHover(Point p)
        {
            int hover = ClientRectangle.Contains(p) && !ThumbTrack.Contains(p) ? RowAt(p.Y) : -1;
            if (hover >= 0 && _rows[hover].Face == null) hover = -1;
            if (hover == _hover) return;
            _hover = hover;
            Cursor = hover >= 0 ? Cursors.Hand : Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_hover >= 0) { _hover = -1; Invalidate(); }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_dragging) { _dragging = false; Capture = false; return; }
            int row = RowAt(e.Y);
            if (e.Button == MouseButtons.Left && row >= 0 && row == _pressed && _rows[row].Face != null && Chosen != null)
            {
                _selected = row;
                Chosen(_rows[row].Face);
            }
            _pressed = -1;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            ScrollBy(-e.Delta);
        }

        // ------------------------------------------------------------ drawing

        /// <summary>The font to show a name in: the typeface itself, or the list's font for symbol fonts and fonts GDI+ cannot open.</summary>
        private Font Preview(TypefaceName face)
        {
            if (face.Symbol) return _rowFont;
            Font f;
            if (_previews.TryGetValue(face.Name, out f)) return f;
            f = null;
            foreach (FontStyle style in new[] { FontStyle.Regular, FontStyle.Bold, FontStyle.Italic })
            {
                try
                {
                    f = new Font(face.Name, _rowFont.Size, style, GraphicsUnit.Pixel);
                    // GDI+ quietly falls back to another family when it does not know the name
                    if (string.Equals(f.Name, face.Name, StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(f.Name, face.AlternateName, StringComparison.OrdinalIgnoreCase)) break;
                }
                catch (ArgumentException) { }
                if (f != null) { f.Dispose(); f = null; }
            }
            _previews[face.Name] = f ?? _rowFont;
            return f ?? _rowFont;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            if (_rowFont == null) return;
            if (_rows.Length == 0)
            {
                TextRenderer.DrawText(g, EmptyText, _smallFont, ClientRectangle, Look.TextSoft,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
                return;
            }
            int pad = Look.S(10), tick = Look.S(22), right = Width - Look.S(26);
            for (int i = RowAt(0); i >= 0 && i < _rows.Length && _tops[i] - _scroll < Height; i++)
            {
                var r = new Rectangle(0, _tops[i] - _scroll, Width, _tops[i + 1] - _tops[i]);
                Row row = _rows[i];
                if (row.Face == null)
                {
                    TextRenderer.DrawText(g, row.Caption, _smallFont, new Rectangle(pad, r.Y, Width - 2 * pad, r.Height - Look.S(3)), Look.TextSoft,
                        TextFormatFlags.Left | TextFormatFlags.Bottom | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                    continue;
                }
                if (i == _selected || i == _hover)
                {
                    Look.Quality(g);
                    using (GraphicsPath p = Look.Round(new RectangleF(Look.S(4), r.Y + 1, Width - Look.S(18), r.Height - 2), Look.S(4)))
                    using (var b = new SolidBrush(i == _selected ? Selected : Hover)) g.FillPath(b, p);
                }
                bool current = !string.IsNullOrEmpty(Current) &&
                    (string.Equals(row.Face.Name, Current, StringComparison.OrdinalIgnoreCase) || string.Equals(row.Face.AlternateName, Current, StringComparison.OrdinalIgnoreCase));
                if (current) DrawTick(g, new RectangleF(pad, r.Y, tick - Look.S(6), r.Height));

                // the other language's name, small and grey at the right, when there is room for it
                int nameRight = right;
                if (row.Face.AlternateName.Length > 0)
                {
                    Size alt = TextRenderer.MeasureText(g, row.Face.AlternateName, _smallFont, Size.Empty, TextFormatFlags.NoPadding);
                    if (alt.Width < (right - pad - tick) * 2 / 5)
                    {
                        TextRenderer.DrawText(g, row.Face.AlternateName, _smallFont, new Rectangle(right - alt.Width, r.Y, alt.Width, r.Height),
                            Color.FromArgb(150, 150, 150), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
                        nameRight = right - alt.Width - Look.S(10);
                    }
                }
                TextRenderer.DrawText(g, row.Face.Name, Preview(row.Face), new Rectangle(pad + tick, r.Y, nameRight - pad - tick, r.Height), Look.Text,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis);
            }
            Rectangle thumb = Thumb;
            if (!thumb.IsEmpty)
            {
                Look.Quality(g);
                using (GraphicsPath p = Look.Round(thumb, thumb.Width / 2f))
                using (var b = new SolidBrush(_dragging ? Color.FromArgb(150, 150, 150) : Color.FromArgb(200, 200, 200))) g.FillPath(b, p);
            }
        }

        private static void DrawTick(Graphics g, RectangleF box)
        {
            Look.Quality(g);
            float s = Math.Min(box.Width, Look.S(12)), x = box.X, y = box.Y + (box.Height - s) / 2;
            using (var pen = new Pen(Look.Accent, Math.Max(1.6f, Look.Scale * 1.8f)) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
                g.DrawLines(pen, new[] { new PointF(x, y + s * 0.55f), new PointF(x + s * 0.38f, y + s * 0.9f), new PointF(x + s, y + s * 0.15f) });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                foreach (Font f in _previews.Values) if (f != _rowFont) f.Dispose();
                _previews.Clear();
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>A full-width line at the bottom of a drop-down that does something, like "More Colors…" under the ribbon's lists.</summary>
    internal sealed class MenuLine : Control
    {
        private bool _hover;

        public MenuLine()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer |
                     ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
            BackColor = Color.White;
            Cursor = Cursors.Hand;
            TabStop = true;
            AccessibleRole = AccessibleRole.MenuItem;
        }

        protected override void OnMouseEnter(EventArgs e) { _hover = true; Invalidate(); base.OnMouseEnter(e); }
        protected override void OnMouseLeave(EventArgs e) { _hover = false; Invalidate(); base.OnMouseLeave(e); }
        protected override void OnGotFocus(EventArgs e) { Invalidate(); base.OnGotFocus(e); }
        protected override void OnLostFocus(EventArgs e) { Invalidate(); base.OnLostFocus(e); }
        protected override void OnTextChanged(EventArgs e) { Invalidate(); base.OnTextChanged(e); }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(_hover || Focused ? Color.FromArgb(243, 243, 243) : BackColor);
            TextRenderer.DrawText(g, Text, Font, ClientRectangle, Look.Text,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.NoPadding);
        }
    }
}
