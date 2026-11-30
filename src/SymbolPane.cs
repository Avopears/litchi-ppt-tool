using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// The symbol library: a search box, the categories, the symbols as thumbnails, and the line weight and size they are
    /// put on the slide with. A click puts the symbol in the middle of the slide. It lives in a task pane on the right of
    /// PowerPoint's window, which Office creates from this class by its ProgID; where Office cannot make one, in a small
    /// window of its own (<see cref="SymbolWindow"/>).
    /// </summary>
    [ComVisible(true)]
    [Guid("5E7C2A94-3B1F-4D6A-8E0C-9F41B7D2A6C3")]
    [ProgId("PptSelectionExport.SymbolPane")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class SymbolPane : UserControl
    {
        /// <summary>Puts a symbol on the slide; returns what went wrong, or null.</summary>
        internal Func<Symbol, string> Insert;
        internal Settings Settings;

        internal static readonly float[] Weights = { 0.75f, 1f, 1.5f, 2f };
        internal static readonly float[] Scales = { 0.75f, 1f, 1.5f };

        private const int Pad = 12, SearchH = 32, ChipH = 26, TileW = 88, TileH = 90, ThumbH = 62, HeaderH = 28, FooterH = 112;

        private enum HitKind { None, Chip, Tile, Weight, Scale }

        /// <summary>Text in the scrolled grid: TextRenderer ignores the Graphics' offset and clip unless told to keep them.</summary>
        private const TextFormatFlags InGrid = TextFormatFlags.PreserveGraphicsTranslateTransform | TextFormatFlags.PreserveGraphicsClipping;

        private struct Hit
        {
            public HitKind Kind;
            public int Index;
            public bool Is(HitKind k, int i) { return Kind == k && Index == i; }
        }

        private sealed class Item { public Rectangle Bounds; public Symbol Symbol; public string Header; }

        private readonly CueTextBox _search = new CueTextBox();
        private readonly VScrollBar _bar = new VScrollBar();
        private readonly ToolTip _tip = new ToolTip();
        private float _s = 1f;
        private Font _font, _small, _bold, _searchFont;

        private int _category = -1;                     // -1: all
        private readonly List<Rectangle> _chips = new List<Rectangle>();
        private readonly List<Item> _items = new List<Item>();
        private readonly List<Rectangle> _weights = new List<Rectangle>(), _scales = new List<Rectangle>();
        private Rectangle _searchBox, _view;
        private int _contentH, _scroll;
        private Hit _hover, _down;
        private string _status;
        private bool _statusError;
        private string _tipText;

        public SymbolPane()
        {
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            BackColor = Color.White;
            _search.BorderStyle = BorderStyle.None;
            _search.BackColor = Color.White;
            _search.ForeColor = Look.Text;
            _search.TextChanged += delegate { _scroll = 0; Relayout(); Invalidate(); };
            _search.KeyDown += OnSearchKey;
            _search.GotFocus += delegate { Invalidate(_searchBox); };
            _search.LostFocus += delegate { Invalidate(_searchBox); };
            _bar.Visible = false;
            _bar.Scroll += delegate { _scroll = _bar.Value; Invalidate(); };
            Controls.Add(_search);
            Controls.Add(_bar);
            _tip.InitialDelay = 500;
        }

        // ------------------------------------------------------------ size and layout

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            UpdateScale();
            _search.Cue = Strings.T("lib.search");
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x02E3 /* WM_DPICHANGED_AFTERPARENT */) UpdateScale();
        }

        private void UpdateScale()
        {
            float s = 1f;
            try
            {
                uint dpi = GetDpiForWindow(Handle);
                if (dpi >= 96) s = dpi / 96f;
            }
            catch (EntryPointNotFoundException)
            {
                using (Graphics g = CreateGraphics()) s = Math.Max(1f, g.DpiX / 96f);
            }
            _s = s;
            foreach (Font f in new[] { _font, _small, _bold, _searchFont }) if (f != null) f.Dispose();
            FontFamily family = SystemFonts.MessageBoxFont.FontFamily;
            _font = new Font(family, 12.5f * s, FontStyle.Regular, GraphicsUnit.Pixel);
            _small = new Font(family, 11.5f * s, FontStyle.Regular, GraphicsUnit.Pixel);
            _bold = new Font(family, 12f * s, FontStyle.Bold, GraphicsUnit.Pixel);
            _searchFont = new Font(family, 13f * s, FontStyle.Regular, GraphicsUnit.Pixel);
            _search.Font = _searchFont;
            _bar.Width = SystemInformation.VerticalScrollBarWidth;
            Relayout();
            Invalidate();
        }

        private int S(double v) { return (int)Math.Round(v * _s); }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            Relayout();
        }

        /// <summary>The symbols to show: those of the chosen category that match the search.</summary>
        private List<Symbol> Shown(SymbolCategory c)
        {
            var list = new List<Symbol>();
            if (_category >= 0 && SymbolCatalog.Categories[_category] != c) return list;
            string q = _search.Text.Trim();
            foreach (Symbol s in SymbolCatalog.All)
                if (s.Category == c && s.Matches(q)) list.Add(s);
            return list;
        }

        private void Relayout()
        {
            if (_font == null) return;
            int w = ClientSize.Width, h = ClientSize.Height;
            _searchBox = new Rectangle(S(Pad), S(Pad), Math.Max(S(40), w - 2 * S(Pad)), S(SearchH));
            int textH = TextRenderer.MeasureText("Ag国", _searchFont).Height;
            _search.SetBounds(_searchBox.X + S(30), _searchBox.Y + (_searchBox.Height - textH) / 2, Math.Max(10, _searchBox.Width - S(38)), textH);

            // the categories, wrapping
            _chips.Clear();
            int x = S(Pad), y = _searchBox.Bottom + S(10);
            for (int i = -1; i < SymbolCatalog.Categories.Length; i++)
            {
                string text = i < 0 ? Strings.T("lib.cat.all") : SymbolCatalog.CategoryName(SymbolCatalog.Categories[i]);
                int cw = TextRenderer.MeasureText(text, _small).Width + S(20);
                if (x + cw > w - S(Pad) && x > S(Pad)) { x = S(Pad); y += S(ChipH) + S(6); }
                _chips.Add(new Rectangle(x, y, cw, S(ChipH)));
                x += cw + S(6);
            }
            int top = y + S(ChipH) + S(10);
            _view = new Rectangle(0, top, w, Math.Max(0, h - S(FooterH) - top));

            // the grid: first as if everything fits, then again beside the scroll bar if it does not
            for (int pass = 0; pass < 2; pass++)
            {
                int right = w - S(Pad) - (pass == 1 ? _bar.Width : 0);
                LayoutItems(right);
                if (_contentH <= _view.Height) break;
            }
            bool scroll = _contentH > _view.Height;
            _bar.Visible = scroll;
            if (scroll)
            {
                _bar.SetBounds(w - _bar.Width, _view.Y, _bar.Width, _view.Height);
                _bar.Minimum = 0;
                _bar.LargeChange = Math.Max(1, _view.Height);
                _bar.SmallChange = S(TileH) / 2;
                _bar.Maximum = _contentH - 1;
            }
            _scroll = Math.Max(0, Math.Min(_scroll, _contentH - _view.Height));
            if (scroll) _bar.Value = _scroll;

            // the footer: line weight and size
            _weights.Clear(); _scales.Clear();
            int fy = h - S(FooterH) + S(14), ox = S(Pad) + S(64);
            int ow = Math.Max(S(34), Math.Min(S(52), (w - ox - S(Pad) - 3 * S(6)) / 4));
            for (int i = 0; i < Weights.Length; i++) _weights.Add(new Rectangle(ox + i * (ow + S(6)), fy, ow, S(26)));
            int sw = (ow * 4 + 3 * S(6) - 2 * S(6)) / 3;
            for (int i = 0; i < Scales.Length; i++) _scales.Add(new Rectangle(ox + i * (sw + S(6)), fy + S(34), sw, S(26)));
        }

        private void LayoutItems(int right)
        {
            _items.Clear();
            int left = S(Pad), width = Math.Max(S(TileW), right - left);
            int cols = Math.Max(1, width / S(TileW)), tw = width / cols;
            int y = 0;
            foreach (SymbolCategory c in SymbolCatalog.Categories)
            {
                List<Symbol> list = Shown(c);
                if (list.Count == 0) continue;
                if (_category < 0)
                {
                    _items.Add(new Item { Header = SymbolCatalog.CategoryName(c), Bounds = new Rectangle(left, y, width, S(HeaderH)) });
                    y += S(HeaderH);
                }
                for (int i = 0; i < list.Count; i++)
                    _items.Add(new Item { Symbol = list[i], Bounds = new Rectangle(left + i % cols * tw, y + i / cols * S(TileH), tw, S(TileH)) });
                y += (list.Count + cols - 1) / cols * S(TileH) + S(6);
            }
            _contentH = y;
        }

        // ------------------------------------------------------------ mouse and keys

        private Hit HitTest(Point p)
        {
            for (int i = 0; i < _chips.Count; i++) if (_chips[i].Contains(p)) return new Hit { Kind = HitKind.Chip, Index = i - 1 };
            for (int i = 0; i < _weights.Count; i++) if (_weights[i].Contains(p)) return new Hit { Kind = HitKind.Weight, Index = i };
            for (int i = 0; i < _scales.Count; i++) if (_scales[i].Contains(p)) return new Hit { Kind = HitKind.Scale, Index = i };
            if (_view.Contains(p))
            {
                var q = new Point(p.X, p.Y - _view.Y + _scroll);
                for (int i = 0; i < _items.Count; i++)
                    if (_items[i].Symbol != null && _items[i].Bounds.Contains(q)) return new Hit { Kind = HitKind.Tile, Index = i };
            }
            return new Hit();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            Hit h = HitTest(e.Location);
            if (h.Kind != _hover.Kind || h.Index != _hover.Index)
            {
                _hover = h;
                Cursor = h.Kind == HitKind.None ? Cursors.Default : Cursors.Hand;
                Invalidate();
            }
            string tip = null;
            if (h.Kind == HitKind.Tile)
            {
                Symbol s = _items[h.Index].Symbol;
                tip = Strings.Chinese ? s.Zh + "（" + s.En + "）\n" + Strings.T("lib.tip.click") : s.En + "\n" + Strings.T("lib.tip.click");
            }
            else if (h.Kind == HitKind.Weight) tip = Strings.T("lib.weight.tip");
            else if (h.Kind == HitKind.Scale) tip = Strings.T("lib.scale.tip");
            if (tip != _tipText) { _tipText = tip; _tip.SetToolTip(this, tip); }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hover = new Hit();
            _down = new Hit();
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left) return;
            _down = HitTest(e.Location);
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            Hit h = HitTest(e.Location), d = _down;
            _down = new Hit();
            Invalidate();
            if (e.Button != MouseButtons.Left || h.Kind != d.Kind || h.Index != d.Index) return;
            switch (h.Kind)
            {
                case HitKind.Chip: _category = h.Index; _scroll = 0; Relayout(); break;
                case HitKind.Tile: Put(_items[h.Index].Symbol); break;
                case HitKind.Weight: if (Settings != null) { Settings.SymbolWeight = Weights[h.Index]; Settings.Save(); } break;
                case HitKind.Scale: if (Settings != null) { Settings.SymbolScale = Scales[h.Index]; Settings.Save(); } break;
            }
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            ScrollBy(-e.Delta * S(TileH) / 120);
        }

        private void ScrollBy(int dy)
        {
            int max = Math.Max(0, _contentH - _view.Height);
            int v = Math.Max(0, Math.Min(max, _scroll + dy));
            if (v == _scroll) return;
            _scroll = v;
            if (_bar.Visible) _bar.Value = v;
            Invalidate();
        }

        private void OnSearchKey(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape && _search.TextLength > 0) { _search.Clear(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Enter)
            {
                // Enter puts in the first symbol found
                foreach (Item it in _items) if (it.Symbol != null) { Put(it.Symbol); break; }
                e.Handled = e.SuppressKeyPress = true;
            }
        }

        private void Put(Symbol s)
        {
            string error = null;
            if (Insert == null) error = Strings.T("lib.err.nowindow");
            else
            {
                try { error = Insert(s); }
                catch (Exception ex) { error = Strings.T("lib.err.other", ex.Message); }
            }
            _status = error ?? Strings.T("lib.inserted", s.Name);
            _statusError = error != null;
            Invalidate();
        }

        // ------------------------------------------------------------ painting

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Look.Quality(g);
            g.Clear(Color.White);
            if (_font == null) return;

            // search box, with a magnifier
            using (GraphicsPath p = Look.Round(new RectangleF(_searchBox.X + 0.5f, _searchBox.Y + 0.5f, _searchBox.Width - 1, _searchBox.Height - 1), S(4)))
            using (var pen = new Pen(_search.Focused ? Look.Accent : Look.Border, 1f))
                g.DrawPath(pen, p);
            using (var pen = new Pen(Look.TextSoft, 1.4f * _s))
            {
                float cx = _searchBox.X + S(15), cy = _searchBox.Y + _searchBox.Height / 2f - S(1), r = S(5);
                g.DrawEllipse(pen, cx - r, cy - r, 2 * r, 2 * r);
                g.DrawLine(pen, cx + r * 0.7f, cy + r * 0.7f, cx + r * 1.6f, cy + r * 1.6f);
            }

            // categories
            for (int i = 0; i < _chips.Count; i++)
            {
                Rectangle r = _chips[i];
                bool on = _category == i - 1, hover = _hover.Is(HitKind.Chip, i - 1);
                Color fill = on ? Look.Accent : hover ? Color.FromArgb(238, 238, 238) : Color.FromArgb(245, 245, 245);
                using (GraphicsPath p = Look.Round(r, r.Height / 2f))
                using (var b = new SolidBrush(fill)) g.FillPath(b, p);
                string text = i == 0 ? Strings.T("lib.cat.all") : SymbolCatalog.CategoryName(SymbolCatalog.Categories[i - 1]);
                TextRenderer.DrawText(g, text, _small, r, on ? Color.White : Look.Text, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }

            // the symbols
            GraphicsState state = g.Save();
            g.SetClip(_view);
            g.TranslateTransform(0, _view.Y - _scroll);
            float weight = Settings != null ? Settings.SymbolWeight : 1.5f;
            float stroke = Math.Max(0.8f, Math.Min(2.4f, 1.4f * weight / 1.5f)) * _s;
            bool any = false;
            for (int i = 0; i < _items.Count; i++)
            {
                Item it = _items[i];
                Rectangle r = it.Bounds;
                if (r.Bottom < _scroll || r.Top > _scroll + _view.Height) continue;
                if (it.Header != null)
                {
                    TextRenderer.DrawText(g, it.Header, _bold, new Rectangle(r.X + S(2), r.Y, r.Width, r.Height), Look.TextSoft, TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | InGrid);
                    continue;
                }
                any = true;
                var tile = new Rectangle(r.X + S(2), r.Y + S(2), r.Width - S(4), r.Height - S(4));
                if (_hover.Is(HitKind.Tile, i) || _down.Is(HitKind.Tile, i))
                    using (GraphicsPath p = Look.Round(tile, S(6)))
                    using (var b = new SolidBrush(_down.Is(HitKind.Tile, i) ? Color.FromArgb(253, 236, 230) : Color.FromArgb(244, 244, 244)))
                        g.FillPath(b, p);
                SymbolArt.Draw(g, it.Symbol, new RectangleF(tile.X + S(6), tile.Y + S(4), tile.Width - S(12), S(ThumbH) - S(6)), Color.FromArgb(30, 30, 30), stroke, 1.05f * _s);
                TextRenderer.DrawText(g, it.Symbol.Name, _small, new Rectangle(tile.X, tile.Y + S(ThumbH), tile.Width, tile.Height - S(ThumbH)), Look.Text,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.Top | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | InGrid);
            }
            g.Restore(state);
            if (!any)
                TextRenderer.DrawText(g, Strings.T("lib.empty"), _font, new Rectangle(S(Pad), _view.Y + S(20), Width - 2 * S(Pad), S(60)), Look.TextSoft,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak);

            // footer
            int fy = Height - S(FooterH);
            using (var pen2 = new Pen(Look.Line, 1f)) g.DrawLine(pen2, 0, fy, Width, fy);
            if (_weights.Count > 0)
            {
                TextRenderer.DrawText(g, Strings.T("lib.weight"), _small, new Rectangle(S(Pad), _weights[0].Y, S(64), _weights[0].Height), Look.TextSoft, TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                TextRenderer.DrawText(g, Strings.T("lib.scale"), _small, new Rectangle(S(Pad), _scales[0].Y, S(64), _scales[0].Height), Look.TextSoft, TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                float curW = Settings != null ? Settings.SymbolWeight : 1.5f, curS = Settings != null ? Settings.SymbolScale : 1f;
                for (int i = 0; i < _weights.Count; i++)
                    Option(g, _weights[i], Weights[i].ToString("0.##", System.Globalization.CultureInfo.InvariantCulture), Math.Abs(curW - Weights[i]) < 0.01f, _hover.Is(HitKind.Weight, i));
                string[] sizes = { Strings.T("lib.scale.small"), Strings.T("lib.scale.medium"), Strings.T("lib.scale.large") };
                for (int i = 0; i < _scales.Count; i++)
                    Option(g, _scales[i], sizes[i], Math.Abs(curS - Scales[i]) < 0.01f, _hover.Is(HitKind.Scale, i));
                string status = _status ?? Strings.T("lib.hint");
                TextRenderer.DrawText(g, status, _small, new Rectangle(S(Pad), _scales[0].Bottom + S(8), Width - 2 * S(Pad), S(22)),
                    _statusError ? Look.Danger : Look.TextSoft, TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine);
            }
        }

        private void Option(Graphics g, Rectangle r, string text, bool on, bool hover)
        {
            using (GraphicsPath p = Look.Round(new RectangleF(r.X + 0.5f, r.Y + 0.5f, r.Width - 1, r.Height - 1), S(4)))
            {
                using (var b = new SolidBrush(on ? Color.FromArgb(253, 240, 235) : hover ? Color.FromArgb(243, 243, 243) : Color.White)) g.FillPath(b, p);
                using (var pen = new Pen(on ? Look.Accent : Look.Border, 1f)) g.DrawPath(pen, p);
            }
            TextRenderer.DrawText(g, text, _small, r, on ? Look.AccentPressed : Look.Text, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _tip.Dispose();
                foreach (Font f in new[] { _font, _small, _bold, _searchFont }) if (f != null) f.Dispose();
            }
            base.Dispose(disposing);
        }

        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr h);
    }

    /// <summary>
    /// A text box that shows a grey hint while it is empty and not being typed in. Windows' own cue banner needs visual
    /// styles, which the text boxes of an add-in inside PowerPoint do not get, so it is drawn here after the box paints itself.
    /// </summary>
    internal sealed class CueTextBox : TextBox
    {
        private string _cue;
        public string Cue { get { return _cue; } set { _cue = value; Invalidate(); } }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == 0x000F /* WM_PAINT */ && TextLength == 0 && !Focused && !string.IsNullOrEmpty(_cue))
                using (Graphics g = CreateGraphics())
                    TextRenderer.DrawText(g, _cue, Font, new Rectangle(1, 0, Width - 1, Height), Color.FromArgb(150, 150, 150), BackColor,
                        TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.NoPadding | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis);
        }

        protected override void OnGotFocus(EventArgs e) { base.OnGotFocus(e); Invalidate(); }
        protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Invalidate(); }
        protected override void OnTextChanged(EventArgs e) { base.OnTextChanged(e); Invalidate(); }
    }

    /// <summary>The library in a window of its own, beside PowerPoint's, for when Office cannot give it a task pane.</summary>
    internal sealed class SymbolWindow : Form
    {
        public readonly SymbolPane Pane = new SymbolPane();

        public SymbolWindow(Rectangle owner)
        {
            Text = Strings.T("lib.title");
            FormBorderStyle = FormBorderStyle.SizableToolWindow;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            float s = 1f;
            using (Graphics g = Graphics.FromHwnd(IntPtr.Zero)) s = Math.Max(1f, g.DpiX / 96f);
            Size = new Size((int)(340 * s), Math.Max((int)(480 * s), owner.IsEmpty ? (int)(640 * s) : owner.Height - (int)(160 * s)));
            Location = owner.IsEmpty ? new Point(100, 100) : new Point(Math.Max(owner.Left, owner.Right - Width - (int)(24 * s)), owner.Top + (int)(130 * s));
            Pane.Dock = DockStyle.Fill;
            Controls.Add(Pane);
        }
    }
}
