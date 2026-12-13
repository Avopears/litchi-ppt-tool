using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// "Width and Height": the size of the selected shapes in centimetres, with the shapes following
    /// on the slide while the user types. A field the user has not changed means "leave that side",
    /// so with several shapes selected changing only the width leaves each one's height. With the
    /// proportions locked the field typed in last leads and each shape keeps its own proportions;
    /// the other field shows what the first shape gets. A percentage scales each shape by itself.
    /// With several shapes four buttons stand under the fields, each doing its part at once: Same
    /// Width and Same Height give the others the first one's width or height (the other side
    /// following each one's proportions when they are locked, staying as it is when not), Same Size
    /// both sides whatever the proportions, and Lock Proportions stands in for the check box. A
    /// button pressed again lets go; typing a size instead puts aside what a button did.
    /// </summary>
    internal sealed class ShapeSizeForm : LitchiForm
    {
        private const int W = 440, H = 318, ManyExtra = 46;
        private const int FieldTop = 110, Field = 150, Cross = 32, LockTop = 162, HintTop = 204;
        private const int GridTop = 160, GridStep = 40, ButtonH = 32;

        /// <summary>What a button under the fields has the others take from the first shape.</summary>
        private enum Match { None, Width, Height, Size }

        private readonly ShapeSizeSelection _shapes;
        private readonly FieldBox _width = new FieldBox(), _height = new FieldBox();
        private readonly CheckLine _lock = new CheckLine();
        private readonly FlatButton _ok = new FlatButton(), _cancel = new FlatButton();
        /// <summary>Several shapes: the buttons under the fields.</summary>
        private readonly FlatButton _sameWidth = new FlatButton(), _sameHeight = new FlatButton(), _sameSize = new FlatButton(), _lockButton = new FlatButton();
        private readonly ToolTip _tips = new ToolTip();
        private readonly bool _many;
        private Match _match = Match.None;
        private readonly string _widthStart, _heightStart;
        /// <summary>What the fields show for values put there by the program, so that a rounded 8.47 stays the 8.4667 it stands for.</summary>
        private readonly Dictionary<string, double> _exact = new Dictionary<string, double>();
        private Font _labelFont, _fieldFont, _buttonFont, _smallFont;
        private bool _filling, _invalid;
        private bool _lead = true;              // the width was typed in last

        /// <summary>Raised whenever both fields hold a size: the owner shows it on the slide.</summary>
        public event EventHandler SizeTyped;

        public ShapeSizeForm(ShapeSizeSelection shapes, Settings settings, IWin32Window owner)
            : base(Strings.T("shapesize.title"), owner)
        {
            _shapes = shapes;
            _many = shapes.Count > 1;
            _widthStart = Put(_width, shapes.FirstWidth);
            _heightStart = Put(_height, shapes.FirstHeight);
            _width.Box.MaxLength = _height.Box.MaxLength = 12;
            _width.Box.AccessibleName = Strings.T("shapesize.width");
            _height.Box.AccessibleName = Strings.T("shapesize.height");
            _width.Box.TextChanged += delegate { Typed(true); };
            _height.Box.TextChanged += delegate { Typed(false); };
            _width.Box.KeyDown += delegate(object s, KeyEventArgs e) { Step(_width, e); };
            _height.Box.KeyDown += delegate(object s, KeyEventArgs e) { Step(_height, e); };
            _lock.Text = Strings.T("shapesize.lock");
            _lock.Checked = settings.ShapeLockRatio;
            _lock.CheckedChanged += delegate { ShowButtons(); Follow(); Changed(); };
            _sameWidth.Text = Strings.T("shapesize.same.width");
            _sameHeight.Text = Strings.T("shapesize.same.height");
            _sameSize.Text = Strings.T("shapesize.same.size");
            _lockButton.Text = Strings.T("shapesize.lock.short");
            _sameWidth.Click += delegate { Press(Match.Width); };
            _sameHeight.Click += delegate { Press(Match.Height); };
            _sameSize.Click += delegate { Press(Match.Size); };
            _lockButton.Click += delegate { _lock.Checked = !_lock.Checked; };
            _tips.SetToolTip(_sameWidth, Strings.T("shapesize.same.width.tip"));
            _tips.SetToolTip(_sameHeight, Strings.T("shapesize.same.height.tip"));
            _tips.SetToolTip(_sameSize, Strings.T("shapesize.same.size.tip"));
            _tips.SetToolTip(_lockButton, Strings.T("shapesize.lock"));
            foreach (FlatButton b in new[] { _sameWidth, _sameHeight, _sameSize, _lockButton }) { b.Visible = _many; b.BackColor = Color.White; }
            _lock.Visible = !_many;             // the Lock Proportions button stands in for it
            ShowButtons();
            _ok.Primary = true;
            _ok.Text = Strings.T("picker.ok");
            _ok.Click += delegate { Accept(); };
            _cancel.Text = Strings.T("picker.cancel");
            _cancel.Click += delegate { DialogResult = DialogResult.Cancel; };
            Controls.AddRange(new Control[] { _width, _height, _lock, _sameWidth, _sameHeight, _lockButton, _sameSize, _cancel, _ok });
        }

        /// <summary>Whether the proportions were locked when the window closed (to remember).</summary>
        public bool KeepRatio { get { return _lock.Checked; } }

        /// <summary>The buttons under the fields, pressed as the user would (for the tests).</summary>
        internal void PressSameWidth() { Press(Match.Width); }
        internal void PressSameHeight() { Press(Match.Height); }
        internal void PressSameSize() { Press(Match.Size); }
        internal void PressLock() { _lock.Checked = !_lock.Checked; }

        /// <summary>Types into the width (true) or height field, as the user would (for the tests).</summary>
        internal void TypeInto(bool width, string text) { (width ? _width : _height).Box.Text = text; }

        /// <summary>
        /// A button under the fields: the others take that much of the first shape at once (pressed
        /// again, it lets go). The fields go back to the first shape's size, which it keeps: a button
        /// is a size of its own, not added to one typed before.
        /// </summary>
        private void Press(Match match)
        {
            _match = _match == match ? Match.None : match;
            Put(_width, _shapes.FirstWidth);
            Put(_height, _shapes.FirstHeight);
            if (_match == Match.Width) _lead = true;
            else if (_match == Match.Height) _lead = false;
            _invalid = false;
            ShowButtons();
            Changed();
        }

        private void ShowButtons()
        {
            _sameWidth.Selected = _match == Match.Width;
            _sameHeight.Selected = _match == Match.Height;
            _sameSize.Selected = _match == Match.Size;
            _lockButton.Selected = _lock.Checked;
            foreach (FlatButton b in new[] { _sameWidth, _sameHeight, _sameSize, _lockButton }) b.Invalidate();
        }

        /// <summary>A side of the first shape for the others; nothing when it has none (a straight line).</summary>
        private static SizeEntry Same(double points) { return points > 0 ? SizeEntry.Points(points) : SizeEntry.None; }

        // ------------------------------------------------------------ values

        private string Put(FieldBox field, double points)
        {
            string text = ShapeSizeSelection.Cm(points);
            _exact[text] = points;
            _filling = true;
            field.Box.Text = text;
            _filling = false;
            return text;
        }

        /// <summary>What a field says: not given when it shows what it showed at first, else a length or a percentage.</summary>
        private bool Read(FieldBox field, string start, out SizeEntry entry)
        {
            string text = field.Box.Text.Trim();
            entry = SizeEntry.None;
            if (text == start) return true;
            double exact;
            if (_exact.TryGetValue(text, out exact)) { entry = SizeEntry.Points(exact); return true; }
            return ShapeSizeSelection.TryParse(text, out entry);
        }

        /// <summary>The size typed, as the owner applies it; false while a field holds something that is not a size.</summary>
        public bool TryGet(out SizeEntry width, out SizeEntry height, out bool keepRatio, out bool lead)
        {
            keepRatio = _lock.Checked;
            lead = _lead;
            if (_match != Match.None)
            {
                width = _match == Match.Height ? SizeEntry.None : Same(_shapes.FirstWidth);
                height = _match == Match.Width ? SizeEntry.None : Same(_shapes.FirstHeight);
                if (_match == Match.Size) keepRatio = false;        // both sides, whatever the proportions
                return true;
            }
            bool w = Read(_width, _widthStart, out width), h = Read(_height, _heightStart, out height);
            if (keepRatio) return lead ? w : h;          // the other field only shows what follows
            return w && h;
        }

        private void Typed(bool inWidth)
        {
            if (_filling) return;
            if (_match != Match.None) { _match = Match.None; ShowButtons(); }      // typing a size puts the button's aside
            _lead = inWidth;
            if (_invalid) { _invalid = false; Invalidate(); }
            Follow();
            Changed();
        }

        /// <summary>With the proportions locked, the other field shows what the first shape gets.</summary>
        private void Follow()
        {
            if (!_lock.Checked) return;
            SizeEntry width, height;
            bool keep, lead;
            if (!TryGet(out width, out height, out keep, out lead)) return;
            SizeEntry given = lead ? width : height;
            FieldBox other = lead ? _height : _width;
            if (!given.Given) { Put(other, lead ? _shapes.FirstHeight : _shapes.FirstWidth); return; }
            if (given.Percent)
            {
                _filling = true;
                other.Box.Text = (lead ? _width : _height).Box.Text.Trim();
                _filling = false;
                return;
            }
            double[] after = _shapes.FirstAfter(width, height, true, lead);
            Put(other, lead ? after[1] : after[0]);
        }

        private void Changed()
        {
            SizeEntry w, h;
            bool keep, lead;
            if (TryGet(out w, out h, out keep, out lead) && SizeTyped != null) SizeTyped(this, EventArgs.Empty);
            Invalidate();
        }

        /// <summary>Up and Down: 0.1 cm (1 cm with Shift), or 1 % for a percentage.</summary>
        private void Step(FieldBox field, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
            e.Handled = e.SuppressKeyPress = true;
            string text = field.Box.Text.Trim();
            int sign = e.KeyCode == Keys.Up ? 1 : -1;
            SizeEntry entry;
            double exact;
            if (_exact.TryGetValue(text, out exact)) entry = SizeEntry.Points(exact);
            else if (!ShapeSizeSelection.TryParse(text, out entry) || !entry.Given) return;
            string next;
            if (entry.Percent)
            {
                double p = Math.Round(entry.Value * 100) + sign;
                if (p < 1) return;
                next = p.ToString("0", CultureInfo.InvariantCulture) + "%";
            }
            else
            {
                double step = e.Shift ? 1 : 0.1;
                double cm = entry.Value * 2.54 / 72;
                cm = sign > 0 ? Math.Floor(cm / step + 1e-6) * step + step : Math.Ceiling(cm / step - 1e-6) * step - step;
                double points = cm * 72 / 2.54;
                if (points < ShapeSizeSelection.MinPoints - 1e-9 || points > ShapeSizeSelection.MaxPoints) return;
                next = cm.ToString("0.##", CultureInfo.InvariantCulture);
            }
            field.Box.Text = next;
            field.Box.SelectAll();
        }

        private void Accept()
        {
            SizeEntry w, h;
            bool keep, lead;
            if (!TryGet(out w, out h, out keep, out lead))
            {
                _invalid = true;
                Invalidate();
                FieldBox wrong = keep ? (lead ? _width : _height) : (Read(_width, _widthStart, out w) ? _height : _width);
                wrong.Box.Focus();
                wrong.Box.SelectAll();
                return;
            }
            DialogResult = DialogResult.OK;
        }

        // ------------------------------------------------------------ window

        protected override Size LogicalSize { get { return new Size(W, H + (_many ? ManyExtra : 0)); } }

        private int HintY { get { return HintTop + (_many ? ManyExtra : 0); } }

        protected override void LayoutControls()
        {
            _labelFont = Look.Font(12.5f, FontStyle.Regular);
            _fieldFont = Look.Font(13.5f, FontStyle.Regular);
            _buttonFont = Look.Font(13.5f, FontStyle.Regular);
            _smallFont = Look.Font(12, FontStyle.Regular);
            _width.Font = _height.Font = _fieldFont;
            _width.SetBounds(Look.S(Pad), Look.S(FieldTop), Look.S(Field), Look.S(34));
            _height.SetBounds(Look.S(Pad + Field + Cross), Look.S(FieldTop), Look.S(Field), Look.S(34));
            _lock.Font = _fieldFont;
            _lock.SetBounds(Look.S(Pad), Look.S(LockTop), Look.S(W - 2 * Pad), Look.S(26));
            int right = Pad + Field + Cross;
            _sameWidth.SetBounds(Look.S(Pad), Look.S(GridTop), Look.S(Field), Look.S(ButtonH));
            _sameHeight.SetBounds(Look.S(right), Look.S(GridTop), Look.S(Field), Look.S(ButtonH));
            _lockButton.SetBounds(Look.S(Pad), Look.S(GridTop + GridStep), Look.S(Field), Look.S(ButtonH));
            _sameSize.SetBounds(Look.S(right), Look.S(GridTop + GridStep), Look.S(Field), Look.S(ButtonH));
            foreach (FlatButton b in new[] { _sameWidth, _sameHeight, _sameSize, _lockButton }) b.Font = _labelFont;
            _ok.Font = _cancel.Font = _buttonFont;
            PlaceBarButtons(_cancel, _ok, _buttonFont);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);                     // beside the shapes when KeepClear is set
            ActiveControl = _width.Box;
            _width.Box.SelectAll();
        }

        private bool _watching;

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_watching) return;
            _watching = true;
            HostIdle.Watch(true);               // so that the slide follows the typing at once, not a second later
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            if (_watching) HostIdle.Watch(false);
            _watching = false;
            base.OnFormClosed(e);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (DialogKeys.Handle(this, e, _cancel)) return;
            if (e.KeyCode == Keys.Enter) { Accept(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; e.Handled = e.SuppressKeyPress = true; }
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            PaintChrome(g);
            string first = Strings.T("shapesize.current", ShapeSizeSelection.Cm(_shapes.FirstWidth), ShapeSizeSelection.Cm(_shapes.FirstHeight));
            if (_shapes.Count > 1) first = Strings.T("shapesize.current.many", _shapes.Count, ShapeSizeSelection.Cm(_shapes.FirstWidth), ShapeSizeSelection.Cm(_shapes.FirstHeight));
            Draw(g, first, _labelFont, Pad, 58, Look.TextSoft);
            Draw(g, Strings.T("shapesize.width"), _labelFont, Pad, FieldTop - 22, Look.TextSoft);
            Draw(g, Strings.T("shapesize.height"), _labelFont, Pad + Field + Cross, FieldTop - 22, Look.TextSoft);
            TextRenderer.DrawText(g, "×", _fieldFont, new Rectangle(Look.S(Pad + Field), Look.S(FieldTop), Look.S(Cross), Look.S(34)), Look.TextSoft,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | Plain);

            SizeEntry w, h;
            bool keep, lead;
            bool valid = TryGet(out w, out h, out keep, out lead);
            if (!valid && _invalid) Draw(g, Strings.T("shapesize.invalid"), _labelFont, Pad, HintY, Look.Danger);
            else if (!valid) Draw(g, Strings.T("shapesize.invalid"), _labelFont, Pad, HintY, Color.FromArgb(150, 150, 150));
            else Draw(g, Strings.T(HintKey()), _labelFont, Pad, HintY, Look.TextSoft);
            Draw(g, Strings.T("shapesize.note"), _smallFont, Pad, HintY + 26, Color.FromArgb(150, 150, 150));
        }

        /// <summary>What the window does to the shapes, in a line.</summary>
        private string HintKey()
        {
            if (!_many) return "shapesize.hint";
            bool keep = _lock.Checked;
            switch (_match)
            {
                case Match.Size: return "shapesize.hint.same.size";
                case Match.Width: return keep ? "shapesize.hint.same.width.lock" : "shapesize.hint.same.width";
                case Match.Height: return keep ? "shapesize.hint.same.height.lock" : "shapesize.hint.same.height";
            }
            return keep ? "shapesize.hint.many.lock" : "shapesize.hint.many";
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_watching) HostIdle.Watch(false);
                _watching = false;
                foreach (Font f in new[] { _labelFont, _fieldFont, _buttonFont, _smallFont }) if (f != null) f.Dispose();
                _tips.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
