using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// One number of the 3-D group, in points, with the slide following while the user types:
    /// the depth (Thickness), the height (Height) and the gap between stacked objects (Stack with
    /// Gaps). A field the user has not changed means "leave it". Up and Down step 1 pt (10 with
    /// Shift), or 1 % for a percentage.
    /// </summary>
    internal sealed class ThreeDValueForm : LitchiForm
    {
        /// <summary>What the window shows and takes.</summary>
        internal sealed class Spec
        {
            public string Title, Current, Caption, Hint, Invalid, Note;
            /// <summary>A check box under the field; null for none.</summary>
            public string Check;
            public bool CheckOn;
            /// <summary>What the field shows at first, in points.</summary>
            public double Start;
            /// <summary>Whether the field starts as a change (the stacking gap): Enter alone applies it.</summary>
            public bool StartGiven;
            public double Min, Max;
            public bool Percent;
            /// <summary>Shown in orange under the note: the objects face the viewer, nothing can be seen yet.</summary>
            public string Warning;
            /// <summary>
            /// Where the top and the bottom of the (first) object would be with the value typed and the check box as it
            /// is: {top, bottom} in points from the ground, shown beside the field; null for none.
            /// </summary>
            public Func<SizeEntry, bool, double[]> Faces;
            /// <summary>Above those two, for several objects: whose they are.</summary>
            public string FacesOf;
        }

        private const int W = 420;
        private const int FieldTop = 110, Field = 170, CheckTop = 162;

        private readonly Spec _spec;
        private readonly FieldBox _field = new FieldBox();
        private readonly CheckLine _check;
        private readonly FlatButton _ok = new FlatButton(), _cancel = new FlatButton();
        private readonly string _start;
        private readonly Dictionary<string, double> _exact = new Dictionary<string, double>();
        private Font _labelFont, _fieldFont, _buttonFont, _smallFont;
        private bool _filling, _invalid;

        /// <summary>Raised whenever the field holds a value (or the check box changes): the owner shows it on the slide.</summary>
        public event EventHandler ValueTyped;

        public ThreeDValueForm(Spec spec, IWin32Window owner)
            : base(spec.Title, owner)
        {
            _spec = spec;
            _start = ThreeDSelection.Pt(spec.Start);
            _exact[_start] = spec.Start;
            _filling = true;
            _field.Box.Text = _start;
            _filling = false;
            _field.Box.MaxLength = 14;
            _field.Box.AccessibleName = spec.Caption;
            _field.Box.TextChanged += delegate { Typed(); };
            _field.Box.KeyDown += delegate(object s, KeyEventArgs e) { Step(e); };
            var controls = new List<Control> { _field };
            if (spec.Check != null)
            {
                _check = new CheckLine { Text = spec.Check, Checked = spec.CheckOn };
                _check.CheckedChanged += delegate { Changed(); };
                controls.Add(_check);
            }
            _ok.Primary = true;
            _ok.Text = Strings.T("picker.ok");
            _ok.Click += delegate { Accept(); };
            _cancel.Text = Strings.T("picker.cancel");
            _cancel.Click += delegate { DialogResult = DialogResult.Cancel; };
            controls.Add(_cancel);
            controls.Add(_ok);
            Controls.AddRange(controls.ToArray());
        }

        /// <summary>Whether the check box was ticked when the window closed.</summary>
        public bool Checked { get { return _check != null && _check.Checked; } }

        /// <summary>The value typed; not given while the field shows what it showed at first. False while it is not a value.</summary>
        public bool TryGet(out SizeEntry entry)
        {
            string text = _field.Box.Text.Trim();
            entry = SizeEntry.None;
            double exact;
            if (text == _start)
            {
                if (_spec.StartGiven) entry = SizeEntry.Points(_spec.Start);
                return true;
            }
            if (_exact.TryGetValue(text, out exact)) { entry = SizeEntry.Points(exact); return true; }
            return ThreeDSelection.TryParse(text, _spec.Percent, _spec.Min, _spec.Max, out entry);   // empty: leave it
        }

        private void Typed()
        {
            if (_filling) return;
            if (_invalid) { _invalid = false; Invalidate(); }
            Changed();
        }

        private void Changed()
        {
            SizeEntry e;
            if (TryGet(out e) && ValueTyped != null) ValueTyped(this, EventArgs.Empty);
            Invalidate();
        }

        /// <summary>Up and Down: 1 pt (10 pt with Shift), or 1 % for a percentage.</summary>
        private void Step(KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
            e.Handled = e.SuppressKeyPress = true;
            string text = _field.Box.Text.Trim();
            int sign = e.KeyCode == Keys.Up ? 1 : -1;
            SizeEntry entry;
            double exact;
            if (_exact.TryGetValue(text, out exact)) entry = SizeEntry.Points(exact);
            else if (text.Length == 0) entry = SizeEntry.Points(0);
            else if (!ThreeDSelection.TryParse(text, _spec.Percent, double.MinValue, double.MaxValue, out entry) || !entry.Given) return;
            string next;
            if (entry.Percent)
            {
                double p = Math.Round(entry.Value * 100) + sign;
                if (p < 0) return;
                next = p.ToString("0", CultureInfo.InvariantCulture) + "%";
            }
            else
            {
                double step = e.Shift ? 10 : 1;
                double v = entry.Value;
                v = sign > 0 ? Math.Floor(v / step + 1e-6) * step + step : Math.Ceiling(v / step - 1e-6) * step - step;
                v = Math.Max(_spec.Min, Math.Min(_spec.Max, v));
                next = ThreeDSelection.Pt(v);
            }
            _field.Box.Text = next;
            _field.Box.SelectAll();
        }

        private void Accept()
        {
            SizeEntry e;
            if (!TryGet(out e))
            {
                _invalid = true;
                Invalidate();
                _field.Box.Focus();
                _field.Box.SelectAll();
                return;
            }
            DialogResult = DialogResult.OK;
        }

        // ------------------------------------------------------------ window

        private int HintTop { get { return _check != null ? 204 : CheckTop; } }

        protected override Size LogicalSize
        {
            get { return new Size(W, HintTop + 26 + 22 + (_spec.Warning != null ? 26 : 0) + 24 + BarH); }
        }

        protected override void LayoutControls()
        {
            _labelFont = Look.Font(12.5f, FontStyle.Regular);
            _fieldFont = Look.Font(13.5f, FontStyle.Regular);
            _buttonFont = Look.Font(13.5f, FontStyle.Regular);
            _smallFont = Look.Font(12, FontStyle.Regular);
            _field.Font = _fieldFont;
            _field.SetBounds(Look.S(Pad), Look.S(FieldTop), Look.S(Field), Look.S(34));
            if (_check != null)
            {
                _check.Font = _fieldFont;
                _check.SetBounds(Look.S(Pad), Look.S(CheckTop), Look.S(W - 2 * Pad), Look.S(26));
            }
            _ok.Font = _cancel.Font = _buttonFont;
            PlaceBarButtons(_cancel, _ok, _buttonFont);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            ActiveControl = _field.Box;
            _field.Box.SelectAll();
        }

        private bool _watching;

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (_watching) return;
            _watching = true;
            HostIdle.Watch(true);               // the slide follows the typing at once
            if (_spec.StartGiven) Changed();    // the gap shown is already the one to preview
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
            Draw(g, _spec.Current, _labelFont, Pad, 58, Look.TextSoft);
            Draw(g, _spec.Caption, _labelFont, Pad, FieldTop - 22, Look.TextSoft);
            SizeEntry v;
            bool valid = TryGet(out v);
            Color hint = !valid ? (_invalid ? Look.Danger : Color.FromArgb(150, 150, 150)) : Look.TextSoft;
            Draw(g, valid ? _spec.Hint : _spec.Invalid, _labelFont, Pad, HintTop, hint);
            Draw(g, _spec.Note, _smallFont, Pad, HintTop + 26, Color.FromArgb(150, 150, 150));
            if (_spec.Warning != null) Draw(g, _spec.Warning, _smallFont, Pad, HintTop + 52, Color.FromArgb(196, 98, 16));
            if (_spec.Faces != null && valid)
            {
                // the top and the bottom as they would be, beside the field, following the typing
                double[] faces = _spec.Faces(v, Checked);
                int x = Pad + Field + 18;
                if (_spec.FacesOf != null) Draw(g, _spec.FacesOf, _smallFont, x, FieldTop - 22, Color.FromArgb(150, 150, 150));
                Draw(g, Strings.T("faces.top", ThreeDSelection.Pt(faces[0])), _smallFont, x, FieldTop + 1, Look.TextSoft);
                Draw(g, Strings.T("faces.bottom", ThreeDSelection.Pt(faces[1])), _smallFont, x, FieldTop + 18, Look.TextSoft);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_watching) HostIdle.Watch(false);
                _watching = false;
                foreach (Font f in new[] { _labelFont, _fieldFont, _buttonFont, _smallFont }) if (f != null) f.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
