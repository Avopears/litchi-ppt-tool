using System;
using System.Drawing;
using System.Globalization;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// Asks for one number in points that is not in a drop-down list: "More Weights…",
    /// "Custom Radius…" and "More Sizes…" all open this window. Up / Down step the number;
    /// a value outside the range turns the hint red instead of closing the window.
    /// </summary>
    internal sealed class NumberForm : LitchiForm
    {
        private const int W = 360;

        private readonly FieldBox _field = new FieldBox();
        private readonly FlatButton _ok = new FlatButton(), _cancel = new FlatButton();
        private readonly string _caption, _hint;
        private readonly float _min, _max, _step;
        private readonly string _initialText;
        private readonly float _initial;
        private Font _labelFont, _fieldFont;
        private bool _invalid;

        /// <summary>The number entered, in points.</summary>
        public float Value { get; private set; }

        /// <param name="initial">What the field shows at first; NaN leaves it empty (a selection with mixed values).</param>
        public NumberForm(string title, string caption, string hint, float min, float max, float step, float initial, IWin32Window owner)
            : base(title, owner)
        {
            _caption = caption;
            _hint = hint;
            _min = min;
            _max = max;
            _step = step;
            _initial = Value = initial;
            // the field shows a rounded number; taking it unchanged keeps the exact value it stands for
            _initialText = float.IsNaN(initial) ? "" : Format(initial);

            _field.Box.MaxLength = 10;
            _field.Box.AccessibleName = caption;
            _field.Box.AccessibleDescription = hint;
            _field.Box.Text = _initialText;
            _field.Box.TextChanged += delegate { if (_invalid) { _invalid = false; Invalidate(); } };
            _field.Box.KeyDown += delegate(object s, KeyEventArgs e) { Step(e); };
            _ok.Primary = true;
            _ok.Text = Strings.T("picker.ok");
            _ok.Click += delegate { Accept(); };
            _cancel.Text = Strings.T("picker.cancel");
            _cancel.Click += delegate { DialogResult = DialogResult.Cancel; };
            Controls.AddRange(new Control[] { _field, _cancel, _ok });
        }

        /// <summary>A number as the add-in shows it: up to two decimals, a dot as decimal separator.</summary>
        public static string Format(float points)
        {
            return points.ToString("0.##", CultureInfo.InvariantCulture);
        }

        private bool TryRead(out float value)
        {
            string text = _field.Box.Text.Trim();
            if (text.Length > 0 && text == _initialText) { value = _initial; return true; }
            return StyleTools.TryParsePoints(text, _min, _max, out value);
        }

        private void Accept()
        {
            float value;
            if (!TryRead(out value))
            {
                _invalid = true;
                Invalidate();
                _field.Box.Focus();
                _field.Box.SelectAll();
                return;
            }
            Value = value;
            DialogResult = DialogResult.OK;
        }

        private void Step(KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Up && e.KeyCode != Keys.Down) return;
            float value;
            if (!TryRead(out value)) value = e.KeyCode == Keys.Up ? _min - _step : _max + _step;
            // to the next multiple of the step, so that 10.3 goes to 11 and 10, not to 11.3 and 9.3
            double steps = value / _step;
            steps = e.KeyCode == Keys.Up ? Math.Floor(steps + 1e-6) + 1 : Math.Ceiling(steps - 1e-6) - 1;
            float next = (float)Math.Max(_min, Math.Min(_max, steps * _step));
            _field.Box.Text = Format(next);
            _field.Box.SelectAll();
            e.Handled = e.SuppressKeyPress = true;
        }

        protected override Size LogicalSize { get { return new Size(W, 214); } }

        protected override void LayoutControls()
        {
            _labelFont = Look.Font(12.5f, FontStyle.Regular);
            _fieldFont = Look.Font(13.5f, FontStyle.Regular);
            _field.Font = _fieldFont;
            _field.SetBounds(Look.S(Pad), Look.S(84), Look.S(W - 2 * Pad), Look.S(34));
            PlaceBarButtons(_cancel, _ok, _fieldFont);
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            ActiveControl = _field.Box;
            _field.Box.SelectAll();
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
            PaintChrome(e.Graphics);
            Draw(e.Graphics, _caption, _labelFont, Pad, 62, Look.TextSoft);
            Draw(e.Graphics, _hint, _labelFont, Pad, 128, _invalid ? Look.Danger : Color.FromArgb(150, 150, 150));
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_labelFont != null) _labelFont.Dispose();
                if (_fieldFont != null) _fieldFont.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
