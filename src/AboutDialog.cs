using System;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Net;
using System.Threading;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// About the add-in: what it is, its version, author, home page and licence, and updating in place: check GitHub for
    /// a newer release, download and check its installer, and start it; the installer upgrades once PowerPoint is closed.
    /// </summary>
    internal sealed class AboutForm : LitchiForm
    {
        private const int W = 520, H = 420;
        private const int RowsTop = 190, RowH = 26, UpdateTop = 296;

        private enum State { Idle, Checking, Latest, Available, Downloading, Ready, Failed }

        private readonly FlatButton _close = new FlatButton(), _action = new FlatButton();
        private readonly LinkLabel _home = new LinkLabel(), _notes = new LinkLabel();
        private readonly bool _checkAtOnce;
        private Font _nameFont, _font, _buttonFont;

        private State _state = State.Idle;
        private State _failedAt;            // what "Try again" does again: check or download
        private ReleaseInfo _release;
        private string _error;
        private float _progress;
        private volatile bool _cancel;
        private int _lastPercent = -1;

        /// <param name="checkAtOnce">Look for a newer version as soon as the window opens (the ribbon's Check for Updates).</param>
        public AboutForm(bool checkAtOnce, IWin32Window owner) : base(Strings.T("about.title"), owner)
        {
            _checkAtOnce = checkAtOnce;
            _close.Text = Strings.T("about.close");
            _close.Click += delegate { DialogResult = DialogResult.Cancel; };
            _action.Primary = true;
            _action.Click += delegate { OnAction(); };

            SetUpLink(_home, Updater.HomePage.Replace("https://", ""), delegate { Open(Updater.HomePage); });
            SetUpLink(_notes, Strings.T("update.notes"), delegate { if (_release != null) Open(_release.PageUrl); });
            _notes.Visible = false;
            Controls.Add(_close);
            Controls.Add(_action);
            GoTo(State.Idle);
        }

        private void SetUpLink(LinkLabel l, string text, LinkLabelLinkClickedEventHandler click)
        {
            l.Text = text;
            l.AutoSize = true;
            l.BackColor = Color.White;
            l.LinkColor = Look.Accent;
            l.ActiveLinkColor = Look.AccentPressed;
            l.VisitedLinkColor = Look.Accent;
            l.LinkBehavior = LinkBehavior.HoverUnderline;
            l.UseMnemonic = false;
            l.LinkClicked += click;
            Controls.Add(l);
        }

        protected override Size LogicalSize { get { return new Size(W, H); } }

        protected override void LayoutControls()
        {
            _nameFont = Look.Font(20, FontStyle.Bold);
            _font = Look.Font(13, FontStyle.Regular);
            _buttonFont = Look.Font(13.5f, FontStyle.Regular);
            _home.Font = _notes.Font = _font;
            // a link label leaves a little room before its text, which the text drawn beside it does not
            int room = (TextRenderer.MeasureText(_home.Text, _font).Width - TextRenderer.MeasureText(_home.Text, _font, Size.Empty, TextFormatFlags.NoPadding).Width) / 2;
            _home.Location = new Point(Look.S(Column) - room, Look.S(RowsTop + RowH));
            _notes.Location = new Point(Look.S(Column) - room, Look.S(UpdateTop + 26));
            _close.Font = _action.Font = _buttonFont;
            _close.BackColor = _action.BackColor = Look.Bar;
            PlaceButtons();
        }

        /// <summary>Where the values start, right of their captions.</summary>
        private const int Column = 100;

        /// <summary>Close, then the action button, as wide as its text needs, at the right end of the bar.</summary>
        private void PlaceButtons()
        {
            if (_buttonFont == null) return;
            int by = H - BarH + (BarH - 36) / 2;
            int aw = Math.Max(Look.S(96), TextRenderer.MeasureText(_action.Text, _buttonFont).Width + Look.S(36));
            int right = Look.S(W - Pad);
            _action.SetBounds(right - aw, Look.S(by), aw, Look.S(36));
            _close.SetBounds(right - aw - Look.S(10) - Look.S(96), Look.S(by), Look.S(96), Look.S(36));
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            ActiveControl = _action;
            if (_checkAtOnce) Check();
        }

        // ------------------------------------------------------------ the steps

        private void OnAction()
        {
            switch (_state)
            {
                case State.Idle:
                case State.Latest: Check(); break;
                case State.Available: Download(); break;
                case State.Ready: DialogResult = DialogResult.OK; break;
                case State.Failed: if (_failedAt == State.Downloading && _release != null) Download(); else Check(); break;
            }
        }

        private void Check()
        {
            GoTo(State.Checking);
            Run(delegate
            {
                ReleaseInfo r = Updater.Latest();
                return (Action)delegate
                {
                    _release = r;
                    GoTo(Updater.IsNewer(r.Version, Updater.Current) ? State.Available : State.Latest);
                };
            }, State.Checking);
        }

        private void Download()
        {
            ReleaseInfo r = _release;
            _progress = 0;
            _lastPercent = -1;
            GoTo(State.Downloading);
            Run(delegate
            {
                string path = Updater.Download(r, Progress, delegate { return _cancel; });
                return (Action)delegate
                {
                    try { Updater.StartInstaller(path); }
                    catch (Exception ex)
                    {
                        // the user said no to Windows, or something stopped it: the file is there to run by hand
                        Fail(Strings.T("update.err.start", path, ex.Message), State.Downloading);
                        try { Process.Start("explorer.exe", "/select,\"" + path + "\""); } catch { }
                        return;
                    }
                    GoTo(State.Ready);
                };
            }, State.Downloading);
        }

        private void Progress(long done, long total)
        {
            int percent = total > 0 ? (int)(done * 100 / total) : -1;
            if (percent == _lastPercent) return;
            _lastPercent = percent;
            Post(delegate
            {
                _progress = total > 0 ? Math.Min(1f, (float)done / total) : 0;
                Invalidate();
            });
        }

        /// <summary>Runs <paramref name="work"/> off the window's thread; what it returns is then done on it.</summary>
        private void Run(Func<Action> work, State step)
        {
            var t = new Thread(delegate ()
            {
                Action then;
                try { then = work(); }
                catch (OperationCanceledException) { return; }
                catch (WebException ex) { then = delegate { Fail(Strings.T("update.err.net", Reason(ex)), step); }; }
                catch (InvalidDataException) { then = delegate { Fail(Strings.T("update.err.bad"), step); }; }
                catch (Exception ex) { then = delegate { Fail(Strings.T("update.err.other", ex.Message), step); }; }
                Post(then);
            });
            t.IsBackground = true;
            t.Name = "Litchi update";
            t.Start();
        }

        private static string Reason(WebException ex)
        {
            var resp = ex.Response as HttpWebResponse;
            if (resp != null) return (int)resp.StatusCode + " " + resp.StatusDescription;
            return ex.Message;
        }

        private void Post(Action a)
        {
            try
            {
                if (!IsDisposed && IsHandleCreated) BeginInvoke((MethodInvoker)delegate { if (!IsDisposed) a(); });
            }
            catch (InvalidOperationException) { }       // closed meanwhile
        }

        private void Fail(string message, State step)
        {
            _error = message;
            _failedAt = step;
            GoTo(State.Failed);
        }

        private void GoTo(State s)
        {
            _state = s;
            switch (s)
            {
                case State.Idle: case State.Latest: case State.Checking: _action.Text = Strings.T("update.check"); break;
                case State.Available: _action.Text = Strings.T("update.install", Updater.Text(_release.Version)); break;
                case State.Downloading: _action.Text = Strings.T("update.downloading.button"); break;
                case State.Ready: _action.Text = Strings.T("update.ok"); break;
                case State.Failed: _action.Text = Strings.T("update.retry"); break;
            }
            _action.Enabled = s != State.Checking && s != State.Downloading;
            _notes.Visible = s == State.Available;
            PlaceButtons();
            Invalidate();
            if (_action.Enabled && IsHandleCreated) ActiveControl = _action;
        }

        /// <summary>The line under "Update" for the state the window is in.</summary>
        private string Status()
        {
            string current = Updater.Text(Updater.Current);
            switch (_state)
            {
                case State.Checking: return Strings.T("update.checking");
                case State.Latest: return Strings.T("update.latest", current);
                case State.Available: return Strings.T("update.available", Updater.Text(_release.Version), current);
                case State.Downloading: return _lastPercent >= 0 ? Strings.T("update.downloading", Updater.Text(_release.Version), _lastPercent) : Strings.T("update.downloading.start", Updater.Text(_release.Version));
                case State.Ready: return Strings.T("update.ready", Updater.Text(_release.Version));
                case State.Failed: return _error;
                default: return Strings.T("update.idle", current);
            }
        }

        private static void Open(string url)
        {
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); } catch { }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            _cancel = true;         // a download stops; the file it had begun is deleted
            base.OnFormClosing(e);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (DialogKeys.Handle(this, e, _close)) return;
            if (e.KeyCode == Keys.Enter && _action.Enabled) { _action.PerformClick(); e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; e.Handled = e.SuppressKeyPress = true; }
            base.OnKeyDown(e);
        }

        // ------------------------------------------------------------ painting

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            PaintChrome(g);
            DrawEmblem(g, Look.S(Pad), Look.S(64), Look.S(52));
            Draw(g, "Litchi PPT Tool", _nameFont, 90, 64, Look.Text);
            Draw(g, Strings.T("about.version", Updater.Text(Updater.Current)), _font, 92, 96, Look.TextSoft);
            TextRenderer.DrawText(g, Strings.T("about.desc"), _font, new Rectangle(Look.S(Pad), Look.S(134), Look.S(W - 2 * Pad), Look.S(44)), Look.Text,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);

            string[] captions = { Strings.T("about.author"), Strings.T("about.home"), Strings.T("about.license") };
            for (int i = 0; i < captions.Length; i++) Draw(g, captions[i], _font, Pad, RowsTop + i * RowH, Look.TextSoft);
            Draw(g, "Avopears", _font, Column, RowsTop, Look.Text);
            Draw(g, Strings.T("about.license.text"), _font, Column, RowsTop + 2 * RowH, Look.Text);

            using (var pen = new Pen(Look.Line, 1f)) g.DrawLine(pen, Look.S(Pad), Look.S(UpdateTop - 16), Look.S(W - Pad), Look.S(UpdateTop - 16));
            Draw(g, Strings.T("about.update"), _font, Pad, UpdateTop, Look.TextSoft);
            Color color = _state == State.Failed ? Look.Danger : _state == State.Available || _state == State.Ready ? Color.FromArgb(16, 124, 16) : Look.Text;
            TextRenderer.DrawText(g, Status(), _font, new Rectangle(Look.S(Column), Look.S(UpdateTop), Look.S(W - Pad - Column), Look.S(H - BarH - UpdateTop - 8)), color,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);

            if (_state == State.Downloading)
            {
                var track = new RectangleF(Look.S(Column), Look.S(UpdateTop + 30), Look.S(W - Pad - Column), Look.S(6));
                using (GraphicsPath p = Look.Round(track, track.Height / 2))
                using (var b = new SolidBrush(Color.FromArgb(232, 232, 232))) g.FillPath(b, p);
                if (_progress > 0)
                    using (GraphicsPath p = Look.Round(new RectangleF(track.X, track.Y, Math.Max(track.Height, track.Width * _progress), track.Height), track.Height / 2))
                    using (var b = new SolidBrush(Look.Accent)) g.FillPath(b, p);
            }
        }

        /// <summary>The add-in's emblem, as on the installer: a sheet of paper with an accent band.</summary>
        private static void DrawEmblem(Graphics g, int x, int y, int size)
        {
            GraphicsState state = g.Save();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TranslateTransform(x, y);
            float k = size / 32f;
            g.ScaleTransform(k, k);
            using (var page = new GraphicsPath())
            {
                page.AddPolygon(new[] { new PointF(6.5f, 1.5f), new PointF(19.5f, 1.5f), new PointF(26.5f, 8.5f), new PointF(26.5f, 30.5f), new PointF(6.5f, 30.5f) });
                g.FillPath(Brushes.White, page);
                using (var pen = new Pen(Color.FromArgb(150, 150, 150), 0.8f)) g.DrawPath(pen, page);
            }
            using (var fold = new GraphicsPath())
            {
                fold.AddPolygon(new[] { new PointF(19.5f, 1.5f), new PointF(19.5f, 8.5f), new PointF(26.5f, 8.5f) });
                using (var b = new SolidBrush(Color.FromArgb(222, 222, 222))) g.FillPath(b, fold);
                using (var pen = new Pen(Color.FromArgb(150, 150, 150), 0.8f)) g.DrawPath(pen, fold);
            }
            using (var pen = new Pen(Color.FromArgb(165, 165, 165), 0.8f) { DashPattern = new[] { 2f, 1.5f } })
                g.DrawRectangle(pen, 10.5f, 6.5f, 7f, 5f);
            using (GraphicsPath band = Look.Round(new RectangleF(1.5f, 14.5f, 25f, 12f), 2.2f))
            using (var b = new SolidBrush(Look.Accent)) g.FillPath(b, band);
            using (var font = new Font("Segoe UI", 7.6f, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var fmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.DrawString("PPT", font, Brushes.White, new RectangleF(1.5f, 14.5f, 25f, 12.6f), fmt);
            }
            g.Restore(state);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _cancel = true;
                foreach (Font f in new[] { _nameFont, _font, _buttonFont }) if (f != null) f.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
