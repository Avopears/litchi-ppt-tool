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
        private readonly bool _checkAtOnce;
        private Font _nameFont, _font, _linkFont, _buttonFont;

        // the two links, drawn like the text around them (a LinkLabel puts its text a few pixels off that column):
        // where they are on the window, and which one the pointer is over (0 none, 1 home page, 2 what's new)
        private Rectangle _homeLink, _notesLink;
        private int _overLink;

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

            Controls.Add(_close);
            Controls.Add(_action);
            GoTo(State.Idle);
        }

        private static string HomeText { get { return Updater.HomePage.Replace("https://", ""); } }

        protected override Size LogicalSize { get { return new Size(W, H); } }

        protected override void LayoutControls()
        {
            _nameFont = Look.Font(20, FontStyle.Bold);
            _font = Look.Font(13, FontStyle.Regular);
            _linkFont = Look.Font(13, FontStyle.Underline);
            _buttonFont = Look.Font(13.5f, FontStyle.Regular);
            Size home = TextRenderer.MeasureText(HomeText, _font, Size.Empty, Plain), notes = TextRenderer.MeasureText(Strings.T("update.notes"), _font, Size.Empty, Plain);
            _homeLink = new Rectangle(new Point(Look.S(Column), Look.S(RowsTop + RowH)), home);
            _notesLink = new Rectangle(new Point(Look.S(Column), Look.S(UpdateTop + 26)), notes);
            _close.Font = _action.Font = _buttonFont;
            _close.BackColor = _action.BackColor = Look.Bar;
            PlaceButtons();
        }

        /// <summary>The link under the pointer: 1 home page, 2 what's new (only while a new version is offered), 0 none.</summary>
        private int LinkAt(Point p)
        {
            Rectangle home = _homeLink, notes = _notesLink;
            home.Inflate(Look.S(2), Look.S(3)); notes.Inflate(Look.S(2), Look.S(3));
            if (home.Contains(p)) return 1;
            if (_state == State.Available && notes.Contains(p)) return 2;
            return 0;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int over = LinkAt(e.Location);
            if (over == _overLink) return;
            _overLink = over;
            Cursor = over != 0 ? Cursors.Hand : Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            if (_overLink == 0) return;
            _overLink = 0;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left) return;
            int link = LinkAt(e.Location);
            if (link == 1) Open(Updater.HomePage);
            else if (link == 2 && _release != null) Open(_release.PageUrl);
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
                case State.Ready: AskToInstall(); break;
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
                    _downloaded = path;
                    GoTo(State.Ready);
                    BeginInvoke((MethodInvoker)AskToInstall);       // once the window shows the new state
                };
            }, State.Downloading);
        }

        /// <summary>
        /// The installer is downloaded and checked: asks whether to save and close PowerPoint now. If so, starts the
        /// installer (it waits for PowerPoint to end) and closes this window, telling the add-in to close PowerPoint.
        /// </summary>
        private void AskToInstall()
        {
            if (IsDisposed || _downloaded == null) return;
            using (var ask = new InstallPromptForm(Updater.Text(_release.Version), this))
                if (ask.ShowDialog(this) != DialogResult.OK) return;
            try { Updater.StartInstaller(_downloaded); }
            catch (Exception ex)
            {
                // something stopped it: the file is there to run by hand
                Fail(Strings.T("update.err.start", _downloaded, ex.Message), State.Downloading);
                try { Process.Start("explorer.exe", "/select,\"" + _downloaded + "\""); } catch { }
                return;
            }
            CloseAndInstall = true;
            DialogResult = DialogResult.OK;
        }

        private string _downloaded;

        /// <summary>True when the user chose to save and close PowerPoint so that the update installs now.</summary>
        public bool CloseAndInstall { get; private set; }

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
                case State.Ready: _action.Text = Strings.T("update.installnow"); break;
                case State.Failed: _action.Text = Strings.T("update.retry"); break;
            }
            _action.Enabled = s != State.Checking && s != State.Downloading;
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
            // the avocado's left edge on the text column below it, as tall as the name and the version beside it
            Avocado.Draw(g, new RectangleF(Look.S(Pad), Look.S(61), Look.S(60), Look.S(54)), true);
            Draw(g, "Litchi PPT Tool", _nameFont, 90, 64, Look.Text);
            Draw(g, Strings.T("about.version", Updater.Text(Updater.Current)), _font, 92, 96, Look.TextSoft);
            TextRenderer.DrawText(g, Strings.T("about.desc"), _font, new Rectangle(Look.S(Pad), Look.S(134), Look.S(W - 2 * Pad), Look.S(44)), Look.Text,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);

            string[] captions = { Strings.T("about.author"), Strings.T("about.home"), Strings.T("about.license") };
            for (int i = 0; i < captions.Length; i++) Draw(g, captions[i], _font, Pad, RowsTop + i * RowH, Look.TextSoft);
            Draw(g, "Avopears", _font, Column, RowsTop, Look.Text);
            DrawLink(g, HomeText, _homeLink, _overLink == 1);
            Draw(g, Strings.T("about.license.text"), _font, Column, RowsTop + 2 * RowH, Look.Text);

            using (var pen = new Pen(Look.Line, 1f)) g.DrawLine(pen, Look.S(Pad), Look.S(UpdateTop - 16), Look.S(W - Pad), Look.S(UpdateTop - 16));
            Draw(g, Strings.T("about.update"), _font, Pad, UpdateTop, Look.TextSoft);
            Color color = _state == State.Failed ? Look.Danger : _state == State.Available || _state == State.Ready ? Color.FromArgb(16, 124, 16) : Look.Text;
            TextRenderer.DrawText(g, Status(), _font, new Rectangle(Look.S(Column), Look.S(UpdateTop), Look.S(W - Pad - Column), Look.S(H - BarH - UpdateTop - 8)), color,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);
            if (_state == State.Available) DrawLink(g, Strings.T("update.notes"), _notesLink, _overLink == 2);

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

        /// <summary>A link: accent coloured, underlined while the pointer is over it, starting on the column like the text.</summary>
        private void DrawLink(Graphics g, string text, Rectangle at, bool over)
        {
            TextRenderer.DrawText(g, text, over ? _linkFont : _font, at.Location, over ? Look.AccentPressed : Look.Accent, Plain);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _cancel = true;
                foreach (Font f in new[] { _nameFont, _font, _linkFont, _buttonFont }) if (f != null) f.Dispose();
            }
            base.Dispose(disposing);
        }
    }

    /// <summary>
    /// "Install now?": the new version is downloaded; Save and Close PowerPoint (presentations with a file are saved,
    /// PowerPoint asks about new ones) or Later.
    /// </summary>
    internal sealed class InstallPromptForm : LitchiForm
    {
        private const int W = 480, TextTop = 62, TextH = 150, H = TextTop + TextH + BarH;
        private readonly FlatButton _later = new FlatButton(), _close = new FlatButton();
        private Font _font;

        public InstallPromptForm(string version, IWin32Window owner) : base(Strings.T("update.prompt.title", version), owner)
        {
            _later.Text = Strings.T("update.prompt.later");
            _close.Text = Strings.T("update.prompt.close");
            _close.Primary = true;
            _later.Click += delegate { DialogResult = DialogResult.Cancel; };
            _close.Click += delegate { DialogResult = DialogResult.OK; };
            Controls.Add(_later);
            Controls.Add(_close);
        }

        protected override Size LogicalSize { get { return new Size(W, H); } }

        protected override void LayoutControls()
        {
            _font = Look.Font(13, FontStyle.Regular);
            Font buttons = Look.Font(13.5f, FontStyle.Regular);
            _later.Font = _close.Font = buttons;
            _later.BackColor = _close.BackColor = Look.Bar;
            int by = Look.S(H - BarH + (BarH - 36) / 2);
            int cw = Math.Max(Look.S(96), TextRenderer.MeasureText(_close.Text, buttons).Width + Look.S(36));
            int right = Look.S(W - Pad);
            _close.SetBounds(right - cw, by, cw, Look.S(36));
            _later.SetBounds(right - cw - Look.S(10) - Look.S(96), by, Look.S(96), Look.S(36));
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            ActiveControl = _close;
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (DialogKeys.Handle(this, e, _later)) return;
            if (e.KeyCode == Keys.Enter) { DialogResult = DialogResult.OK; e.Handled = e.SuppressKeyPress = true; }
            else if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.Cancel; e.Handled = e.SuppressKeyPress = true; }
            base.OnKeyDown(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            PaintChrome(e.Graphics);
            TextRenderer.DrawText(e.Graphics, Strings.T("update.prompt.text"), _font,
                new Rectangle(Look.S(Pad), Look.S(TextTop), Look.S(W - 2 * Pad), Look.S(TextH)), Look.Text, TextFormatFlags.WordBreak | TextFormatFlags.NoPadding);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _font != null) _font.Dispose();
            base.Dispose(disposing);
        }
    }
}
