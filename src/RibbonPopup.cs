using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Accessibility;

namespace PptSelectionExport
{
    /// <summary>
    /// A drop-down of our own that opens from a ribbon button, like the ribbon's own lists: right
    /// under the button, with a border and a shadow, and gone when the user clicks anywhere else,
    /// presses Esc or clicks the button again.
    ///
    /// It is not modal. A modal window would disable PowerPoint, and Windows answers a click on a
    /// disabled window with its error sound: every click outside the list, the usual way to close
    /// it, would "ding". PowerPoint stays usable instead, and the list closes when it loses the focus.
    /// </summary>
    internal abstract class RibbonPopup : Form
    {
        /// <summary>The (empty) menu a ribbon dynamicMenu gets from its getContent callback.</summary>
        public const string EmptyMenu = "<menu xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\"></menu>";

        private static Timer _launch;
        private static List<IntPtr> _menusBefore;
        private static int _launchTicks;
        private static bool _escSent;
        private static Action _open;
        private static Rectangle _menuBox;             // where Office's empty menu came up: right under the button
        private static bool _menuSeen;
        private static int _menuAt;

        /// <summary>
        /// For the getContent callback of a ribbon dynamicMenu whose drop-down is a popup of ours:
        /// a dynamicMenu, unlike a button, gets the ribbon's own drop-down arrow. Office shows the
        /// empty menu this returns as a small box under the button; once it is up, Esc closes it (it
        /// has the keyboard while it is open), and then <paramref name="open"/> shows the popup.
        /// </summary>
        public static string FromMenu(Action open)
        {
            _open = open;
            _menusBefore = MenuWindows();
            _launchTicks = 0;
            _escSent = false;
            _menuBox = Rectangle.Empty;
            _menuSeen = false;
            if (_launch == null)
            {
                _launch = new Timer { Interval = 5 };
                _launch.Tick += delegate { LaunchTick(); };
            }
            _launch.Interval = 5;
            _launch.Start();
            return EmptyMenu;
        }

        private static void LaunchTick()
        {
            _launchTicks++;
            if (!_escSent)
            {
                List<IntPtr> added = MenuWindows().FindAll(h => !_menusBefore.Contains(h));
                if (added.Count == 0 && _menuSeen)
                {
                    // Office's menu went away before the Esc: the user clicked the button again (or
                    // pressed Esc), as fast clicking does. Every click counts, as for the ribbon's own
                    // lists: this one closes, so the list does not open.
                    _launch.Stop();
                    _open = null;
                    return;
                }
                if (added.Count > 0) _menuSeen = true;
                if (added.Contains(GetForegroundWindow()))
                {
                    RECT box;
                    if (GetWindowRect(added[0], out box)) _menuBox = Rectangle.FromLTRB(box.L, box.T, box.R, box.B);
                    _menuAt = Environment.TickCount;
                    // Only while Office's menu has the keyboard: anywhere else in PowerPoint Esc would,
                    // for one, take away the selection the font list is meant for.
                    keybd_event(0x1B, 0, 0, IntPtr.Zero);
                    keybd_event(0x1B, 0, 2 /* KEYEVENTF_KEYUP */, IntPtr.Zero);
                    _escSent = true;
                    // the next tick comes after the key: timer messages wait until input has been handled
                    return;
                }
                if (_launchTicks < 30) return;  // no box after 150 ms: Office did not show one
            }
            _launch.Stop();
            Action open = _open;
            _open = null;
            if (open != null) open();
        }

        /// <summary>The visible drop-down windows of Office's ribbon on this thread.</summary>
        private static List<IntPtr> MenuWindows()
        {
            var list = new List<IntPtr>();
            EnumThreadWindows(GetCurrentThreadId(), delegate(IntPtr h, IntPtr l)
            {
                var name = new StringBuilder(32);
                GetClassName(h, name, name.Capacity);
                if (name.ToString() == "Net UI Tool Window" && IsWindowVisible(h)) list.Add(h);
                return true;
            }, IntPtr.Zero);
            return list;
        }



        private Rectangle _button;              // the ribbon button it belongs to, on the screen; empty when not known
        private Point _anchor;
        private int _dpi = 96;
        private int _openedAt;
        private IntPtr _owner;
        private bool _leaving;
        private readonly Timer _clicks = new Timer { Interval = 25 };
        private bool _buttonWasDown;
        private int _outsideAt;                 // when a click on another program was seen; 0 for none

        protected RibbonPopup()
        {
            // the child controls are built in code and sized once the window knows its monitor's scaling
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            KeyPreview = true;
            BackColor = Color.White;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
            _clicks.Tick += delegate
            {
                // a click anywhere else closes the list, even one that does not take the focus from it
                bool down = GetAsyncKeyState(1) < 0 || GetAsyncKeyState(2) < 0 || GetAsyncKeyState(4) < 0;
                if (down && !_buttonWasDown && !Bounds.Contains(Cursor.Position) && !_leaving)
                {
                    if (IsOurs(WindowFromPoint(new POINT { X = Cursor.Position.X, Y = Cursor.Position.Y }))) CloseForClick(true);
                    // Another program: it is about to become the active window. Closing the list now,
                    // while it still is, would hand PowerPoint the activation first and keep that
                    // program behind; the deactivation that follows closes the list instead.
                    else if (_outsideAt == 0) _outsideAt = Environment.TickCount;
                }
                // a click elsewhere that activated nothing (the desktop, say): close after all
                if (_outsideAt != 0 && !_leaving && unchecked(Environment.TickCount - _outsideAt) > 300) CloseForClick(false);
                _buttonWasDown = down;
            };
        }

        protected int Pixels(double logical) { return (int)Math.Round(logical * _dpi / 96.0); }

        /// <summary>Sizes the window and places the controls, in pixels for this monitor (Pixels, Look.Scale).</summary>
        protected abstract void SizeForDpi();

        /// <summary>Shows the popup below the ribbon button under the pointer (or, opened from the keyboard, below the ribbon).</summary>
        public void Open(IWin32Window owner)
        {
            Point cursor = Cursor.Position;
            Rectangle frame = Rectangle.Empty;
            RECT r;
            if (owner != null && GetWindowRect(owner.Handle, out r)) frame = Rectangle.FromLTRB(r.L, r.T, r.R, r.B);
            _button = RibbonButtonAt(cursor, frame);
            if (_button.IsEmpty && !_menuBox.IsEmpty && unchecked(Environment.TickCount - _menuAt) < 1000)
                _button = RibbonButtonAt(new Point(_menuBox.Left + 3, _menuBox.Top - 3), frame);     // opened from the keyboard
            if (!_button.IsEmpty) _anchor = new Point(_button.Left, _button.Bottom);
            else if (!frame.IsEmpty && (!frame.Contains(cursor) || cursor.Y > frame.Top + WindowDpi(owner.Handle) * 180 / 96))
            {
                // opened with the keyboard (Alt key tips): the pointer may be anywhere
                _anchor = new Point(frame.Left + frame.Width / 2, frame.Top + WindowDpi(owner.Handle) * 150 / 96);
            }
            else _anchor = cursor;
            Location = _anchor;
            _openedAt = Environment.TickCount;
            _owner = owner != null ? owner.Handle : IntPtr.Zero;
            if (!_button.IsEmpty && _owner != IntPtr.Zero)
            {
                try
                {
                    _highlight = new ButtonHighlight(_button, WindowDpi(_owner) / 96f);
                    _highlight.ShowOver(_owner);
                }
                catch { _highlight = null; }        // only a look: the list works without it
            }
            HoldActiveLook(_owner);             // before the list takes the keyboard: PowerPoint is not drawn inactive in between
            if (owner != null) Show(owner); else Show();
            Activate();
            _buttonWasDown = true;              // the click that opened it does not close it
            _clicks.Start();
            HookClicks();
        }

        private ButtonHighlight _highlight;

        private void RemoveHighlight()
        {
            if (_highlight == null) return;
            try { _highlight.Close(); _highlight.Dispose(); } catch { }
            _highlight = null;
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int round = 3;                  // DWMWCP_ROUNDSMALL: the small rounding of Windows 11 menus
                DwmSetWindowAttribute(Handle, 33, ref round, sizeof(int));
                int border = 0x00616161;        // the border Windows draws along the rounding, in the lists' grey
                DwmSetWindowAttribute(Handle, 34 /* DWMWA_BORDER_COLOR */, ref border, sizeof(int));
            }
            catch { }
            _dpi = WindowDpi(Handle);
            Look.Scale = _dpi / 96f;
        }

        protected override void OnLoad(EventArgs e)
        {
            SuspendLayout();
            try { SizeForDpi(); }
            finally { ResumeLayout(true); }
            base.OnLoad(e);

            Rectangle work = Screen.FromPoint(_anchor).WorkingArea;
            int x = Math.Max(work.Left, Math.Min(_anchor.X, work.Right - Width));
            int y = _anchor.Y + (_button.IsEmpty ? Pixels(3) : 0);
            _above = y + Height > work.Bottom;
            if (_above) y = (_button.IsEmpty ? _anchor.Y - Pixels(3) : _button.Top) - Height;     // no room below: above it
            Location = new Point(x, Math.Max(work.Top, Math.Min(y, work.Bottom - Height)));

            _final = Bounds;
            if (Animated) Opacity = 0;          // shown, and painted, but not seen until OnShown slides it in
        }

        private bool _above;
        private Rectangle _final;

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            if (Animated && !IsDisposed) SlideIn();
        }

        /// <summary>
        /// Opens the way the ribbon's own lists do (measured from screen captures of the font size list):
        /// it slides down out from under its button, by about a row, while fading in, in about a tenth
        /// of a second. Everything is painted before the first frame.
        /// </summary>
        private void SlideIn()
        {
            const double Duration = 110;
            int distance = Pixels(24), w = _final.Width, h = _final.Height;
            RedrawWindow(Handle, IntPtr.Zero, IntPtr.Zero, 0x0001 | 0x0004 | 0x0080 | 0x0100);    // INVALIDATE | ERASE | ALLCHILDREN | UPDATENOW
            var clock = System.Diagnostics.Stopwatch.StartNew();
            while (true)
            {
                double t = Math.Min(1, clock.ElapsedMilliseconds / Duration);
                double k = 1 - Math.Pow(1 - t, 3);                     // ease out
                int d = (int)Math.Round((1 - k) * distance);
                // slide toward the button side it opens from, cut off at the button's edge
                int y = _above ? _final.Y + d : _final.Y - d;
                SetWindowRgn(Handle, _above ? CreateRectRgn(0, 0, w, h - d) : CreateRectRgn(0, d, w, h), true);
                SetWindowPos(Handle, IntPtr.Zero, _final.X, y, 0, 0, 0x0001 | 0x0004 | 0x0010);   // NOSIZE | NOZORDER | NOACTIVATE
                Opacity = Math.Max(0.01, k);
                if (t >= 1) break;
                try { DwmFlush(); } catch { System.Threading.Thread.Sleep(10); }   // one frame of the screen
            }
            SetWindowRgn(Handle, IntPtr.Zero, true);
            Opacity = 1;
        }

        /// <summary>Whether Windows animates menus (Settings, Accessibility, Animation effects).</summary>
        private static bool Animated { get { return SystemInformation.IsMenuAnimationEnabled && SystemInformation.UIEffectsEnabled; } }

        /// <summary>Hides the popup at once, as the ribbon's own lists close (they have no closing animation).</summary>
        protected void HideAnimated()
        {
            RemoveHighlight();
            if (IsDisposed || !IsHandleCreated || !IsWindowVisible(Handle)) return;
            Hide();
        }

        /// <summary>
        /// Hands the active window back to PowerPoint before the popup goes away. Left to itself,
        /// Windows activates the next window in its list when an active window is hidden or closed,
        /// and that can be another program's window, which then jumps in front of PowerPoint.
        /// (When the user clicks elsewhere, the window clicked is activated anyway.)
        /// </summary>
        protected void ReturnActivation()
        {
            _leaving = true;
            if (_owner == IntPtr.Zero || GetForegroundWindow() != Handle) return;     // not ours to give away
            if (SetActiveWindow(_owner) == IntPtr.Zero || GetForegroundWindow() != _owner) SetForegroundWindow(_owner);
        }

        /// <summary>Closes the popup the way Esc does: PowerPoint becomes the active window again.</summary>
        public void Dismiss()
        {
            if (IsDisposed) return;
            ReturnActivation();
            HideAnimated();
            Close();
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!Visible || _leaving) return;
            // Right after the ribbon button's click PowerPoint may take the focus back to the slide:
            // take it again. Later, losing the focus means the user went elsewhere: with a click,
            // or with the keyboard (Alt+Tab), which must never bring PowerPoint back.
            bool down = GetAsyncKeyState(1) < 0 || GetAsyncKeyState(2) < 0;
            if (!down && unchecked(Environment.TickCount - _openedAt) < 600)
                BeginInvoke(new MethodInvoker(delegate { if (Visible) Activate(); }));
            else
            {
                // after Windows has finished switching the active window: anything set in here would be undone
                _leaving = true;
                bool onPowerPoint = down && IsOurs(WindowFromPoint(new POINT { X = Cursor.Position.X, Y = Cursor.Position.Y }));
                BeginInvoke(new MethodInvoker(delegate { CloseForClick(onPowerPoint); }));
            }
        }

        /// <summary>
        /// Closes the popup for a click elsewhere. A click on another program brings that program
        /// forward, as it should. A click on PowerPoint (its ribbon, say, the Font button again) does
        /// not always make PowerPoint the active window, and with the popup gone Windows would then
        /// bring forward whatever window comes next, possibly another program's: give PowerPoint
        /// the active window instead.
        /// </summary>
        /// <param name="onPowerPoint">The click was on PowerPoint (false for another program, or for Alt+Tab).</param>
        private void CloseForClick(bool onPowerPoint)
        {
            if (IsDisposed) return;
            IntPtr owner = _owner;
            if (onPowerPoint) ReturnActivation();
            _leaving = true;
            HideAnimated();
            Close();
            ReleaseActiveLook();
            if (owner == IntPtr.Zero || IsOurs(GetForegroundWindow())) return;
            // Only when no window or another program's ended up active. A window of PowerPoint's own
            // (the menu Office opens for that same click, say) keeps the keyboard.
            if (onPowerPoint) SetForegroundWindow(owner);
            else
            {
                // The user went to another program: PowerPoint, kept looking active while the list was
                // open, is told now what it was not told then.
                SendMessage(owner, WM_ACTIVATE, IntPtr.Zero, GetForegroundWindow());
                SendMessage(owner, WM_NCACTIVATE, IntPtr.Zero, IntPtr.Zero);
            }
        }

        // ------------------------------------------------------------ PowerPoint keeps its active look

        private static SubclassProc _subclassProc;
        private static IntPtr _heldFrame;
        private static readonly UIntPtr SubclassId = new UIntPtr(0x4C495443);     // "LITC"

        /// <summary>
        /// While the list is open, PowerPoint's window keeps its active look, as it does while one of
        /// the ribbon's own lists is open. Those never take the keyboard from it; ours must, for the
        /// search field, and Windows then tells PowerPoint it is no longer the active window: it draws
        /// its title bar inactive (a grey flash, even when told to draw itself active right after) and
        /// its whole background in the flat grey of an inactive window. The two messages that say so
        /// are caught on their way to PowerPoint's window (SetWindowSubclass, which chains with other
        /// add-ins' hooks on that window): WM_NCACTIVATE is turned into "active", WM_ACTIVATE is kept
        /// back. It is undone as soon as the list closes. Measured from the screen: with the list open,
        /// the title bar was grey in about a third of fast samples and some 740 000 pixels of the
        /// window changed; after, none and none, as for the ribbon's own lists.
        /// </summary>
        private static void HoldActiveLook(IntPtr frame)
        {
            if (frame == IntPtr.Zero || _heldFrame != IntPtr.Zero) return;
            if (_subclassProc == null) _subclassProc = FrameProc;
            try { if (SetWindowSubclass(frame, _subclassProc, SubclassId, IntPtr.Zero)) _heldFrame = frame; }
            catch { }       // only a look
        }

        private static void ReleaseActiveLook()
        {
            if (_heldFrame == IntPtr.Zero) return;
            try { RemoveWindowSubclass(_heldFrame, _subclassProc, SubclassId); }
            catch { }
            _heldFrame = IntPtr.Zero;
        }

        private static IntPtr FrameProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, UIntPtr id, IntPtr data)
        {
            if (msg == WM_NCACTIVATE && wParam == IntPtr.Zero)
            {
                // drawn active all the same, and the switch to the list goes on
                DefSubclassProc(hwnd, msg, new IntPtr(1), lParam);
                return new IntPtr(1);
            }
            if (msg == WM_ACTIVATE && (wParam.ToInt64() & 0xFFFF) == 0 /* WA_INACTIVE */) return IntPtr.Zero;    // not told
            return DefSubclassProc(hwnd, msg, wParam, lParam);
        }

        private delegate IntPtr SubclassProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, UIntPtr id, IntPtr data);
        [DllImport("comctl32.dll")] private static extern bool SetWindowSubclass(IntPtr hwnd, SubclassProc proc, UIntPtr id, IntPtr data);
        [DllImport("comctl32.dll")] private static extern bool RemoveWindowSubclass(IntPtr hwnd, SubclassProc proc, UIntPtr id);
        [DllImport("comctl32.dll")] private static extern IntPtr DefSubclassProc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);

        private const int WM_ACTIVATE = 0x0006, WM_NCACTIVATE = 0x0086;

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            // While the list has the keyboard, PowerPoint keeps its active title bar, as it does while
            // one of the ribbon's own lists is open: tell it to draw itself active again (Windows has
            // just told it the opposite). The same is done by the drop-downs of Windows Forms.
            // Only once the switch is over: told while Windows is still switching, PowerPoint draws itself
            // inactive anyway (checked by measuring its title bar on the screen).
            if (m.Msg == WM_ACTIVATE && (m.WParam.ToInt64() & 0xFFFF) != 0 && _owner != IntPtr.Zero && !_leaving)
                BeginInvoke(new MethodInvoker(delegate
                {
                    if (!_leaving && !IsDisposed && GetForegroundWindow() == Handle) SendMessage(_owner, WM_NCACTIVATE, new IntPtr(1), IntPtr.Zero);
                }));
        }

        // ------------------------------------------------------------ the click that closes the list

        private static RibbonPopup _hooked;             // the open popup whose outside clicks are taken
        private static IntPtr _hook;
        private static HookProc _hookProc;
        private static int _eatRelease, _eatSince;      // button (1 left, 2 right, 3 middle) whose release is still to be taken

        /// <summary>
        /// While the list is open, a click on any other part of PowerPoint (the slide, the ribbon, the
        /// list's own button) only closes the list, as it does for the ribbon's own lists: it does not
        /// also select or deselect something on the slide, or press a ribbon button. A mouse hook on
        /// PowerPoint's thread takes that one click (press and release). Clicks on other programs are
        /// not PowerPoint's and are left alone.
        /// </summary>
        private void HookClicks()
        {
            _hooked = this;
            if (_hook != IntPtr.Zero) return;
            if (_hookProc == null) _hookProc = MouseHook;
            _hook = SetWindowsHookEx(7 /* WH_MOUSE */, _hookProc, IntPtr.Zero, GetCurrentThreadId());
        }

        private static void Unhook()
        {
            if (_hook == IntPtr.Zero || _hooked != null || _eatRelease != 0) return;
            UnhookWindowsHookEx(_hook);
            _hook = IntPtr.Zero;
        }

        private static int ButtonOf(int msg, bool down)
        {
            switch (msg)
            {
                case 0x201: case 0x203: case 0xA1: case 0xA3: return down ? 1 : 0;     // left: down, double click, non-client too
                case 0x204: case 0x206: case 0xA4: case 0xA6: return down ? 2 : 0;
                case 0x207: case 0x209: case 0xA7: case 0xA9: return down ? 3 : 0;
                case 0x202: case 0xA2: return down ? 0 : 1;                             // releases
                case 0x205: case 0xA5: return down ? 0 : 2;
                case 0x208: case 0xA8: return down ? 0 : 3;
            }
            return 0;
        }

        private static IntPtr MouseHook(int code, IntPtr wParam, IntPtr lParam)
        {
            if (code == 0 /* HC_ACTION */)
            {
                int msg = wParam.ToInt32();
                if (_eatRelease != 0)
                {
                    if (unchecked(Environment.TickCount - _eatSince) > 3000) _eatRelease = 0;     // released over another program
                    else if (ButtonOf(msg, false) == _eatRelease)
                    {
                        _eatRelease = 0;
                        Unhook();
                        return new IntPtr(1);
                    }
                }
                int button = ButtonOf(msg, true);
                RibbonPopup popup = _hooked;
                if (button != 0 && popup != null && !popup._leaving && !popup.IsDisposed && popup.IsHandleCreated)
                {
                    IntPtr target = Marshal.ReadIntPtr(lParam, 8);     // MOUSEHOOKSTRUCT: a POINT, then the window
                    if (target != popup.Handle && !IsChild(popup.Handle, target))
                    {
                        _eatRelease = button;
                        _eatSince = Environment.TickCount;
                        popup._leaving = true;
                        popup.BeginInvoke(new MethodInvoker(delegate { popup.CloseForClick(true); }));
                        return new IntPtr(1);
                    }
                }
            }
            return CallNextHookEx(_hook, code, wParam, lParam);
        }

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr hwnd);

        private static bool IsOurs(IntPtr hwnd)
        {
            uint process;
            if (hwnd == IntPtr.Zero) return false;
            GetWindowThreadProcessId(hwnd, out process);
            return process == (uint)System.Diagnostics.Process.GetCurrentProcess().Id;
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            ReleaseActiveLook();
            RemoveHighlight();
            if (_hooked == this) { _hooked = null; Unhook(); }
            _clicks.Stop();
            base.OnFormClosed(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _clicks.Dispose();
            base.Dispose(disposing);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Escape && e.Modifiers == Keys.None)
            {
                Dismiss();
                e.Handled = e.SuppressKeyPress = true;
                return;
            }
            base.OnKeyDown(e);
        }

        /// <summary>The frame of the ribbon's lists (measured from a screenshot): #616161, 1 point wide, slightly rounded.</summary>
        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(BackColor);
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
            float line = Math.Max(1, Pixels(1));
            using (var pen = new Pen(Color.FromArgb(0x61, 0x61, 0x61), line))
            using (System.Drawing.Drawing2D.GraphicsPath p = Look.Round(new RectangleF(line / 2, line / 2, ClientSize.Width - line, ClientSize.Height - line), Pixels(4)))
                g.DrawPath(pen, p);
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams p = base.CreateParams;
                p.ClassStyle |= 0x20000;        // CS_DROPSHADOW
                p.ExStyle |= 0x80;              // WS_EX_TOOLWINDOW: not in Alt+Tab
                return p;
            }
        }

        /// <summary>
        /// The ribbon button at a point of the screen, as the ribbon reports it to screen readers;
        /// empty when the point is not on a ribbon button of the owner window.
        /// </summary>
        private static Rectangle RibbonButtonAt(Point point, Rectangle frame)
        {
            if (frame.IsEmpty || !frame.Contains(point)) return Rectangle.Empty;
            try
            {
                IAccessible acc;
                object child;
                if (AccessibleObjectFromPoint(new POINT { X = point.X, Y = point.Y }, out acc, out child) != 0 || acc == null) return Rectangle.Empty;
                int role = Convert.ToInt32(acc.get_accRole(child));
                // push button, drop-down button, menu button, split button
                if (role != 0x2B && role != 0x38 && role != 0x39 && role != 0x3E) return Rectangle.Empty;
                int left, top, width, height;
                acc.accLocation(out left, out top, out width, out height, child);
                var bounds = new Rectangle(left, top, width, height);
                // a sensible ribbon button: holds the point, small, in the upper part of the window
                if (!bounds.Contains(point) || width > 400 || height > 140 || !frame.Contains(bounds)) return Rectangle.Empty;
                return bounds;
            }
            catch { return Rectangle.Empty; }
        }

        private static int WindowDpi(IntPtr hwnd)
        {
            try
            {
                uint dpi = GetDpiForWindow(hwnd);
                if (dpi != 0) return (int)dpi;
            }
            catch (EntryPointNotFoundException) { }
            using (Graphics g = Graphics.FromHwnd(hwnd)) return (int)Math.Round(g.DpiY);
        }

        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] private struct POINT { public int X, Y; }
        private delegate bool EnumThreadProc(IntPtr hwnd, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumThreadWindows(uint thread, EnumThreadProc proc, IntPtr data);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr hwnd, StringBuilder name, int size);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr SetActiveWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(POINT point);
        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint process);
        [DllImport("user32.dll")] private static extern void keybd_event(byte key, byte scan, uint flags, IntPtr extra);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] private static extern bool RedrawWindow(IntPtr hwnd, IntPtr rect, IntPtr region, uint flags);
        [DllImport("user32.dll")] private static extern int SetWindowRgn(IntPtr hwnd, IntPtr region, bool redraw);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateRectRgn(int left, int top, int right, int bottom);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("dwmapi.dll")] private static extern int DwmFlush();
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out RECT rect);
        [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);
        [DllImport("oleacc.dll")]
        private static extern int AccessibleObjectFromPoint(POINT point, [MarshalAs(UnmanagedType.Interface)] out IAccessible acc, out object child);
    }
}
