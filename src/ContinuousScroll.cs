using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// Continuous scrolling in Normal view, as in a PDF reader's continuous mode.
    ///
    /// PowerPoint's slide pane shows one slide at a time: at "fit" it sits in the middle and one
    /// notch of the wheel jumps to the next slide; zoomed in, the wheel moves it 36 px a notch but
    /// its edges can only come a few pixels into the pane before the next notch jumps. A slide
    /// cannot sit half way out of the pane, so the pane itself cannot scroll continuously.
    ///
    /// So the add-in takes the wheel over the slide pane and lays a window of its own over the
    /// pane: the slides one under the other with a small gap, drawn from pictures of them (the
    /// current one taken from the screen as the scrolling starts, the others exported in idle time
    /// and kept). The strip hangs on a critically damped spring: a notch moves only the point it is
    /// pulled to, so the speed never jumps and notch after notch runs into one smooth movement. The
    /// frames are drawn by a thread of their own, one per refresh of the screen (it waits for the
    /// desktop compositor), so whatever PowerPoint is busy with on its own thread does not hold the
    /// movement up; everything that talks to PowerPoint stays on PowerPoint's thread. It stays where the wheel leaves it, two slides half in view if
    /// so, and the slide across the middle line becomes PowerPoint's current one (the thumbnails
    /// follow). When it stops close to where PowerPoint can show a slide, or when the user clicks
    /// a slide or presses a key, that slide glides to that place and the window goes: what is left
    /// is PowerPoint's own pane, ready for editing. Anything that changes the pane underneath
    /// (moving the window, zooming, a thumbnail click, another view) puts the window away.
    /// Ctrl, Shift or Alt with the wheel are left to PowerPoint.
    /// </summary>
    internal sealed class ContinuousScroll : IDisposable
    {
        private const int WM_MOUSEWHEEL = 0x020A;
        private const int ViewNormal = 9, ViewSlide = 1;     // PpViewType
        private const long PictureBudget = 160L * 1024 * 1024;
        // no picture has more pixels than this: a slide zoomed far in is drawn from a smaller one, scaled up
        // (at 400 % on a 5K screen a slide is 7680 x 4320, 130 MB, and took two seconds to export)
        private const double MaxPicturePixels = 10e6;

        private enum State { Off, Scrolling, Resting, Settling }

        private readonly PowerPoint.Application _app;
        private HookProc _mouseProc, _keyProc;
        private IntPtr _mouseHook, _keyHook;
        private readonly Timer _tick = new Timer { Interval = 150 };    // a decision put off a moment
        private readonly Timer _watch = new Timer { Interval = 120 };
        private readonly Timer _hold = new Timer { Interval = 150 };
        private StripWindow _strip;

        // pictures of slides at the size they are shown, by slide id (of one presentation)
        private readonly Dictionary<string, Picture> _pictures = new Dictionary<string, Picture>();
        private int _lastSlideId;                           // the current slide the last time we looked
        private string _presName;
        private string _design;                             // its themes as last seen: when they change, every picture of it is old
        private int _focus = 1, _dir = 1;                   // the slide pictures are made around, and the way the wheel went last

        // one scroll, from the first notch until the pane is PowerPoint's again
        private State _state = State.Off;
        private PowerPoint.DocumentWindow _win;
        private PowerPoint.Presentation _pres;
        private IntPtr _frame, _client;
        private Rectangle _clientRect;
        private float _zoom;
        private readonly List<int> _ids = new List<int>();  // slide ids, in order
        private Rectangle _pane;                            // the slide pane on the screen, in pixels
        private int _slideX, _w, _h, _gap, _current, _restTop;
        private double _pos, _target, _min, _max;           // strip offset at the top of the pane

        // the movement, shared with the drawing thread: everything below and the pictures are guarded by _sync
        internal readonly object _sync = new object();
        private System.Threading.Thread _render;
        private readonly System.Threading.AutoResetEvent _wake = new System.Threading.AutoResetEvent(false);
        private volatile bool _quit;
        private bool _animating;
        private double _vel, _omega;                        // pixels a second; the spring's stiffness (1/s)
        private double _goal;                               // where the wheel wants it; _target eases towards it first
        private double _lag;                                // seconds the target takes to follow the goal (0: at once)
        private long _stepTicks;
        private int _whiteFrames;                           // frames of this movement that drew a white page (for the log)
        internal volatile bool _missing;                    // a page was drawn white: make its picture (on PowerPoint's thread)
        private static readonly System.Diagnostics.Stopwatch Clock = System.Diagnostics.Stopwatch.StartNew();
        private int _lastWheel, _settleSlide;
        private Rectangle _settleFrom, _settleTo;           // the settling slide, in the strip window
        private double _settleStart;
        private bool _tall;                                 // the slide is taller than the pane (zoomed in)
        private double _unit;                               // pixels of one SmallScroll step
        private float _scale = 1;
        private Color _back = Color.FromArgb(228, 229, 230);
        private string _layout;                             // the window layout the pane was measured in
        private Rectangle _measured;

        public ContinuousScroll(PowerPoint.Application app)
        {
            _app = app;
            _tick.Tick += delegate { _tick.Stop(); MotionDone(); };
            _watch.Tick += delegate { Watch(); };
            _hold.Tick += delegate { _hold.Stop(); if (_state == State.Settling) Finish(); };
        }

        public bool Enabled { get { return _mouseHook != IntPtr.Zero; } }

        private PowerPoint.EApplication_PresentationCloseFinalEventHandler _onClosed;

        /// <summary>
        /// A presentation closed for good: its pictures go. Opened again (say after closing it without saving),
        /// it has the same name and the same slide ids, and pictures kept from before could show what was discarded.
        /// </summary>
        private void OnPresentationClosed(PowerPoint.Presentation pres)
        {
            try
            {
                string name = pres.FullName;
                if (name == _presName)
                {
                    if (_state != State.Off) Abandon();
                    lock (_sync) { _ids.Clear(); }
                    _win = null;
                    _pres = null;
                    _design = null;
                    _lastSlideId = 0;
                }
                DropAll(name);
                if (name == _presName) _presName = null;
                Log("closed " + name + ": its pictures dropped");
            }
            catch { }
        }

        public void Enable()
        {
            if (_mouseHook != IntPtr.Zero) return;
            _mouseProc = OnMouse;
            _keyProc = OnKey;
            _mouseHook = SetWindowsHookEx(7 /* WH_MOUSE */, _mouseProc, IntPtr.Zero, GetCurrentThreadId());
            _keyHook = SetWindowsHookEx(2 /* WH_KEYBOARD */, _keyProc, IntPtr.Zero, GetCurrentThreadId());
            _watch.Start();
            if (_onClosed == null)
            {
                _onClosed = OnPresentationClosed;
                try { ((PowerPoint.EApplication_Event)_app).PresentationCloseFinal += _onClosed; } catch { _onClosed = null; }
            }
            if (_render == null)
            {
                _quit = false;
                _render = new System.Threading.Thread(RenderLoop) { IsBackground = true, Name = "Litchi continuous scroll", Priority = System.Threading.ThreadPriority.AboveNormal };
                _render.Start();
            }
        }

        public void Disable()
        {
            if (_state != State.Off) Abandon();
            if (_mouseHook != IntPtr.Zero) UnhookWindowsHookEx(_mouseHook);
            if (_keyHook != IntPtr.Zero) UnhookWindowsHookEx(_keyHook);
            _mouseHook = _keyHook = IntPtr.Zero;
            _watch.Stop();
            if (_onClosed != null)
            {
                try { ((PowerPoint.EApplication_Event)_app).PresentationCloseFinal -= _onClosed; } catch { }
                _onClosed = null;
            }
            ClearPictures();
        }

        public void Dispose()
        {
            Disable();
            _quit = true;
            _wake.Set();
            if (_render != null) _render.Join(500);
            _render = null;
            _tick.Dispose();
            _watch.Dispose();
            _hold.Dispose();
            if (_strip != null) _strip.Dispose();
            _strip = null;
        }

        // ------------------------------------------------------------ the wheel and the keys

        private IntPtr OnMouse(int code, IntPtr wParam, IntPtr lParam)
        {
            // HC_ACTION only: the hook also runs when PowerPoint just peeks at the message (HC_NOREMOVE),
            // which would count every notch twice; the peeked message comes back as HC_ACTION
            int message = wParam.ToInt32();
            if (code == 0 && _state != State.Off && (message == 0x0201 || message == 0x0204 || message == 0x0207 || message == 0x020B
                                                       || message == 0x00A1 || message == 0x00A4 || message == 0x00A7 || message == 0x00AB))
            {
                // a button pressed in PowerPoint somewhere other than the strip (a thumbnail, the ribbon, the title bar,
                // another window): what the user does there wins; the strip goes at once, before PowerPoint acts on
                // it, so that the end of the movement cannot take PowerPoint back to the slide it was passing
                var info = (MOUSEHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(MOUSEHOOKSTRUCT));
                bool ours = info.hwnd == _ownClickWindow && Environment.TickCount - _ownClickUntil < 0 && _pane.Contains(new Point(info.pt.X, info.pt.Y));
                if (!ours && (_strip == null || info.hwnd != _strip.Handle))
                {
                    Log("a click elsewhere in PowerPoint while " + _state);
                    Abandon();
                }
            }
            if (code == 0 && message == WM_MOUSEWHEEL)
            {
                try
                {
                    var info = (MOUSEHOOKSTRUCTEX)Marshal.PtrToStructure(lParam, typeof(MOUSEHOOKSTRUCTEX));
                    int delta = (short)((info.mouseData >> 16) & 0xFFFF);
                    if (Wheel(new Point(info.pt.X, info.pt.Y), info.hwnd, delta)) return new IntPtr(1);
                    if (Logging > 0 && _state != State.Off)
                        Log(string.Format("wheel left alone in {0}: at {1},{2} to {3:X} (strip {4:X}), keys {5}", _state, info.pt.X, info.pt.Y,
                            info.hwnd.ToInt64(), _strip == null ? 0 : _strip.Handle.ToInt64(), Modifiers()));
                    if (_strip != null && _state != State.Off && info.hwnd == _strip.Handle)
                    {
                        // a wheel that is PowerPoint's (Ctrl to zoom, Shift across) but came to the strip: PowerPoint goes to
                        // the slide in view (while moving it is still on the one the scroll began on), the strip makes way
                        // and the wheel goes on to the window under it, as if the strip had never been there
                        try
                        {
                            if (_state == State.Scrolling || _state == State.Resting)
                            {
                                int k = SlideAtMiddle();
                                if (_win.View.Slide.SlideID != _ids[k - 1]) GoTo(k);
                            }
                        }
                        catch { }
                        Abandon();
                        IntPtr under = WindowFromPoint(info.pt);
                        Keys mods = Modifiers();
                        int keys = ((mods & Keys.Control) != 0 ? 0x0008 : 0) | ((mods & Keys.Shift) != 0 ? 0x0004 : 0);
                        if (under != IntPtr.Zero && under != _strip.Handle)
                            PostMessage(under, WM_MOUSEWHEEL, new IntPtr((delta << 16) | keys), new IntPtr((info.pt.Y << 16) | (info.pt.X & 0xFFFF)));
                        return new IntPtr(1);
                    }
                }
                catch (Exception e) { if (Logging > 0) Log("wheel failed: " + e); }
            }
            return CallNextHookEx(_mouseHook, code, wParam, lParam);
        }

        /// <summary>A key going down while the strip is up: PowerPoint's slide comes back first, then the key goes to it.</summary>
        private IntPtr OnKey(int code, IntPtr wParam, IntPtr lParam)
        {
            if (code == 0 && _state != State.Off && (lParam.ToInt64() & 0x80000000L) == 0)
            {
                int vk = wParam.ToInt32();
                bool modifier = vk == 0x10 || vk == 0x11 || vk == 0x12 || vk == 0x5B || vk == 0x5C || vk == 0x14;
                if (!modifier) { try { HandBackNow(); } catch { Abandon(); } }
            }
            return CallNextHookEx(_keyHook, code, wParam, lParam);
        }

        /// <summary>
        /// Ctrl, Shift and Alt for the wheel message being read. While PowerPoint has the keyboard: as its thread has
        /// them, in order with the keys before the notch (a Ctrl let go right after the notch still counts; on the
        /// keyboard it is already up). Otherwise as they are on the keyboard now: a PowerPoint window that is not the
        /// active one gets no keys, and its thread's state is old (Alt still down from the Alt+Tab that left it).
        /// </summary>
        private static Keys Modifiers()
        {
            bool ours = GetWindowThreadProcessId(GetForegroundWindow(), IntPtr.Zero) == GetCurrentThreadId();
            Func<int, bool> down = vk => ((ours ? GetKeyState(vk) : GetAsyncKeyState(vk)) & 0x8000) != 0;
            Keys k = Keys.None;
            if (down(0x11)) k |= Keys.Control;
            if (down(0x10)) k |= Keys.Shift;
            if (down(0x12)) k |= Keys.Alt;
            return k;
        }

        /// <summary>A notch (or part of one, from a touchpad): true when the add-in has taken it.</summary>
        private bool Wheel(Point at, IntPtr target, int delta)
        {
            if (Modifiers() != Keys.None) return false;
            if (_state != State.Off && (!_pane.Contains(at) || !(target == _strip.Handle || target == _client || IsChild(_client, target))))
            {
                // the thumbnails, a slide show, another window: theirs; but a strip at rest gives way to a scroll elsewhere
                if (_state != State.Resting) return false;
                Abandon();
            }
            if (_state == State.Off && !Begin(at, target)) return false;
            _hold.Stop();                                   // settling, or holding the last frame: scrolling goes on from here
            _tick.Stop();
            _dir = delta < 0 ? 1 : -1;
            double step = Math.Max(60, Math.Min(340, Math.Min(_h + _gap, _pane.Height) * 0.14));
            lock (_sync)
            {
                // the notch moves the goal; the point the spring pulls to eases after it (60 ms), so the push of a notch
                // comes on gradually instead of all at once: notch after notch runs into one even movement
                if (_state != State.Scrolling) _goal = _target;
                if ((_goal - _pos) * delta > 0)
                {
                    // turned the other way: what was still to come the old way is dropped, and the notch counts from
                    // where the strip is (else it went on the old way until it had caught up with that: 170 ms);
                    // the speed it has is kept, so it slows and turns rather than stopping dead
                    _goal = _pos;
                    _target = _pos;
                }
                _goal = Math.Max(_min, Math.Min(_max, _goal - delta / 120.0 * step));
                _lag = 0.06;
                _omega = 20;
                Animate();
            }
            _lastWheel = Environment.TickCount;
            _state = State.Scrolling;
            if (Logging > 1) Log("wheel " + delta + " taken at qpc " + System.Diagnostics.Stopwatch.GetTimestamp());
            return true;
        }

        /// <summary>Takes over the pane under the cursor, if it is a slide pane in Normal view.</summary>
        private bool Begin(Point at, IntPtr target)
        {
            var clock = System.Diagnostics.Stopwatch.StartNew();
            // the PowerPoint window the wheel is for, which need not be the active one (with two screens,
            // one presentation on each, Windows scrolls the one under the pointer)
            IntPtr frame = GetAncestor(target, 2 /* GA_ROOT */);
            IntPtr client = FindWindowEx(frame, IntPtr.Zero, "MDIClient", null);
            RECT cr;
            if (client == IntPtr.Zero || !GetWindowRect(client, out cr)) return false;
            // the wheel must be meant for this window's panes, not for a slide show or a dialog in front of them
            if (target != client && !IsChild(client, target)) return false;
            var clientRect = Rectangle.FromLTRB(cr.L, cr.T, cr.R, cr.B);
            if (!clientRect.Contains(at)) return false;
            PowerPoint.DocumentWindow win = WindowIn(frame);
            if (win == null) return false;
            int view = (int)win.ViewType;
            if (view != ViewNormal && view != ViewSlide) return false;
            // after a click on a thumbnail the thumbnails are the active pane, and where the slide is cannot be read;
            // a wheel over the slide makes the slide pane the active one in PowerPoint itself, so it does here too
            try { if ((int)win.ActivePane.ViewType != ViewSlide) ActivateSlidePane(win); } catch { }

            long tFind = clock.ElapsedTicks;
            PowerPoint.Presentation pres = win.Presentation;
            int count = pres.Slides.Count;
            if (count < 2) return false;
            int index;
            try { index = win.View.Slide.SlideIndex; }
            catch { return false; }
            float sw = pres.PageSetup.SlideWidth, sh = pres.PageSetup.SlideHeight;
            int x0 = win.PointsToScreenPixelsX(0), y0 = win.PointsToScreenPixelsY(0);
            int w = win.PointsToScreenPixelsX(sw) - x0, h = win.PointsToScreenPixelsY(sh) - y0;
            if (w < 40 || h < 30) return false;
            var slide = new Rectangle(x0, y0, w, h);
            try { _scale = Math.Max(1f, GetDpiForWindow(frame) / 96f); } catch { _scale = 1; }

            // the pane as measured last time while nothing about the layout has changed; else measured on a picture of the screen
            float splitH = 0, splitV = 0;
            try { splitH = win.SplitHorizontal; splitV = win.SplitVertical; } catch { }
            string layout = clientRect + "|" + slide + "|" + splitH + "|" + splitV;
            Rectangle pane;
            bool measured = false;
            if (layout == _layout && !_measured.IsEmpty)
            {
                pane = _measured;
                // the grey again all the same: PowerPoint draws it lighter in a window that is not the active one
                int gx = slide.Left - 14, gy = slide.Top + slide.Height / 3;
                if (gx > pane.Left + 2 && gy > pane.Top && gy < pane.Bottom) _back = PanePixel(frame, gx, gy);
            }
            else
            {
                pane = Measure(frame, clientRect, slide, Estimate(win, clientRect));
                _measured = pane;
                _layout = layout;
                measured = true;
            }
            long tPane = clock.ElapsedTicks, tIds = 0, tPicture = 0;
            if (!pane.Contains(at) || pane.Width < 100 || pane.Height < 80) return false;
              lock (_sync)
              {
                // slide ids start at 256 in every file: the pictures are kept by presentation and id
                string name = "";
                try { name = pres.FullName; } catch { }
                if (name != _presName) _design = null;
                _presName = name;
                _win = win;
                _pres = pres;
                _frame = frame;
                _client = client;
                _clientRect = clientRect;
                try { _zoom = win.View.Zoom; } catch { _zoom = 0; }
                ReadIds();
                CheckDesign();                          // before the current slide's picture is taken
                tIds = clock.ElapsedTicks;
                _pane = pane;
                _slideX = x0;
                _w = w;
                _h = h;
                _gap = Math.Max(8, (int)Math.Round(h * 0.022));
                _current = index;
                _focus = index;
                _lastSlideId = _ids[index - 1];
                _tall = h > pane.Height - 4;
                _unit = 24 * _scale;
                _restTop = y0;
                double pitch = h + _gap;
                _pos = _target = _goal = (index - 1) * pitch - (y0 - pane.Top);
                double margin = 18 * _scale;
                // from the first slide's top a little below the pane's top to the last slide's bottom a little above its bottom
                _min = -Math.Max(margin, _tall ? margin : y0 - pane.Top);
                _max = (count - 1) * pitch + h - pane.Height + Math.Max(margin, _tall ? margin : pane.Bottom - (y0 + h));
                _vel = 0;
                _animating = false;
                // the current slide as it is on the screen now (it may have just been edited), copied straight into
                // a GDI bitmap; with another window over part of it (that would be copied in with it), as PowerPoint's
                // window has it under that window
                Drop(_ids[index - 1]);
                if (!_tall && pane.Contains(slide))
                {
                    IntPtr shot = Unobstructed(slide) ? CaptureBitmap(slide) : CaptureOwn(slide);
                    if (shot != IntPtr.Zero) Keep(_ids[index - 1], new Picture { Bitmap = shot, W = w, H = h, ForW = w, ForH = h });
                }
              }
            if (!_tall && pane.Contains(slide) && Have(index) == null) { if (MayMake(index)) Make(index, false); }
            else if (_tall || !pane.Contains(slide))
            {
                // part of it hidden (zoomed in): the part on the screen as it is there, sharp, over a quick draft of
                // the whole slide; the sharp picture of it follows once the strip is still
                Rectangle seen = Rectangle.Intersect(slide, pane);
                IntPtr patch = seen.Width > 0 && seen.Height > 0 ? (Unobstructed(seen) ? CaptureBitmap(seen) : CaptureOwn(seen)) : IntPtr.Zero;
                Picture draft = MayMake(index) ? Make(index, true) : null;
                if (patch != IntPtr.Zero)
                {
                    var patchAt = new Rectangle(seen.X - slide.X, seen.Y - slide.Y, seen.Width, seen.Height);
                    lock (_sync)
                    {
                        if (draft != null) { draft.Patch = patch; draft.PatchAt = patchAt; }
                        // no draft (its export failed): the part from the screen alone, white around it until one is made
                        else Keep(_ids[index - 1], new Picture { ForW = w, ForH = h, Draft = true, Patch = patch, PatchAt = patchAt });
                    }
                }
            }
            tPicture = clock.ElapsedTicks;

            if (_strip == null) _strip = new StripWindow(this);
            _strip.ShowOver(frame, pane);
            _state = State.Scrolling;
            _paints = 0; _paintMs = 0; _paintMax = 0;
            if (Logging > 0)
            {
                double f = System.Diagnostics.Stopwatch.Frequency / 1000.0;
                Log("begin: slide " + index + " of " + count + ", pane " + pane + ", slide " + slide + ", grey " + _back.R + "," + _back.G + "," + _back.B + ", " + clock.ElapsedMilliseconds + " ms (find "
                    + (tFind / f).ToString("0") + ", pane " + ((tPane - tFind) / f).ToString("0") + (measured ? " measured" : " kept") + ", ids " + ((tIds - tPane) / f).ToString("0")
                    + ", picture " + ((tPicture - tIds) / f).ToString("0") + ", show " + ((clock.ElapsedTicks - tPicture) / f).ToString("0") + ")");
            }
            return true;
        }

        /// <summary>The document window shown in a PowerPoint frame: the active one, or the one whose slide is drawn there.</summary>
        private PowerPoint.DocumentWindow WindowIn(IntPtr frame)
        {
            try { if (new IntPtr(_app.HWND) == frame) return _app.ActiveWindow; } catch { }
            // by its window: the one whose slide is where the pointer is could be another window's, with two windows
            // over each other; none: the wheel stays PowerPoint's
            PowerPoint.DocumentWindows all = _app.Windows;
            for (int i = 1; i <= all.Count; i++)
            {
                try
                {
                    PowerPoint.DocumentWindow w = all[i];
                    IntPtr h = new IntPtr(w.HWND);
                    if (h == frame || GetAncestor(h, 2 /* GA_ROOT */) == frame) return w;
                }
                catch { }
            }
            return null;
        }

        private static void ActivateSlidePane(PowerPoint.DocumentWindow win)
        {
            PowerPoint.Panes panes = win.Panes;
            for (int i = 1; i <= panes.Count; i++)
                if ((int)panes[i].ViewType == ViewSlide) { panes[i].Activate(); return; }
        }

        private void ReadIds()
        {
            _ids.Clear();
            PowerPoint.Slides slides = _pres.Slides;
            int count = slides.Count;
            for (int i = 1; i <= count; i++) _ids.Add(slides[i].SlideID);
        }

        // ------------------------------------------------------------ moving

        /// <summary>Sets the strip moving towards <see cref="_target"/> (call with _sync held).</summary>
        private void Animate()
        {
            if (_animating) return;
            _animating = true;
            _vel = 0;
            _stepTicks = Clock.ElapsedTicks;
            _wake.Set();
        }

        /// <summary>
        /// The critically damped spring, solved exactly for the time since the last frame, so the movement is the
        /// same whatever the frame rate and however late a frame is: x(t) = (x0 + (v0 + w x0) t) e^(-w t).
        /// </summary>
        private void Advance()
        {
            long now = Clock.ElapsedTicks;
            double dt = Math.Min(0.05, (now - _stepTicks) / (double)System.Diagnostics.Stopwatch.Frequency);
            _stepTicks = now;
            _target = _lag <= 0 ? _goal : _target + (_goal - _target) * (1 - Math.Exp(-dt / _lag));
            double w = _omega, x = _pos - _target, v = _vel, e = Math.Exp(-w * dt);
            _pos = _target + (x + (v + w * x) * dt) * e;
            _vel = (v - w * (v + w * x) * dt) * e;
        }

        /// <summary>
        /// The drawing thread: while the strip moves, one frame per refresh of the screen (DwmFlush returns when
        /// the compositor has shown the last one). It touches only GDI and the fields under _sync, never PowerPoint.
        /// </summary>
        private void RenderLoop()
        {
            while (!_quit)
            {
                _wake.WaitOne();
                int frames = 0;
                _whiteFrames = 0;
                long firstQpc = System.Diagnostics.Stopwatch.GetTimestamp();
                long drawn = 0, drawnMax = 0, flushed = 0, locked = 0, lockedMax = 0;
                long first = Clock.ElapsedTicks, last = first, worst = 0;
                var trace = Logging > 1 ? new System.Text.StringBuilder() : null;   // ScrollLog = 2: every frame's time and place
                while (!_quit)
                {
                    long f0 = Clock.ElapsedTicks;
                    if (DwmFlush() != 0) System.Threading.Thread.Sleep(7);
                    long now = Clock.ElapsedTicks;
                    flushed += now - f0;
                    if (frames > 0) worst = Math.Max(worst, now - last);
                    last = now;
                    frames++;
                    bool done = false;
                    lock (_sync)
                    {
                        long w0 = Clock.ElapsedTicks - now;
                        locked += w0;
                        lockedMax = Math.Max(lockedMax, w0);
                        if (!_animating) break;
                        Advance();
                        if (trace != null) trace.Append(((now - first) * 1000 / System.Diagnostics.Stopwatch.Frequency) + ":" + _pos.ToString("0") + " ");
                        if (Math.Abs(_goal - _pos) < 0.75 && Math.Abs(_vel) < 20) { _pos = _target = _goal; _vel = 0; _animating = false; done = true; }
                        long d0 = Clock.ElapsedTicks;
                        try { _strip.DrawNow(); } catch { }
                        d0 = Clock.ElapsedTicks - d0;
                        drawn += d0;
                        drawnMax = Math.Max(drawnMax, d0);
                    }
                    if (done)
                    {
                        double f = System.Diagnostics.Stopwatch.Frequency / 1000.0;
                        Log("moved: " + frames + " frames in " + ((last - first) / f).ToString("0") + " ms, " + (frames > 1 ? ((last - first) / f / (frames - 1)).ToString("0.0") : "-") + " ms apart, at most " + (worst / f).ToString("0.0") + " ms; drawing " + (drawn / f / frames).ToString("0.0") + " ms a frame, at most " + (drawnMax / f).ToString("0.0") + "; waiting for the compositor " + (flushed / f / frames).ToString("0.0") + " ms a frame, for the lock " + (locked / f / frames).ToString("0.00") + " (at most " + (lockedMax / f).ToString("0.0") + ")" + (_whiteFrames > 0 ? ", " + _whiteFrames + " with a white page" : ""));
                        if (trace != null) Log("trace from qpc " + firstQpc + ": " + trace);
                        try { _strip.BeginInvoke((MethodInvoker)MotionDone); } catch { }
                        break;
                    }
                }
            }
        }

        /// <summary>On PowerPoint's thread when the strip has come to a stop: settled, or the wheel has stopped.</summary>
        private void MotionDone()
        {
            try
            {
                lock (_sync) { if (_animating) return; }       // moving again already
                if (_state == State.Settling) { Hold(); return; }
                if (_state != State.Scrolling) return;
                if (Environment.TickCount - _lastWheel < 140) { _tick.Start(); return; }
                if (ChangedElsewhere()) { Log("the slide was changed meanwhile: left as it is"); Abandon(); return; }
                // the wheel has stopped: close to where PowerPoint can show the slide across the middle, it takes over; else stay
                int k = SlideAtMiddle();
                if (Representable(k, Math.Max(16 * _scale, _pane.Height * 0.025))) Settle(k, 22);
                else Rest(k);
            }
            catch (Exception e) { Log("stop failed: " + e.GetType().Name + ": " + e.Message + " " + e.StackTrace); Abandon(); }
        }

        /// <summary>The strip stays where it is; the slide across the middle is PowerPoint's current one.</summary>
        private void Rest(int k)
        {
            _state = State.Resting;
            if (k != _current) GoTo(k);
            Log("rest at " + _pos.ToString("0") + ", slide " + k);
        }

        /// <summary>Whether PowerPoint can show slide k where the strip has it now, give or take <paramref name="slack"/> pixels.</summary>
        private bool Representable(int k, double slack)
        {
            double top = _pane.Top + (k - 1) * (double)(_h + _gap) - _pos;
            if (!_tall) return Math.Abs(top - _restTop) <= slack;
            double m = 18 * _scale + slack;
            return top <= _pane.Top + m && top + _h >= _pane.Bottom - m;
        }

        /// <summary>PowerPoint shows slide k (as near the place it has on the strip as it can), and the strip glides there.</summary>
        private void Settle(int k, double omega)
        {
            GoTo(k);
            double pitch = _h + _gap;
            int y = _win.PointsToScreenPixelsY(0);
            if (_tall)
            {
                // zoomed in: inside the range PowerPoint allows, as near as its scroll steps go
                double m = 18 * _scale;
                double want = _pane.Top + (k - 1) * pitch - _pos;
                want = Math.Max(_pane.Bottom - m - _h, Math.Min(_pane.Top + m, want));
                for (int i = 0; i < 6; i++)
                {
                    double off = y - want;
                    if (Math.Abs(off) < _unit / 2) break;
                    int steps = Math.Max(1, (int)Math.Round(Math.Abs(off) / _unit));
                    if (off > 0) _win.SmallScroll(steps, 0, 0, 0);
                    else _win.SmallScroll(0, steps, 0, 0);
                    if (_win.View.Slide.SlideID != _ids[k - 1]) { GoTo(k); y = _win.PointsToScreenPixelsY(0); break; }
                    int ny = _win.PointsToScreenPixelsY(0);
                    if (ny == y) break;                 // as far as it goes
                    _unit = Math.Abs(ny - y) / (double)steps;
                    y = ny;
                }
            }
            int x1 = _win.PointsToScreenPixelsX(0), y1 = _win.PointsToScreenPixelsY(0);
            var to = new Rectangle(x1 - _pane.Left, y1 - _pane.Top,
                                   _win.PointsToScreenPixelsX(_pres.PageSetup.SlideWidth) - x1, _win.PointsToScreenPixelsY(_pres.PageSetup.SlideHeight) - y1);
            lock (_sync)
            {
                _target = _goal = (k - 1) * pitch - (y - _pane.Top);
                _lag = 0;
                _omega = omega;
                _settleSlide = k;
                // where it is drawn now, and where PowerPoint shows it (another place or size when it has objects off it)
                _settleFrom = new Rectangle(_slideX - _pane.Left, (int)Math.Round((k - 1) * pitch - _pos), _w, _h);
                _settleTo = to;
                _settleStart = _pos;
                _state = State.Settling;
                Animate();
            }
        }

        /// <summary>A key: the slide across the middle comes back at once, without gliding (the key then goes to it).</summary>
        private void HandBackNow()
        {
            if (_state == State.Off) return;
            if (_state != State.Settling && ChangedElsewhere()) { Abandon(); return; }
            int k = _state == State.Settling ? _settleSlide : SlideAtMiddle();
            if (_state != State.Settling) Settle(k, 30);
            lock (_sync)
            {
                _pos = _target = _goal;
                _vel = 0;
                _animating = false;
            }
            _strip.Redraw();
            Hold();
        }

        /// <summary>
        /// In place: the last frame stays a moment, with no timer of ours running, so that PowerPoint gets
        /// the idle time it draws the slide in; only then does the strip go (else the pane shows empty for a frame).
        /// </summary>
        private void Hold()
        {
            _hold.Stop();
            _hold.Start();
        }

        /// <summary>
        /// A click on the strip. The slide under the pointer glides into PowerPoint's place for it, and the click goes
        /// to PowerPoint at once, at the same spot of that slide, posted to PowerPoint's window under the strip (which
        /// glides on over it): what was clicked is selected straight away, so keys typed while the strip still glides
        /// come after the click, in order (passed on only at the end, 470 ms later, the first letter was lost).
        /// Another click while it glides goes where it falls then; the second click of a double click goes to the
        /// first one's spot, as a double click.
        /// </summary>
        internal void Clicked(Point screen, bool left, int clicks)
        {
            Log("click at " + screen + " while " + _state + (clicks > 1 ? ", the second of a double click" : ""));
            if (_state == State.Off) return;
            try
            {
                int k;
                double fx, fy;
                Spot(screen, out k, out fx, out fy);
                bool twice = clicks > 1 && _state == State.Settling && k == _settleSlide && _clickId == _ids[k - 1];
                if (twice) { fx = _clickX; fy = _clickY; }
                if (_state != State.Settling || k != _settleSlide) Settle(k, 30);
                _clickId = _ids[k - 1];
                _clickX = fx;
                _clickY = fy;
                if (left && fx >= 0 && fx <= 1 && fy >= 0 && fy <= 1) PassClick(k, fx, fy, twice);
            }
            catch (Exception e) { Log("click failed: " + e.Message); Abandon(); }
        }

        private int _clickId;
        private double _clickX, _clickY;
        // the window our own click was posted to, and until when: the hook does not take it for a click elsewhere
        private IntPtr _ownClickWindow;
        private int _ownClickUntil;

        /// <summary>The slide under a point of the screen as the strip shows it now, and where on it (0 to 1 across and down).</summary>
        private void Spot(Point screen, out int k, out double fx, out double fy)
        {
            double pos;
            Rectangle moving;
            lock (_sync) { pos = _pos; moving = SettlingRect(); }
            var local = new Point(screen.X - _pane.Left, screen.Y - _pane.Top);
            if (!moving.IsEmpty && moving.Contains(local))
            {
                // the slide settling is drawn over the others, at its place on the way
                k = _settleSlide;
                fx = (local.X - moving.X) / (double)moving.Width;
                fy = (local.Y - moving.Y) / (double)moving.Height;
                return;
            }
            double pitch = _h + _gap;
            double s = pos + local.Y;
            k = (int)Math.Floor(s / pitch) + 1;
            if (s - (k - 1) * pitch > _h + _gap / 2.0) k++;
            k = Math.Max(1, Math.Min(_ids.Count, k));
            fx = (screen.X - _slideX) / (double)_w;
            fy = (s - (k - 1) * pitch) / _h;
        }

        /// <summary>
        /// Where the settling slide is drawn now in the strip, when PowerPoint shows it at another place or size than
        /// the strip's own for it (it moves between the two); else empty. Call with _sync held.
        /// </summary>
        private Rectangle SettlingRect()
        {
            if (_state != State.Settling || _settleFrom == _settleTo) return Rectangle.Empty;
            double span = _target - _settleStart, t = Math.Abs(span) < 0.5 ? 1 : 1 - (_target - _pos) / span;
            t = Math.Max(0, Math.Min(1, t));
            return new Rectangle((int)Math.Round(_settleFrom.X + (_settleTo.X - _settleFrom.X) * t), (int)Math.Round(_settleFrom.Y + (_settleTo.Y - _settleFrom.Y) * t),
                                 (int)Math.Round(_settleFrom.Width + (_settleTo.Width - _settleFrom.Width) * t), (int)Math.Round(_settleFrom.Height + (_settleTo.Height - _settleFrom.Height) * t));
        }

        /// <summary>
        /// A click on PowerPoint's own slide k at (fx, fy) of it, posted to PowerPoint's window there with that place
        /// in it: PowerPoint takes it as a real click (the object is selected, text gets the cursor there), and the
        /// pointer stays where the hand left it (moved there for a real click and back, it was seen to jump).
        /// </summary>
        private void PassClick(int k, double fx, double fy, bool twice)
        {
            if (_win.View.Slide.SlideID != _ids[k - 1]) { Log("click not passed on: PowerPoint shows another slide"); return; }
            PowerPoint.PageSetup page = _pres.PageSetup;
            int x0 = _win.PointsToScreenPixelsX(0), y0 = _win.PointsToScreenPixelsY(0);
            var at = new Point(x0 + (int)Math.Round((_win.PointsToScreenPixelsX(page.SlideWidth) - x0) * fx),
                               y0 + (int)Math.Round((_win.PointsToScreenPixelsY(page.SlideHeight) - y0) * fy));
            if (!_pane.Contains(at)) { Log("click not passed on: that spot is outside the pane"); return; }
            // a window that is not the active one would take a click as only bringing it forward
            if (new IntPtr(_app.HWND) != _frame) { _win.Activate(); SetForegroundWindow(_frame); }
            // PowerPoint's own window at that point, under the strip (the strip is not one of its child windows)
            IntPtr target = _frame;
            for (int i = 0; i < 8; i++)
            {
                var cp = new POINT { X = at.X, Y = at.Y };
                ScreenToClient(target, ref cp);
                IntPtr child = ChildWindowFromPointEx(target, cp, 0x0001 /* CWP_SKIPINVISIBLE */);
                if (child == IntPtr.Zero || child == target) break;
                target = child;
            }
            var pt = new POINT { X = at.X, Y = at.Y };
            ScreenToClient(target, ref pt);
            var place = new IntPtr((pt.Y << 16) | (pt.X & 0xFFFF));
            _ownClickWindow = target;
            _ownClickUntil = Environment.TickCount + 1000;
            PostMessage(target, twice ? 0x0203 /* WM_LBUTTONDBLCLK */ : 0x0201 /* WM_LBUTTONDOWN */, new IntPtr(1 /* MK_LBUTTON */), place);
            PostMessage(target, 0x0202 /* WM_LBUTTONUP */, IntPtr.Zero, place);
            Log((twice ? "double click" : "click") + " passed on at " + at);
        }

        /// <summary>The pane is PowerPoint's again, as the strip showed it.</summary>
        private void Finish()
        {
            Log("finish on slide " + _current + "; " + _paints + " frames, " + (_paints > 0 ? (_paintMs / _paints).ToString("0.0") : "-") + " ms each, at most " + _paintMax.ToString("0.0") + " ms");
            Abandon();
        }

        /// <summary>The strip goes, whatever PowerPoint shows underneath.</summary>
        private void Abandon()
        {
            if (Logging > 0 && _state != State.Off) Log("abandon while " + _state);
            _state = State.Off;
            lock (_sync) { _animating = false; }          // the drawing thread stops before its next frame
            _tick.Stop();
            _hold.Stop();
            if (_strip != null) { try { _strip.Hide(); } catch { } }
        }

        /// <summary>
        /// PowerPoint shows the slide that is k-th on the strip: found by its id, as the slides may have been put in
        /// another order meanwhile (in another window of the presentation); gone, it throws and the strip goes.
        /// </summary>
        private void GoTo(int k)
        {
            int id = _ids[k - 1];
            _win.View.GotoSlide(_pres.Slides.FindBySlideID(id).SlideIndex);
            _current = k;
            _lastSlideId = id;                          // left by scrolling past: not edited, its picture stays good
            // PowerPoint may fit another zoom to a slide with objects off it (and show a scroll bar):
            // that is its doing, not the user's, so it is the new state to watch for changes from
            try { _zoom = _win.View.Zoom; } catch { }
            RECT cr;
            if (GetWindowRect(_client, out cr)) _clientRect = Rectangle.FromLTRB(cr.L, cr.T, cr.R, cr.B);
        }

        /// <summary>PowerPoint's current slide is not the one the strip left it on (a thumbnail, another window, a macro).</summary>
        private bool ChangedElsewhere()
        {
            try { return _win.View.Slide.SlideID != _lastSlideId; }
            catch { return true; }
        }

        private int SlideAtMiddle()
        {
            double pitch = _h + _gap;
            double m = _pos + _pane.Height / 2.0;
            int k = (int)Math.Floor(m / pitch) + 1;
            if (m - (k - 1) * pitch > _h + _gap / 2.0) k++;
            return Math.Max(1, Math.Min(_ids.Count, k));
        }

        // ------------------------------------------------------------ watching

        /// <summary>
        /// While the strip rests: anything that changes the pane underneath puts it away. Otherwise, for the
        /// active window: a slide that was current and is left by other means may have been edited (its picture
        /// goes); and when the user has been idle a while, pictures of the slides around the current one are made,
        /// one a tick, before the wheel is ever turned: sharp ones next to it, quick drafts further on the way the
        /// wheel went last (see <see cref="Wanted"/>).
        /// </summary>
        private void Watch()
        {
            try
            {
                if (_state == State.Resting) { if (Changed()) Abandon(); return; }
                if (_state != State.Off) return;
                if (_app.SlideShowWindows.Count > 0) return;          // nothing that could make a show stutter
                PowerPoint.DocumentWindow win = _app.ActiveWindow;
                if ((int)win.ViewType != ViewNormal && (int)win.ViewType != ViewSlide) return;
                PowerPoint.Presentation pres = win.Presentation;
                string name = pres.FullName;
                int id = win.View.Slide.SlideID;
                if (name != _presName)
                {
                    lock (_sync) { _win = win; _pres = pres; _presName = name; ReadIds(); }
                    _lastSlideId = id;
                    _design = null;
                }
                else
                {
                    _win = win;
                    if (id != _lastSlideId)
                    {
                        Drop(_lastSlideId);             // left by other means than scrolling: it may have been edited
                        _lastSlideId = id;
                    }
                }
                if (IdleMs() < 700) return;
                CheckDesign();
                if (_pres.Slides.Count != _ids.Count) lock (_sync) ReadIds();
                // the size it is shown at; while the thumbnails are the active pane it cannot be read: as last time then
                try
                {
                    PowerPoint.PageSetup page = _pres.PageSetup;
                    int x0 = win.PointsToScreenPixelsX(0), y0 = win.PointsToScreenPixelsY(0);
                    int w = win.PointsToScreenPixelsX(page.SlideWidth) - x0, h = win.PointsToScreenPixelsY(page.SlideHeight) - y0;
                    if (w >= 40 && h >= 30) lock (_sync) { _w = w; _h = h; }
                }
                catch { }
                if (_w < 40 || _h < 30) return;
                _focus = win.View.Slide.SlideIndex;
                int k;
                bool draft;
                if (NextWanted(_focus, false, out k, out draft)) Make(k, draft);
            }
            catch { }
        }

        /// <summary>When the presentation's themes have changed (another design, other theme colours), all its pictures are old.</summary>
        private void CheckDesign()
        {
            var sb = new System.Text.StringBuilder();
            try
            {
                PowerPoint.Designs designs = _pres.Designs;
                for (int i = 1; i <= designs.Count; i++)
                {
                    PowerPoint.Design d = designs[i];
                    sb.Append(d.Name).Append('|');
                    try
                    {
                        Office.ThemeColorScheme colors = d.SlideMaster.Theme.ThemeColorScheme;
                        for (int c = 1; c <= 12; c++) sb.Append(colors.Colors((Office.MsoThemeColorSchemeIndex)c).RGB).Append(',');
                    }
                    catch { }
                    try
                    {
                        // the theme fonts, Latin and East Asian (changed alone from Design > Variants > Fonts)
                        Office.ThemeFontScheme fonts = d.SlideMaster.Theme.ThemeFontScheme;
                        foreach (Office.MsoFontLanguageIndex l in new[] { Office.MsoFontLanguageIndex.msoThemeLatin, Office.MsoFontLanguageIndex.msoThemeEastAsian })
                            sb.Append(fonts.MajorFont.Item(l).Name).Append('/').Append(fonts.MinorFont.Item(l).Name).Append(',');
                    }
                    catch { }
                    try
                    {
                        // the master's background (Format Background > Apply to All)
                        PowerPoint.FillFormat fill = d.SlideMaster.Background.Fill;
                        sb.Append((int)fill.Type).Append(':').Append(fill.ForeColor.RGB).Append(':').Append(fill.BackColor.RGB).Append(',');
                    }
                    catch { }
                }
            }
            catch { return; }
            string now = sb.ToString();
            if (_design != null && now != _design) { Log("themes changed: pictures dropped"); DropAll(); }
            _design = now;
        }

        private bool Changed()
        {
            if (!IsWindowVisible(_frame) || IsIconic(_frame)) return true;
            if (_app.SlideShowWindows.Count > 0) return true;
            RECT cr;
            if (!GetWindowRect(_client, out cr) || Rectangle.FromLTRB(cr.L, cr.T, cr.R, cr.B) != _clientRect) return true;
            if ((int)_win.ViewType != ViewNormal && (int)_win.ViewType != ViewSlide) return true;
            if (_win.View.Slide.SlideID != _lastSlideId) return true;
            try { if (Math.Abs(_win.View.Zoom - _zoom) > 0.01f) return true; } catch { }
            return false;
        }

        private static int IdleMs()
        {
            var info = new LASTINPUTINFO { cbSize = (uint)Marshal.SizeOf(typeof(LASTINPUTINFO)) };
            return GetLastInputInfo(ref info) ? Environment.TickCount - (int)info.dwTime : 0;
        }

        // ------------------------------------------------------------ pictures

        /// <summary>A slide's picture as a GDI bitmap, ready to be copied to the screen.</summary>
        internal sealed class Picture
        {
            public IntPtr Bitmap;
            public int W, H;                    // its pixels
            public int ForW, ForH;              // the size the slide was shown at when it was made: drawn at that size
            public bool Draft;                  // made small on purpose, to have something at once: made again sharp
            public IntPtr Patch;                // zoomed in: the part that was on the screen, as it was there (sharp)
            public Rectangle PatchAt;           // where that part is in the slide shown at ForW x ForH
            public long Bytes { get { return 4L * W * H + (Patch != IntPtr.Zero ? 4L * PatchAt.Width * PatchAt.Height : 0); } }
        }

        private string Key(int id) { return _presName + "\u0001" + id; }

        /// <summary>The size pictures are made at: the slide's size on the screen up to <see cref="MaxPicturePixels"/>; a draft half that each way.</summary>
        private Size PictureSize(bool draft)
        {
            double pixels = (double)_w * _h, f = pixels > MaxPicturePixels ? Math.Sqrt(MaxPicturePixels / pixels) : 1;
            if (draft) f /= 2;
            return new Size(Math.Max(1, (int)Math.Round(_w * f)), Math.Max(1, (int)Math.Round(_h * f)));
        }

        /// <summary>The picture of slide <paramref name="index"/> (1-based) there is, of whatever size; or null.</summary>
        internal Picture Have(int index)
        {
            lock (_sync)
            {
                if (index < 1 || index > _ids.Count) return null;
                Picture p;
                return _pictures.TryGetValue(Key(_ids[index - 1]), out p) ? p : null;
            }
        }

        /// <summary>No picture, or only the part of it that was on the screen.</summary>
        private static bool Missing(Picture p) { return p == null || p.Bitmap == IntPtr.Zero; }

        /// <summary>Made for the size the slide is shown at now (a draft or not).</summary>
        private bool Fits(Picture p) { return p != null && p.ForW == _w && p.ForH == _h; }

        /// <summary>As sharp as pictures are made at this size.</summary>
        private bool Sharp(Picture p) { return Fits(p) && !p.Draft; }

        /// <summary>
        /// Exports slide <paramref name="index"/> and keeps its picture, on PowerPoint's thread (held up meanwhile).
        /// As a BMP: for a slide with a photo PowerPoint took 350 ms to write a PNG at 3027 x 1703 and 94 ms a BMP,
        /// and a BMP is read straight into a GDI bitmap.
        /// </summary>
        // exports that failed, by picture key: how often, and when to try again (Environment.TickCount)
        private readonly Dictionary<string, int> _failures = new Dictionary<string, int>(), _retryAt = new Dictionary<string, int>();

        /// <summary>Not a slide whose export failed a moment ago.</summary>
        private bool MayMake(int index)
        {
            if (index < 1 || index > _ids.Count) return false;
            int at;
            return !_retryAt.TryGetValue(Key(_ids[index - 1]), out at) || unchecked(Environment.TickCount - at) >= 0;
        }

        internal Picture Make(int index, bool draft)
        {
            int id, forW, forH;
            Size size;
            lock (_sync)
            {
                if (index < 1 || index > _ids.Count || _w <= 0 || _h <= 0) return null;
                id = _ids[index - 1];
                forW = _w;
                forH = _h;
                size = PictureSize(draft);
            }
            var clock = System.Diagnostics.Stopwatch.StartNew();
            long exported = 0;
            string file = Path.Combine(Path.GetTempPath(), "litchi-scroll-" + id + ".bmp");
            IntPtr bitmap = IntPtr.Zero;
            try
            {
                _pres.Slides.FindBySlideID(id).Export(file, "BMP", size.Width, size.Height);
                exported = clock.ElapsedMilliseconds;
                bitmap = LoadBitmap(file, ref size);
            }
            catch { }
            finally { try { File.Delete(file); } catch { } }
            string key = Key(id);
            if (bitmap == IntPtr.Zero)
            {
                // tried again later, more and more seldom (1 s, 2 s, 4 s ... 30 s); meanwhile the other pages are made
                int failures;
                _failures.TryGetValue(key, out failures);
                failures++;
                _failures[key] = failures;
                int wait = Math.Min(30000, 1000 << Math.Min(5, failures - 1));
                _retryAt[key] = Environment.TickCount + wait;
                Log("slide " + index + " could not be exported (" + failures + " times): again in " + wait + " ms");
                return null;
            }
            _failures.Remove(key);
            _retryAt.Remove(key);
            Picture p = Keep(id, new Picture { Bitmap = bitmap, W = size.Width, H = size.Height, ForW = forW, ForH = forH, Draft = draft });
            Log((draft ? "draft of slide " : "picture of slide ") + index + " at " + size.Width + "x" + size.Height + " in " + clock.ElapsedMilliseconds + " ms (" + exported + " export)");
            return p;
        }

        /// <summary>A BMP file as a bitmap in the screen's own format (copied to the screen every frame without converting).</summary>
        private static IntPtr LoadBitmap(string file, ref Size size)
        {
            IntPtr dib = LoadImage(IntPtr.Zero, file, 0 /* IMAGE_BITMAP */, 0, 0, 0x0010 | 0x2000 /* LR_LOADFROMFILE | LR_CREATEDIBSECTION */);
            if (dib == IntPtr.Zero) return IntPtr.Zero;
            try
            {
                BITMAP bm;
                if (GetObject(dib, Marshal.SizeOf(typeof(BITMAP)), out bm) != 0) size = new Size(bm.bmWidth, Math.Abs(bm.bmHeight));
                IntPtr screen = GetDC(IntPtr.Zero);
                IntPtr from = CreateCompatibleDC(screen), to = CreateCompatibleDC(screen);
                IntPtr bitmap = CreateCompatibleBitmap(screen, size.Width, size.Height);
                if (bitmap != IntPtr.Zero)
                {
                    IntPtr a = SelectObject(from, dib), b = SelectObject(to, bitmap);
                    BitBlt(to, 0, 0, size.Width, size.Height, from, 0, 0, 0x00CC0020 /* SRCCOPY */);
                    SelectObject(from, a);
                    SelectObject(to, b);
                }
                DeleteDC(from);
                DeleteDC(to);
                ReleaseDC(IntPtr.Zero, screen);
                return bitmap;
            }
            finally { DeleteObject(dib); }
        }

        /// <summary>Keeps a picture, making room by dropping pictures wanted less (never one on the screen).</summary>
        private Picture Keep(int id, Picture p)
        {
            lock (_sync)
            {
                string key = Key(id);
                Picture old;
                if (_pictures.TryGetValue(key, out old))
                {
                    // the part taken from the screen stays with a picture less sharp than it
                    if (old.Patch != IntPtr.Zero && p.Patch == IntPtr.Zero && old.ForW == p.ForW && old.ForH == p.ForH && p.W < p.ForW)
                    {
                        p.Patch = old.Patch;
                        p.PatchAt = old.PatchAt;
                        old.Patch = IntPtr.Zero;
                    }
                    _pictures.Remove(key);
                    Free(old);
                }
                long total = p.Bytes;
                foreach (Picture q in _pictures.Values) total += q.Bytes;
                int rank = Rank(key);
                while (total > PictureBudget)
                {
                    long freed = Evict(rank);
                    if (freed == 0) break;              // every other one is wanted more: over the budget for a while
                    total -= freed;
                }
                _pictures[key] = p;
                return p;
            }
        }

        private static void Free(Picture p)
        {
            DeleteObject(p.Bitmap);
            if (p.Patch != IntPtr.Zero) DeleteObject(p.Patch);
            p.Bitmap = p.Patch = IntPtr.Zero;
        }

        private void Drop(int id)
        {
            lock (_sync)
            {
                Picture p;
                string key = Key(id);
                if (!_pictures.TryGetValue(key, out p)) return;
                _pictures.Remove(key);
                Free(p);
            }
        }

        /// <summary>Every picture of the presentation (by default the one scrolled last).</summary>
        private void DropAll(string presentation = null)
        {
            lock (_sync)
            {
                string mine = (presentation ?? _presName) + "\u0001";
                foreach (string key in new List<string>(_retryAt.Keys))
                    if (key.StartsWith(mine, StringComparison.Ordinal)) { _retryAt.Remove(key); _failures.Remove(key); }
                foreach (string key in new List<string>(_pictures.Keys))
                    if (key.StartsWith(mine, StringComparison.Ordinal)) { Free(_pictures[key]); _pictures.Remove(key); }
            }
        }

        /// <summary>Makes room: drops the picture wanted least, if it is wanted less than rank <paramref name="than"/>; returns its size (0: none).</summary>
        private long Evict(int than)
        {
            string worst = null;
            int worstRank = than;
            foreach (string key in _pictures.Keys)
            {
                int r = Rank(key);
                if (r > worstRank) { worstRank = r; worst = key; }
            }
            if (worst == null) return 0;
            Picture p = _pictures[worst];
            long bytes = p.Bytes;
            _pictures.Remove(worst);
            Free(p);
            return bytes;
        }

        /// <summary>
        /// The pictures wanted, best first, as steps from the slide in focus the way the wheel went last: the slide
        /// itself, its neighbours and the one after (sharp), then drafts on ahead and a couple behind. As many are
        /// made as <see cref="PictureBudget"/> holds; at "fit" on a 5K screen that is 4 sharp ones and 12 drafts.
        /// </summary>
        private static readonly int[] Wanted = { 0, 1, -1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, -2, -3 };
        private const int SharpWanted = 4;

        /// <summary>How much slide k's picture is wanted, lower first: -1 on the screen, then as <see cref="Wanted"/>, then by distance.</summary>
        private int Rank(int k)
        {
            if (_state != State.Off && _h > 0)
            {
                double pitch = _h + _gap;
                if (k >= (int)Math.Floor(_pos / pitch) + 1 && k <= (int)Math.Floor((_pos + _pane.Height) / pitch) + 1) return -1;
            }
            int step = (k - _focus) * _dir;
            int r = Array.IndexOf(Wanted, step);
            return r >= 0 ? r : 100 + Math.Abs(step);
        }

        private int Rank(string key)
        {
            string mine = _presName + "\u0001";
            if (!key.StartsWith(mine, StringComparison.Ordinal)) return int.MaxValue;        // another presentation's: first to go
            int i;
            if (!int.TryParse(key.Substring(mine.Length), out i)) return int.MaxValue;
            i = _ids.IndexOf(i) + 1;
            return i > 0 ? Rank(i) : int.MaxValue - 1;                                        // a slide no longer there
        }

        /// <summary>The next picture to make around slide <paramref name="c"/> (with or without c itself), within the budget.</summary>
        private bool NextWanted(int c, bool withC, out int k, out bool draft)
        {
            Size full = PictureSize(false), small = PictureSize(true);
            long used = 0;
            for (int r = 0; r < Wanted.Length; r++)
            {
                k = c + Wanted[r] * _dir;
                draft = r >= SharpWanted;
                if (k < 1 || k > _ids.Count) continue;
                used += draft ? 4L * small.Width * small.Height : 4L * full.Width * full.Height;
                if (used > PictureBudget) break;
                if (r == 0 && !withC) continue;         // the current slide: taken from the screen when the wheel turns
                Picture p = Have(k);
                if (draft ? Fits(p) : Sharp(p)) continue;
                if (!MayMake(k)) continue;
                return true;
            }
            k = 0;
            draft = false;
            return false;
        }

        private void ClearPictures()
        {
            lock (_sync)
            {
                foreach (Picture p in _pictures.Values) Free(p);
                _pictures.Clear();
            }
        }

        // ------------------------------------------------------------ where the pane is

        /// <summary>The slide pane from the window's layout: right of the thumbnails, above the notes, left of the scroll bar.</summary>
        private Rectangle Estimate(PowerPoint.DocumentWindow win, Rectangle client)
        {
            double left = client.Left, bottom = client.Bottom;
            try { left = client.Left + client.Width * win.SplitHorizontal / 100.0; } catch { }
            try { bottom = client.Top + client.Height * win.SplitVertical / 100.0; } catch { }
            int right = client.Right - (int)Math.Round(17 * _scale);
            return Rectangle.FromLTRB((int)Math.Round(left), client.Top, right, (int)Math.Round(bottom));
        }

        /// <summary>
        /// The pane's edges, where they can be seen: from the slide outwards along a few lines (not
        /// through the middle, where guides run) to the first pixel that is not the pane's grey.
        /// Sides the slide covers keep the estimate. Also takes the grey itself. Only those lines are read
        /// from the screen (a picture of the whole window took a tenth of a second on a 5K screen).
        /// </summary>
        private Rectangle Measure(IntPtr frame, Rectangle client, Rectangle slide, Rectangle guess)
        {
            var rows = new Dictionary<int, int[]>();
            var columns = new Dictionary<int, int[]>();
            // with another window over the pane's edges the screen would show its edges instead: then the window's own picture
            int[] own = null;
            if (!Unobstructed(Rectangle.Intersect(Rectangle.Inflate(guess, 48, 48), client), frame)) own = OwnPixels(frame, client);
            Func<int, int, bool, Color> at = (x, y, alongRow) =>
            {
                if (!client.Contains(x, y)) return Color.Empty;
                if (own != null) return Color.FromArgb(own[(y - client.Top) * client.Width + (x - client.Left)]);
                int[] line;
                if (alongRow)
                {
                    if (!rows.TryGetValue(y, out line)) rows[y] = line = ScreenLine(new Rectangle(client.Left, y, client.Width, 1));
                    return Color.FromArgb(line[x - client.Left]);
                }
                if (!columns.TryGetValue(x, out line)) columns[x] = line = ScreenLine(new Rectangle(x, client.Top, 1, client.Height));
                return Color.FromArgb(line[y - client.Top]);
            };
            int sy = slide.Top + slide.Height / 3;
            foreach (int sx in new[] { slide.Left - 14, slide.Right + 14 })
                if (sx > guess.Left + 2 && sx < guess.Right - 2 && sy > guess.Top && sy < guess.Bottom) { _back = at(sx, sy, true); break; }
            Func<Color, bool> grey = c => !c.IsEmpty && Math.Abs(c.R - _back.R) + Math.Abs(c.G - _back.G) + Math.Abs(c.B - _back.B) <= 9;

            int left = Edge(guess.Left, slide.Left, -1, true, slide, guess, at, grey);
            int right = Edge(guess.Right, slide.Right, 1, true, slide, guess, at, grey);
            int top = Edge(guess.Top, slide.Top, -1, false, slide, guess, at, grey);
            int bottom = Edge(guess.Bottom, slide.Bottom, 1, false, slide, guess, at, grey);
            return Rectangle.FromLTRB(left, top, right, bottom);
        }

        private static int Edge(int guess, int from, int dir, bool across, Rectangle slide, Rectangle pane,
                                Func<int, int, bool, Color> at, Func<Color, bool> grey)
        {
            if (dir < 0 ? from <= guess + 3 : from >= guess - 3) return guess;
            var found = new List<int>();
            foreach (double f in new[] { 0.15, 0.35, 0.62, 0.85 })
            {
                int line = across ? slide.Top + (int)(slide.Height * f) : slide.Left + (int)(slide.Width * f);
                if (across ? line <= pane.Top || line >= pane.Bottom : line <= pane.Left || line >= pane.Right) continue;
                int p = from + dir * 6, limit = guess + dir * 40;
                while ((dir < 0 ? p > limit : p < limit) && grey(across ? at(p, line, true) : at(line, p, false))) p += dir;
                found.Add(dir < 0 ? p + 1 : p);
            }
            if (found.Count == 0) return guess;
            found.Sort();
            return found[found.Count / 2];
        }

        /// <summary>A rectangle of PowerPoint's window as it has it itself (whatever is over it), as pixels.</summary>
        private int[] OwnPixels(IntPtr frame, Rectangle r)
        {
            IntPtr bitmap = CaptureOwn(r, frame);
            if (bitmap == IntPtr.Zero) return null;
            try
            {
                using (Bitmap b = Image.FromHbitmap(bitmap))
                {
                    var data = b.LockBits(new Rectangle(0, 0, r.Width, r.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                    var px = new int[r.Width * r.Height];
                    Marshal.Copy(data.Scan0, px, 0, px.Length);
                    b.UnlockBits(data);
                    return px;
                }
            }
            finally { DeleteObject(bitmap); }
        }

        /// <summary>A pixel of PowerPoint's window: from the screen, or from the window's own picture where another window is over it.</summary>
        private Color PanePixel(IntPtr frame, int x, int y)
        {
            if (Unobstructed(new Rectangle(x, y, 1, 1), frame)) return ScreenPixel(x, y);
            int[] px = OwnPixels(frame, new Rectangle(x, y, 1, 1));
            return px == null ? _back : Color.FromArgb(px[0]);
        }

        /// <summary>One row or one column of the screen.</summary>
        private static int[] ScreenLine(Rectangle r)
        {
            using (var b = new Bitmap(r.Width, r.Height, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(b)) g.CopyFromScreen(r.Left, r.Top, 0, 0, r.Size);
                var data = b.LockBits(new Rectangle(0, 0, r.Width, r.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var px = new int[r.Width * r.Height];
                Marshal.Copy(data.Scan0, px, 0, px.Length);
                b.UnlockBits(data);
                return px;
            }
        }

        private static Color ScreenPixel(int x, int y)
        {
            IntPtr dc = GetDC(IntPtr.Zero);
            try { int c = GetPixel(dc, x, y); return Color.FromArgb(c & 0xFF, (c >> 8) & 0xFF, (c >> 16) & 0xFF); }
            finally { ReleaseDC(IntPtr.Zero, dc); }
        }

        /// <summary>
        /// Whether what the screen shows in r is this PowerPoint window's own: all of it on a screen, and no other
        /// window over any of it (a dialog, a tool window, a notification, another program's window on top).
        /// </summary>
        private bool Unobstructed(Rectangle r) { return Unobstructed(r, _frame); }

        private bool Unobstructed(Rectangle r, IntPtr frame)
        {
            foreach (var p in new[] { new POINT { X = r.Left, Y = r.Top }, new POINT { X = r.Right - 1, Y = r.Top }, new POINT { X = r.Left, Y = r.Bottom - 1 },
                                      new POINT { X = r.Right - 1, Y = r.Bottom - 1 }, new POINT { X = r.Left + r.Width / 2, Y = r.Top + r.Height / 2 } })
                if (MonitorFromPoint(p, 0 /* MONITOR_DEFAULTTONULL */) == IntPtr.Zero) { Log("part of the slide is off the screens"); return false; }
            // the windows above PowerPoint's, nearest first
            for (IntPtr h = GetWindow(frame, 3 /* GW_HWNDPREV */); h != IntPtr.Zero; h = GetWindow(h, 3))
            {
                if (!IsWindowVisible(h) || IsIconic(h)) continue;
                // overlays the pointer goes through (a graphics driver's, a recorder's frame): there to be not there
                int ex = GetWindowLong(h, -20 /* GWL_EXSTYLE */);
                if ((ex & 0x00080000 /* WS_EX_LAYERED */) != 0 && (ex & 0x00000020 /* WS_EX_TRANSPARENT */) != 0) continue;
                int cloaked;
                if (DwmGetWindowAttribute(h, 14 /* DWMWA_CLOAKED */, out cloaked, 4) == 0 && cloaked != 0) continue;
                RECT wr;
                if (DwmGetWindowAttribute(h, 9 /* DWMWA_EXTENDED_FRAME_BOUNDS */, out wr, Marshal.SizeOf(typeof(RECT))) != 0 && !GetWindowRect(h, out wr)) continue;
                if (Rectangle.FromLTRB(wr.L, wr.T, wr.R, wr.B).IntersectsWith(r))
                {
                    if (Logging > 0)
                    {
                        var c = new System.Text.StringBuilder(128);
                        GetClassName(h, c, 128);
                        Log(r + " is partly covered by " + c + " " + Rectangle.FromLTRB(wr.L, wr.T, wr.R, wr.B) + ": taken from the window itself");
                    }
                    return false;
                }
            }
            return true;
        }

        /// <summary>
        /// A rectangle of the screen as PowerPoint's window has it, whatever is over it or off the screens: the
        /// window's own picture from DWM (PrintWindow, PW_RENDERFULLCONTENT; 50 ms for a 5K window, against
        /// 30 ms to copy the screen and 60 to 120 ms to export a slide with a photo), the rectangle cut from it.
        /// </summary>
        private IntPtr CaptureOwn(Rectangle r) { return CaptureOwn(r, _frame); }

        private IntPtr CaptureOwn(Rectangle r, IntPtr frame)
        {
            RECT fr;
            if (!GetWindowRect(frame, out fr)) return IntPtr.Zero;
            int fw = fr.R - fr.L, fh = fr.B - fr.T;
            IntPtr screen = GetDC(IntPtr.Zero);
            IntPtr whole = CreateCompatibleDC(screen), part = CreateCompatibleDC(screen);
            IntPtr wholeBitmap = CreateCompatibleBitmap(screen, fw, fh), partBitmap = CreateCompatibleBitmap(screen, r.Width, r.Height);
            IntPtr a = SelectObject(whole, wholeBitmap), b = SelectObject(part, partBitmap);
            bool ok = PrintWindow(frame, whole, 2 /* PW_RENDERFULLCONTENT */);
            if (ok) BitBlt(part, 0, 0, r.Width, r.Height, whole, r.Left - fr.L, r.Top - fr.T, 0x00CC0020 /* SRCCOPY */);
            SelectObject(whole, a);
            SelectObject(part, b);
            DeleteObject(wholeBitmap);
            DeleteDC(whole);
            DeleteDC(part);
            ReleaseDC(IntPtr.Zero, screen);
            if (ok) return partBitmap;
            DeleteObject(partBitmap);
            return IntPtr.Zero;
        }

        /// <summary>The screen in a rectangle, straight into a GDI bitmap (no GDI+ picture in between).</summary>
        private static IntPtr CaptureBitmap(Rectangle r)
        {
            IntPtr screen = GetDC(IntPtr.Zero);
            IntPtr mem = CreateCompatibleDC(screen);
            IntPtr bitmap = CreateCompatibleBitmap(screen, r.Width, r.Height);
            IntPtr old = SelectObject(mem, bitmap);
            BitBlt(mem, 0, 0, r.Width, r.Height, screen, r.Left, r.Top, 0x00CC0020 /* SRCCOPY */);
            SelectObject(mem, old);
            DeleteDC(mem);
            ReleaseDC(IntPtr.Zero, screen);
            return bitmap;
        }

        // ------------------------------------------------------------ drawing the strip

        /// <summary>
        /// The slides one under the other, moved up by the scroll position, straight to the window's
        /// device context: the grey around them, then each picture copied with BitBlt (no GDI+ and no
        /// second buffer, so a frame of a 4 K pane takes a few milliseconds). A picture not made yet
        /// shows as a white page and is made a moment later.
        /// </summary>
        /// <summary>
        /// The part of the strip a frame changes while it scrolls: the column of pages (the grey either side stays
        /// as it was drawn). Empty while a slide settles, which can move out of the column: whole frames then.
        /// </summary>
        internal Rectangle Column(Size size)
        {
            if (_state == State.Settling || _h <= 0) return Rectangle.Empty;
            return Rectangle.Intersect(new Rectangle(_slideX - _pane.Left - 1, 0, _w + 2, size.Height), new Rectangle(Point.Empty, size));
        }

        internal void Paint(IntPtr hdc, int width, int height, bool columnOnly = false)
        {
            if (_h <= 0) return;
            double pitch = _h + _gap;
            int x = _slideX - _pane.Left;
            int first = Math.Max(1, (int)Math.Floor(_pos / pitch) + 1);
            int last = Math.Min(_ids.Count, (int)Math.Floor((_pos + height) / pitch) + 1);
            IntPtr grey = CreateSolidBrush(ToColorRef(_back)), white = CreateSolidBrush(0xFFFFFF), edge = CreateSolidBrush(ToColorRef(Color.FromArgb(198, 198, 198)));
            IntPtr mem = CreateCompatibleDC(hdc);
            bool missing = false;
            try
            {
                if (!columnOnly)
                {
                    Fill(hdc, grey, 0, 0, Math.Max(0, x - 1), height);                 // left of the pages
                    Fill(hdc, grey, x + _w + 1, 0, width, height);                     // right of them
                }
                int filled = 0;                                                         // the column: pages and the gaps between them
                Rectangle moving = Rectangle.Empty;
                for (int k = first; k <= last; k++)
                {
                    int y = (int)Math.Round((k - 1) * pitch - _pos);
                    Fill(hdc, grey, x - 1, filled, x + _w + 1, y - 1);
                    filled = y + _h + 1;
                    var r = new Rectangle(x, y, _w, _h);
                    if (_state == State.Settling && k == _settleSlide && _settleFrom != _settleTo)
                    {
                        // drawn last, over its neighbours, on its way to PowerPoint's place and size for it
                        moving = SettlingRect();
                        Fill(hdc, grey, r.Left - 1, r.Top - 1, r.Right + 1, r.Bottom + 1);
                        continue;
                    }
                    if (!Page(hdc, mem, edge, white, k, r, width, height)) missing = true;
                }
                Fill(hdc, grey, x - 1, filled, x + _w + 1, height);
                // every frame repaints the margins, the column and the settling slide's place on it, so the
                // slide on its way leaves nothing behind
                if (!moving.IsEmpty && !Page(hdc, mem, edge, white, _settleSlide, moving, width, height)) missing = true;
            }
            finally
            {
                DeleteDC(mem);
                DeleteObject(grey); DeleteObject(white); DeleteObject(edge);
            }
            if (missing) { _missing = true; _whiteFrames++; }   // made on PowerPoint's thread, when the wheel lets it
        }

        /// <summary>One page with its hairline frame: its picture (scaled when made at another size), or a white page.</summary>
        private bool Page(IntPtr hdc, IntPtr mem, IntPtr edge, IntPtr white, int k, Rectangle r, int width, int height)
        {
            Fill(hdc, edge, r.Left - 1, r.Top - 1, r.Right + 1, r.Top);
            Fill(hdc, edge, r.Left - 1, r.Bottom, r.Right + 1, r.Bottom + 1);
            Fill(hdc, edge, r.Left - 1, r.Top, r.Left, r.Bottom);
            Fill(hdc, edge, r.Right, r.Top, r.Right + 1, r.Bottom);
            Picture p = Have(k);
            if (p == null) { Fill(hdc, white, r.Left, r.Top, r.Right, r.Bottom); return false; }
            bool patched = p.Patch != IntPtr.Zero && p.ForW == r.Width && p.ForH == r.Height;
            if (p.Bitmap == IntPtr.Zero)
            {
                // only the part taken from the screen: white around it
                Fill(hdc, white, r.Left, r.Top, r.Right, r.Bottom);
                if (patched)
                {
                    IntPtr was = SelectObject(mem, p.Patch);
                    BitBlt(hdc, r.Left + p.PatchAt.X, r.Top + p.PatchAt.Y, p.PatchAt.Width, p.PatchAt.Height, mem, 0, 0, 0x00CC0020);
                    SelectObject(mem, was);
                }
                return false;
            }
            IntPtr old = SelectObject(mem, p.Bitmap);
            var seen = Rectangle.Intersect(r, new Rectangle(0, 0, width, height));
            if (p.W == r.Width && p.H == r.Height) BitBlt(hdc, r.Left, r.Top, r.Width, r.Height, mem, 0, 0, 0x00CC0020 /* SRCCOPY */);
            else if (seen.Width > 0 && seen.Height > 0 && !(patched && new Rectangle(r.Left + p.PatchAt.X, r.Top + p.PatchAt.Y, p.PatchAt.Width, p.PatchAt.Height).Contains(seen)))
            {
                // smaller than shown (a draft, zoomed far in, or made at another size): plain scaling while it moves,
                // smooth scaling once it is still; and only the part in the window (GDI scales the whole rectangle it is
                // given, seen or not: a slide zoomed in to 7680 x 4320 took 47 ms a frame), in whole source pixels
                double fx = (double)p.W / r.Width, fy = (double)p.H / r.Height;
                int sx0 = Math.Max(0, (int)Math.Floor((seen.Left - r.Left) * fx)), sy0 = Math.Max(0, (int)Math.Floor((seen.Top - r.Top) * fy));
                int sx1 = Math.Min(p.W, (int)Math.Ceiling((seen.Right - r.Left) * fx)), sy1 = Math.Min(p.H, (int)Math.Ceiling((seen.Bottom - r.Top) * fy));
                int dx0 = r.Left + (int)Math.Round(sx0 / fx), dy0 = r.Top + (int)Math.Round(sy0 / fy);
                int dx1 = r.Left + (int)Math.Round(sx1 / fx), dy1 = r.Top + (int)Math.Round(sy1 / fy);
                SetStretchBltMode(hdc, _animating ? 3 /* COLORONCOLOR */ : 4 /* HALFTONE */);
                SetBrushOrgEx(hdc, 0, 0, IntPtr.Zero);
                // not under the part from the screen, which is drawn over it anyway
                if (patched) ExcludeClipRect(hdc, r.Left + p.PatchAt.Left, r.Top + p.PatchAt.Top, r.Left + p.PatchAt.Right, r.Top + p.PatchAt.Bottom);
                StretchBlt(hdc, dx0, dy0, dx1 - dx0, dy1 - dy0, mem, sx0, sy0, sx1 - sx0, sy1 - sy0, 0x00CC0020);
                if (patched) SelectClipRgn(hdc, IntPtr.Zero);
            }
            if (patched)
            {
                SelectObject(mem, p.Patch);
                BitBlt(hdc, r.Left + p.PatchAt.X, r.Top + p.PatchAt.Y, p.PatchAt.Width, p.PatchAt.Height, mem, 0, 0, 0x00CC0020);
            }
            SelectObject(mem, old);
            return true;
        }

        /// <summary>
        /// Pictures for the strip, one a call (an export holds up PowerPoint's thread). While it moves: a quick
        /// draft of a page on the screen, or the next one to come, that has none, so no page stays white for long.
        /// Once it is still: the pages on the screen sharp, then in idle time the ones around, as <see cref="Watch"/>.
        /// </summary>
        internal void Prepare()
        {
            if (_state == State.Off || _h <= 0) return;
            bool moving;
            double pos;
            lock (_sync) { moving = _animating; pos = _pos; }
            bool busy = moving || _state == State.Settling || (_state == State.Scrolling && Environment.TickCount - _lastWheel < 250);
            double pitch = _h + _gap;
            int first = Math.Max(1, (int)Math.Floor(pos / pitch) + 1);
            int last = Math.Min(_ids.Count, (int)Math.Floor((pos + _pane.Height) / pitch) + 1);
            _focus = Math.Max(1, Math.Min(_ids.Count, (int)Math.Floor((pos + _pane.Height / 2.0) / pitch) + 1));
            if (busy)
            {
                if (_state == State.Settling && !_missing) return;
                _missing = false;
                // the pages on the screen, the way it moves first, and the next one to come
                int to = _dir > 0 ? last + 1 : first - 1;
                for (int k = _dir > 0 ? first : last; ; k += _dir)
                {
                    if (k >= 1 && k <= _ids.Count && Missing(Have(k)) && MayMake(k)) { Make(k, true); RedrawIfStill(); return; }
                    if (k == to) break;
                }
                return;
            }
            _missing = false;
            for (int k = first; k <= last; k++)
                if (!Sharp(Have(k)) && MayMake(k)) { Make(k, false); RedrawIfStill(); return; }
            if (_state == State.Resting && IdleMs() >= 300)
            {
                int k;
                bool draft;
                if (NextWanted(_focus, true, out k, out draft)) Make(k, draft);
            }
        }

        private void RedrawIfStill()
        {
            bool moving;
            lock (_sync) moving = _animating;
            if (!moving && _state != State.Off && _strip != null) _strip.Redraw();
        }


        private static void Fill(IntPtr hdc, IntPtr brush, int l, int t, int r, int b)
        {
            if (r <= l || b <= t) return;
            var rc = new RECT { L = l, T = t, R = r, B = b };
            FillRect(hdc, ref rc, brush);
        }

        private static int ToColorRef(Color c) { return c.R | (c.G << 8) | (c.B << 16); }

        private sealed class StripWindow : Form
        {
            private readonly ContinuousScroll _owner;
            private readonly Timer _later = new Timer { Interval = 60 };
            private IntPtr _frame;

            public StripWindow(ContinuousScroll owner)
            {
                _owner = owner;
                FormBorderStyle = FormBorderStyle.None;
                ShowInTaskbar = false;
                StartPosition = FormStartPosition.Manual;
                AutoScaleMode = AutoScaleMode.None;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.Opaque, true);
                SetStyle(ControlStyles.OptimizedDoubleBuffer, false);
                _later.Tick += delegate { try { _owner.Prepare(); } catch { } };
                _uiThread = System.Threading.Thread.CurrentThread.ManagedThreadId;
            }

            private readonly int _uiThread;
            private IntPtr _hwnd;                   // for the drawing thread, which may not ask the form for it
            private Size _size;

            protected override bool ShowWithoutActivation { get { return true; } }

            protected override CreateParams CreateParams
            {
                get
                {
                    CreateParams cp = base.CreateParams;
                    cp.Style = unchecked((int)0x80000000);                // WS_POPUP
                    cp.ExStyle |= 0x08000000 | 0x00000080;                // WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW
                    if (_frame != IntPtr.Zero) cp.Parent = _frame;       // owned by PowerPoint's window: above it, not above other programs
                    return cp;
                }
            }

            public void ShowOver(IntPtr frame, Rectangle pane)
            {
                if (frame != _frame)
                {
                    _frame = frame;
                    if (IsHandleCreated) SetWindowLongPtr(Handle, -8 /* GWLP_HWNDPARENT */, frame);
                }
                if (!IsHandleCreated) CreateHandle();
                _hwnd = Handle;
                _size = pane.Size;
                // right above PowerPoint's window: an owned window that was hidden while its owner came to the
                // front can be left under it; not at the very top either, over other programs' windows
                IntPtr above = GetWindow(frame, 3 /* GW_HWNDPREV */);
                if (above == Handle) SetWindowPos(Handle, IntPtr.Zero, pane.Left, pane.Top, pane.Width, pane.Height, 0x0010 | 0x0004 /* NOACTIVATE | NOZORDER */);
                else SetWindowPos(Handle, above == IntPtr.Zero ? IntPtr.Zero /* HWND_TOP */ : above, pane.Left, pane.Top, pane.Width, pane.Height, 0x0010 /* NOACTIVATE */);
                lock (_owner._sync) { _uiBack.Column = Rectangle.Empty; _renderBack.Column = Rectangle.Empty; }
                if (!Visible) Show();
                _later.Start();
                Redraw();
            }

            protected override void OnVisibleChanged(EventArgs e)
            {
                base.OnVisibleChanged(e);
                if (!Visible) _later.Stop();
            }

            // a frame is drawn into a buffer first and then copied to the window in one go (drawn straight to the
            // window, the screen could show it half done); one buffer for each thread that draws
            private sealed class Back { public IntPtr DC, Bitmap, Old; public Size Size; public Rectangle Column; }
            private readonly Back _uiBack = new Back(), _renderBack = new Back();

            /// <summary>Draws a frame now, on PowerPoint's thread.</summary>
            public void Redraw()
            {
                lock (_owner._sync) DrawNow();
            }

            /// <summary>Draws a frame now, on whichever thread (the caller holds _sync).</summary>
            public void DrawNow()
            {
                if (_hwnd == IntPtr.Zero) return;
                var clock = System.Diagnostics.Stopwatch.StartNew();
                IntPtr hdc = GetDC(_hwnd);
                try { Present(hdc); }
                finally { ReleaseDC(_hwnd, hdc); }
                _owner.Painted(clock.Elapsed.TotalMilliseconds);
            }

            private void Present(IntPtr hdc)
            {
                Size size = _size;
                if (size.Width <= 0 || size.Height <= 0) return;
                Back b = System.Threading.Thread.CurrentThread.ManagedThreadId == _uiThread ? _uiBack : _renderBack;
                if (b.DC == IntPtr.Zero || size != b.Size)
                {
                    FreeBack(b);
                    b.DC = CreateCompatibleDC(hdc);
                    b.Bitmap = CreateCompatibleBitmap(hdc, size.Width, size.Height);
                    b.Old = SelectObject(b.DC, b.Bitmap);
                    b.Size = size;
                }
                // the column of pages only, once this buffer and the window have the grey either side of it
                // (a whole 4230 x 1748 frame copied 144 times a second was most of a frame's time)
                Rectangle column = _owner.Column(size);
                bool columnOnly = !column.IsEmpty && column == b.Column;
                _owner.Paint(b.DC, size.Width, size.Height, columnOnly);
                if (columnOnly) BitBlt(hdc, column.X, 0, column.Width, size.Height, b.DC, column.X, 0, 0x00CC0020 /* SRCCOPY */);
                else BitBlt(hdc, 0, 0, size.Width, size.Height, b.DC, 0, 0, 0x00CC0020);
                b.Column = column;
            }

            private static void FreeBack(Back b)
            {
                if (b.DC == IntPtr.Zero) return;
                SelectObject(b.DC, b.Old);
                DeleteObject(b.Bitmap);
                DeleteDC(b.DC);
                b.DC = b.Bitmap = b.Old = IntPtr.Zero;
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                IntPtr hdc = e.Graphics.GetHdc();
                // Windows asks for a part it has lost (anywhere, not only the column): a whole frame
                try { lock (_owner._sync) { _uiBack.Column = Rectangle.Empty; Present(hdc); } }
                catch { }
                finally { e.Graphics.ReleaseHdc(hdc); }
            }

            protected override void OnMouseDown(MouseEventArgs e)
            {
                base.OnMouseDown(e);
                _owner.Clicked(PointToScreen(e.Location), e.Button == MouseButtons.Left, e.Clicks);
            }

            protected override void WndProc(ref Message m)
            {
                if (m.Msg == 0x0021) { m.Result = new IntPtr(3); return; }   // WM_MOUSEACTIVATE: MA_NOACTIVATE
                if (m.Msg == 0x02E0) { m.Result = IntPtr.Zero; return; }     // WM_DPICHANGED: keep the size we gave it, in pixels
                base.WndProc(ref m);
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing) _later.Dispose();
                lock (_owner._sync) { FreeBack(_uiBack); FreeBack(_renderBack); }
                base.Dispose(disposing);
            }
        }

        // ------------------------------------------------------------ timings, for trying it out (HKCU\Software\PptSelectionExport\ScrollLog = 1)

        private int _paints;
        private double _paintMs, _paintMax;
        private static int _logging = -1;

        private static int Logging { get { if (_logging < 0) Log(null); return _logging; } }

        internal void Painted(double ms)
        {
            _paints++;
            _paintMs += ms;
            _paintMax = Math.Max(_paintMax, ms);
        }

        private static void Log(string line)
        {
            if (_logging < 0)
            {
                try
                {
                    using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\PptSelectionExport"))
                        _logging = k == null ? 0 : Math.Max(0, Math.Min(2, Convert.ToInt32(k.GetValue("ScrollLog", 0))));
                }
                catch { _logging = 0; }
            }
            if (_logging < 1 || line == null) return;
            try { File.AppendAllText(Path.Combine(Path.GetTempPath(), "litchi-scroll.log"), DateTime.Now.ToString("HH:mm:ss.fff") + " " + line + Environment.NewLine); }
            catch { }
        }

        // ------------------------------------------------------------ Win32

        [StructLayout(LayoutKind.Sequential)] private struct POINT { public int X, Y; }
        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int L, T, R, B; }
        [StructLayout(LayoutKind.Sequential)] private struct BITMAP { public int bmType, bmWidth, bmHeight, bmWidthBytes; public ushort bmPlanes, bmBitsPixel; public IntPtr bmBits; }
        [StructLayout(LayoutKind.Sequential)] private struct LASTINPUTINFO { public uint cbSize; public uint dwTime; }
        [StructLayout(LayoutKind.Sequential)]
        private struct MOUSEHOOKSTRUCT { public POINT pt; public IntPtr hwnd; public uint wHitTestCode; public IntPtr dwExtraInfo; }
        [StructLayout(LayoutKind.Sequential)]
        private struct MOUSEHOOKSTRUCTEX { public POINT pt; public IntPtr hwnd; public uint wHitTestCode; public IntPtr dwExtraInfo; public uint mouseData; }

        private delegate IntPtr HookProc(int code, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern IntPtr SetWindowsHookEx(int id, HookProc proc, IntPtr module, uint thread);
        [DllImport("user32.dll")] private static extern bool UnhookWindowsHookEx(IntPtr hook);
        [DllImport("user32.dll")] private static extern IntPtr CallNextHookEx(IntPtr hook, int code, IntPtr wParam, IntPtr lParam);
        [DllImport("kernel32.dll")] private static extern uint GetCurrentThreadId();
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern IntPtr FindWindowEx(IntPtr parent, IntPtr after, string cls, string title);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern bool IsChild(IntPtr parent, IntPtr child);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr h);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr h, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr h, uint cmd);
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(POINT p);
        [DllImport("user32.dll")] private static extern bool ScreenToClient(IntPtr h, ref POINT p);
        [DllImport("user32.dll")] private static extern IntPtr ChildWindowFromPointEx(IntPtr parent, POINT p, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr MonitorFromPoint(POINT p, uint flags);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")] private static extern int GetWindowLong(IntPtr h, int index);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, System.Text.StringBuilder name, int size);
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr h, int attribute, out int value, int size);
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr h, int attribute, out RECT value, int size);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
        [DllImport("user32.dll")] private static extern bool SetCursorPos(int x, int y);
        [DllImport("user32.dll")] private static extern short GetAsyncKeyState(int key);
        [DllImport("user32.dll")] private static extern short GetKeyState(int key);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, IntPtr processId);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr h);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr h);
        [DllImport("dwmapi.dll")] private static extern int DwmFlush();
        [DllImport("user32.dll")] private static extern bool GetLastInputInfo(ref LASTINPUTINFO info);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr h);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr h, IntPtr hdc);
        [DllImport("user32.dll")] private static extern int FillRect(IntPtr hdc, ref RECT r, IntPtr brush);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateSolidBrush(int color);
        [DllImport("gdi32.dll")] private static extern int GetPixel(IntPtr hdc, int x, int y);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr hdc);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleBitmap(IntPtr hdc, int w, int h);
        [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr hdc);
        [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool BitBlt(IntPtr dst, int x, int y, int w, int h, IntPtr src, int sx, int sy, int rop);
        [DllImport("gdi32.dll")] private static extern bool StretchBlt(IntPtr dst, int x, int y, int w, int h, IntPtr src, int sx, int sy, int sw, int sh, int rop);
        [DllImport("gdi32.dll")] private static extern int SetStretchBltMode(IntPtr hdc, int mode);
        [DllImport("gdi32.dll")] private static extern bool SetBrushOrgEx(IntPtr hdc, int x, int y, IntPtr old);
        [DllImport("gdi32.dll")] private static extern int ExcludeClipRect(IntPtr hdc, int left, int top, int right, int bottom);
        [DllImport("gdi32.dll")] private static extern int SelectClipRgn(IntPtr hdc, IntPtr region);
        [DllImport("gdi32.dll", EntryPoint = "GetObjectW")] private static extern int GetObject(IntPtr obj, int size, out BITMAP bm);
        [DllImport("user32.dll", CharSet = CharSet.Unicode, EntryPoint = "LoadImageW")] private static extern IntPtr LoadImage(IntPtr instance, string name, uint type, int cx, int cy, uint flags);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] private static extern IntPtr SetWindowLongPtr64(IntPtr h, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")] private static extern IntPtr SetWindowLong32(IntPtr h, int index, IntPtr value);

        private static IntPtr SetWindowLongPtr(IntPtr h, int index, IntPtr value)
        {
            return IntPtr.Size == 8 ? SetWindowLongPtr64(h, index, value) : SetWindowLong32(h, index, value);
        }
    }
}
