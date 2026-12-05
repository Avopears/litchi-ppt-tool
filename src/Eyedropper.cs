using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// Takes a colour from anywhere on the screen, as PowerPoint's own eyedropper does: the screen is taken as it is and
    /// shown over itself, a magnifier follows the pointer with the colour under it, a click takes that colour, Esc or a
    /// right click gives up. The arrow keys move the pointer a pixel at a time and Enter takes the colour under it.
    /// </summary>
    internal static class Eyedropper
    {
        /// <summary>The colour picked, or null when the user gave up.</summary>
        public static Color? Pick(IWin32Window owner)
        {
            // physical pixels on every screen, also with screens scaled differently
            IntPtr previous = IntPtr.Zero;
            try { previous = SetThreadDpiAwarenessContext(PerMonitorAwareV2); }
            catch (EntryPointNotFoundException) { }        // before Windows 10 1607: the process's own scaling
            try
            {
                var all = new Rectangle(GetSystemMetrics(76), GetSystemMetrics(77), GetSystemMetrics(78), GetSystemMetrics(79));
                if (all.Width <= 0 || all.Height <= 0) return null;
                using (Bitmap shot = Capture(all))
                using (var form = new EyedropperForm(shot, all))
                    return form.ShowDialog(owner) == DialogResult.OK ? form.Picked : (Color?)null;
            }
            finally
            {
                if (previous != IntPtr.Zero)
                {
                    try { SetThreadDpiAwarenessContext(previous); } catch (EntryPointNotFoundException) { }
                }
            }
        }

        /// <summary>
        /// The same a moment later, once the ribbon's menu has closed and what was under it is drawn again;
        /// <paramref name="picked"/> gets the colour (it is not called when the user gives up).
        /// </summary>
        public static void PickLater(Func<IWin32Window> owner, Action<Color> picked)
        {
            var timer = new Timer { Interval = 200 };
            timer.Tick += delegate
            {
                timer.Stop();
                timer.Dispose();
                IWin32Window o = owner();
                try
                {
                    Color? c = Pick(o);
                    if (c.HasValue) picked(c.Value);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(o, Strings.T("msg.shape.failed", ex.Message), Strings.T("eyedropper.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            timer.Start();
        }

        /// <summary>
        /// What the screen shows in <paramref name="area"/> (screen coordinates), layered windows included. BitBlt is called
        /// directly: Graphics.CopyFromScreen refuses SRCCOPY with CAPTUREBLT as a value its enumeration does not have.
        /// </summary>
        internal static Bitmap Capture(Rectangle area)
        {
            var shot = new Bitmap(area.Width, area.Height, PixelFormat.Format32bppRgb);
            try
            {
                using (Graphics g = Graphics.FromImage(shot))
                {
                    IntPtr into = g.GetHdc();
                    IntPtr screen = GetDC(IntPtr.Zero);
                    try
                    {
                        if (!BitBlt(into, 0, 0, area.Width, area.Height, screen, area.X, area.Y, SrcCopy | CaptureBlt))
                            throw new System.ComponentModel.Win32Exception(Marshal.GetLastWin32Error());
                    }
                    finally
                    {
                        ReleaseDC(IntPtr.Zero, screen);
                        g.ReleaseHdc(into);
                    }
                }
                return shot;
            }
            catch
            {
                shot.Dispose();
                throw;
            }
        }

        private const int SrcCopy = 0x00CC0020, CaptureBlt = 0x40000000;
        private static readonly IntPtr PerMonitorAwareV2 = new IntPtr(-4);

        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern int GetSystemMetrics(int index);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern bool BitBlt(IntPtr dest, int x, int y, int w, int h, IntPtr src, int sx, int sy, int rop);
    }

    /// <summary>The screen as it was taken, over the whole desktop, with the magnifier at the pointer.</summary>
    internal sealed class EyedropperForm : Form
    {
        private const int Cells = 15, Cell = 9, Gap = 22;          // the magnifier: 15 x 15 pixels, each 9 wide; its distance from the pointer

        private readonly Bitmap _shot;
        private readonly Rectangle _area;
        private Point _at = new Point(-1, -1);                     // the pixel under the pointer, in the window
        private Rectangle _drawn;                                  // where the magnifier is drawn
        private bool _pressed;

        public Color Picked { get; private set; }

        public EyedropperForm(Bitmap shot, Rectangle area)
        {
            _shot = shot;
            _area = area;
            Text = Strings.T("eyedropper.title");
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            KeyPreview = true;
            Bounds = area;
            Cursor = Cursors.Cross;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.Opaque, true);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x02E0) { m.Result = IntPtr.Zero; return; }    // WM_DPICHANGED: it covers every screen as it is
            base.WndProc(ref m);
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Bounds = _area;
            Activate();
            MoveTo(PointToClient(Cursor.Position));
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (DialogResult == DialogResult.None && Visible) DialogResult = DialogResult.Cancel;     // switched away: give up
        }

        // ------------------------------------------------------------------ input

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            MoveTo(e.Location);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button == MouseButtons.Left) _pressed = true;
            else if (e.Button == MouseButtons.Right) DialogResult = DialogResult.Cancel;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            // on release, so that PowerPoint does not get a release without its press
            if (e.Button == MouseButtons.Left && _pressed) Take(e.Location);
        }

        protected override void OnKeyDown(KeyEventArgs e)
        {
            base.OnKeyDown(e);
            int dx = 0, dy = 0;
            switch (e.KeyCode)
            {
                case Keys.Escape: DialogResult = DialogResult.Cancel; break;
                case Keys.Enter: case Keys.Space: Take(_at); break;
                case Keys.Left: dx = -1; break;
                case Keys.Right: dx = 1; break;
                case Keys.Up: dy = -1; break;
                case Keys.Down: dy = 1; break;
                default: return;
            }
            if (dx != 0 || dy != 0)
            {
                Point p = Cursor.Position;
                Cursor.Position = new Point(p.X + dx, p.Y + dy);
                MoveTo(PointToClient(Cursor.Position));
            }
            e.Handled = e.SuppressKeyPress = true;
        }

        private void Take(Point p)
        {
            if (!Inside(p)) return;
            Picked = Color.FromArgb(255, _shot.GetPixel(p.X, p.Y));
            DialogResult = DialogResult.OK;
        }

        private bool Inside(Point p) { return p.X >= 0 && p.Y >= 0 && p.X < _shot.Width && p.Y < _shot.Height; }

        // ------------------------------------------------------------------ drawing

        private void MoveTo(Point p)
        {
            _at = p;
            Rectangle old = _drawn;
            _drawn = Inside(p) ? Box(p) : Rectangle.Empty;
            if (!old.IsEmpty) Invalidate(old);
            if (!_drawn.IsEmpty) Invalidate(_drawn);
        }

        /// <summary>The scaling of the screen under the pointer.</summary>
        private float ScaleAt(Point client)
        {
            try
            {
                IntPtr monitor = MonitorFromPoint(new POINT { X = client.X + _area.X, Y = client.Y + _area.Y }, 2);
                uint dx, dy;
                if (GetDpiForMonitor(monitor, 0, out dx, out dy) == 0 && dx >= 96) return dx / 96f;
            }
            catch (DllNotFoundException) { }
            catch (EntryPointNotFoundException) { }
            return 1f;
        }

        /// <summary>The magnifier with its label, beside the pointer, inside the screen the pointer is on.</summary>
        private Rectangle Box(Point p)
        {
            float s = ScaleAt(p);
            int size = Cells * (int)Math.Round(Cell * s), label = (int)Math.Round(44 * s), gap = (int)Math.Round(Gap * s);
            Rectangle screen = Screen.FromPoint(new Point(p.X + _area.X, p.Y + _area.Y)).Bounds;
            screen.Offset(-_area.X, -_area.Y);
            int x = p.X + gap, y = p.Y + gap;
            if (x + size > screen.Right) x = p.X - gap - size;
            if (y + size + label > screen.Bottom) y = p.Y - gap - size - label;
            return new Rectangle(x, y, size, size + label);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle clip = e.ClipRectangle;
            g.DrawImage(_shot, clip, clip, GraphicsUnit.Pixel);
            if (!_drawn.IsEmpty && _drawn.IntersectsWith(clip)) DrawMagnifier(g);
        }

        private void DrawMagnifier(Graphics g)
        {
            float s = ScaleAt(_at);
            int cell = (int)Math.Round(Cell * s), size = Cells * cell, half = Cells / 2;
            var lens = new Rectangle(_drawn.X, _drawn.Y, size, size);
            var label = new Rectangle(_drawn.X, _drawn.Y + size, size, _drawn.Height - size);

            // the pixels around the pointer, each a square
            using (var grey = new SolidBrush(Color.FromArgb(128, 128, 128))) g.FillRectangle(grey, lens);
            g.InterpolationMode = InterpolationMode.NearestNeighbor;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.DrawImage(_shot, lens, new Rectangle(_at.X - half, _at.Y - half, Cells, Cells), GraphicsUnit.Pixel);
            g.PixelOffsetMode = PixelOffsetMode.Default;
            using (var grid = new Pen(Color.FromArgb(36, 0, 0, 0)))
                for (int i = 1; i < Cells; i++)
                {
                    g.DrawLine(grid, lens.X + i * cell, lens.Y, lens.X + i * cell, lens.Bottom - 1);
                    g.DrawLine(grid, lens.X, lens.Y + i * cell, lens.Right - 1, lens.Y + i * cell);
                }
            var middle = new Rectangle(lens.X + half * cell, lens.Y + half * cell, cell, cell);
            using (var black = new Pen(Color.Black, 1)) g.DrawRectangle(black, middle.X - 1, middle.Y - 1, middle.Width + 1, middle.Height + 1);
            using (var white = new Pen(Color.White, 1)) g.DrawRectangle(white, middle.X, middle.Y, middle.Width - 1, middle.Height - 1);

            // the colour under the pointer and what to do
            Color c = Inside(_at) ? _shot.GetPixel(_at.X, _at.Y) : Color.Gray;
            using (var bar = new SolidBrush(Color.FromArgb(250, 250, 250))) g.FillRectangle(bar, label);
            int pad = (int)Math.Round(6 * s), sw = (int)Math.Round(16 * s);
            var swatch = new Rectangle(label.X + pad, label.Y + pad, sw, sw);
            using (var b = new SolidBrush(Color.FromArgb(255, c))) g.FillRectangle(b, swatch);
            using (var pen = new Pen(Color.FromArgb(140, 140, 140))) g.DrawRectangle(pen, swatch.X, swatch.Y, swatch.Width - 1, swatch.Height - 1);
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            using (var big = new Font(SystemFonts.MessageBoxFont.FontFamily, 13 * s, FontStyle.Bold, GraphicsUnit.Pixel))
            using (var small = new Font(SystemFonts.MessageBoxFont.FontFamily, 11 * s, FontStyle.Regular, GraphicsUnit.Pixel))
            using (var text = new SolidBrush(Color.FromArgb(27, 27, 27)))
            using (var soft = new SolidBrush(Color.FromArgb(100, 100, 100)))
            {
                g.DrawString("#" + Settings.ToHex(c), big, text, swatch.Right + pad, swatch.Y - (int)Math.Round(1 * s));
                g.DrawString(Strings.T("eyedropper.hint"), small, soft, label.X + pad - (int)Math.Round(2 * s), swatch.Bottom + (int)Math.Round(3 * s));
            }
            using (var frame = new Pen(Color.FromArgb(60, 60, 60), 1)) g.DrawRectangle(frame, _drawn.X, _drawn.Y, _drawn.Width - 1, _drawn.Height - 1);
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        [DllImport("user32.dll")] private static extern IntPtr MonitorFromPoint(POINT pt, uint flags);
        [DllImport("shcore.dll")] private static extern int GetDpiForMonitor(IntPtr monitor, int type, out uint dpiX, out uint dpiY);
    }
}
