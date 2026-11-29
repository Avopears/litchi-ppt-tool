using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace PptSelectionExport
{
    /// <summary>
    /// The look of a pressed ribbon button, laid over the button whose drop-down of ours is open: the
    /// ribbon draws its own buttons that way while their lists are open, but has no way to be told
    /// that a list of an add-in is. A see-through window that takes no clicks and no focus, with the
    /// dark rounded frame and the light grey tint of the pressed button (measured from a screenshot of
    /// the Size button: frame #616161, fill #EBEBEB on the white ribbon).
    /// </summary>
    internal sealed class ButtonHighlight : Form
    {
        private readonly float _scale;

        public ButtonHighlight(Rectangle bounds, float scale)
        {
            _scale = scale;
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            Bounds = bounds;
        }

        protected override bool ShowWithoutActivation { get { return true; } }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams p = base.CreateParams;
                // layered (drawn with its own transparency), clicks fall through, never active, not in Alt+Tab
                p.ExStyle |= 0x80000 | 0x20 | 0x08000000 | 0x80;
                return p;
            }
        }

        /// <summary>Shows it over the button, owned by PowerPoint's window so that it stays with it.</summary>
        public void ShowOver(IntPtr owner)
        {
            IntPtr created = Handle;           // the window exists from here on, still hidden
            SetWindowLongPtr(Handle, -8 /* GWLP_HWNDPARENT: the owner */, owner);
            Draw();
            ShowWindow(Handle, 4 /* SW_SHOWNOACTIVATE */);
        }

        private void Draw()
        {
            int w = Width, h = Height;
            using (var bmp = new Bitmap(w, h, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(bmp))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.Clear(Color.Transparent);
                    float line = Math.Max(1f, (float)Math.Floor(_scale));
                    var r = new RectangleF(line / 2, line / 2, w - line, h - line);
                    using (GraphicsPath p = Look.Round(r, 3f * _scale))
                    {
                        using (var fill = new SolidBrush(Color.FromArgb(20, 0, 0, 0))) g.FillPath(fill, p);   // white → #EBEBEB
                        using (var pen = new Pen(Color.FromArgb(0x61, 0x61, 0x61), line)) g.DrawPath(pen, p);
                    }
                }
                IntPtr screen = GetDC(IntPtr.Zero), memory = CreateCompatibleDC(screen);
                IntPtr bitmap = bmp.GetHbitmap(Color.FromArgb(0)), old = SelectObject(memory, bitmap);
                try
                {
                    var size = new SIZE { cx = w, cy = h };
                    var source = new POINT();
                    var position = new POINT { x = Left, y = Top };
                    var blend = new BLENDFUNCTION { BlendOp = 0, BlendFlags = 0, SourceConstantAlpha = 255, AlphaFormat = 1 /* AC_SRC_ALPHA */ };
                    UpdateLayeredWindow(Handle, screen, ref position, ref size, memory, ref source, 0, ref blend, 2 /* ULW_ALPHA */);
                }
                finally
                {
                    SelectObject(memory, old);
                    DeleteObject(bitmap);
                    DeleteDC(memory);
                    ReleaseDC(IntPtr.Zero, screen);
                }
            }
        }

        [StructLayout(LayoutKind.Sequential)] private struct POINT { public int x, y; }
        [StructLayout(LayoutKind.Sequential)] private struct SIZE { public int cx, cy; }
        [StructLayout(LayoutKind.Sequential, Pack = 1)] private struct BLENDFUNCTION { public byte BlendOp, BlendFlags, SourceConstantAlpha, AlphaFormat; }

        [DllImport("user32.dll")]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr screen, ref POINT position, ref SIZE size, IntPtr source, ref POINT sourcePoint, int key, ref BLENDFUNCTION blend, int flags);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
        [DllImport("gdi32.dll")] private static extern IntPtr CreateCompatibleDC(IntPtr dc);
        [DllImport("gdi32.dll")] private static extern bool DeleteDC(IntPtr dc);
        [DllImport("gdi32.dll")] private static extern IntPtr SelectObject(IntPtr dc, IntPtr obj);
        [DllImport("gdi32.dll")] private static extern bool DeleteObject(IntPtr obj);
        [DllImport("user32.dll")] private static extern bool ShowWindow(IntPtr hwnd, int cmd);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtr")] private static extern IntPtr SetWindowLongPtr64(IntPtr hwnd, int index, IntPtr value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLong")] private static extern int SetWindowLong32(IntPtr hwnd, int index, int value);

        private static void SetWindowLongPtr(IntPtr hwnd, int index, IntPtr value)
        {
            if (IntPtr.Size == 8) SetWindowLongPtr64(hwnd, index, value);
            else SetWindowLong32(hwnd, index, value.ToInt32());
        }
    }
}
