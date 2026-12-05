// Text colour (Style → Text) and the eyedropper's window.
using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class TextColorTests
    {
        private static int passed, failed;

        private static void Check(string name, bool ok)
        {
            Console.WriteLine("text color: {0,-58} {1}", name, ok ? "OK" : "MISMATCH");
            if (ok) passed++; else failed++;
        }

        private static int Rgb(Color c) { return ColorTranslator.ToOle(c); }

        public static void Run(PowerPoint.Application app)
        {
            passed = failed = 0;
            Color red = Color.FromArgb(200, 30, 40), teal = Color.FromArgb(20, 140, 130);
            var pres = app.Presentations.Add(Office.MsoTriState.msoTrue);
            try
            {
                var shapes = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes;
                var window = pres.Windows[1];
                window.View.GotoSlide(1);
                int entries = 0;
                Action undo = delegate { entries++; app.StartNewUndoEntry(); };

                // characters selected while editing: only those, other formatting kept
                var label = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 30, 30, 210, 50);
                label.TextFrame.TextRange.Text = "aaBBBBzz";
                var text = label.TextFrame.TextRange;
                text.Font.Color.RGB = 0;
                text.Characters(3, 4).Font.Bold = Office.MsoTriState.msoTrue;
                text.Characters(2, 4).Select();
                Check("selected characters only, in one undo entry",
                    TextColorTools.TryApply(window.Selection, red, undo) && entries == 1
                    && text.Characters(1, 1).Font.Color.RGB == 0 && text.Characters(2, 1).Font.Color.RGB == Rgb(red)
                    && text.Characters(5, 1).Font.Color.RGB == Rgb(red) && text.Characters(6, 1).Font.Color.RGB == 0
                    && text.Characters(4, 1).Font.Bold == Office.MsoTriState.msoTrue);
                Check("the colour of the selected characters is read back", TextColorTools.Current(window.Selection) == ColorTranslator.FromOle(Rgb(red)));

                // shapes selected: all of their text; a shape not selected stays
                var box = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 30, 110, 210, 60);
                box.TextFrame.TextRange.Text = "Second";
                var outside = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 260, 30, 180, 50);
                outside.TextFrame.TextRange.Text = "Outside";
                outside.TextFrame.TextRange.Font.Color.RGB = 0x123456;
                shapes.Range(new[] { label.Name, box.Name }).Select(Office.MsoTriState.msoTrue);
                entries = 0;
                Check("two shapes, all of their text, one undo entry",
                    TextColorTools.TryApply(window.Selection, teal, undo) && entries == 1
                    && text.Characters(1, 1).Font.Color.RGB == Rgb(teal) && text.Characters(8, 1).Font.Color.RGB == Rgb(teal)
                    && box.TextFrame.TextRange.Font.Color.RGB == Rgb(teal) && outside.TextFrame.TextRange.Font.Color.RGB == 0x123456);
                outside.TextFrame.TextRange.Characters(1, 2).Font.Color.RGB = 0xFF;
                outside.Select();
                Check("text of two colours has no one colour", TextColorTools.Current(window.Selection) == null);

                // a whole table: every cell
                var grid = shapes.AddTable(2, 2, 260, 120, 200, 60);
                for (int r = 1; r <= 2; r++)
                    for (int c = 1; c <= 2; c++) grid.Table.Cell(r, c).Shape.TextFrame.TextRange.Text = "c" + r + c;
                grid.Select();
                Check("a selected table: all of its cells",
                    TextColorTools.TryApply(window.Selection, red, null)
                    && grid.Table.Cell(1, 1).Shape.TextFrame.TextRange.Font.Color.RGB == Rgb(red)
                    && grid.Table.Cell(2, 2).Shape.TextFrame.TextRange.Font.Color.RGB == Rgb(red));

                // a group: the text of the shapes inside it
                var g1 = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 30, 200, 100, 30);
                g1.TextFrame.TextRange.Text = "one";
                var g2 = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 140, 200, 100, 30);
                g2.TextFrame.TextRange.Text = "two";
                var group = shapes.Range(new[] { g1.Name, g2.Name }).Group();
                group.Select();
                Check("a group: the text inside it",
                    TextColorTools.TryApply(window.Selection, teal, null)
                    && group.GroupItems[1].TextFrame.TextRange.Font.Color.RGB == Rgb(teal)
                    && group.GroupItems[2].TextFrame.TextRange.Font.Color.RGB == Rgb(teal));

                // nothing with text: refused, nothing changed
                var line = shapes.AddLine(300, 250, 400, 260);
                line.Select();
                entries = 0;
                Check("a line has no text: refused, no undo entry", !TextColorTools.TryApply(window.Selection, red, undo) && entries == 0);
            }
            finally
            {
                pres.Saved = Office.MsoTriState.msoTrue;
                pres.Close();
            }

            EyedropperWindow();
            EyedropperPick();
            Console.WriteLine("text color tests: {0} passed, {1} failed", passed, failed);
        }

        /// <summary>The whole of Pick: the screen taken as it is, the window over it, then a click (or Esc) sent to that window.</summary>
        private static void EyedropperPick()
        {
            Exception error = null;
            Size size = Size.Empty;
            try { using (Bitmap part = Eyedropper.Capture(new Rectangle(0, 0, 64, 48))) size = part.Size; }
            catch (Exception ex) { error = ex; }
            Check("a part of the screen is taken", error == null && size == new Size(64, 48));

            // a red window put on the screen in physical pixels: a click on it in the eyedropper picks its red, at any scaling
            Color red = Color.FromArgb(230, 20, 60);
            IntPtr previous = SetThreadDpiAwarenessContext(new IntPtr(-4));
            Form patch = null;
            Point onPatch;
            try
            {
                int vx = GetSystemMetrics(76), vy = GetSystemMetrics(77);
                patch = new Form
                {
                    FormBorderStyle = FormBorderStyle.None, StartPosition = FormStartPosition.Manual, ShowInTaskbar = false, TopMost = true,
                    BackColor = red, Bounds = new Rectangle(vx + 100, vy + 100, 120, 90),
                };
                patch.Show();
                patch.Update();
                onPatch = new Point(100 + 60, 100 + 45);              // in the eyedropper's window, which starts where the screens start
            }
            finally { if (previous != IntPtr.Zero) SetThreadDpiAwarenessContext(previous); }
            Application.DoEvents();
            System.Threading.Thread.Sleep(200);
            Color? onRed = null;
            var press = new Timer { Interval = 300 };
            press.Tick += delegate
            {
                press.Stop();
                foreach (Form f in Application.OpenForms)
                {
                    if (!(f is EyedropperForm)) continue;
                    SendMessage(f.Handle, WM_MOUSEMOVE, IntPtr.Zero, At(onPatch.X, onPatch.Y));
                    SendMessage(f.Handle, WM_LBUTTONDOWN, new IntPtr(1), At(onPatch.X, onPatch.Y));
                    SendMessage(f.Handle, WM_LBUTTONUP, IntPtr.Zero, At(onPatch.X, onPatch.Y));
                    break;
                }
            };
            press.Start();
            try { onRed = Eyedropper.Pick(null); }
            catch (Exception ex) { error = ex; }
            finally { press.Dispose(); patch.Close(); patch.Dispose(); }
            Check("a click on a red window picks its red", error == null && onRed.HasValue && onRed.Value.ToArgb() == red.ToArgb());
            if (onRed.HasValue && onRed.Value.ToArgb() != red.ToArgb()) Console.WriteLine("    picked #" + Settings.ToHex(onRed.Value));

            foreach (bool click in new[] { true, false })
            {
                var timer = new Timer { Interval = 300 };
                timer.Tick += delegate
                {
                    timer.Stop();
                    foreach (Form f in Application.OpenForms)
                    {
                        if (!(f is EyedropperForm)) continue;
                        if (click)
                        {
                            SendMessage(f.Handle, WM_MOUSEMOVE, IntPtr.Zero, At(20, 20));
                            SendMessage(f.Handle, WM_LBUTTONDOWN, new IntPtr(1), At(20, 20));
                            SendMessage(f.Handle, WM_LBUTTONUP, IntPtr.Zero, At(20, 20));
                        }
                        else SendMessage(f.Handle, WM_KEYDOWN, new IntPtr((int)Keys.Escape), IntPtr.Zero);
                        break;
                    }
                };
                timer.Start();
                Color? got = null;
                error = null;
                try { got = Eyedropper.Pick(null); }
                catch (Exception ex) { error = ex; }
                finally { timer.Dispose(); }
                if (click) Check("the whole screen is taken, a click picks a colour", error == null && got.HasValue);
                else Check("the whole screen is taken, Esc gives up", error == null && !got.HasValue);
                if (error != null) Console.WriteLine("    " + error.GetType().Name + ": " + error.Message);
            }
        }

        // ------------------------------------------------------------------ the eyedropper's window

        private const int WM_MOUSEMOVE = 0x0200, WM_LBUTTONDOWN = 0x0201, WM_LBUTTONUP = 0x0202, WM_KEYDOWN = 0x0100;

        [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);
        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern int GetSystemMetrics(int index);

        private static IntPtr At(int x, int y) { return new IntPtr((y << 16) | (x & 0xFFFF)); }

        /// <summary>
        /// A made-up screen: a click takes the colour of the pixel under it (a lone pixel among others), Esc gives up, and
        /// the magnifier draws near every edge.
        /// </summary>
        private static void EyedropperWindow()
        {
            Color left = Color.FromArgb(200, 40, 40), right = Color.FromArgb(40, 60, 200), dot = Color.FromArgb(10, 200, 90);
            using (var shot = new Bitmap(320, 200))
            {
                using (Graphics g = Graphics.FromImage(shot))
                {
                    using (var b = new SolidBrush(left)) g.FillRectangle(b, 0, 0, 160, 200);
                    using (var b = new SolidBrush(right)) g.FillRectangle(b, 160, 0, 160, 200);
                }
                shot.SetPixel(150, 100, dot);
                var area = new Rectangle(40, 40, 320, 200);

                Color? picked = null;
                DialogResult result;
                bool drew = true;
                using (var form = new EyedropperForm(shot, area))
                {
                    form.Shown += delegate
                    {
                        try
                        {
                            // over every corner and edge first: the magnifier must find room for itself
                            foreach (Point p in new[] { new Point(1, 1), new Point(318, 1), new Point(1, 198), new Point(318, 198), new Point(160, 100) })
                            {
                                SendMessage(form.Handle, WM_MOUSEMOVE, IntPtr.Zero, At(p.X, p.Y));
                                form.Update();
                            }
                        }
                        catch { drew = false; }
                        SendMessage(form.Handle, WM_MOUSEMOVE, IntPtr.Zero, At(150, 100));
                        SendMessage(form.Handle, WM_LBUTTONDOWN, new IntPtr(1), At(150, 100));
                        SendMessage(form.Handle, WM_LBUTTONUP, IntPtr.Zero, At(150, 100));
                    };
                    result = form.ShowDialog();
                    if (result == DialogResult.OK) picked = form.Picked;
                }
                Check("a click takes the colour of the pixel under it", result == DialogResult.OK && picked.HasValue && picked.Value.ToArgb() == dot.ToArgb());
                Check("the magnifier draws at every edge", drew);

                using (var form = new EyedropperForm(shot, area))
                {
                    form.Shown += delegate { SendMessage(form.Handle, WM_KEYDOWN, new IntPtr((int)Keys.Escape), IntPtr.Zero); };
                    result = form.ShowDialog();
                }
                Check("Esc gives up", result == DialogResult.Cancel);
            }
        }
    }
}
