using System;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>Same Size (five ways, the first selected shape as the model) and the Width and Height window's sizes.</summary>
    internal static class ShapeSizeTests
    {
        private static int passed, failed;
        private static readonly Office.MsoTriState T = Office.MsoTriState.msoTrue, F = Office.MsoTriState.msoFalse;

        public static void Run(PowerPoint.Application app)
        {
            passed = failed = 0;
            PowerPoint.Presentation pres = app.Presentations.Add(F);
            try
            {
                PowerPoint.Shapes sh = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes;
                var rect = Office.MsoAutoShapeType.msoShapeRectangle;
                int entries = 0;
                Action undo = delegate { entries++; };
                Func<PowerPoint.Shape[], PowerPoint.ShapeRange> R = shapes =>
                {
                    var names = new object[shapes.Length];
                    for (int i = 0; i < shapes.Length; i++) names[i] = shapes[i].Name;
                    return sh.Range(names);
                };
                Func<PowerPoint.Shape, float, float, float, float, bool> Is = (s, l, t, w, h) =>
                    Near(s.Left, l) && Near(s.Top, t) && Near(s.Width, w) && Near(s.Height, h);

                // ---- the five ways, the first one selected as the model
                foreach (UnifyMode mode in new[] { UnifyMode.Both, UnifyMode.WidthKeepRatio, UnifyMode.HeightKeepRatio, UnifyMode.WidthOnly, UnifyMode.HeightOnly })
                {
                    var model = sh.AddShape(rect, 10, 10, 100, 50);
                    var wide = sh.AddShape(rect, 150, 10, 200, 80);
                    var tall = sh.AddShape(rect, 400, 10, 40, 120);
                    entries = 0;
                    int skipped = new ShapeSizeSelection(R(new[] { model, wide, tall })).Unify(mode, undo);
                    bool ok;
                    switch (mode)
                    {
                        case UnifyMode.Both: ok = Is(wide, 150, 10, 100, 50) && Is(tall, 400, 10, 100, 50); break;
                        case UnifyMode.WidthKeepRatio: ok = Is(wide, 150, 10, 100, 40) && Is(tall, 400, 10, 100, 300); break;
                        case UnifyMode.HeightKeepRatio: ok = Is(wide, 150, 10, 125, 50) && Is(tall, 400, 10, 50f / 3, 50); break;
                        case UnifyMode.WidthOnly: ok = Is(wide, 150, 10, 100, 80) && Is(tall, 400, 10, 100, 120); break;
                        default: ok = Is(wide, 150, 10, 200, 50) && Is(tall, 400, 10, 40, 50); break;
                    }
                    Check("same size, " + mode + ": the others follow the first, top-left corners stay",
                        ok && Is(model, 10, 10, 100, 50) && skipped == 0 && entries == 1,
                        string.Format("wide {0}x{1} at {2},{3}; tall {4}x{5}; entries {6}", wide.Width, wide.Height, wide.Left, wide.Top, tall.Width, tall.Height, entries));
                    model.Delete(); wide.Delete(); tall.Delete();
                }

                // ---- a picture whose proportions are locked, a turned shape, a group
                {
                    var model = sh.AddShape(rect, 10, 200, 90, 60);
                    string png = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "litchi-size-test.png");
                    using (var bmp = new System.Drawing.Bitmap(40, 30)) bmp.Save(png, System.Drawing.Imaging.ImageFormat.Png);
                    var pic = sh.AddPicture(png, F, T, 120, 200, 80, 60);
                    pic.LockAspectRatio = T;
                    var turned = sh.AddShape(rect, 230, 200, 120, 40);
                    turned.Rotation = 30;
                    var g1 = sh.AddShape(rect, 380, 200, 40, 40);
                    var g2 = sh.AddShape(Office.MsoAutoShapeType.msoShapeOval, 430, 220, 60, 50);
                    var group = R(new[] { g1, g2 }).Group();
                    float gl = group.Left, gt = group.Top;
                    entries = 0;
                    new ShapeSizeSelection(R(new[] { model, pic, turned, group })).Unify(UnifyMode.Both, undo);
                    Check("a locked picture is stretched all the same and stays locked",
                        Is(pic, 120, 200, 90, 60) && pic.LockAspectRatio == T, pic.Width + "x" + pic.Height + " lock " + pic.LockAspectRatio);
                    Check("a turned shape keeps its turn and its frame's top-left corner",
                        Is(turned, 230, 200, 90, 60) && Near(turned.Rotation, 30), turned.Left + "," + turned.Top + " " + turned.Width + "x" + turned.Height);
                    Check("a group is resized as a whole", Is(group, gl, gt, 90, 60), group.Width + "x" + group.Height);
                    Check("all of it is one undo step", entries == 1, entries.ToString());
                    entries = 0;
                    new ShapeSizeSelection(R(new[] { model, pic, turned, group })).Unify(UnifyMode.Both, undo);
                    Check("already the same: nothing to do, no undo step", entries == 0, entries.ToString());

                    // inside the group: one of its shapes, its sibling stays
                    PowerPoint.Shape a = group.GroupItems[1], b = group.GroupItems[2];
                    float bw = b.Width, bh = b.Height;
                    new ShapeSizeSelection(group.GroupItems.Range(new object[] { 2, 1 })).Unify(UnifyMode.WidthOnly, undo);
                    Check("inside a group: the second shape selected takes the first one's width, nothing else changes",
                        Near(a.Width, bw) && Near(b.Width, bw) && Near(b.Height, bh), a.Width + " / " + b.Width);
                    model.Delete(); pic.Delete(); turned.Delete(); group.Delete();
                    try { System.IO.File.Delete(png); } catch { }
                }

                // ---- straight lines: no side to scale by
                {
                    var model = sh.AddShape(rect, 10, 300, 100, 50);
                    var flat = sh.AddLine(150, 300, 250, 300);          // 100 wide, 0 high
                    var upright = sh.AddLine(300, 300, 300, 380);       // 0 wide, 80 high
                    int skipped = new ShapeSizeSelection(R(new[] { model, flat, upright })).Unify(UnifyMode.WidthKeepRatio, undo);
                    Check("a flat line takes the width, an upright one is left (nothing to scale by)",
                        skipped == 1 && Near(flat.Width, 100) && Near(flat.Height, 0) && Near(upright.Width, 0) && Near(upright.Height, 80),
                        "skipped " + skipped + ", flat " + flat.Width + "x" + flat.Height + ", upright " + upright.Width + "x" + upright.Height);
                    int refused = new ShapeSizeSelection(R(new[] { flat, model })).Unify(UnifyMode.HeightOnly, undo);
                    Check("a line as the model for heights: refused, nothing changes", refused == -1 && Is(model, 10, 300, 100, 50), refused.ToString());
                    model.Delete(); flat.Delete(); upright.Delete();
                }

                // ---- the Width and Height window's sizes
                {
                    var one = sh.AddShape(rect, 10, 400, 100, 50);
                    var two = sh.AddShape(rect, 150, 400, 40, 80);
                    one.LockAspectRatio = T;
                    var sel = new ShapeSizeSelection(R(new[] { one, two }));
                    double cm5 = 5 * 72 / 2.54;
                    entries = 0;
                    sel.Resize(SizeEntry.Points(cm5), SizeEntry.None, true, true, undo);
                    Check("locked, 5 cm wide: every shape 5 cm wide, each keeping its proportions",
                        Is(one, 10, 400, (float)cm5, (float)(cm5 / 2)) && Is(two, 150, 400, (float)cm5, (float)(cm5 * 2)) && entries == 1,
                        one.Width + "x" + one.Height + ", " + two.Width + "x" + two.Height);
                    sel.Resize(SizeEntry.Points(cm5), SizeEntry.None, false, true, undo);
                    Check("not locked, only the width given: each keeps its height",
                        Is(one, 10, 400, (float)cm5, 50) && Is(two, 150, 400, (float)cm5, 80), one.Height + ", " + two.Height);
                    sel.Resize(SizeEntry.Factor(0.5), SizeEntry.None, true, true, undo);
                    Check("locked, 50%: each at half its size (worked out from the sizes it had, not the preview)",
                        Is(one, 10, 400, 50, 25) && Is(two, 150, 400, 20, 40), one.Width + "x" + one.Height + ", " + two.Width + "x" + two.Height);
                    sel.Resize(SizeEntry.None, SizeEntry.Factor(2), false, false, undo);
                    Check("not locked, height 200%: heights double, widths stay",
                        Is(one, 10, 400, 100, 100) && Is(two, 150, 400, 40, 160), one.Width + "x" + one.Height + ", " + two.Width + "x" + two.Height);
                    sel.Restore();
                    Check("Cancel puts back sizes, places and the locked proportions",
                        Is(one, 10, 400, 100, 50) && Is(two, 150, 400, 40, 80) && one.LockAspectRatio == T && two.LockAspectRatio == F);
                    one.Delete(); two.Delete();
                }

                // ---- the Width and Height window with several shapes: a size typed goes to all of them (only
                //      the side typed); the buttons under the fields have the others match the first one at once
                {
                    var model = sh.AddShape(rect, 10, 300, 100, 50);
                    var wide = sh.AddShape(rect, 150, 300, 200, 40);
                    var tall = sh.AddShape(rect, 400, 300, 30, 120);
                    var sel = new ShapeSizeSelection(R(new[] { model, wide, tall }));
                    float cm5 = (float)(5 * 72 / 2.54);
                    // opens the window as the ribbon does, types or presses buttons, presses OK; false when OK would be refused
                    Func<ShapeSizeSelection, bool, Action<ShapeSizeForm>, bool> Window = (shapes, locked, doing) =>
                    {
                        shapes.Restore();
                        entries = 0;
                        using (var form = new ShapeSizeForm(shapes, new Settings { ShapeLockRatio = locked }, null))
                        {
                            if (doing != null) doing(form);
                            SizeEntry w, h;
                            bool keep, lead;
                            if (!form.TryGet(out w, out h, out keep, out lead)) return false;
                            shapes.Resize(w, h, keep, lead, undo);
                        }
                        return true;
                    };
                    Func<string> Sizes = () => model.Width + "x" + model.Height + ", " + wide.Width + "x" + wide.Height + ", " + tall.Width + "x" + tall.Height;
                    Func<bool> Untouched = () => Is(model, 10, 300, 100, 50) && Is(wide, 150, 300, 200, 40) && Is(tall, 400, 300, 30, 120);

                    Check("window, several, OK alone: nothing changes, no undo step",
                        Window(sel, false, null) && Untouched() && entries == 0, Sizes());
                    Check("window, several, not locked, 5 cm typed as the width: widths 5 cm, heights stay",
                        Window(sel, false, f => f.TypeInto(true, "5")) && Is(model, 10, 300, cm5, 50) && Is(wide, 150, 300, cm5, 40) && Is(tall, 400, 300, cm5, 120), Sizes());
                    Check("window, several, locked, 5 cm typed as the height: heights 5 cm, each keeping its proportions",
                        Window(sel, true, f => f.TypeInto(false, "5")) && Is(model, 10, 300, cm5 * 2, cm5) && Is(wide, 150, 300, cm5 * 5, cm5) && Is(tall, 400, 300, cm5 / 4, cm5), Sizes());
                    Check("window, several, Same Size: all as large as the first, proportions or not, one undo step",
                        Window(sel, true, f => f.PressSameSize()) && Is(model, 10, 300, 100, 50) && Is(wide, 150, 300, 100, 50) && Is(tall, 400, 300, 100, 50) && entries == 1, Sizes());
                    Check("window, several, locked, Same Width: all as wide as the first, each keeping its proportions",
                        Window(sel, true, f => f.PressSameWidth()) && Is(model, 10, 300, 100, 50) && Is(wide, 150, 300, 100, 20) && Is(tall, 400, 300, 100, 400), Sizes());
                    Check("window, several, not locked, Same Width: all as wide as the first, heights stay",
                        Window(sel, false, f => f.PressSameWidth()) && Is(wide, 150, 300, 100, 40) && Is(tall, 400, 300, 100, 120), Sizes());
                    Check("window, several, locked, Same Height: all as high as the first, each keeping its proportions",
                        Window(sel, true, f => f.PressSameHeight()) && Is(model, 10, 300, 100, 50) && Is(wide, 150, 300, 250, 50) && Is(tall, 400, 300, 12.5f, 50), Sizes());
                    Check("window, several, not locked, Same Height: all as high as the first, widths stay",
                        Window(sel, false, f => f.PressSameHeight()) && Is(wide, 150, 300, 200, 50) && Is(tall, 400, 300, 30, 50), Sizes());
                    Check("window, several, Same Width, then Lock Proportions let go: heights stay",
                        Window(sel, true, f => { f.PressSameWidth(); f.PressLock(); }) && Is(wide, 150, 300, 100, 40) && Is(tall, 400, 300, 100, 120), Sizes());
                    Check("window, several, Same Width pressed twice: let go, nothing changes",
                        Window(sel, true, f => { f.PressSameWidth(); f.PressSameWidth(); }) && Untouched() && entries == 0, Sizes());
                    Check("window, several, Same Size, then 5 cm typed as the width: the typing counts, heights stay",
                        Window(sel, false, f => { f.PressSameSize(); f.TypeInto(true, "5"); }) && Is(wide, 150, 300, cm5, 40) && Is(tall, 400, 300, cm5, 120), Sizes());
                    Check("window, several, 5 cm typed, then Same Height: the button counts, the width typed is gone",
                        Window(sel, true, f => { f.TypeInto(true, "5"); f.PressSameHeight(); }) && Is(model, 10, 300, 100, 50) && Is(wide, 150, 300, 250, 50) && Is(tall, 400, 300, 12.5f, 50), Sizes());

                    sel.Restore();                      // before the next selection takes the frames as they are
                    var alone = new ShapeSizeSelection(R(new[] { wide }));
                    Check("window, one shape, OK alone: nothing changes, no undo step",
                        Window(alone, false, null) && Is(wide, 150, 300, 200, 40) && entries == 0 && !alone.Changed, Sizes());

                    var line = sh.AddLine(10, 500, 110, 500);
                    var afterLine = new ShapeSizeSelection(R(new[] { line, wide, tall }));
                    Check("window, a straight line first, Same Size: its width for all, heights stay",
                        Window(afterLine, false, f => f.PressSameSize()) && Is(wide, 150, 300, 100, 40) && Is(tall, 400, 300, 100, 120) && line.Height == 0, Sizes());
                    afterLine.Restore();
                    Check("Cancel after the window: every shape as it was", Untouched(), Sizes());
                    model.Delete(); wide.Delete(); tall.Delete(); line.Delete();
                }

                // ---- typing a size
                SizeEntry e;
                Check("typed sizes: cm, mm, pt, in, %",
                    ShapeSizeSelection.TryParse("8.5", out e) && Near(e.Value, 8.5 * 72 / 2.54) && !e.Percent
                    && ShapeSizeSelection.TryParse("85 mm", out e) && Near(e.Value, 8.5 * 72 / 2.54)
                    && ShapeSizeSelection.TryParse("36磅", out e) && Near(e.Value, 36)
                    && ShapeSizeSelection.TryParse("2 in", out e) && Near(e.Value, 144)
                    && ShapeSizeSelection.TryParse("4,5 厘米", out e) && Near(e.Value, 4.5 * 72 / 2.54)
                    && ShapeSizeSelection.TryParse("50%", out e) && e.Percent && Near(e.Value, 0.5)
                    && ShapeSizeSelection.TryParse("", out e) && !e.Given);
                Check("refused: words, zero, more than 1422 cm",
                    !ShapeSizeSelection.TryParse("abc", out e) && !ShapeSizeSelection.TryParse("0", out e)
                    && !ShapeSizeSelection.TryParse("2000", out e) && !ShapeSizeSelection.TryParse("-3", out e) && !ShapeSizeSelection.TryParse("0%", out e));
            }
            finally
            {
                pres.Saved = T;
                pres.Close();
            }
            Console.WriteLine("size tests: {0} passed, {1} failed", passed, failed);
        }

        private static bool Near(double a, double b) { return Math.Abs(a - b) < 0.02; }

        private static void Check(string name, bool ok, string detail = "")
        {
            if (ok) passed++; else failed++;
            Console.WriteLine("size: {0,-90} {1} {2}", name, ok ? "OK" : "MISMATCH", ok ? "" : detail);
        }
    }
}
