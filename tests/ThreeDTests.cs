using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// The 3-D group: turning about the object's own axes (the maths, then what PowerPoint draws),
    /// thickness, height, stacking and the stacking order.
    /// </summary>
    internal static class ThreeDTests
    {
        private static int passed, failed;
        private static readonly Office.MsoTriState T = Office.MsoTriState.msoTrue, F = Office.MsoTriState.msoFalse;
        private static string dir;

        public static void Run(PowerPoint.Application app, string outDir)
        {
            passed = failed = 0;
            dir = Path.Combine(outDir, "threed");
            Directory.CreateDirectory(dir);
            MathTests();
            PowerPoint.Presentation pres = app.Presentations.Add(F);
            try
            {
                PowerPoint.Slide slide = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank);
                DrawnTurns(slide);
                Clear(slide);
                Heights(slide);
                Clear(slide);
                DrawnStacks(slide);
                Clear(slide);
                Order(slide);
            }
            finally
            {
                pres.Saved = T;
                pres.Close();
            }
            Console.WriteLine("3-D tests: {0} passed, {1} failed", passed, failed);
        }

        // ------------------------------------------------------------ the maths

        private static void MathTests()
        {
            var rnd = new Random(11);
            Func<double> angle = () => Math.Round(rnd.NextDouble() * 360 - 180, 2);
            double worstTrip = 0, worstX = 0, worstSpin = 0, worstAxis = 0, worstBack = 0;
            for (int n = 0; n < 300; n++)
            {
                var a = new[] { angle(), angle(), angle() };
                double[] trip = ThreeDMath.Angles(ThreeDMath.Matrix(a[0], a[1], a[2]), a);
                for (int i = 0; i < 3; i++) worstTrip = Math.Max(worstTrip, Math.Abs(ThreeDMath.Wrap(trip[i] - a[i])));

                double d = Math.Round(rnd.NextDouble() * 120 - 60, 1);
                double[] x = ThreeDMath.Spin(a, SpinAxis.X, d);
                worstX = Math.Max(worstX, Math.Abs(ThreeDMath.Wrap(x[0] - a[0] - d)) + Math.Abs(ThreeDMath.Wrap(x[1] - a[1])) + Math.Abs(ThreeDMath.Wrap(x[2] - a[2])));

                foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.Z })
                {
                    double[] b = ThreeDMath.Spin(a, axis, d);
                    double[,] want = ThreeDMath.Multiply(ThreeDMath.Matrix(a[0], a[1], a[2]), ThreeDMath.Turn(axis, d));
                    double[,] got = ThreeDMath.Matrix(b[0], b[1], b[2]);
                    worstSpin = Math.Max(worstSpin, Gap(want, got));
                    // the object's own axis it turns about keeps pointing the same way
                    int col = axis == SpinAxis.X ? 1 : axis == SpinAxis.Y ? 0 : 2;
                    double[,] before = ThreeDMath.Matrix(a[0], a[1], a[2]);
                    for (int r = 0; r < 3; r++) worstAxis = Math.Max(worstAxis, Math.Abs(before[r, col] - got[r, col]));
                    double[] back = ThreeDMath.Spin(b, axis, -d);
                    worstBack = Math.Max(worstBack, Gap(ThreeDMath.Matrix(back[0], back[1], back[2]), before));
                }
            }
            Check("angles -> matrix -> angles gives the same angles back", worstTrip < 1e-6, worstTrip.ToString("0.########"));
            Check("Turn X is PowerPoint's own X (the one field that already turns about the object's axis)", worstX < 1e-6, worstX.ToString("0.########"));
            Check("the new angles draw the object turned about its own axis", worstSpin < 1e-9, worstSpin.ToString("0.############"));
            Check("the axis it turns about stays where it was", worstAxis < 1e-9, worstAxis.ToString("0.############"));
            Check("turning back (Shift) gives the orientation it had", worstBack < 1e-9, worstBack.ToString("0.############"));

            double[] y = ThreeDMath.Spin(new double[] { 0, 20, 0 }, SpinAxis.Y, 15);
            double[] z = ThreeDMath.Spin(new double[] { 0, 0, 30 }, SpinAxis.Z, -45);
            Check("straight on, Turn Y and Turn Z are PowerPoint's Y and Z", Near(y[0], 0) && Near(y[1], 35) && Near(y[2], 0) && Near(z[2], -15) && Near(z[0], 0) && Near(z[1], 0),
                string.Join(",", y) + " / " + string.Join(",", z));
            // what the built-in Y does to a turned object is not a turn about its own axis
            double[,] m = ThreeDMath.Matrix(60, 0, 0), builtIn = ThreeDMath.Matrix(60, 30, 0);
            Check("PowerPoint's own Y on an object turned by X moves its horizontal axis (the problem)", Math.Abs(m[1, 0] - builtIn[1, 0]) > 0.1);

            // straight up (Y = 90): X and Z are tied; the result still draws right
            double[] a90 = { 30, 90, 0 };
            double worst90 = 0;
            foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.Z })
            {
                double[] b = ThreeDMath.Spin(a90, axis, 10);
                worst90 = Math.Max(worst90, Gap(ThreeDMath.Multiply(ThreeDMath.Matrix(30, 90, 0), ThreeDMath.Turn(axis, 10)), ThreeDMath.Matrix(b[0], b[1], b[2])));
            }
            double[] lockY = ThreeDMath.Angles(ThreeDMath.Matrix(30, 90, 0), new double[] { 30, 90, 0 });
            Check("at Y = 90° (gimbal lock) the angles still draw right", worst90 < 1e-9 && Near(lockY[0], 30) && Near(lockY[1], 90), worst90 + " " + string.Join(",", lockY));
            // the nearer of the two sets of angles
            double[] near = ThreeDMath.Angles(ThreeDMath.Matrix(10, 120, 20), new double[] { 10, 120, 20 });
            Check("Y past 90° keeps its numbers (the other set, 190 / 60 / 200, is not taken)", Near(near[0], 10) && Near(near[1], 120) && Near(near[2], 20), string.Join(",", near));

            SizeEntry e;
            Check("typed heights: pt by default, cm, mm, in, negative, %",
                ThreeDSelection.TryParse("12", false, -2880, 2880, out e) && Near(e.Value, 12)
                && ThreeDSelection.TryParse("1 cm", false, -2880, 2880, out e) && Near(e.Value, 72 / 2.54)
                && ThreeDSelection.TryParse("5毫米", false, -2880, 2880, out e) && Near(e.Value, 5 * 72 / 25.4)
                && ThreeDSelection.TryParse("-0,5 in", false, -2880, 2880, out e) && Near(e.Value, -36)
                && ThreeDSelection.TryParse("20 磅", false, -2880, 2880, out e) && Near(e.Value, 20)
                && ThreeDSelection.TryParse("50%", true, 0, 9600, out e) && e.Percent && Near(e.Value, 0.5)
                && ThreeDSelection.TryParse("", false, 0, 9600, out e) && !e.Given);
            Check("refused: words, % where not taken, out of range",
                !ThreeDSelection.TryParse("abc", false, 0, 9600, out e) && !ThreeDSelection.TryParse("50%", false, -2880, 2880, out e)
                && !ThreeDSelection.TryParse("-1", false, 0, 9600, out e) && !ThreeDSelection.TryParse("3000", false, -2880, 2880, out e));
        }

        private static double Gap(double[,] a, double[,] b)
        {
            double g = 0;
            for (int i = 0; i < 3; i++) for (int j = 0; j < 3; j++) g = Math.Max(g, Math.Abs(a[i, j] - b[i, j]));
            return g;
        }

        // ------------------------------------------------------------ what PowerPoint draws

        /// <summary>
        /// A rectangle with four coloured quarters: where the centres of the colours land on the
        /// exported slide shows where the object's own x and y axes point. After each turn they must
        /// point where the maths says.
        /// </summary>
        private static void DrawnTurns(PowerPoint.Slide slide)
        {
            string quad = Path.Combine(dir, "quad.png");
            using (var b = new Bitmap(200, 100))
            using (var g = Graphics.FromImage(b))
            {
                g.FillRectangle(Brushes.Red, 0, 0, 100, 50); g.FillRectangle(new SolidBrush(Color.FromArgb(0, 200, 0)), 100, 0, 100, 50);
                g.FillRectangle(Brushes.Blue, 0, 50, 100, 50); g.FillRectangle(new SolidBrush(Color.FromArgb(255, 220, 0)), 100, 50, 100, 50);
                b.Save(quad, ImageFormat.Png);
            }
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            PowerPoint.Shape s = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 100, sh / 2 - 50, 200, 100);
            s.Fill.UserPicture(quad);
            s.Line.Visible = F;
            var starts = new[] { new double[] { 0, 0, 0 }, new double[] { 50, 0, 0 }, new double[] { 40, 30, 0 }, new double[] { 314.7, 324.7, 60 }, new double[] { -70, 25, 130 } };
            double worst = 0;
            string where = "";
            int entries = 0, edgeOn = 0;
            Action undo = delegate { entries++; };
            foreach (double[] start in starts)
                foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.Z })
                {
                    s.ThreeD.RotationX = (float)start[0]; s.ThreeD.RotationY = (float)start[1]; s.ThreeD.RotationZ = (float)start[2];
                    double[] a = { s.ThreeD.RotationX, s.ThreeD.RotationY, s.ThreeD.RotationZ };
                    entries = 0;
                    int skipped = new ThreeDSelection(slide.Shapes.Range(new object[] { s.Name })).Spin(axis, 35, undo);
                    double[,] m = ThreeDMath.Multiply(ThreeDMath.Matrix(a[0], a[1], a[2]), ThreeDMath.Turn(axis, 35));
                    // nearly edge on, the face is a sliver whose colours cannot be measured
                    if (Math.Abs(m[0, 0] * m[1, 1] - m[0, 1] * m[1, 0]) < 0.2) { edgeOn++; continue; }
                    double[] got = Axes(slide);
                    double e = Math.Max(Math.Max(Math.Abs(got[0] - m[0, 0]), Math.Abs(got[1] - m[1, 0])), Math.Max(Math.Abs(got[2] - m[0, 1]), Math.Abs(got[3] - m[1, 1])));
                    if (skipped != 0 || entries != 1) e = 99;
                    if (e > worst) { worst = e; where = string.Format("{0} from {1}: drawn {2:0.###},{3:0.###} / {4:0.###},{5:0.###}, want {6:0.###},{7:0.###} / {8:0.###},{9:0.###}",
                        axis, string.Join(",", start), got[0], got[1], got[2], got[3], m[0, 0], m[1, 0], m[0, 1], m[1, 1]); }
                }
            Check("PowerPoint draws each turn about the object's own axis (coloured quarters measured)", worst < 0.03 && edgeOn <= 3,
                worst.ToString("0.###") + " " + where + "; edge on: " + edgeOn);

            // a 2-D rotation on top changes nothing about the object's own axes
            s.ThreeD.RotationX = 40; s.ThreeD.RotationY = 20; s.ThreeD.RotationZ = 0; s.Rotation = 30;
            new ThreeDSelection(slide.Shapes.Range(new object[] { s.Name })).Spin(SpinAxis.Y, 35, null);
            // the 2-D rotation comes in front of everything: Matrix(0, 0, 30) is that turn
            double[,] r = ThreeDMath.Multiply(ThreeDMath.Matrix(0, 0, 30), ThreeDMath.Multiply(ThreeDMath.Matrix(40, 20, 0), ThreeDMath.Turn(SpinAxis.Y, 35)));
            double[] two = Axes(slide);
            double e2 = Math.Max(Math.Max(Math.Abs(two[0] - r[0, 0]), Math.Abs(two[1] - r[1, 0])), Math.Max(Math.Abs(two[2] - r[0, 1]), Math.Abs(two[3] - r[1, 1])));
            Check("with a 2-D rotation as well, the turn is still about the object's own axis", e2 < 0.03 && Near(s.Rotation, 30), e2.ToString("0.###"));
            s.Delete();

            // several objects, a group, and a table that PowerPoint cannot turn
            var a1 = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 20, 20, 80, 40);
            var b1 = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeOval, 120, 20, 80, 40);
            var c1 = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 220, 20, 80, 40);
            a1.ThreeD.RotationX = 50; b1.ThreeD.RotationY = 30;
            var grp = slide.Shapes.Range(new object[] { b1.Name, c1.Name }).Group();
            var tbl = slide.Shapes.AddTable(2, 2, 20, 300, 120, 60);
            entries = 0;
            int skip = new ThreeDSelection(slide.Shapes.Range(new object[] { a1.Name, grp.Name, tbl.Name })).Spin(SpinAxis.Y, 20, undo);
            double[] wa = ThreeDMath.Spin(new double[] { 50, 0, 0 }, SpinAxis.Y, 20), wb = ThreeDMath.Spin(new double[] { 0, 30, 0 }, SpinAxis.Y, 20);
            PowerPoint.Shape gb = grp.GroupItems[1], gc = grp.GroupItems[2];
            Check("several objects and the shapes of a group each turn about their own axes; a table is counted, not turned",
                skip == 1 && entries == 1 && Near(a1.ThreeD.RotationX, wa[0]) && Near(a1.ThreeD.RotationY, wa[1]) && Near(a1.ThreeD.RotationZ, wa[2])
                && Near(gb.ThreeD.RotationX, wb[0]) && Near(gb.ThreeD.RotationY, wb[1]) && Near(gb.ThreeD.RotationZ, wb[2])
                && Near(gc.ThreeD.RotationY, 20) && tbl.ThreeD.Visible == F,
                string.Format("skipped {0}, entries {1}; a {2},{3},{4}; b {5},{6},{7}; c {8}", skip, entries, a1.ThreeD.RotationX, a1.ThreeD.RotationY, a1.ThreeD.RotationZ,
                    gb.ThreeD.RotationX, gb.ThreeD.RotationY, gb.ThreeD.RotationZ, gc.ThreeD.RotationY));
        }

        /// <summary>{x, y of the object's own x axis; x, y of its own y axis} on the slide, from the centres of the colours.</summary>
        private static double[] Axes(PowerPoint.Slide slide)
        {
            const int scale = 2;
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            string png = Path.Combine(dir, "turn.png");
            slide.Export(png, "PNG", (int)(sw * scale), (int)(sh * scale));
            var sum = new double[4, 3];
            using (var b = new Bitmap(png))
            {
                BitmapData data = b.LockBits(new Rectangle(0, 0, b.Width, b.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var px = new int[b.Width * b.Height];
                System.Runtime.InteropServices.Marshal.Copy(data.Scan0, px, 0, px.Length);
                b.UnlockBits(data);
                for (int y = 0; y < b.Height; y++)
                    for (int x = 0; x < b.Width; x++)
                    {
                        int c = px[y * b.Width + x];
                        int r = (c >> 16) & 255, g = (c >> 8) & 255, bl = c & 255;
                        int max = Math.Max(r, Math.Max(g, bl)), min = Math.Min(r, Math.Min(g, bl));
                        if (max < 40 || max - min < 0.5 * max) continue;
                        double h = Hue(r, g, bl);
                        int k = h < 25 || h > 335 ? 0 : h < 85 ? 3 : h < 170 ? 1 : h > 200 && h < 280 ? 2 : -1;
                        if (k < 0) continue;
                        sum[k, 0] += x; sum[k, 1] += y; sum[k, 2]++;
                    }
            }
            Func<int, int, double> at = (k, i) => sum[k, 2] > 0 ? sum[k, i] / sum[k, 2] / scale : double.NaN;
            // red = top left, green = top right, blue = bottom left: 100 pt and 50 pt apart on the object
            return new[] { (at(1, 0) - at(0, 0)) / 100, (at(1, 1) - at(0, 1)) / 100, (at(2, 0) - at(0, 0)) / 50, (at(2, 1) - at(0, 1)) / 50 };
        }

        private static double Hue(int r, int g, int b)
        {
            double R = r / 255.0, G = g / 255.0, B = b / 255.0;
            double max = Math.Max(R, Math.Max(G, B)), min = Math.Min(R, Math.Min(G, B)), d = max - min;
            if (d == 0) return 0;
            double h = max == R ? 60 * (((G - B) / d) % 6) : max == G ? 60 * ((B - R) / d + 2) : 60 * ((R - G) / d + 4);
            return h < 0 ? h + 360 : h;
        }

        // ------------------------------------------------------------ thickness and height

        private static void Heights(PowerPoint.Slide slide)
        {
            var sh = slide.Shapes;
            var rect = Office.MsoAutoShapeType.msoShapeRectangle;
            int entries = 0;
            Action undo = delegate { entries++; };
            Func<PowerPoint.Shape[], PowerPoint.ShapeRange> R = shapes =>
            {
                var names = new object[shapes.Length];
                for (int i = 0; i < shapes.Length; i++) names[i] = shapes[i].Name;
                return sh.Range(names);
            };

            var fresh = sh.AddShape(rect, 20, 20, 80, 40);
            fresh.ThreeD.RotationY = 30;                     // 3-D on, but no depth or height of its own yet
            var read = new ThreeDSelection(R(new[] { fresh }));
            Check("a shape that never had a depth reads 0, not PowerPoint's 36", Near(read.FirstDepth, 0) && Near(read.FirstHeight, 0), read.FirstDepth + " / " + read.FirstHeight);

            var a = sh.AddShape(rect, 20, 100, 80, 40);
            var b = sh.AddShape(rect, 120, 100, 80, 40);
            b.ThreeD.Depth = 30; b.ThreeD.Z = 5;
            entries = 0;
            new ThreeDSelection(R(new[] { a, b })).SetDepth(SizeEntry.Points(20), false, undo);
            Check("thickness: every object gets it, the face stays (heights unchanged), one undo step",
                Near(a.ThreeD.Depth, 20) && Near(b.ThreeD.Depth, 20) && Near(a.ThreeD.Z, 0) && Near(b.ThreeD.Z, 5) && entries == 1,
                a.ThreeD.Depth + " " + b.ThreeD.Depth + " z " + a.ThreeD.Z + " " + b.ThreeD.Z + " entries " + entries);
            new ThreeDSelection(R(new[] { a, b })).SetDepth(SizeEntry.Points(50), true, null);
            Check("thickness, bottom kept: the face rises by as much", Near(a.ThreeD.Depth, 50) && Near(a.ThreeD.Z, 30) && Near(b.ThreeD.Z, 35),
                a.ThreeD.Z + " " + b.ThreeD.Z);
            new ThreeDSelection(R(new[] { a, b })).SetDepth(SizeEntry.Factor(0.5), false, null);
            Check("thickness 50% halves each", Near(a.ThreeD.Depth, 25) && Near(b.ThreeD.Depth, 25), a.ThreeD.Depth + " " + b.ThreeD.Depth);

            var c = sh.AddShape(rect, 220, 100, 80, 40);
            a.ThreeD.Z = 0; b.ThreeD.Z = 10; c.ThreeD.Z = 30;
            entries = 0;
            new ThreeDSelection(R(new[] { b, a, c })).MoveTo(25, undo);
            Check("height: the first selected goes there, the others move as far", Near(b.ThreeD.Z, 25) && Near(a.ThreeD.Z, 15) && Near(c.ThreeD.Z, 45) && entries == 1,
                a.ThreeD.Z + " " + b.ThreeD.Z + " " + c.ThreeD.Z);
            new ThreeDSelection(R(new[] { c, a, b })).SameHeight(null);
            Check("same height: all at the first one's", Near(a.ThreeD.Z, 45) && Near(b.ThreeD.Z, 45) && Near(c.ThreeD.Z, 45));
            new ThreeDSelection(R(new[] { a })).MoveTo(-5000, null);
            Check("a height beyond PowerPoint's ±2880 pt is held at the limit", Near(a.ThreeD.Z, -2880), a.ThreeD.Z.ToString());

            // stacking: depths 10, 20, 5 plus a bevel; the order from the bottom up is kept, ties go by selection
            foreach (PowerPoint.Shape s in new[] { a, b, c }) { s.ThreeD.Z = 0; }
            a.ThreeD.Depth = 10; b.ThreeD.Depth = 20; c.ThreeD.Depth = 5;
            c.ThreeD.BevelTopType = Office.MsoBevelType.msoBevelCircle; c.ThreeD.BevelTopDepth = 4;
            entries = 0;
            new ThreeDSelection(R(new[] { a, b, c })).Stack(0, undo);
            Check("stack: the lowest stays, each bottom on the top below (bevels count)", Near(a.ThreeD.Z, 0) && Near(b.ThreeD.Z, 20) && Near(c.ThreeD.Z, 29) && entries == 1,
                a.ThreeD.Z + " " + b.ThreeD.Z + " " + c.ThreeD.Z + " entries " + entries);
            new ThreeDSelection(R(new[] { c, b, a })).Stack(10, null);
            Check("stack with a gap of 10 keeps the order they are in, whatever the selection", Near(a.ThreeD.Z, 0) && Near(b.ThreeD.Z, 30) && Near(c.ThreeD.Z, 49),
                a.ThreeD.Z + " " + b.ThreeD.Z + " " + c.ThreeD.Z);
            b.ThreeD.Z = -50;
            new ThreeDSelection(R(new[] { a, b, c })).Stack(0, null);
            Check("one moved below the others is now the bottom of the stack", Near(b.ThreeD.Z, -50) && Near(a.ThreeD.Z, -40) && Near(c.ThreeD.Z, -31),
                a.ThreeD.Z + " " + b.ThreeD.Z + " " + c.ThreeD.Z);

            // putting back what a window previewed
            var sel = new ThreeDSelection(R(new[] { a, b, c }));
            sel.Stack(25, null);
            sel.SetDepth(SizeEntry.Points(3), true, null);
            bool changed = sel.Changed && !sel.AsBefore();
            sel.Restore();
            Check("everything a preview changed goes back", changed && sel.AsBefore() && Near(b.ThreeD.Z, -50) && Near(a.ThreeD.Depth, 10) && Near(c.ThreeD.Z, -31),
                a.ThreeD.Z + " " + b.ThreeD.Z + " " + c.ThreeD.Z + " depth " + a.ThreeD.Depth);
        }

        // ------------------------------------------------------------ stacks as PowerPoint draws them

        /// <summary>Three slabs seen edge on (X = 90°): after stacking they touch, with a gap they are that far apart.</summary>
        private static void DrawnStacks(PowerPoint.Slide slide)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            var list = new List<PowerPoint.Shape>();
            foreach (float depth in new[] { 10f, 20f, 15f })
            {
                var s = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 100, sh / 2 - 50, 200, 100);
                s.Line.Visible = F;
                s.ThreeD.RotationX = 90;
                s.ThreeD.Depth = depth;
                list.Add(s);
            }
            var range = slide.Shapes.Range(new object[] { list[0].Name, list[1].Name, list[2].Name });
            new ThreeDSelection(range).Stack(0, null);
            int[] runs = Runs(slide, "stack0");
            Check("stacked, PowerPoint draws them touching: one block 45 pt thick from 10 pt behind the slide",
                runs.Length == 2 && Math.Abs(runs[0] / 2.0 - (sw / 2 - 10)) <= 1 && Math.Abs(runs[1] / 2.0 - (sw / 2 + 35)) <= 1, string.Join(",", runs));
            new ThreeDSelection(range).Stack(10, null);
            runs = Runs(slide, "stack10");
            Check("with gaps of 10 pt: three blocks, 10 pt apart",
                runs.Length == 6 && Math.Abs((runs[2] - runs[1]) / 2.0 - 10) <= 1 && Math.Abs((runs[4] - runs[3]) / 2.0 - 10) <= 1 && Math.Abs((runs[5] - runs[0]) / 2.0 - 65) <= 1,
                string.Join(",", runs));
        }

        /// <summary>Where drawn columns start and stop across the middle row of the exported slide (2 px per point).</summary>
        private static int[] Runs(PowerPoint.Slide slide, string name)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            string png = Path.Combine(dir, name + ".png");
            slide.Export(png, "PNG", (int)(sw * 2), (int)(sh * 2));
            var edges = new List<int>();
            using (var b = new Bitmap(png))
            {
                int y = b.Height / 2;
                bool inside = false;
                for (int x = 0; x < b.Width; x++)
                {
                    Color c = b.GetPixel(x, y);
                    bool drawn = c.R < 235 || c.G < 235 || c.B < 235;
                    if (drawn != inside) { edges.Add(x); inside = drawn; }
                }
                if (inside) edges.Add(b.Width);
            }
            return edges.ToArray();
        }

        // ------------------------------------------------------------ stacking order

        private static void Order(PowerPoint.Slide slide)
        {
            var sh = slide.Shapes;
            var rect = Office.MsoAutoShapeType.msoShapeRectangle;
            Func<PowerPoint.Shape[], PowerPoint.ShapeRange> R = shapes =>
            {
                var names = new object[shapes.Length];
                for (int i = 0; i < shapes.Length; i++) names[i] = shapes[i].Name;
                return sh.Range(names);
            };
            // top-down: the highest must be drawn last; an unselected shape between them keeps its place
            var low = sh.AddShape(rect, 100, 100, 100, 60);
            var other = sh.AddShape(rect, 400, 100, 50, 50);
            var mid = sh.AddShape(rect, 100, 100, 100, 60);
            var high = sh.AddShape(rect, 100, 100, 100, 60);
            foreach (PowerPoint.Shape s in new[] { low, mid, high }) { s.ThreeD.SetPresetCamera(Office.MsoPresetCamera.msoCameraIsometricTopUp); s.ThreeD.Depth = 10; }
            // the wrong way round: the lowest in front
            high.ZOrder(Office.MsoZOrderCmd.msoSendToBack);
            low.ZOrder(Office.MsoZOrderCmd.msoBringToFront);
            int otherAt = other.ZOrderPosition;
            int entries = 0;
            Action undo = delegate { entries++; };
            new ThreeDSelection(R(new[] { low, mid, high })).Stack(0, undo);
            Check("stack puts the higher ones in front; a shape between them keeps its place; one undo step",
                low.ZOrderPosition < mid.ZOrderPosition && mid.ZOrderPosition < high.ZOrderPosition && other.ZOrderPosition == otherAt && entries == 1,
                string.Format("low {0} mid {1} high {2} other {3} (was {4}) entries {5}", low.ZOrderPosition, mid.ZOrderPosition, high.ZOrderPosition, other.ZOrderPosition, otherAt, entries));

            // seen from below (the face turned away), the highest is the furthest: it goes to the back
            foreach (PowerPoint.Shape s in new[] { low, mid, high }) { s.ThreeD.RotationX = 0; s.ThreeD.RotationY = 160; }
            new ThreeDSelection(R(new[] { low, mid, high })).ArrangeByHeight(null);
            Check("seen from below, the highest is drawn first", high.ZOrderPosition < mid.ZOrderPosition && mid.ZOrderPosition < low.ZOrderPosition && other.ZOrderPosition == otherAt,
                string.Format("low {0} mid {1} high {2} other {3}", low.ZOrderPosition, mid.ZOrderPosition, high.ZOrderPosition, other.ZOrderPosition));

            // in a group: the shapes change places within it
            foreach (PowerPoint.Shape s in new[] { low, mid, high }) { s.ThreeD.RotationY = 20; }
            var grp = R(new[] { low, mid, high }).Group();
            new ThreeDSelection(R(new[] { grp })).ArrangeByHeight(null);
            PowerPoint.Shape gl = grp.GroupItems[low.Name], gm = grp.GroupItems[mid.Name], gh = grp.GroupItems[high.Name];
            Check("inside a group the higher ones go in front too", gl.ZOrderPosition < gm.ZOrderPosition && gm.ZOrderPosition < gh.ZOrderPosition,
                string.Format("low {0} mid {1} high {2}", gl.ZOrderPosition, gm.ZOrderPosition, gh.ZOrderPosition));
            var back = new ThreeDSelection(R(new[] { grp }));
            back.Stack(30, null);
            back.Restore();
            Check("putting a group's stack back restores heights and places", back.AsBefore(), "");
        }

        private static void Clear(PowerPoint.Slide slide)
        {
            for (int i = slide.Shapes.Count; i >= 1; i--) slide.Shapes[i].Delete();
        }

        private static bool Near(double a, double b) { return Math.Abs(a - b) < 0.02; }

        private static void Check(string name, bool ok, string detail = "")
        {
            if (ok) passed++; else failed++;
            Console.WriteLine("3d: {0,-100} {1} {2}", name, ok ? "OK" : "MISMATCH", ok ? "" : detail);
        }
    }
}
