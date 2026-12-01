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
                GroupTurns(slide);
                Clear(slide);
                Middles(slide);
                Clear(slide);
                Centring(slide);
                Clear(slide);
                MeasuredPoses(slide);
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
            // turning about the middle: how far the frame moves
            double worstZ = 0, worstBackShift = 0;
            for (int n = 0; n < 100; n++)
            {
                var a = new[] { angle(), angle(), angle() };
                double mid = rnd.NextDouble() * 200 - 100, rot = angle(), d = Math.Round(rnd.NextDouble() * 120 - 60, 1);
                // parallel, perspective at 45° and 80°, oblique
                CameraLens far = n % 4 == 0 ? CameraLens.Parallel : n % 4 == 1 ? CameraLens.Of(Office.MsoPresetCamera.msoCameraPerspectiveFront, 45)
                    : n % 4 == 2 ? CameraLens.Of(Office.MsoPresetCamera.msoCameraObliqueTopLeft, 45) : CameraLens.Of(Office.MsoPresetCamera.msoCameraPerspectiveFront, 80);
                double[] zs = ThreeDMath.Shift(a, ThreeDMath.Spin(a, SpinAxis.Z, d), mid, rot, far);
                worstZ = Math.Max(worstZ, Math.Abs(zs[0]) + Math.Abs(zs[1]));
                foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y })
                {
                    double[] b = ThreeDMath.Spin(a, axis, d);
                    double[] there = ThreeDMath.Shift(a, b, mid, rot, far), back = ThreeDMath.Shift(b, ThreeDMath.Spin(b, axis, -d), mid, rot, far);
                    worstBackShift = Math.Max(worstBackShift, Math.Abs(there[0] + back[0]) + Math.Abs(there[1] + back[1]));
                }
            }
            Check("a turn about the object's own normal (Z) does not move it; turning there and back moves it back", worstZ < 1e-9 && worstBackShift < 1e-9,
                worstZ + " " + worstBackShift);
            // a cube 100 pt thick standing on the slide (middle 50 pt behind it), X +30° from straight on: its face turns right,
            // its middle swings 50 sin 30° = 25 pt to the left, so the frame goes 25 pt right; with a 2-D rotation of 90°, down
            double[] cube = ThreeDMath.Shift(new double[3], new double[] { 30, 0, 0 }, -50, 0, CameraLens.Parallel);
            double[] cube90 = ThreeDMath.Shift(new double[3], new double[] { 30, 0, 0 }, -50, 90, CameraLens.Parallel);
            double[] up = ThreeDMath.Shift(new double[3], new double[] { 0, 30, 0 }, -50, 0, CameraLens.Parallel);
            double[] none = ThreeDMath.Shift(new double[] { 10, 20, 30 }, new double[] { 50, -20, 30 }, 0, 0, CameraLens.Parallel);
            Check("a cube standing on the slide: X +30° moves the frame 25 pt right (down when turned 90° on the slide), Y +30° 25 pt down; a solid as thick in front as behind does not move",
                Near(cube[0], 25) && Near(cube[1], 0) && Near(cube90[0], 0) && Near(cube90[1], 25) && Near(up[0], 0) && Near(up[1], 25) && Near(none[0], 0) && Near(none[1], 0),
                string.Join(",", cube) + " / " + string.Join(",", cube90) + " / " + string.Join(",", up) + " / " + string.Join(",", none));
            // a perspective camera draws the middle, now 173 pt nearer, larger: 100 pt across becomes 100 · d / (d − 173)
            CameraLens p45 = CameraLens.Of(Office.MsoPresetCamera.msoCameraPerspectiveFront, 45);
            double d45 = p45.Distance;
            double[] nearer = ThreeDMath.Shift(new double[3], new double[] { 30, 0, 0 }, 200, 0, p45);
            Check("perspective: the camera 454 / tan(fov / 2) away (1096 pt at 45°); a middle that comes nearer is drawn further out",
                Math.Abs(d45 - 1096.06) < 0.1 && Near(nearer[0], -100 * d45 / (d45 - 200 * Math.Cos(Math.PI / 6))) && Near(nearer[1], 0),
                d45 + " / " + string.Join(",", nearer));
            Func<CameraLens, string> show = l => string.Format("{0:0.#} {1:0.###},{2:0.###}", l.Distance, l.SkewX, l.SkewY);
            Func<CameraLens, bool> flat = l => l.Distance == 0 && l.SkewX == 0 && l.SkewY == 0;
            CameraLens ortho = CameraLens.Of(Office.MsoPresetCamera.msoCameraOrthographicFront, 45), iso = CameraLens.Of(Office.MsoPresetCamera.msoCameraIsometricOffAxis2Top, 45);
            CameraLens obl = CameraLens.Of(Office.MsoPresetCamera.msoCameraObliqueTopLeft, 45), oblTop = CameraLens.Of(Office.MsoPresetCamera.msoCameraObliqueTop, 45);
            CameraLens legObl = CameraLens.Of(Office.MsoPresetCamera.msoCameraLegacyObliqueBottomRight, 45), legPer = CameraLens.Of(Office.MsoPresetCamera.msoCameraLegacyPerspectiveTopLeft, 65);
            double h = 0.3 / Math.Sqrt(2);
            Check("cameras as measured: parallel ones draw a point where it is; oblique ones 0.3 pt off for 1 pt up; legacy ones taken for parallel",
                flat(ortho) && flat(iso) && Near(obl.SkewX, h) && Near(obl.SkewY, h) && obl.Distance == 0 && Near(oblTop.SkewX, 0) && Near(oblTop.SkewY, 0.3) && flat(legObl) && flat(legPer),
                string.Join(" | ", new[] { show(ortho), show(iso), show(obl), show(oblTop), show(legObl), show(legPer) }));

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
            Check("several objects, and the shapes of a group turned each their own way, turn about their own axes; a table is counted, not turned",
                skip == 1 && entries == 1 && Near(a1.ThreeD.RotationX, wa[0]) && Near(a1.ThreeD.RotationY, wa[1]) && Near(a1.ThreeD.RotationZ, wa[2])
                && Near(gb.ThreeD.RotationX, wb[0]) && Near(gb.ThreeD.RotationY, wb[1]) && Near(gb.ThreeD.RotationZ, wb[2])
                && Near(gc.ThreeD.RotationY, 20) && tbl.ThreeD.Visible == F,
                string.Format("skipped {0}, entries {1}; a {2},{3},{4}; b {5},{6},{7}; c {8}", skip, entries, a1.ThreeD.RotationX, a1.ThreeD.RotationY, a1.ThreeD.RotationZ,
                    gb.ThreeD.RotationX, gb.ThreeD.RotationY, gb.ThreeD.RotationZ, gc.ThreeD.RotationY));
        }

        // ------------------------------------------------------------ flipped shapes and groups

        /// <summary>
        /// A flipped shape turns its frame the way an unflipped one does (the flip is inside the 3-D rotation: only the
        /// picture is mirrored in its frame). A group turns as one piece, in a 3-D scene of its own in which its shapes keep
        /// their thickness and heights; a group whose shapes are turned each their own way turns shape by shape.
        /// </summary>
        private static void GroupTurns(PowerPoint.Slide slide)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            PowerPoint.Shape s = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 100, sh / 2 - 50, 200, 100);
            s.Fill.UserPicture(Path.Combine(dir, "quad.png"));
            s.Line.Visible = F;
            s.ThreeD.RotationX = 40; s.ThreeD.RotationY = 20; s.ThreeD.RotationZ = 0;
            s.Flip(Office.MsoFlipCmd.msoFlipHorizontal);
            new ThreeDSelection(slide.Shapes.Range(new object[] { s.Name })).Spin(SpinAxis.X, 35, null);
            double[,] m = ThreeDMath.Multiply(ThreeDMath.Matrix(40, 20, 0), ThreeDMath.Turn(SpinAxis.X, 35));
            double[] got = Axes(slide);
            // mirrored in its frame: the picture's left-to-right runs against the frame's x axis
            double ef = Math.Max(Math.Max(Math.Abs(got[0] + m[0, 0]), Math.Abs(got[1] + m[1, 0])), Math.Max(Math.Abs(got[2] - m[0, 1]), Math.Abs(got[3] - m[1, 1])));
            Check("a flipped shape turns its frame about its own axis, the same way as unflipped", ef < 0.03, ef.ToString("0.###"));
            s.Delete();

            PowerPoint.Shape l, r, grp;
            // two halves of one plane, grouped: they turn as one and stay together
            grp = Halves(slide, out l, out r);
            int entries = 0;
            new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(SpinAxis.X, 60, delegate { entries++; });
            int[] span = Spans(slide);
            Check("a group turns as one piece: the two halves of a plane stay together (shape by shape they came apart)",
                grp.ThreeD.Visible == T && Near(grp.ThreeD.RotationX, 60) && Math.Abs(span[2] - span[1] - 1) <= 2 && span[1] - span[0] > 90 && entries == 1,
                string.Format("group 3-D {0}, X {1}; left {2}..{3}, right {4}..{5}; undo steps {6}", grp.ThreeD.Visible, grp.ThreeD.RotationX, span[0], span[1], span[2], span[3], entries));
            new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(SpinAxis.Y, 30, null);
            double[] want = ThreeDMath.Spin(new double[] { 60, 0, 0 }, SpinAxis.Y, 30);
            Check("turned again, it goes on from the group's own angles", Near(grp.ThreeD.RotationX, want[0]) && Near(grp.ThreeD.RotationY, want[1]) && Near(grp.ThreeD.RotationZ, want[2]),
                grp.ThreeD.RotationX + "," + grp.ThreeD.RotationY + "," + grp.ThreeD.RotationZ);
            grp.Delete();

            // a stack (20 pt thick, the right half 30 pt higher), grouped and turned: thickness and heights kept, and drawn in 3-D
            grp = Halves(slide, out l, out r);
            l = grp.GroupItems[1]; r = grp.GroupItems[2];
            l.ThreeD.Depth = 20; r.ThreeD.Depth = 20; l.ThreeD.Z = 0; r.ThreeD.Z = 30;
            new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(SpinAxis.X, 60, null);
            span = Spans(slide);
            // 30 pt up along the normal, turned 60° about the vertical axis: 30 sin 60° = 26 pt across
            Check("a stack turns as one: thickness and heights kept, the higher layer drawn 30 sin 60° = 26 pt across",
                grp.ThreeD.Visible == T && Near(l.ThreeD.Depth, 20) && Near(r.ThreeD.Depth, 20) && Near(l.ThreeD.Z, 0) && Near(r.ThreeD.Z, 30) && Math.Abs(span[2] - span[1] - 1 - 26) <= 3,
                string.Format("depths {0} {1}, heights {2} {3}; left {4}..{5}, right {6}..{7}", l.ThreeD.Depth, r.ThreeD.Depth, l.ThreeD.Z, r.ThreeD.Z, span[0], span[1], span[2], span[3]));
            grp.Delete();

            // a group whose shapes were turned alike one by one (as before): now it turns as one piece from that pose
            grp = Halves(slide, out l, out r);
            foreach (PowerPoint.Shape c in grp.GroupItems) c.ThreeD.RotationX = 60;
            new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(SpinAxis.Y, 30, null);
            span = Spans(slide);
            Check("a group turned shape by shape alike: turned as one piece from that pose, together again",
                grp.ThreeD.Visible == T && Near(grp.ThreeD.RotationX, want[0]) && Near(grp.ThreeD.RotationY, want[1]) && Near(grp.ThreeD.RotationZ, want[2]) && Math.Abs(span[2] - span[1] - 1) <= 2,
                string.Format("group {0},{1},{2}; left {3}..{4}, right {5}..{6}", grp.ThreeD.RotationX, grp.ThreeD.RotationY, grp.ThreeD.RotationZ, span[0], span[1], span[2], span[3]));
            grp.Delete();

            // a group whose shapes are turned each their own way: each about its own axes, and no scene of the group's
            grp = Halves(slide, out l, out r);
            l = grp.GroupItems[1]; r = grp.GroupItems[2];
            l.ThreeD.RotationX = 30; r.ThreeD.RotationY = 40;
            new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(SpinAxis.X, 20, null);
            double[] wl = ThreeDMath.Spin(new double[] { 30, 0, 0 }, SpinAxis.X, 20), wr = ThreeDMath.Spin(new double[] { 0, 40, 0 }, SpinAxis.X, 20);
            Check("a group whose shapes are turned their own ways: each turns about its own axes, their poses kept",
                grp.ThreeD.Visible != T && Near(l.ThreeD.RotationX, wl[0]) && Near(l.ThreeD.RotationY, wl[1]) && Near(r.ThreeD.RotationX, wr[0]) && Near(r.ThreeD.RotationY, wr[1]),
                string.Format("group 3-D {0}; left {1},{2},{3}; right {4},{5},{6}", grp.ThreeD.Visible, l.ThreeD.RotationX, l.ThreeD.RotationY, l.ThreeD.RotationZ, r.ThreeD.RotationX, r.ThreeD.RotationY, r.ThreeD.RotationZ));
            grp.Delete();
        }

        /// <summary>Two 200 x 100 halves of one plane side by side in the middle of the slide, red on the left and blue on the right, grouped.</summary>
        private static PowerPoint.Shape Halves(PowerPoint.Slide slide, out PowerPoint.Shape l, out PowerPoint.Shape r)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            l = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 200, sh / 2 - 50, 200, 100);
            r = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2, sh / 2 - 50, 200, 100);
            l.Fill.ForeColor.RGB = 0x0000FF; r.Fill.ForeColor.RGB = 0xFF0000;      // BGR: red, blue
            l.Line.Visible = F; r.Line.Visible = F;
            return slide.Shapes.Range(new object[] { l.Name, r.Name }).Group();
        }

        /// <summary>{first, last red pixel; first, last blue pixel} across the middle row of the slide exported at 1 px a point.</summary>
        private static int[] Spans(PowerPoint.Slide slide)
        {
            string png = Path.Combine(dir, "halves.png");
            slide.Export(png, "PNG", (int)slide.Parent.PageSetup.SlideWidth, (int)slide.Parent.PageSetup.SlideHeight);
            using (var b = new Bitmap(png))
            {
                int y = b.Height / 2;
                var span = new[] { -1, -1, -1, -1 };
                for (int x = 0; x < b.Width; x++)
                {
                    Color c = b.GetPixel(x, y);
                    if (c.R > 150 && c.G < 90 && c.B < 90) { if (span[0] < 0) span[0] = x; span[1] = x; }
                    if (c.B > 150 && c.R < 90 && c.G < 90) { if (span[2] < 0) span[2] = x; span[3] = x; }
                }
                return span;
            }
        }

        // ------------------------------------------------------------ turning about the middle

        /// <summary>
        /// PowerPoint turns an object about the point it stands on (the middle of its frame, at height 0). A cube standing on
        /// the slide (height 0 and as thick as it is wide, so all of it behind its face: the cube the user tried) swung round
        /// its face on X and Y. Each click now moves the frame so that the middle of the solid stays where it is drawn. A cube
        /// or a slab drawn in parallel is symmetric about its middle, so the middle of what is drawn is where its middle is.
        /// </summary>
        private static void Middles(PowerPoint.Slide slide)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            PowerPoint.Shape s = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 50, sh / 2 - 50, 100, 100);
            s.Line.Visible = F;
            s.ThreeD.Depth = 100;
            s.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;     // no face lit near white: the outline is all drawn
            PowerPoint.ShapeRange one = slide.Shapes.Range(new object[] { s.Name });
            float left = s.Left, top = s.Top;
            // the user's cube: X 31.49°, Y −33.67°, Z −31.75°
            var starts = new[] { new double[] { 0, 0, 0 }, new double[] { 25, 15, 0 }, new double[] { -30, 20, 40 }, new double[] { 31.49, -33.67, -31.75 },
                                 new double[] { 40, -25, -60 } };
            double worst = 0, moved = 0;
            string where = "";
            int entries = 0;
            bool oneStep = true;
            foreach (double[] start in starts)
                foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.Z })
                    foreach (int sign in new[] { 1, -1 })
                    {
                        s.Left = left; s.Top = top;
                        s.ThreeD.RotationX = (float)start[0]; s.ThreeD.RotationY = (float)start[1]; s.ThreeD.RotationZ = (float)start[2];
                        double[] before = Centre(slide);
                        entries = 0;
                        new ThreeDSelection(one).Spin(axis, sign * 30, delegate { entries++; });
                        if (entries != 1) oneStep = false;
                        double[] after = Centre(slide);
                        moved = Math.Max(moved, Math.Abs(s.Left - left) + Math.Abs(s.Top - top));
                        double e = Math.Max(Math.Abs(after[0] - before[0]), Math.Abs(after[1] - before[1]));
                        if (e > worst)
                        {
                            worst = e;
                            where = string.Format("{0} {1}30° from {2}: drawn middle {3:0.#},{4:0.#} -> {5:0.#},{6:0.#}", axis, sign > 0 ? "+" : "-", string.Join(",", start),
                                before[0], before[1], after[0], after[1]);
                        }
                    }
            Check("a cube standing on the slide turns in place: the middle of what is drawn stays where it was (X, Y and Z, both ways, from turned poses)",
                worst < 1 && moved > 20 && oneStep, string.Format("worst {0:0.##} pt ({1}); frame moved up to {2:0.#} pt; one undo step each: {3}", worst, where, moved, oneStep));

            // with a 2-D rotation as well
            s.Left = left; s.Top = top;
            s.ThreeD.RotationX = 25; s.ThreeD.RotationY = 15; s.ThreeD.RotationZ = 0;
            s.Rotation = 30;
            double worst2 = 0;
            foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y })
            {
                double[] before = Centre(slide);
                new ThreeDSelection(one).Spin(axis, 40, null);
                double[] after = Centre(slide);
                worst2 = Math.Max(worst2, Math.Max(Math.Abs(after[0] - before[0]), Math.Abs(after[1] - before[1])));
            }
            Check("turned on the slide as well (2-D rotation 30°), it still turns in place", worst2 < 1, worst2.ToString("0.##"));
            s.Delete();

            // a slab standing above the ground: 20 pt thick, its top 40 pt up, its middle 30 pt in front of the slide
            PowerPoint.Shape slab = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 80, sh / 2 - 40, 160, 80);
            slab.Line.Visible = F;
            slab.ThreeD.Depth = 20; slab.ThreeD.Z = 40;
            slab.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;
            double worst3 = 0;
            foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.X })
            {
                double[] before = Centre(slide);
                new ThreeDSelection(slide.Shapes.Range(new object[] { slab.Name })).Spin(axis, 35, null);
                double[] after = Centre(slide);
                worst3 = Math.Max(worst3, Math.Max(Math.Abs(after[0] - before[0]), Math.Abs(after[1] - before[1])));
            }
            Check("a slab above the ground turns in place too, its height and thickness kept", worst3 < 1 && Near(slab.ThreeD.Z, 40) && Near(slab.ThreeD.Depth, 20),
                string.Format("{0:0.##} pt; height {1}, thickness {2}", worst3, slab.ThreeD.Z, slab.ThreeD.Depth));
            slab.Delete();

            // a group: two layers 20 pt thick, one on the ground and one 40 pt up, turned as one about the middle of the two
            PowerPoint.Shape lo = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 60, sh / 2 - 60, 120, 120);
            PowerPoint.Shape hi = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 60, sh / 2 - 60, 120, 120);
            lo.Line.Visible = F; hi.Line.Visible = F;
            lo.ThreeD.Depth = 20; lo.ThreeD.Z = 0; hi.ThreeD.Depth = 20; hi.ThreeD.Z = 40;
            lo.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat; hi.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;
            PowerPoint.Shape grp = slide.Shapes.Range(new object[] { lo.Name, hi.Name }).Group();
            double worst4 = 0;
            foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.X })
            {
                double[] before = Centre(slide);
                new ThreeDSelection(slide.Shapes.Range(new object[] { grp.Name })).Spin(axis, 40, null);
                double[] after = Centre(slide);
                worst4 = Math.Max(worst4, Math.Max(Math.Abs(after[0] - before[0]), Math.Abs(after[1] - before[1])));
            }
            Check("a group turns in place about the middle of all its layers", worst4 < 1.5 && grp.ThreeD.Visible == T, worst4.ToString("0.##"));
            grp.Delete();

            // other cameras: a small square 200 pt off the ground, away from the middle of the slide, turned three times. Each
            // camera draws it somewhere else (perspective nearer things larger, oblique ones skewed with the shape), so each needs
            // its own sums: taken for a parallel camera it would be off by "miss"
            var cases = new[]
            {
                new object[] { Office.MsoPresetCamera.msoCameraPerspectiveFront, 45f, 0f }, new object[] { Office.MsoPresetCamera.msoCameraPerspectiveFront, 80f, 0f },
                new object[] { Office.MsoPresetCamera.msoCameraPerspectiveRelaxed, 45f, 30f }, new object[] { Office.MsoPresetCamera.msoCameraIsometricTopUp, 0f, 0f },
                new object[] { Office.MsoPresetCamera.msoCameraObliqueTopLeft, 0f, 0f }, new object[] { Office.MsoPresetCamera.msoCameraObliqueTop, 0f, 30f },
                new object[] { Office.MsoPresetCamera.msoCameraObliqueBottomRight, 0f, 30f }, new object[] { Office.MsoPresetCamera.msoCameraLegacyObliqueFront, 0f, 0f },
            };
            double worst5 = 0;
            var seen5 = new System.Text.StringBuilder();
            bool discerning = true;
            foreach (object[] c in cases)
            {
                var camera = (Office.MsoPresetCamera)c[0];
                float fov = (float)c[1], rot = (float)c[2];
                PowerPoint.Shape tile = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 330, 200, 24, 24);
                tile.Line.Visible = F;
                tile.Rotation = rot;
                tile.ThreeD.SetPresetCamera(camera);
                if (fov > 0) tile.ThreeD.FieldOfView = fov;
                tile.ThreeD.RotationX = 0; tile.ThreeD.RotationY = 0; tile.ThreeD.RotationZ = 0;
                tile.ThreeD.Z = 200;
                double worstHere = 0, miss = 0;
                foreach (double[] turn in new[] { new double[] { 0, 30 }, new double[] { 1, 30 }, new double[] { 0, -20 } })
                {
                    double[] pose = { tile.ThreeD.RotationX, tile.ThreeD.RotationY, tile.ThreeD.RotationZ };
                    double[] before = Centre(slide);
                    new ThreeDSelection(slide.Shapes.Range(new object[] { tile.Name })).Spin(turn[0] == 0 ? SpinAxis.X : SpinAxis.Y, turn[1], null);
                    double[] after = Centre(slide);
                    worstHere = Math.Max(worstHere, Math.Max(Math.Abs(after[0] - before[0]), Math.Abs(after[1] - before[1])));
                    double[] now = { tile.ThreeD.RotationX, tile.ThreeD.RotationY, tile.ThreeD.RotationZ };
                    CameraLens lens = CameraLens.Of(tile.ThreeD.PresetCamera, tile.ThreeD.FieldOfView);
                    double[] p = ThreeDMath.Shift(pose, now, 200, rot, CameraLens.Parallel), q = ThreeDMath.Shift(pose, now, 200, rot, lens);
                    miss = Math.Max(miss, Math.Max(Math.Abs(p[0] - q[0]), Math.Abs(p[1] - q[1])));
                }
                CameraLens own = CameraLens.Of(camera, fov);
                if ((own.Distance != 0 || own.SkewX != 0 || own.SkewY != 0) && miss < 5) discerning = false;
                worst5 = Math.Max(worst5, worstHere);
                seen5.AppendFormat("{0}{1}{2}: {3:0.##} (miss {4:0.#}); ", camera.ToString().Replace("msoCamera", ""), fov > 0 ? " " + fov + "°" : "", rot != 0 ? " turned " + rot + "°" : "", worstHere, miss);
                tile.Delete();
            }
            Check("every kind of camera (perspective, isometric, oblique, legacy oblique front; with 2-D rotations): a square 200 pt up turns in place",
                worst5 < 1 && discerning, seen5.ToString());
        }

        /// <summary>
        /// Centre on Ground puts the middle of the objects' thickness on the ground, where PowerPoint turns them about: then
        /// the turns leave every frame (the selection box) where it is, as in ThreeD Tools. Facing the slide nothing shows; an
        /// object already turned is moved back once. Several objects keep their heights relative to each other, and a stack
        /// selected layer by layer turns as one about its middle.
        /// </summary>
        private static void Centring(PowerPoint.Slide slide)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            Func<PowerPoint.Shape, PowerPoint.ShapeRange> one = s => slide.Shapes.Range(new object[] { s.Name });
            Func<PowerPoint.Shape, float[]> frame = s => new[] { s.Left, s.Top };

            // the user's cube: its face on the slide, the rest behind it; facing the slide
            PowerPoint.Shape cube = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 50, sh / 2 - 50, 100, 100);
            cube.Line.Visible = F;
            cube.ThreeD.Depth = 100;
            cube.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;
            double[] before = Centre(slide);
            float[] f0 = frame(cube);
            int entries = 0;
            double down = new ThreeDSelection(one(cube)).CentreOnGround(delegate { entries++; });
            double[] after = Centre(slide);
            Check("centre on ground: a cube 100 thick with its top at 0 gets its top at 50 (its middle on the ground); facing the slide nothing moves; one undo step",
                Near(down, -50) && Near(cube.ThreeD.Z, 50) && Near(cube.ThreeD.Depth, 100) && cube.Left == f0[0] && cube.Top == f0[1]
                && Math.Abs(after[0] - before[0]) < 0.6 && Math.Abs(after[1] - before[1]) < 0.6 && entries == 1,
                string.Format("down {0}, height {1}, frame {2},{3} (was {4},{5}), drawn middle {6},{7} -> {8},{9}, undo steps {10}", down, cube.ThreeD.Z,
                    cube.Left, cube.Top, f0[0], f0[1], before[0], before[1], after[0], after[1], entries));
            // then every turn leaves the frame where it is, and the cube in place
            double worst = 0;
            bool still = true;
            foreach (double[] turn in new[] { new double[] { 0, 30 }, new double[] { 1, -45 }, new double[] { 2, 20 }, new double[] { 0, -60 }, new double[] { 1, 35 } })
            {
                double[] b = Centre(slide);
                new ThreeDSelection(one(cube)).Spin(turn[0] == 0 ? SpinAxis.X : turn[0] == 1 ? SpinAxis.Y : SpinAxis.Z, turn[1], null);
                double[] a = Centre(slide);
                worst = Math.Max(worst, Math.Max(Math.Abs(a[0] - b[0]), Math.Abs(a[1] - b[1])));
                if (cube.Left != f0[0] || cube.Top != f0[1]) still = false;
            }
            Check("centred, the cube turns in place and its frame (the selection box) never moves", still && worst < 1 && Near(cube.ThreeD.Z, 50),
                string.Format("frame still {0}; worst {1:0.##} pt", still, worst));
            cube.Delete();

            // a cube already turned: centring moves its frame once, so that it stays where it is drawn; then it stays put
            cube = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 50, sh / 2 - 50, 100, 100);
            cube.Line.Visible = F;
            cube.ThreeD.Depth = 100;
            cube.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;
            cube.ThreeD.RotationX = 25; cube.ThreeD.RotationY = 15; cube.ThreeD.RotationZ = 10;
            cube.Rotation = 20;
            before = Centre(slide);
            f0 = frame(cube);
            new ThreeDSelection(one(cube)).CentreOnGround(null);
            after = Centre(slide);
            float[] f1 = frame(cube);
            bool moved = Math.Abs(f1[0] - f0[0]) + Math.Abs(f1[1] - f0[1]) > 5;
            new ThreeDSelection(one(cube)).Spin(SpinAxis.Y, 30, null);
            double[] turned = Centre(slide);
            Check("a cube already turned (and turned on the slide): centring keeps it where it is drawn, moving its frame once; turned again, the frame stays",
                moved && Math.Abs(after[0] - before[0]) < 1 && Math.Abs(after[1] - before[1]) < 1 && cube.Left == f1[0] && cube.Top == f1[1]
                && Math.Abs(turned[0] - after[0]) < 1 && Math.Abs(turned[1] - after[1]) < 1,
                string.Format("drawn {0},{1} -> {2},{3} -> {4},{5}; frame {6},{7} -> {8},{9} -> {10},{11}", before[0], before[1], after[0], after[1], turned[0], turned[1],
                    f0[0], f0[1], f1[0], f1[1], cube.Left, cube.Top));
            cube.Delete();

            // two layers selected one by one (20 pt thick, one on the ground, one 40 pt up): heights kept apart, the middle of
            // both (10 pt up) to the ground; turned, both turn as one about it (their frames stay)
            PowerPoint.Shape lo = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 60, sh / 2 - 60, 120, 120);
            PowerPoint.Shape hi = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 60, sh / 2 - 60, 120, 120);
            foreach (PowerPoint.Shape s in new[] { lo, hi }) { s.Line.Visible = F; s.ThreeD.Depth = 20; s.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat; }
            lo.ThreeD.Z = 0; hi.ThreeD.Z = 40;
            PowerPoint.ShapeRange both = slide.Shapes.Range(new object[] { lo.Name, hi.Name });
            // before centring: turned together about the middle of both, their frames move alike (a stack, not two pieces)
            float[] l0 = frame(lo), h0 = frame(hi);
            before = Centre(slide);
            new ThreeDSelection(both).Spin(SpinAxis.X, 40, null);
            after = Centre(slide);
            bool alike = Math.Abs((lo.Left - l0[0]) - (hi.Left - h0[0])) < 0.01 && Math.Abs((lo.Top - l0[1]) - (hi.Top - h0[1])) < 0.01 && Math.Abs(lo.Left - l0[0]) > 1;
            Check("two layers selected one by one turn as one stack about the middle of both", alike && Math.Abs(after[0] - before[0]) < 1 && Math.Abs(after[1] - before[1]) < 1,
                string.Format("moved {0},{1} and {2},{3}; drawn {4:0.#},{5:0.#} -> {6:0.#},{7:0.#}", lo.Left - l0[0], lo.Top - l0[1], hi.Left - h0[0], hi.Top - h0[1],
                    before[0], before[1], after[0], after[1]));
            before = Centre(slide);
            new ThreeDSelection(both).CentreOnGround(null);
            after = Centre(slide);
            l0 = frame(lo); h0 = frame(hi);
            new ThreeDSelection(both).Spin(SpinAxis.Y, -35, null);
            double[] again = Centre(slide);
            Check("centring two layers: both down by 10 pt (40 apart still), drawn where they were; turned again, neither frame moves",
                Near(lo.ThreeD.Z, -10) && Near(hi.ThreeD.Z, 30) && Math.Abs(after[0] - before[0]) < 1 && Math.Abs(after[1] - before[1]) < 1
                && lo.Left == l0[0] && lo.Top == l0[1] && hi.Left == h0[0] && hi.Top == h0[1] && Math.Abs(again[0] - after[0]) < 1 && Math.Abs(again[1] - after[1]) < 1,
                string.Format("heights {0} {1}; drawn {2:0.#},{3:0.#} -> {4:0.#},{5:0.#} -> {6:0.#},{7:0.#}", lo.ThreeD.Z, hi.ThreeD.Z, before[0], before[1], after[0], after[1], again[0], again[1]));

            // grouped: the group's layers go down alike and the group turns about its middle without moving
            PowerPoint.Shape grp = both.Group();
            new ThreeDSelection(one(grp)).Spin(SpinAxis.X, 20, null);       // a scene of the group's own
            lo = grp.GroupItems[1]; hi = grp.GroupItems[2];
            lo.ThreeD.Z = 0; hi.ThreeD.Z = 60;                              // middle 20 pt up
            before = Centre(slide);
            new ThreeDSelection(one(grp)).CentreOnGround(null);
            after = Centre(slide);
            float[] g0 = frame(grp);
            new ThreeDSelection(one(grp)).Spin(SpinAxis.Y, 30, null);
            again = Centre(slide);
            Check("a group: its layers go down alike (60 apart still), it stays where it is drawn, and then turns without its frame moving",
                Near(lo.ThreeD.Z, -20) && Near(hi.ThreeD.Z, 40) && Math.Abs(after[0] - before[0]) < 1 && Math.Abs(after[1] - before[1]) < 1
                && grp.Left == g0[0] && grp.Top == g0[1] && Math.Abs(again[0] - after[0]) < 1.5 && Math.Abs(again[1] - after[1]) < 1.5,
                string.Format("heights {0} {1}; drawn {2:0.#},{3:0.#} -> {4:0.#},{5:0.#} -> {6:0.#},{7:0.#}", lo.ThreeD.Z, hi.ThreeD.Z, before[0], before[1], after[0], after[1], again[0], again[1]));
            grp.Delete();
        }

        /// <summary>The middle of everything drawn on the slide, in points (the slide exported at 2 px a point).</summary>
        private static double[] Centre(PowerPoint.Slide slide)
        {
            const int scale = 2;
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            string png = Path.Combine(dir, "middle.png");
            slide.Export(png, "PNG", (int)(sw * scale), (int)(sh * scale));
            int l = int.MaxValue, t = int.MaxValue, r = -1, b = -1;
            using (var bmp = new Bitmap(png))
            {
                BitmapData data = bmp.LockBits(new Rectangle(0, 0, bmp.Width, bmp.Height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
                var px = new int[bmp.Width * bmp.Height];
                System.Runtime.InteropServices.Marshal.Copy(data.Scan0, px, 0, px.Length);
                bmp.UnlockBits(data);
                for (int y = 0; y < bmp.Height; y++)
                    for (int x = 0; x < bmp.Width; x++)
                    {
                        int c = px[y * bmp.Width + x];
                        if (((c >> 16) & 255) > 235 && ((c >> 8) & 255) > 235 && (c & 255) > 235) continue;
                        l = Math.Min(l, x); r = Math.Max(r, x); t = Math.Min(t, y); b = Math.Max(b, y);
                    }
            }
            return r < 0 ? new double[] { double.NaN, double.NaN } : new[] { (l + r + 1) / 2.0 / scale, (t + b + 1) / 2.0 / scale };
        }

        // ------------------------------------------------------------ the whole 3-D pose, measured

        /// <summary>
        /// What a flat picture cannot show: which way an object faces in depth. Turned 30° to the left or to the right, a
        /// face looks the same in a parallel projection, so the coloured quarters alone would pass even if every X and Y
        /// turn went the wrong way. A thickness with sides of their own colour settles it: the sides show on the side the
        /// object's back points to. From the quarters (the object's own x and y axes as drawn) and where the sides show, the
        /// whole orientation is rebuilt before and after each click, and the change must be a turn about the object's own
        /// axis by the step, the way the button says. Nothing here rests on PowerPoint's angles or on the add-in's sums: the
        /// turns expected are written out from what the buttons promise, and the poses are what PowerPoint draws.
        /// </summary>
        private static void MeasuredPoses(PowerPoint.Slide slide)
        {
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            PowerPoint.Shape s = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, sw / 2 - 100, sh / 2 - 50, 200, 100);
            s.Fill.UserPicture(Path.Combine(dir, "quad.png"));
            s.Line.Visible = F;
            s.ThreeD.Depth = 60;
            s.ThreeD.ExtrusionColorType = Office.MsoExtrusionColorType.msoExtrusionColorCustom;
            s.ThreeD.ExtrusionColor.RGB = 0xFF00FF;                                 // magenta sides
            s.ThreeD.PresetLighting = Office.MsoLightRigType.msoLightRigFlat;       // even colours, no highlights
            s.ThreeD.PresetMaterial = Office.MsoPresetMaterial.msoMaterialFlat;
            PowerPoint.ShapeRange one = slide.Shapes.Range(new object[] { s.Name });

            // the six buttons from straight on: the sides show opposite the way the face turns
            string[] names = { "X right (+)", "X left (-)", "Y down (+)", "Y up (-)" };
            SpinAxis[] axes = { SpinAxis.X, SpinAxis.X, SpinAxis.Y, SpinAxis.Y };
            int[] signs = { 1, -1, 1, -1 };
            // where the sides must show, from the face's centre: x, y on the slide (y down)
            double[][] sideAt = { new double[] { -1, 0 }, new double[] { 1, 0 }, new double[] { 0, -1 }, new double[] { 0, 1 } };
            var seen = new System.Text.StringBuilder();
            bool sidesRight = true;
            for (int k = 0; k < 4; k++)
            {
                s.ThreeD.RotationX = 0; s.ThreeD.RotationY = 0; s.ThreeD.RotationZ = 0;
                new ThreeDSelection(one).Spin(axes[k], signs[k] * 30, null);
                double[] m = Measure(slide);
                double dot = m[6] * sideAt[k][0] + m[7] * sideAt[k][1];
                double len = Math.Sqrt(m[6] * m[6] + m[7] * m[7]);
                if (!(m[8] > 200 && dot > 0.9 * len)) sidesRight = false;
                seen.AppendFormat("{0}: sides at {1:0},{2:0}; ", names[k], m[6], m[7]);
            }
            Check("from straight on: X+ turns the face right (its sides show on the left), X- left, Y+ down, Y- up", sidesRight, seen.ToString());

            // turns from turned poses, each way, rebuilt in full from what is drawn
            var starts = new[] { new double[] { 0, 0, 0 }, new double[] { 25, 15, 0 }, new double[] { -30, 20, 40 }, new double[] { 40, -25, -60 },
                                 new double[] { -15, -35, 120 }, new double[] { 35, 30, -150 } };
            double worst = 0, worstExcess = double.MinValue;
            string where = "", whereExcess = "";
            int clicks = 0, unmeasured = 0;
            foreach (double[] start in starts)
                foreach (SpinAxis axis in new[] { SpinAxis.X, SpinAxis.Y, SpinAxis.Z })
                    foreach (int sign in new[] { 1, -1 })
                    {
                        s.ThreeD.RotationX = (float)start[0]; s.ThreeD.RotationY = (float)start[1]; s.ThreeD.RotationZ = (float)start[2];
                        double[,] before = Rebuild(Measure(slide));
                        new ThreeDSelection(one).Spin(axis, sign * 30, null);
                        double[,] after = Rebuild(Measure(slide));
                        if (before == null || after == null) { unmeasured++; continue; }
                        double[,] want = ThreeDMath.Multiply(before, Promised(axis, sign * 30));
                        double e = AngleBetween(want, after);
                        clicks++;
                        // how far the measuring itself is off, against the poses PowerPoint's angles give: a right turn adds nothing
                        // to that (turning both by the same turn keeps their distance), so it is off by at most the two together
                        double mb = AngleBetween(before, ThreeDMath.Matrix(start[0], start[1], start[2]));
                        double ma = AngleBetween(after, ThreeDMath.Matrix(s.ThreeD.RotationX, s.ThreeD.RotationY, s.ThreeD.RotationZ));
                        if (e - mb - ma > worstExcess)
                        {
                            worstExcess = e - mb - ma;
                            whereExcess = string.Format("{0} {1}30° from {2}: {3:0.0}° off, measuring {4:0.0}° + {5:0.0}°", axis, sign > 0 ? "+" : "-", string.Join(",", start), e, mb, ma);
                        }
                        if (e > worst)
                        {
                            worst = e;
                            where = string.Format("{0} {1}30° from {2}", axis, sign > 0 ? "+" : "-", string.Join(",", start));
                        }
                    }
            // a turn the wrong way in depth would be 60° off (+30° drawn where -30° was promised), about the wrong axis tens of
            // degrees; measuring is good to under a degree, up to about 6° for a face nearly square to the viewer (its depth
            // parts come from 1 - (drawn length)², which magnifies the measuring error there)
            Check("measured in 3-D: every click is a turn about the object's own axis, by the step, the way its button says",
                worst < 8 && clicks >= 30, string.Format("worst {0:0.#}° off ({1}); {2} clicks measured, {3} too edge on", worst, where, clicks, unmeasured));
            Check("  and no click is off by more than measuring the two poses is", worstExcess < 0.5, whereExcess);
            s.Delete();
        }

        /// <summary>
        /// The turn each button promises, in the object's own axes (x right, y down, z into the object, away from its face):
        /// X turns about its own vertical axis, + turning the face to its right; Y about its own horizontal axis, + turning
        /// the face down; Z round in its own plane, + clockwise as you look at the face.
        /// </summary>
        private static double[,] Promised(SpinAxis axis, double degrees)
        {
            double t = degrees * Math.PI / 180, c = Math.Cos(t), sn = Math.Sin(t);
            switch (axis)
            {
                // the face's normal (0, 0, -1) to (sin t, 0, -cos t): towards +x, its right
                case SpinAxis.X: return new[,] { { c, 0, -sn }, { 0, 1, 0 }, { sn, 0, c } };
                // the face's normal to (0, sin t, -cos t): towards +y, down
                case SpinAxis.Y: return new[,] { { 1, 0, 0 }, { 0, c, -sn }, { 0, sn, c } };
                // the own x axis (1, 0, 0) to (cos t, sin t, 0): towards +y, clockwise on a slide whose y points down
                default: return new[,] { { c, -sn, 0 }, { sn, c, 0 }, { 0, 0, 1 } };
            }
        }

        /// <summary>
        /// What the slide shows of the object: {own x axis as drawn (x, y), own y axis as drawn (x, y), pixels of the face,
        /// 0, where its sides show from the face's centre (x, y, in slide points), pixels of the sides}.
        /// </summary>
        private static double[] Measure(PowerPoint.Slide slide)
        {
            const int scale = 2;
            float sw = slide.Parent.PageSetup.SlideWidth, sh = slide.Parent.PageSetup.SlideHeight;
            string png = Path.Combine(dir, "pose.png");
            slide.Export(png, "PNG", (int)(sw * scale), (int)(sh * scale));
            var sum = new double[5, 3];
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
                        // red, green, blue, yellow quarters; magenta sides
                        int k = h < 25 || h > 335 ? 0 : h < 85 ? 3 : h < 170 ? 1 : h > 200 && h < 270 ? 2 : h >= 285 && h <= 320 ? 4 : -1;
                        if (k < 0) continue;
                        sum[k, 0] += x; sum[k, 1] += y; sum[k, 2]++;
                    }
            }
            Func<int, int, double> at = (k, i) => sum[k, 2] > 0 ? sum[k, i] / sum[k, 2] / scale : double.NaN;
            double cx = (at(0, 0) + at(1, 0) + at(2, 0) + at(3, 0)) / 4, cy = (at(0, 1) + at(1, 1) + at(2, 1) + at(3, 1)) / 4;
            double face = Math.Min(Math.Min(sum[0, 2], sum[1, 2]), Math.Min(sum[2, 2], sum[3, 2]));
            return new[] { (at(1, 0) - at(0, 0)) / 100, (at(1, 1) - at(0, 1)) / 100, (at(2, 0) - at(0, 0)) / 50, (at(2, 1) - at(0, 1)) / 50, face, 0,
                           sum[4, 2] > 0 ? at(4, 0) - cx : 0, sum[4, 2] > 0 ? at(4, 1) - cy : 0, sum[4, 2] };
        }

        /// <summary>
        /// The whole orientation from what is drawn: columns the object's own x, y and z axes in slide axes (x right, y down,
        /// z into the slide). The drawn x and y parts are measured; their depth parts follow from each axis being one long
        /// and the two being square to each other, but for one sign for both, which the side the sides show on settles (they
        /// show where the object's z axis, its back, points). Null when the face is too edge on to measure.
        /// </summary>
        private static double[,] Rebuild(double[] m)
        {
            if (m[4] < 1500 || double.IsNaN(m[0]) || double.IsNaN(m[3])) return null;
            double r00 = m[0], r10 = m[1], r01 = m[2], r11 = m[3];
            double a = Math.Sqrt(Math.Max(0, 1 - r00 * r00 - r10 * r10)), b = Math.Sqrt(Math.Max(0, 1 - r01 * r01 - r11 * r11));
            // of the four signs the depth parts can have: those whose back points where the sides show, and of them the one
            // whose x and y axes are most nearly square (x . y = 0); a depth part near 0 makes that sign a guess, which is
            // why the product of the two is not used on its own
            double[,] best = null;
            double bestScore = double.MaxValue;
            foreach (int s1 in new[] { 1, -1 })
                foreach (int s2 in new[] { 1, -1 })
                {
                    double r20 = s1 * a, r21 = s2 * b;
                    double square = Math.Abs(r00 * r01 + r10 * r11 + r20 * r21);
                    // z = x × y on the slide: where the back points
                    double zx = r10 * r21 - r20 * r11, zy = r20 * r01 - r00 * r21;
                    bool agrees = m[8] < 200 || zx * m[6] + zy * m[7] >= 0;
                    double score = square + (agrees ? 0 : 10);
                    if (score < bestScore) { bestScore = score; best = WithZ(r00, r10, r20, r01, r11, r21); }
                }
            return best;
        }

        private static double[,] WithZ(double r00, double r10, double r20, double r01, double r11, double r21)
        {
            // made exactly square and one long (what is measured is a little off): x as it is, y square to it, z = x × y,
            // which points into the slide when x points right and y down
            double n = Math.Sqrt(r00 * r00 + r10 * r10 + r20 * r20);
            r00 /= n; r10 /= n; r20 /= n;
            double d = r00 * r01 + r10 * r11 + r20 * r21;
            r01 -= d * r00; r11 -= d * r10; r21 -= d * r20;
            n = Math.Sqrt(r01 * r01 + r11 * r11 + r21 * r21);
            r01 /= n; r11 /= n; r21 /= n;
            return new[,]
            {
                { r00, r01, r10 * r21 - r20 * r11 },
                { r10, r11, r20 * r01 - r00 * r21 },
                { r20, r21, r00 * r11 - r10 * r01 },
            };
        }

        /// <summary>How far apart two orientations are: the angle of the turn from one to the other, in degrees.</summary>
        private static double AngleBetween(double[,] a, double[,] b)
        {
            // trace of a · bᵀ = 1 + 2 cos(angle)
            double tr = 0;
            for (int i = 0; i < 3; i++) for (int k = 0; k < 3; k++) tr += a[i, k] * b[i, k];
            return Math.Acos(Math.Max(-1, Math.Min(1, (tr - 1) / 2))) * 180 / Math.PI;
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

            // the top and bottom the Height and Thickness windows show (c: depth 5 and a bevel of 4, at -31; a: depth 10, at -40)
            double[] faces = new ThreeDSelection(R(new[] { c })).FirstFaces(SizeEntry.None, SizeEntry.None, false);
            Check("faces: the top is the height, the bottom the depth and the bevel below it", Near(faces[0], -31) && Near(faces[1], -40), faces[0] + " / " + faces[1]);
            faces = new ThreeDSelection(R(new[] { c, a })).FirstFaces(SizeEntry.Points(10), SizeEntry.None, false);
            Check("faces for a height typed: the first object's, at that height", Near(faces[0], 10) && Near(faces[1], 1), faces[0] + " / " + faces[1]);
            faces = new ThreeDSelection(R(new[] { a })).FirstFaces(SizeEntry.None, SizeEntry.Points(30), false);
            Check("faces for a thickness typed: the top stays, the bottom goes down", Near(faces[0], -40) && Near(faces[1], -70), faces[0] + " / " + faces[1]);
            faces = new ThreeDSelection(R(new[] { a })).FirstFaces(SizeEntry.None, SizeEntry.Points(30), true);
            Check("faces for a thickness typed, bottom kept: the top rises", Near(faces[0], -20) && Near(faces[1], -50), faces[0] + " / " + faces[1]);
            faces = new ThreeDSelection(R(new[] { a })).FirstFaces(SizeEntry.None, SizeEntry.Factor(0.5), false);
            Check("faces for 50%: half the depth below the same top", Near(faces[0], -40) && Near(faces[1], -45), faces[0] + " / " + faces[1]);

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
