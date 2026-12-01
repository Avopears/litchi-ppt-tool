using System;
using System.Collections.Generic;
using System.Globalization;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// The three turning buttons. Each turns the object about one of its own axes, in the direction
    /// PowerPoint's field of the same name turns an object that faces the slide straight on:
    /// X about its vertical axis (left / right), Y about its horizontal axis (up / down), Z about the
    /// axis out of its face (round, in its own plane).
    /// </summary>
    internal enum SpinAxis { X, Y, Z }

    /// <summary>
    /// PowerPoint's 3-D rotation (RotationX / Y / Z) as a rotation matrix, measured from what PowerPoint
    /// draws for many angles. In a frame with x to the right, y down and z into the slide, a point of
    /// the object goes to M · p with M = Rz(Z) · Rx(Y) · Ry(−X): X is applied first, in the object's
    /// own frame, Y then about the slide's horizontal axis and Z last about the axis into the slide.
    /// So only X turns an object about an axis of its own; once it is turned, Y and Z turn it about
    /// the slide's axes, which is why the built-in fields are hard to use. The 2-D rotation is applied
    /// after all three, in the slide's plane, and flips before them, in the object's own plane.
    /// </summary>
    internal static class ThreeDMath
    {
        public static double[,] Matrix(double x, double y, double z)
        {
            return Multiply(Multiply(Rz(Rad(z)), Rx(Rad(y))), Ry(Rad(-x)));
        }

        /// <summary>The turn about one of the object's own axes, in the frame of the object.</summary>
        public static double[,] Turn(SpinAxis axis, double degrees)
        {
            switch (axis)
            {
                case SpinAxis.X: return Ry(Rad(-degrees));
                case SpinAxis.Y: return Rx(Rad(degrees));
                default: return Rz(Rad(degrees));
            }
        }

        /// <summary>
        /// The angles {X, Y, Z} after turning an object with <paramref name="angles"/> by
        /// <paramref name="degrees"/> about its own <paramref name="axis"/>. Of the two sets of angles
        /// that give the same orientation, the one nearer the old angles is chosen, so that the numbers
        /// in PowerPoint's own pane change no more than they must.
        /// </summary>
        public static double[] Spin(double[] angles, SpinAxis axis, double degrees)
        {
            double[,] m = Multiply(Matrix(angles[0], angles[1], angles[2]), Turn(axis, degrees));
            return Angles(m, angles);
        }

        /// <summary>The angles {X, Y, Z} of a rotation matrix, each in (−180, 180], nearest to <paramref name="near"/>.</summary>
        public static double[] Angles(double[,] m, double[] near)
        {
            // M = Rz(c) Rx(b) Ry(t), t = −X:  m21 = sin b,  m01 = −sin c cos b,  m11 = cos c cos b,
            //                                  m20 = −cos b sin t,  m22 = cos b cos t
            double sb = Math.Max(-1, Math.Min(1, m[2, 1]));
            double b = Math.Asin(sb), t, c;
            if (Math.Sqrt(m[0, 1] * m[0, 1] + m[1, 1] * m[1, 1]) > 1e-7)
            {
                c = Math.Atan2(-m[0, 1], m[1, 1]);
                t = Math.Atan2(-m[2, 0], m[2, 2]);
            }
            else
            {
                // Y at ±90°: only X ∓ Z is fixed. Keep X and put the rest into Z.
                t = -Rad(near[0]);
                double sum = Math.Atan2(m[1, 0], m[0, 0]);      // c + t when sin b = 1, c − t when sin b = −1
                c = sb > 0 ? sum - t : sum + t;
            }
            var one = new[] { Wrap(Deg(-t)), Wrap(Deg(b)), Wrap(Deg(c)) };
            var other = new[] { Wrap(Deg(-t) + 180), Wrap(180 - Deg(b)), Wrap(Deg(c) + 180) };
            return Distance(other, near) < Distance(one, near) - 1e-9 ? other : one;
        }

        /// <summary>
        /// How far to move an object's frame on the slide, {x, y} in points, so that the middle of its solid stays where it
        /// is drawn when its angles go from <paramref name="from"/> to <paramref name="to"/>. PowerPoint turns an object about
        /// the point it stands on (the middle of its frame, at height 0), so a cube standing on the slide, which is all behind
        /// its face, swings round its face instead of turning in place. Its middle is <paramref name="middle"/> points up the
        /// object's own normal from that point: in the object's frame (z away from the face) at (0, 0, −middle), turned by M
        /// to M · (0, 0, −middle) from the point, and drawn there by the object's camera (<paramref name="lens"/>) and its 2-D
        /// rotation (<paramref name="rotation"/>, clockwise). The frame moves by as much as that middle would.
        /// A turn about the object's own normal (Z) leaves the middle where it is, and so does an object as thick in front of
        /// the ground as behind it.
        /// </summary>
        public static double[] Shift(double[] from, double[] to, double middle, double rotation, CameraLens lens)
        {
            double[] p = Drawn(Matrix(from[0], from[1], from[2]), middle, rotation, lens), q = Drawn(Matrix(to[0], to[1], to[2]), middle, rotation, lens);
            return new[] { p[0] - q[0], p[1] - q[1] };
        }

        /// <summary>
        /// Where a point of an object turned by <paramref name="m"/>, <paramref name="middle"/> points up its own normal from the
        /// point it turns about, is drawn on the slide: {x, y} from that point.
        /// </summary>
        public static double[] Drawn(double[,] m, double middle, double rotation, CameraLens lens)
        {
            double x = -middle * m[0, 2], y = -middle * m[1, 2], z = -middle * m[2, 2], up = -z;
            double k = lens.Distance > 0 && lens.Distance + z > 1 ? lens.Distance / (lens.Distance + z) : 1;
            double sx = x * k + lens.SkewX * up, sy = y * k + lens.SkewY * up;
            double r = Rad(rotation), c = Math.Cos(r), s = Math.Sin(r);
            return new[] { sx * c - sy * s, sx * s + sy * c };
        }

        /// <summary>How much an object's face turns towards the viewer: 1 straight on, 0 edge on, −1 from behind.</summary>
        public static double Facing(double x, double y)
        {
            return Math.Cos(Rad(x)) * Math.Cos(Rad(y));
        }

        /// <summary>An angle in (−180, 180], as PowerPoint reads them back.</summary>
        public static double Wrap(double degrees)
        {
            double d = degrees % 360;
            if (d <= -180) d += 360;
            else if (d > 180) d -= 360;
            return d;
        }

        private static double Distance(double[] a, double[] b)
        {
            double s = 0;
            for (int i = 0; i < 3; i++) s += Math.Abs(Wrap(a[i] - b[i]));
            return s;
        }

        public static double[,] Multiply(double[,] a, double[,] b)
        {
            var m = new double[3, 3];
            for (int i = 0; i < 3; i++)
                for (int j = 0; j < 3; j++)
                    m[i, j] = a[i, 0] * b[0, j] + a[i, 1] * b[1, j] + a[i, 2] * b[2, j];
            return m;
        }

        private static double Rad(double d) { return d * Math.PI / 180; }
        private static double Deg(double r) { return r * 180 / Math.PI; }

        private static double[,] Rx(double a)
        {
            double c = Math.Cos(a), s = Math.Sin(a);
            return new[,] { { 1, 0, 0 }, { 0, c, -s }, { 0, s, c } };
        }

        private static double[,] Ry(double a)
        {
            double c = Math.Cos(a), s = Math.Sin(a);
            return new[,] { { c, 0, s }, { 0, 1, 0 }, { -s, 0, c } };
        }

        private static double[,] Rz(double a)
        {
            double c = Math.Cos(a), s = Math.Sin(a);
            return new[,] { { c, -s, 0 }, { s, c, 0 }, { 0, 0, 1 } };
        }
    }

    /// <summary>
    /// How an object's camera draws a point of it that is off the slide's plane, measured for every preset camera with a
    /// square at heights of −200, 0 and 200 pt and then turned (points are measured from where the object turns about, the
    /// middle of its frame; "up" is towards the viewer). Parallel cameras (orthographic, all the isometric and off-axis
    /// ones) draw a point where it is. The others:
    /// - perspective: a point z points behind is drawn at d / (d + z) of its distance from the middle, d = 454 / tan(f / 2)
    ///   for a field of view f (1096 pt for the usual 45°), whatever the size of the object or of the slide;
    /// - oblique: a point 1 pt up is drawn 0.3 pt off towards the side opposite the camera's (TopLeft: down and to the
    ///   right), on the shape, so that this turns with the shape's 2-D rotation.
    /// The legacy cameras (PowerPoint 2003's 3-D styles) turn objects by rules of their own (a legacy perspective one leaves
    /// out the Z angle, the side ones look past the shape's box, a 2-D rotation goes in differently): they are taken for
    /// parallel ones, which is exact for Legacy Oblique Front on a shape not turned on the slide, and near for the rest.
    /// </summary>
    internal struct CameraLens
    {
        public double Distance;
        public double SkewX, SkewY;

        public static readonly CameraLens Parallel = new CameraLens();

        private const double PerspectiveReach = 454, ObliqueSkew = 0.3;
        private static readonly string[] Sides = { "TopLeft", "TopRight", "BottomLeft", "BottomRight", "Top", "Bottom", "Left", "Right" };
        private static readonly int[] SideX = { -1, 1, -1, 1, 0, 0, -1, 1 }, SideY = { -1, -1, 1, 1, -1, 1, 0, 0 };

        /// <summary>The lens of a camera with a field of view of <paramref name="fieldOfView"/>°.</summary>
        public static CameraLens Of(Office.MsoPresetCamera camera, double fieldOfView)
        {
            string name = camera.ToString();
            var lens = new CameraLens();
            if (name.StartsWith("msoCameraPerspective", StringComparison.Ordinal))
            {
                if (fieldOfView >= 1 && fieldOfView <= 179) lens.Distance = PerspectiveReach / Math.Tan(fieldOfView * Math.PI / 360);
            }
            else if (name.StartsWith("msoCameraOblique", StringComparison.Ordinal))
            {
                // the side the camera looks from, from the end of its name: -1 left / top, +1 right / bottom
                for (int i = 0; i < Sides.Length; i++)
                {
                    if (!name.EndsWith(Sides[i], StringComparison.Ordinal)) continue;
                    double len = Math.Sqrt(SideX[i] * SideX[i] + SideY[i] * SideY[i]);
                    lens.SkewX = -ObliqueSkew * SideX[i] / len;
                    lens.SkewY = -ObliqueSkew * SideY[i] / len;
                    break;
                }
            }
            return lens;
        }
    }

    /// <summary>
    /// The objects of a 3-D command: the selected shapes, with every group replaced by the shapes in
    /// it (PowerPoint's 3-D settings belong to those; a group passes them on to each of its shapes).
    ///
    /// What PowerPoint does, measured: "distance from ground" (ThreeDFormat.Z, here the height) moves
    /// an object's face towards the viewer along the axis out of the face, so it turns with the
    /// object; the object turns about the point it stands on (its centre on the slide, at height 0).
    /// The depth, and the bevels on top of it, go backwards from the face: an object takes up the
    /// heights from Height − Depth − bevels (its bottom) to Height (its top). A shape that has never
    /// had a depth or height reads a depth of 36 that is not drawn (and a height of int.MinValue).
    /// PowerPoint draws shapes one after the other in their stacking order, not by how near they are,
    /// so a stack looks right only when the higher objects are also further forward in that order.
    ///
    /// Heights and depths are worked out from the values the objects had at first, so a window that
    /// previews them while the user types never drifts, and can put everything back.
    /// </summary>
    internal sealed class ThreeDSelection
    {
        /// <summary>What PowerPoint takes, in points: ±40 inches of height, 133⅓ inches of depth.</summary>
        public const double MaxHeight = 2880, MaxDepth = 9600;

        private sealed class Item
        {
            public PowerPoint.Shape Shape;
            public int Index;                       // in the order of the selection
            public double Height, Depth, Bevel;     // as they were
            public double X, Y, Z;                  // the rotation as it was
            public int Container;                   // 0: on the slide; else the id of the group it is in
            public int Position;                    // in the stacking order, as it was
            public bool Flat = true;                // faces the viewer straight on, with the usual camera
            public double NewHeight, NewDepth;      // what the last command gave it
        }

        private readonly List<Item> _items = new List<Item>();
        private bool _changed, _reordered;
        private readonly PowerPoint.ShapeRange _range;          // as selected: groups as groups (for turning)

        public ThreeDSelection(PowerPoint.ShapeRange range)
        {
            _range = range;
            int index = 0;
            foreach (PowerPoint.Shape s in StyleTools.Leaves(range))
            {
                var item = new Item { Shape = s, Index = index++ };
                double[] solid = Solid(s);
                item.Height = solid[0];
                item.Depth = solid[1];
                item.Bevel = solid[2];
                try
                {
                    PowerPoint.ThreeDFormat t = s.ThreeD;
                    if (t.Visible == Office.MsoTriState.msoTrue)
                    {
                        item.X = t.RotationX; item.Y = t.RotationY; item.Z = t.RotationZ;
                        // oblique and perspective cameras show heights and depths even straight on
                        Office.MsoPresetCamera camera = t.PresetCamera;
                        item.Flat = Math.Abs(ThreeDMath.Facing(item.X, item.Y)) > 0.9999
                            && (camera == Office.MsoPresetCamera.msoCameraOrthographicFront || camera == Office.MsoPresetCamera.msoPresetCameraMixed);
                    }
                }
                catch { }
                try { item.Container = s.ParentGroup.Id; } catch { item.Container = 0; }
                try { item.Position = s.ZOrderPosition; } catch { }
                item.NewHeight = item.Height;
                item.NewDepth = item.Depth;
                _items.Add(item);
            }
        }

        /// <summary>
        /// {height, depth, bevels} of a shape, in points: its top, how far its solid goes back from there, and the bevels'
        /// depths on top of that. A shape that never had a height or a depth reads int.MinValue for its height (and a depth
        /// of 36 that is not drawn): 0, 0.
        /// </summary>
        private static double[] Solid(PowerPoint.Shape s)
        {
            var solid = new double[3];
            try
            {
                PowerPoint.ThreeDFormat t = s.ThreeD;
                float z = t.Z;
                bool own = z > -1e9f;
                solid[0] = own ? z : 0;
                solid[1] = own ? t.Depth : 0;
                if (t.BevelTopType != Office.MsoBevelType.msoBevelNone && t.BevelTopType != Office.MsoBevelType.msoBevelTypeMixed) solid[2] += Math.Max(0, t.BevelTopDepth);
                if (t.BevelBottomType != Office.MsoBevelType.msoBevelNone && t.BevelBottomType != Office.MsoBevelType.msoBevelTypeMixed) solid[2] += Math.Max(0, t.BevelBottomDepth);
            }
            catch { }
            return solid;
        }

        public int Count { get { return _items.Count; } }

        /// <summary>Height and depth of the first object selected, as they were, in points.</summary>
        public double FirstHeight { get { return _items.Count == 0 ? 0 : _items[0].Height; } }
        public double FirstDepth { get { return _items.Count == 0 ? 0 : _items[0].Depth; } }

        /// <summary>
        /// Where the first object's top and bottom would be, in points from the ground, with a height and a
        /// depth as typed (not given: as they are), the depth kept or the bottom kept as SetDepth does:
        /// {top, bottom}. The top is the height; the depth and the bevels are below it.
        /// </summary>
        public double[] FirstFaces(SizeEntry height, SizeEntry depth, bool keepBottom)
        {
            if (_items.Count == 0) return new double[] { 0, 0 };
            Item i = _items[0];
            double d = depth.Given ? Math.Max(0, Math.Min(MaxDepth, depth.Percent ? i.Depth * depth.Value : depth.Value)) : i.Depth;
            double top = height.Given ? ClampHeight(height.Value) : keepBottom ? ClampHeight(i.Height + d - i.Depth) : i.Height;
            return new[] { top, top - d - i.Bevel };
        }

        /// <summary>The smallest and largest height (or depth) among the objects, as they were.</summary>
        public double[] HeightRange() { return Range(i => i.Height); }
        public double[] DepthRange() { return Range(i => i.Depth); }

        private double[] Range(Func<Item, double> of)
        {
            double lo = double.MaxValue, hi = double.MinValue;
            foreach (Item i in _items) { lo = Math.Min(lo, of(i)); hi = Math.Max(hi, of(i)); }
            return _items.Count == 0 ? new double[] { 0, 0 } : new[] { lo, hi };
        }

        /// <summary>
        /// Whether every object faces the slide straight on with PowerPoint's usual camera: then
        /// neither a height nor a depth can be seen, and the window says so.
        /// </summary>
        public bool AllFlat
        {
            get
            {
                foreach (Item i in _items) if (!i.Flat) return false;
                return true;
            }
        }

        /// <summary>{left, top, width, height} in slide points around all of the objects' frames.</summary>
        public double[] Extent()
        {
            if (_items.Count == 0) return null;
            double l = double.MaxValue, t = double.MaxValue, r = double.MinValue, b = double.MinValue;
            foreach (Item i in _items)
            {
                try
                {
                    PowerPoint.Shape s = i.Shape;
                    l = Math.Min(l, s.Left); t = Math.Min(t, s.Top);
                    r = Math.Max(r, s.Left + s.Width); b = Math.Max(b, s.Top + s.Height);
                }
                catch { }
            }
            return l > r ? null : new[] { l, t, r - l, b - t };
        }

        // ------------------------------------------------------------ turning

        /// <summary>
        /// Turns every object by <paramref name="degrees"/> about its own <paramref name="axis"/>, through the middle of the
        /// objects' thickness (CommonMiddle: one object's own middle; for several, the middle of them all, so that a stack
        /// selected layer by layer turns as one): PowerPoint turns an object about the point it stands on, so each turn also
        /// moves the object's frame on the slide by as much as that middle would have moved (ThreeDMath.Shift). A cube
        /// standing on the slide then turns in place instead of swinging round its face; its height and thickness are not
        /// touched. After Centre on Ground the middle is on the ground and no frame moves at all.
        /// A group turns as one piece, about its own axes and its own middle: PowerPoint gives a group its own 3-D scene, in
        /// which the shapes keep their thickness and heights, so a stack turns as a whole (measured: turned shape by shape,
        /// two halves of a plane came apart). Not when the shapes in it are turned each their own way, as the faces
        /// of a box: the group's turn would put every one of them at its angles; then each turns about its own axes.
        /// Returns how many objects could not be turned (PowerPoint gives tables no 3-D rotation).
        /// </summary>
        public int Spin(SpinAxis axis, double degrees, Action startUndo)
        {
            int skipped = 0;
            double middle = CommonMiddle();
            foreach (KeyValuePair<PowerPoint.Shape, double[]> unit in TurnUnits())
            {
                double[] a = ThreeDMath.Spin(unit.Value, axis, degrees);
                try
                {
                    PowerPoint.Shape s = unit.Key;
                    Begin(startUndo);
                    PowerPoint.ThreeDFormat t = s.ThreeD;
                    t.RotationX = (float)a[0];
                    t.RotationY = (float)a[1];
                    t.RotationZ = (float)a[2];
                    var now = new double[] { t.RotationX, t.RotationY, t.RotationZ };
                    if (Math.Abs(ThreeDMath.Wrap(now[0] - a[0])) > 0.01 || Math.Abs(ThreeDMath.Wrap(now[1] - a[1])) > 0.01
                        || Math.Abs(ThreeDMath.Wrap(now[2] - a[2])) > 0.01) { skipped++; continue; }
                    if (Math.Abs(middle) < 0.005) continue;
                    try
                    {
                        double[] by = ThreeDMath.Shift(unit.Value, now, middle, s.Rotation, Lens(s, t));
                        if (Math.Abs(by[0]) > 1e-4) s.Left += (float)by[0];
                        if (Math.Abs(by[1]) > 1e-4) s.Top += (float)by[1];
                    }
                    catch { }                       // turned all the same, about the point it stands on
                }
                catch { skipped++; }
            }
            // the shapes' own angles now (a group's are the group's)
            foreach (Item i in _items)
            {
                try
                {
                    PowerPoint.ThreeDFormat t = i.Shape.ThreeD;
                    if (t.Visible == Office.MsoTriState.msoTrue) { i.X = t.RotationX; i.Y = t.RotationY; i.Z = t.RotationZ; }
                }
                catch { }
            }
            return skipped;
        }

        /// <summary>How the camera of <paramref name="s"/> draws it; a parallel one when it cannot be read.</summary>
        private static CameraLens Lens(PowerPoint.Shape s, PowerPoint.ThreeDFormat t)
        {
            try
            {
                return CameraLens.Of(t.PresetCamera, t.FieldOfView);
            }
            catch { return CameraLens.Parallel; }
        }

        /// <summary>What a turn turns, with the angles it starts from: each shape selected, and each group as one piece unless its shapes are turned each their own way.</summary>
        private List<KeyValuePair<PowerPoint.Shape, double[]>> TurnUnits()
        {
            var units = new List<KeyValuePair<PowerPoint.Shape, double[]>>();
            int n = _range.Count;
            for (int k = 1; k <= n; k++)
            {
                PowerPoint.Shape s = _range[k];
                bool group = false;
                try { group = s.Type == Office.MsoShapeType.msoGroup; } catch { }
                if (!group) { units.Add(new KeyValuePair<PowerPoint.Shape, double[]>(s, Pose(s))); continue; }
                double[] whole = GroupPose(s);
                if (whole != null) { units.Add(new KeyValuePair<PowerPoint.Shape, double[]>(s, whole)); continue; }
                PowerPoint.GroupShapes items = s.GroupItems;
                for (int j = 1; j <= items.Count; j++) units.Add(new KeyValuePair<PowerPoint.Shape, double[]>(items[j], Pose(items[j])));
            }
            return units;
        }

        /// <summary>A shape's angles {X, Y, Z}; {0, 0, 0} when it has no 3-D rotation.</summary>
        private static double[] Pose(PowerPoint.Shape s)
        {
            try
            {
                PowerPoint.ThreeDFormat t = s.ThreeD;
                if (t.Visible == Office.MsoTriState.msoTrue) return new double[] { t.RotationX, t.RotationY, t.RotationZ };
            }
            catch { }
            return new double[3];
        }

        /// <summary>
        /// The angles a group turns from as one piece: its own, when it has a 3-D scene of its own; else those all of its
        /// shapes share (none, or turned alike shape by shape, as this add-in did before). Null when its shapes are turned
        /// each their own way.
        /// </summary>
        private static double[] GroupPose(PowerPoint.Shape g)
        {
            try
            {
                PowerPoint.ThreeDFormat t = g.ThreeD;
                if (t.Visible == Office.MsoTriState.msoTrue) return new double[] { t.RotationX, t.RotationY, t.RotationZ };
            }
            catch { }
            double[] first = null;
            double[,] firstM = null;
            PowerPoint.GroupShapes items = g.GroupItems;
            for (int j = 1; j <= items.Count; j++)
            {
                double[] p = Pose(items[j]);
                double[,] m = ThreeDMath.Matrix(p[0], p[1], p[2]);
                if (first == null) { first = p; firstM = m; continue; }
                for (int r = 0; r < 3; r++)
                    for (int c = 0; c < 3; c++)
                        if (Math.Abs(m[r, c] - firstM[r, c]) > 1e-4) return null;
            }
            return first ?? new double[3];
        }

        // ------------------------------------------------------------ heights

        /// <summary>The first object at <paramref name="height"/>, every other one moved by as much: their heights relative to each other stay.</summary>
        public void MoveTo(double height, Action startUndo)
        {
            if (_items.Count == 0) return;
            double by = height - _items[0].Height;
            foreach (Item i in _items) i.NewHeight = ClampHeight(i.Height + by);
            Apply(startUndo);
        }

        /// <summary>Every object at the height of the first one.</summary>
        public void SameHeight(Action startUndo)
        {
            if (_items.Count == 0) return;
            foreach (Item i in _items) i.NewHeight = _items[0].Height;
            Apply(startUndo);
        }

        /// <summary>
        /// How high the middle of the objects' thickness stands, as they were: halfway between the lowest bottom and the
        /// highest top. What a turn turns about, and what Centre on Ground puts on the ground.
        /// </summary>
        public double CommonMiddle()
        {
            if (_items.Count == 0) return 0;
            double bottom = double.MaxValue, top = double.MinValue;
            foreach (Item i in _items)
            {
                top = Math.Max(top, i.Height);
                bottom = Math.Min(bottom, i.Height - i.Depth - i.Bevel);
            }
            return (bottom + top) / 2;
        }

        /// <summary>
        /// Centre on Ground: every height goes down by as much (their heights relative to each other stay), so that the middle
        /// of the objects' thickness (CommonMiddle) is on the ground. PowerPoint turns an object about the point on the ground
        /// in the middle of its frame, so from then on a turn is about the object's own middle without its frame moving, as in
        /// ThreeD Tools' demonstrations, whose objects are built that way. Facing the slide with the usual camera nothing shows
        /// (the objects move straight towards you); an object already turned would move along its own normal, so its frame
        /// takes that back, once. Returns how far the heights went down (0: already there).
        /// </summary>
        public double CentreOnGround(Action startUndo)
        {
            double middle = CommonMiddle();
            if (Math.Abs(middle) < 0.005) return 0;
            foreach (KeyValuePair<PowerPoint.Shape, double[]> unit in TurnUnits())
            {
                try
                {
                    // the middle, now drawn this far from the point it turns about, is drawn on that point once it is on the ground
                    PowerPoint.Shape s = unit.Key;
                    double[] p = unit.Value;
                    double[] by = ThreeDMath.Drawn(ThreeDMath.Matrix(p[0], p[1], p[2]), middle, s.Rotation, Lens(s, s.ThreeD));
                    if (Math.Abs(by[0]) <= 1e-4 && Math.Abs(by[1]) <= 1e-4) continue;
                    Begin(startUndo);
                    if (Math.Abs(by[0]) > 1e-4) s.Left += (float)by[0];
                    if (Math.Abs(by[1]) > 1e-4) s.Top += (float)by[1];
                }
                catch { }                           // the heights still change
            }
            foreach (Item i in _items) i.NewHeight = ClampHeight(i.Height - middle);
            Apply(startUndo);
            return middle;
        }

        /// <summary>
        /// Stacks the objects: each one's bottom on the top of the one below, <paramref name="gap"/>
        /// points above it. They keep the order of their tops from the bottom up (objects with their
        /// tops at the same height, such as new ones at 0, go in the order they were selected), and
        /// the lowest one stays where it is. Then the higher ones are put in front of the lower ones,
        /// so that they cover them. The tops, because a thickness changed the usual way grows
        /// downwards from the top: stacking again after that keeps the order.
        /// </summary>
        public void Stack(double gap, Action startUndo)
        {
            var order = new List<Item>(_items);
            order.Sort((a, b) =>
            {
                double d = a.Height - b.Height;
                return Math.Abs(d) > 0.005 ? Math.Sign(d) : a.Index.CompareTo(b.Index);
            });
            double top = double.NaN;
            foreach (Item i in order)
            {
                i.NewHeight = double.IsNaN(top) ? i.Height : ClampHeight(top + gap + i.Depth + i.Bevel);
                top = i.NewHeight;
            }
            Apply(startUndo);
            ArrangeByHeight(startUndo);
        }

        // ------------------------------------------------------------ depth

        /// <summary>
        /// Gives every object the depth typed (a percentage scales each one's own). The face stays
        /// where it is and the object gets deeper behind it, as in PowerPoint, or with
        /// <paramref name="keepBottom"/> the bottom stays and the face rises.
        /// </summary>
        public void SetDepth(SizeEntry depth, bool keepBottom, Action startUndo)
        {
            foreach (Item i in _items)
            {
                i.NewDepth = depth.Given ? Math.Max(0, Math.Min(MaxDepth, depth.Percent ? i.Depth * depth.Value : depth.Value)) : i.Depth;
                i.NewHeight = keepBottom ? ClampHeight(i.Height + i.NewDepth - i.Depth) : i.Height;
            }
            Apply(startUndo);
        }

        // ------------------------------------------------------------ stacking order

        /// <summary>
        /// Puts the objects in the stacking order of how near they are: the nearest one in front.
        /// For objects that face the viewer, that is the highest one in front. They only change places
        /// among themselves (other shapes keep their places), and only with objects in the same group
        /// or on the slide alike. Returns whether anything moved.
        /// </summary>
        public bool ArrangeByHeight(Action startUndo)
        {
            return Arrange(i => (i.NewHeight - (i.NewDepth + i.Bevel) / 2) * ThreeDMath.Facing(i.X, i.Y), startUndo);
        }

        private bool Arrange(Func<Item, double> nearness, Action startUndo)
        {
            bool moved = false;
            var containers = new Dictionary<int, List<Item>>();
            foreach (Item i in _items)
            {
                List<Item> list;
                if (!containers.TryGetValue(i.Container, out list)) containers[i.Container] = list = new List<Item>();
                list.Add(i);
            }
            foreach (List<Item> list in containers.Values)
            {
                if (list.Count < 2) continue;
                var now = new Dictionary<Item, int>();
                foreach (Item i in list) now[i] = i.Shape.ZOrderPosition;
                var slots = new List<int>(now.Values);
                slots.Sort();
                var wanted = new List<Item>(list);
                wanted.Sort((a, b) =>
                {
                    double d = nearness(a) - nearness(b);
                    return Math.Abs(d) > 0.005 ? Math.Sign(d) : now[a].CompareTo(now[b]);
                });
                for (int k = 0; k < wanted.Count; k++)
                {
                    Item want = wanted[k];
                    int from = want.Shape.ZOrderPosition;
                    if (from == slots[k]) continue;
                    Item there = null;
                    foreach (Item i in list) if (i != want && i.Shape.ZOrderPosition == slots[k]) { there = i; break; }
                    if (there == null || from < slots[k]) return moved;     // not the order expected: leave the rest
                    if (!_changed && startUndo != null) startUndo();
                    _changed = _reordered = moved = true;
                    // swap the two, so that whatever is between them keeps its place
                    if (!Step(want.Shape, from, slots[k])) return moved;
                    if (!Step(there.Shape, slots[k] + 1, from)) return moved;
                }
            }
            return moved;
        }

        /// <summary>Moves a shape one place at a time from <paramref name="from"/> to <paramref name="to"/> in the stacking order.</summary>
        private static bool Step(PowerPoint.Shape s, int from, int to)
        {
            int at = from;
            while (at != to)
            {
                s.ZOrder(at > to ? Office.MsoZOrderCmd.msoSendBackward : Office.MsoZOrderCmd.msoBringForward);
                int next = s.ZOrderPosition;
                if (next != at + (at > to ? -1 : 1)) return false;
                at = next;
            }
            return true;
        }

        // ------------------------------------------------------------ writing, and putting back

        /// <summary>Whether an object has been changed (and so an undo step started).</summary>
        public bool Changed { get { return _changed; } }

        private void Begin(Action startUndo)
        {
            if (!_changed && startUndo != null) startUndo();
            _changed = true;
        }

        private void Apply(Action startUndo)
        {
            foreach (Item i in _items)
            {
                try
                {
                    PowerPoint.ThreeDFormat t = i.Shape.ThreeD;
                    float z = t.Z;
                    double height = z > -1e9f ? z : 0, depth = z > -1e9f ? t.Depth : 0;
                    if (Math.Abs(depth - i.NewDepth) > 0.004) { Begin(startUndo); t.Depth = (float)i.NewDepth; }
                    if (Math.Abs(height - i.NewHeight) > 0.004) { Begin(startUndo); t.Z = (float)i.NewHeight; }
                }
                catch { }                           // the others still change
            }
        }

        /// <summary>Whether every object has its height, depth and place in the stacking order as it was.</summary>
        public bool AsBefore()
        {
            foreach (Item i in _items)
            {
                try
                {
                    PowerPoint.ThreeDFormat t = i.Shape.ThreeD;
                    float z = t.Z;
                    double height = z > -1e9f ? z : 0, depth = z > -1e9f ? t.Depth : 0;
                    if (Math.Abs(height - i.Height) > 0.01 || Math.Abs(depth - i.Depth) > 0.01 || i.Shape.ZOrderPosition != i.Position) return false;
                }
                catch { return false; }
            }
            return true;
        }

        /// <summary>Every object back to its height, depth and place in the stacking order (those that are not already).</summary>
        public void Restore()
        {
            if (!_changed) return;
            foreach (Item i in _items) { i.NewHeight = i.Height; i.NewDepth = i.Depth; }
            Apply(null);
            if (_reordered) { try { Arrange(i => i.Position, null); } catch { } }
            _changed = _reordered = false;
        }

        private static double ClampHeight(double h)
        {
            return Math.Max(-MaxHeight, Math.Min(MaxHeight, h));
        }

        // ------------------------------------------------------------ typing a height or a depth

        /// <summary>
        /// A height, depth or gap as typed: points by default ("12", "12 磅" / "pt", as PowerPoint's
        /// 3-D pane shows them), "0.5 厘米" / "cm", "5 毫米" / "mm", "1 英寸" / "in", or, where
        /// <paramref name="percent"/> allows, "50%" of each object's own. An empty text is "not given".
        /// </summary>
        public static bool TryParse(string text, bool percent, double min, double max, out SizeEntry entry)
        {
            entry = SizeEntry.None;
            string t = (text ?? "").Trim().ToLowerInvariant().Replace(',', '.').Replace('％', '%').Replace('－', '-');
            if (t.Length == 0) return true;
            double unit = 1;
            bool isPercent = false;
            string[][] units =
            {
                new[] { "%" }, new[] { "厘米", "cm" }, new[] { "毫米", "mm" }, new[] { "磅", "pt" }, new[] { "英寸", "inch", "in", "\"" },
            };
            double[] factors = { 0, 72 / 2.54, 72 / 25.4, 1, 72 };
            for (int i = 0; i < units.Length; i++)
            {
                foreach (string u in units[i])
                {
                    if (!t.EndsWith(u, StringComparison.Ordinal)) continue;
                    t = t.Substring(0, t.Length - u.Length).Trim();
                    if (i == 0) isPercent = true; else unit = factors[i];
                    i = units.Length;
                    break;
                }
            }
            double v;
            if (!double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out v) || double.IsNaN(v) || double.IsInfinity(v)) return false;
            if (isPercent)
            {
                if (!percent || v < 0 || v > 100000) return false;
                entry = SizeEntry.Factor(v / 100);
                return true;
            }
            double points = v * unit;
            if (points < min - 1e-6 || points > max + 1e-6) return false;
            entry = SizeEntry.Points(Math.Max(min, Math.Min(max, points)));
            return true;
        }

        /// <summary>Points the way the windows show them: up to two decimals.</summary>
        public static string Pt(double points)
        {
            double r = Math.Round(points, 2);
            return (r == 0 ? 0 : r).ToString("0.##", CultureInfo.InvariantCulture);
        }
    }
}
