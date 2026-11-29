using System;
using System.Collections.Generic;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// The rounded rectangles of one ribbon command and their physical dimensions, so that one
    /// radius in points can be given to rectangles of different sizes.
    ///
    /// Only rounded rectangles count while there are any in the selection: plain rectangles that
    /// happen to be selected with them (backgrounds, thin dividers) are left as they are and do not
    /// limit the radius. A selection of plain rectangles only is what the user wants rounded, so
    /// setting a radius turns them into rounded rectangles.
    /// </summary>
    internal sealed class CornerSelection
    {
        private sealed class Corner
        {
            public PowerPoint.Shape Shape;
            public bool Plain;              // a plain rectangle, to become a rounded one
            public float ShortSide;
            public float Value;

            // Office can store a handle outside the preset's range; the rendered corner is clamped.
            public float VisibleAdjustment { get { return Plain ? 0f : Math.Max(0f, Math.Min(0.5f, Value)); } }
        }

        private readonly List<Corner> _corners = new List<Corner>();

        /// <summary>The rectangles the radius goes to.</summary>
        public int Count { get { return _corners.Count; } }

        /// <summary>True when the selection had no rounded rectangles and its plain rectangles are the ones to round.</summary>
        public bool PlainOnly { get; private set; }

        /// <summary>The radius of the first selected rounded rectangle, in points (0 for plain rectangles).</summary>
        public float FirstRadius { get { return Count == 0 ? 0f : _corners[0].ShortSide * _corners[0].VisibleAdjustment; } }

        /// <summary>Half the shortest side among the rectangles: the largest radius all of them can take.</summary>
        public float MaximumRadius { get; private set; }

        /// <param name="roundPlain">Whether plain rectangles may be rounded when no rounded rectangle is selected (not when matching).</param>
        public CornerSelection(PowerPoint.ShapeRange range, bool roundPlain = true)
        {
            var plain = new List<Corner>();
            foreach (PowerPoint.Shape shape in StyleTools.Leaves(range))
            {
                if (shape.Type != Office.MsoShapeType.msoAutoShape) continue;
                Office.MsoAutoShapeType kind = shape.AutoShapeType;
                if (kind != Office.MsoAutoShapeType.msoShapeRoundedRectangle && kind != Office.MsoAutoShapeType.msoShapeRectangle) continue;

                // The roundRect preset defines the handle as a fraction of its shorter, unrotated side.
                float shortSide = Math.Min(shape.Width, shape.Height);
                if (shortSide <= 0f) continue;
                if (kind == Office.MsoAutoShapeType.msoShapeRectangle)
                    plain.Add(new Corner { Shape = shape, Plain = true, ShortSide = shortSide });
                else
                    _corners.Add(new Corner { Shape = shape, ShortSide = shortSide, Value = shape.Adjustments[1] });
            }
            if (_corners.Count == 0 && roundPlain)
            {
                _corners.AddRange(plain);
                PlainOnly = plain.Count > 0;
            }
            foreach (Corner corner in _corners)
                MaximumRadius = corner == _corners[0] ? corner.ShortSide / 2f : Math.Min(MaximumRadius, corner.ShortSide / 2f);
        }

        /// <summary>Set a common radius in points and return the radius that fits every selected rectangle.</summary>
        public float Apply(float requestedRadius, Action startUndo)
        {
            if (requestedRadius < 0f || float.IsNaN(requestedRadius) || float.IsInfinity(requestedRadius))
                throw new ArgumentOutOfRangeException("requestedRadius");

            float appliedRadius = Math.Min(requestedRadius, MaximumRadius);
            var changed = new List<Corner>();
            try
            {
                foreach (Corner corner in _corners)
                {
                    float adjustment = appliedRadius / corner.ShortSide;
                    if (corner.Plain && appliedRadius == 0f) continue;      // square corners already
                    // Allow for DrawingML's 1/100000 precision, but make both endpoints exact.
                    float difference = Math.Abs(adjustment - corner.VisibleAdjustment);
                    if (!corner.Plain && (difference == 0f || (adjustment > 0f && adjustment < 0.5f && difference < 0.000005f))) continue;
                    if (changed.Count == 0 && startUndo != null) startUndo();
                    changed.Add(corner);
                    if (corner.Plain) corner.Shape.AutoShapeType = Office.MsoAutoShapeType.msoShapeRoundedRectangle;
                    corner.Shape.Adjustments[1] = adjustment;
                }
            }
            catch
            {
                foreach (Corner corner in changed)
                {
                    try
                    {
                        if (corner.Plain) corner.Shape.AutoShapeType = Office.MsoAutoShapeType.msoShapeRectangle;
                        else corner.Shape.Adjustments[1] = corner.Value;
                    }
                    catch { }   // Try all remaining shapes and preserve the original PowerPoint error.
                }
                throw;
            }
            foreach (Corner corner in changed)
            {
                corner.Plain = false;
                corner.Value = appliedRadius / corner.ShortSide;
            }
            return appliedRadius;
        }

        public static bool TryParseRadius(string text, out float points)
        {
            return StyleTools.TryParsePoints(text, 0f, float.MaxValue, out points);
        }
    }
}
