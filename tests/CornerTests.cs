using System;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class CornerTests
    {
        public static void Run(PowerPoint.Application app)
        {
            PowerPoint.Presentation pres = app.Presentations.Add(Office.MsoTriState.msoFalse);
            try
            {
                var shapes = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes;
                var rounded = Office.MsoAutoShapeType.msoShapeRoundedRectangle;
                var wide = shapes.AddShape(rounded, 10, 20, 180, 60);
                var tall = shapes.AddShape(rounded, 200, 30, 36, 140);
                var plain = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 260, 20, 4, 4);
                var outside = shapes.AddShape(rounded, 300, 40, 80, 60);
                wide.Adjustments[1] = 0.1f;
                tall.Adjustments[1] = 0.25f;
                float outsideBefore = outside.Adjustments[1];
                wide.Rotation = 35;
                wide.TextFrame.TextRange.Text = "Sample";
                wide.Line.Weight = 2.5f;
                float left = wide.Left, top = wide.Top;
                int fill = wide.Fill.ForeColor.RGB;
                // The small ordinary rectangle leads the selection. It must neither supply nor limit the radius.
                var mixed = shapes.Range(new[] { plain.Name, tall.Name, wide.Name });
                int entries = 0;
                Action undo = delegate { entries++; };
                var selection = new CornerSelection(mixed);
                float actual;
                Check("read reference and largest shared radius",
                    selection.Count == 2 && Near(selection.FirstRadius, 9) && Near(selection.MaximumRadius, 18));
                actual = selection.Apply(selection.FirstRadius, undo);
                Check("match first eligible shape in selection order",
                    Near(actual, 9) && Near(wide.Adjustments[1], 9.0 / 60) && Near(tall.Adjustments[1], 0.25) && entries == 1);

                entries = 0;
                actual = selection.Apply(12, undo);
                Check("one undo entry covers different dimensions",
                    Near(actual, 12) && Near(wide.Adjustments[1], 12.0 / 60)
                    && Near(tall.Adjustments[1], 12.0 / 36) && entries == 1);
                actual = selection.Apply(1000, undo);
                Check("larger request capped once for all rectangles",
                    Near(actual, 18) && Near(wide.Adjustments[1], 0.3) && Near(tall.Adjustments[1], 0.5));
                Check("preserve geometry, text, appearance and other shapes",
                    Near(wide.Width, 180) && Near(wide.Height, 60) && Near(wide.Left, left) && Near(wide.Top, top)
                    && Near(wide.Rotation, 35) && Near(wide.Line.Weight, 2.5) && wide.Fill.ForeColor.RGB == fill
                    && wide.TextFrame.TextRange.Text == "Sample" && plain.AutoShapeType == Office.MsoAutoShapeType.msoShapeRectangle
                    && outside.Adjustments[1] == outsideBefore);

                // PowerPoint can store a value beyond 0.5, but draws it at 0.5.
                tall.Adjustments[1] = 0.9f;
                selection = new CornerSelection(mixed);
                Check("read the visible radius for an out-of-range source",
                    Near(selection.FirstRadius, 18) && Near(selection.Apply(selection.FirstRadius, undo), 18));
                selection.Apply(0, undo);
                entries = 0;
                new CornerSelection(mixed).Apply(0, undo);
                Check("square corners and repeated application",
                    wide.Adjustments[1] == 0 && tall.Adjustments[1] == 0 && entries == 0);
                var unmatched = new CornerSelection(shapes.Range(new[] { plain.Name }), false);
                Check("matching ignores plain rectangles",
                    unmatched.Count == 0 && unmatched.Apply(3, undo) == 0 && entries == 0
                    && plain.AutoShapeType == Office.MsoAutoShapeType.msoShapeRectangle);

                // Values close to the endpoints should still reach a true square corner or semicircle.
                tall.Adjustments[1] = 0.00001f;
                selection = new CornerSelection(mixed);
                selection.Apply(0, undo);
                Check("near-zero handle reaches zero exactly", tall.Adjustments[1] == 0);
                tall.Adjustments[1] = 0.49999f;
                selection = new CornerSelection(mixed);
                selection.Apply(selection.MaximumRadius, undo);
                Check("near-maximum handle reaches half exactly", tall.Adjustments[1] == 0.5f);

                var inner = shapes.AddShape(rounded, 30, 220, 100, 40);
                var sibling = shapes.AddShape(rounded, 180, 220, 60, 40);
                var group = shapes.Range(new[] { inner.Name, sibling.Name }).Group();
                group.LockAspectRatio = Office.MsoTriState.msoFalse;
                group.Height = 80;
                new CornerSelection(shapes.Range(new[] { group.Name })).Apply(12, undo);
                Check("resized group uses displayed child dimensions",
                    Near(inner.Adjustments[1], 12.0 / 80) && Near(sibling.Adjustments[1], 12.0 / 60));
                new CornerSelection(group.GroupItems.Range(new object[] { 1 })).Apply(8, undo);
                Check("individually selected child leaves sibling alone",
                    Near(inner.Adjustments[1], 8.0 / 80) && Near(sibling.Adjustments[1], 12.0 / 60));
                // Only plain rectangles selected: a radius rounds them, in one undo entry, keeping their look and text.
                var card = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 400, 260, 160, 40);
                var chip = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 400, 320, 60, 30);
                card.TextFrame.TextRange.Text = "Card";
                card.Fill.ForeColor.RGB = 0x336699;
                var plainOnly = new CornerSelection(shapes.Range(new[] { card.Name, chip.Name }));
                entries = 0;
                actual = plainOnly.Apply(10, undo);
                Check("plain rectangles alone become rounded",
                    plainOnly.PlainOnly && Near(actual, 10) && entries == 1
                    && card.AutoShapeType == Office.MsoAutoShapeType.msoShapeRoundedRectangle && Near(card.Adjustments[1], 10.0 / 40)
                    && chip.AutoShapeType == Office.MsoAutoShapeType.msoShapeRoundedRectangle && Near(chip.Adjustments[1], 10.0 / 30)
                    && card.TextFrame.TextRange.Text == "Card" && card.Fill.ForeColor.RGB == 0x336699 && Near(card.Width, 160));
                var square = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 400, 380, 60, 30);
                entries = 0;
                new CornerSelection(shapes.Range(new[] { square.Name })).Apply(0, undo);
                Check("a zero radius leaves a plain rectangle plain",
                    square.AutoShapeType == Office.MsoAutoShapeType.msoShapeRectangle && entries == 0);
                Check("numeric input accepts points and rejects invalid values",
                    CornerSelection.TryParseRadius("0", out actual) && actual == 0
                    && CornerSelection.TryParseRadius("6.5pt", out actual) && Near(actual, 6.5)
                    && CornerSelection.TryParseRadius("6,5 磅", out actual) && Near(actual, 6.5)
                    && !CornerSelection.TryParseRadius("-1", out actual) && !CornerSelection.TryParseRadius("NaN", out actual)
                    && !CornerSelection.TryParseRadius("Infinity", out actual) && !CornerSelection.TryParseRadius("", out actual));
            }
            finally
            {
                pres.Saved = Office.MsoTriState.msoTrue;
                pres.Close();
            }
        }

        private static bool Near(double a, double b) { return Math.Abs(a - b) < 0.001; }

        private static void Check(string name, bool ok)
        {
            Console.WriteLine("corner: {0,-54} {1}", name, ok ? "OK" : "MISMATCH");
            if (!ok) throw new InvalidOperationException("Corner regression: " + name);
        }
    }
}
