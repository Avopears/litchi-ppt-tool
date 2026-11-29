using System;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class TextSizeTests
    {
        public static void Run(PowerPoint.Application app)
        {
            var pres = app.Presentations.Add(Office.MsoTriState.msoTrue);
            try
            {
                var shapes = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes;
                var window = pres.Windows[1];
                window.View.GotoSlide(1);
                var label = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 30, 30, 210, 50);
                label.TextFrame.TextRange.Text = "aaBBBBzz";
                var text = label.TextFrame.TextRange;
                text.Font.Size = 14;
                text.Characters(3, 4).Font.Size = 28;
                text.Characters(3, 4).Font.Bold = Office.MsoTriState.msoTrue;
                text.Characters(3, 4).Font.Color.RGB = 0x884422;

                // The highlighted substring begins at the requested size and ends inside a larger run.
                text.Characters(2, 4).Select();
                int entries = 0;
                Action undo = delegate { entries++; app.StartNewUndoEntry(); };
                Check("mixed substring starting at requested size",
                    TextSizeTools.TryApply(window.Selection, 14, undo) && entries == 1
                    && text.Characters(1, 1).Font.Size == 14 && text.Characters(5, 1).Font.Size == 14
                    && text.Characters(6, 1).Font.Size == 28 && text.Characters(7, 1).Font.Size == 14
                    && text.Characters(4, 1).Font.Bold == Office.MsoTriState.msoTrue
                    && text.Characters(4, 1).Font.Color.RGB == 0x884422);
                Check("already matching text needs no undo entry", TextSizeTools.TryApply(window.Selection, 14, undo) && entries == 1);

                var box = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 30, 110, 210, 60);
                box.TextFrame.TextRange.Text = "Second";
                box.TextFrame.TextRange.Font.Size = 18;
                var outside = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 260, 30, 180, 50);
                outside.TextFrame.TextRange.Text = "Outside";
                outside.TextFrame.TextRange.Font.Size = 32;
                shapes.Range(new[] { label.Name, box.Name }).Select(Office.MsoTriState.msoTrue);
                entries = 0;
                Check("two selected shapes in one undo entry",
                    TextSizeTools.TryApply(window.Selection, 24, undo) && entries == 1
                    && text.Characters(1, 1).Font.Size == 24 && text.Characters(6, 1).Font.Size == 24
                    && box.TextFrame.TextRange.Font.Size == 24 && outside.TextFrame.TextRange.Font.Size == 32
                    && text.Characters(4, 1).Font.Bold == Office.MsoTriState.msoTrue);
                Check("the size of a uniform selection is read back", TextSizeTools.CurrentSize(window.Selection) == 24);
                outside.TextFrame.TextRange.Characters(1, 3).Font.Size = 10.5f;
                outside.Select();
                Check("a mixed selection has no single size", float.IsNaN(TextSizeTools.CurrentSize(window.Selection)));

                // A whole table: every cell, in one undo entry.
                var grid = shapes.AddTable(2, 3, 260, 120, 300, 80);
                for (int r = 1; r <= 2; r++)
                    for (int c = 1; c <= 3; c++)
                    {
                        grid.Table.Cell(r, c).Shape.TextFrame.TextRange.Text = "c" + r + c;
                        grid.Table.Cell(r, c).Shape.TextFrame.TextRange.Font.Size = 12 + c;
                    }
                grid.Select();
                entries = 0;
                Check("a selected table: all of its cells",
                    TextSizeTools.TryApply(window.Selection, 20, undo) && entries == 1
                    && grid.Table.Cell(1, 1).Shape.TextFrame.TextRange.Font.Size == 20
                    && grid.Table.Cell(2, 3).Shape.TextFrame.TextRange.Font.Size == 20);
            }
            finally
            {
                pres.Saved = Office.MsoTriState.msoTrue;
                pres.Close();
            }
        }

        private static void Check(string name, bool ok)
        {
            Console.WriteLine("text size: {0,-50} {1}", name, ok ? "OK" : "MISMATCH");
            if (!ok) throw new InvalidOperationException("Text size regression: " + name);
        }
    }
}
