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

                // Increase and Decrease Font Size: the next size in the list, each piece of text from its own size.
                Check("steps up: in the list, below it, above it",
                    TextSizeTools.Step(18, true) == 20 && TextSizeTools.Step(10, true) == 10.5f && TextSizeTools.Step(5, true) == 6
                    && TextSizeTools.Step(7.5f, true) == 8 && TextSizeTools.Step(96, true) == 106 && TextSizeTools.Step(4000, true) == 4000);
                Check("steps down: in the list, below it, above it",
                    TextSizeTools.Step(20, false) == 18 && TextSizeTools.Step(10.5f, false) == 10 && TextSizeTools.Step(8, false) == 7
                    && TextSizeTools.Step(1, false) == 1 && TextSizeTools.Step(106, false) == 96 && TextSizeTools.Step(200, false) == 182);

                var mixed = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 30, 200, 210, 50);
                mixed.TextFrame.TextRange.Text = "abcd";
                var letters = mixed.TextFrame.TextRange;
                letters.Font.Size = 12;
                letters.Characters(3, 2).Font.Size = 24;
                letters.Characters(3, 2).Font.Bold = Office.MsoTriState.msoTrue;
                var plain = shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, 260, 220, 120, 50);
                plain.TextFrame.TextRange.Text = "x";
                plain.TextFrame.TextRange.Font.Size = 18;
                shapes.Range(new[] { mixed.Name, plain.Name }).Select(Office.MsoTriState.msoTrue);
                entries = 0;
                Check("Increase: two shapes, each piece from its own size, one undo entry",
                    TextSizeTools.TryStep(window.Selection, true, undo) && entries == 1
                    && letters.Characters(1, 1).Font.Size == 14 && letters.Characters(4, 1).Font.Size == 28
                    && plain.TextFrame.TextRange.Font.Size == 20 && letters.Characters(4, 1).Font.Bold == Office.MsoTriState.msoTrue);
                Check("Decrease: back to the sizes they had",
                    TextSizeTools.TryStep(window.Selection, false, undo) && entries == 2
                    && letters.Characters(1, 1).Font.Size == 12 && letters.Characters(4, 1).Font.Size == 24 && plain.TextFrame.TextRange.Font.Size == 18);

                letters.Characters(1, 2).Select();
                Check("Increase on selected characters: only those",
                    TextSizeTools.TryStep(window.Selection, true, undo)
                    && letters.Characters(1, 1).Font.Size == 14 && letters.Characters(2, 1).Font.Size == 14 && letters.Characters(3, 1).Font.Size == 24);

                string mixedName = mixed.Name, plainName = plain.Name;
                var group = shapes.Range(new[] { mixedName, plainName }).Group();
                group.Select();
                bool stepped = TextSizeTools.TryStep(window.Selection, false, undo);
                var inGroup = group.GroupItems[mixedName].TextFrame.TextRange;
                Check("Decrease on a group: the text of every shape in it",
                    stepped && inGroup.Characters(1, 1).Font.Size == 12 && inGroup.Characters(4, 1).Font.Size == 20
                    && group.GroupItems[plainName].TextFrame.TextRange.Font.Size == 16);

                bool known;
                try { app.CommandBars.GetEnabledMso("FontSizeIncrease"); app.CommandBars.GetEnabledMso("FontSizeDecrease"); known = true; }
                catch (Exception) { known = false; }
                Check("PowerPoint's own commands for charts and SmartArt exist", known);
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
