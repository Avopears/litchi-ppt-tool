using System;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class TextFontTests
    {
        public static void Run(PowerPoint.Application app)
        {
            var pres = app.Presentations.Add(Office.MsoTriState.msoTrue);
            try
            {
                var shapes = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutBlank).Shapes;
                var window = pres.Windows[1];
                window.View.GotoSlide(1);
                var label = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 20, 20, 210, 60);
                label.TextFrame.TextRange.Text = "首A中B尾";
                var text = label.TextFrame2.TextRange;
                text.Font.NameAscii = "Courier New";
                text.Font.NameFarEast = "+mn-ea";
                text.Font.NameComplexScript = "Courier New";
                text.Font.Size = 12;
                var chinese = text.get_Characters(3, 1).Font;
                chinese.Size = 27;
                chinese.Bold = Office.MsoTriState.msoTrue;
                string outsideLatin = text.get_Characters(4, 1).Font.NameAscii;
                string outsideChinese = text.get_Characters(1, 1).Font.NameFarEast;

                // Ask Office directly which localized faces it accepts on this machine.
                var yaHei = new TypefaceName("Microsoft YaHei", "微软雅黑", true, false);
                var reference = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, 20, 120, 210, 60);
                reference.TextFrame.TextRange.Text = "A中";
                var expected = reference.TextFrame2.TextRange;
                expected.Font.NameAscii = "Courier New";
                expected.Font.NameFarEast = "+mn-ea";
                expected.Font.NameAscii = yaHei.Name;
                expected.Font.NameFarEast = yaHei.Name;
                label.TextFrame.TextRange.Characters(2, 2).Select();
                int entries = 0;
                Action undo = delegate { entries++; app.StartNewUndoEntry(); };
                Check("a Chinese font: selected Latin and Chinese runs, adjacent text and sizes",
                    TextFontTools.TryApply(window.Selection, yaHei, undo) && entries == 1
                    && text.get_Characters(2, 1).Font.NameAscii == expected.get_Characters(1, 1).Font.NameAscii
                    && chinese.NameFarEast == expected.get_Characters(2, 1).Font.NameFarEast
                    && chinese.NameComplexScript == "Courier New"
                    && text.get_Characters(4, 1).Font.NameAscii == outsideLatin
                    && text.get_Characters(1, 1).Font.NameFarEast == outsideChinese
                    && text.get_Characters(2, 1).Font.Size == 12 && chinese.Size == 27
                    && chinese.Bold == Office.MsoTriState.msoTrue);

                // As PowerPoint's font box: a Latin font afterwards leaves the Chinese characters in their font.
                string chineseFace = chinese.NameFarEast;
                entries = 0;
                Check("a Latin font changes the Latin letters only",
                    TextFontTools.TryApply(window.Selection, new TypefaceName("Georgia", null), undo) && entries == 1
                    && text.get_Characters(2, 1).Font.NameAscii == "Georgia" && chinese.NameAscii == "Georgia"
                    && chinese.NameFarEast == chineseFace && chinese.NameComplexScript == "Courier New");
                Check("a Latin font with Arabic and Hebrew is also the complex-script font",
                    TextFontTools.TryApply(window.Selection, new TypefaceName("Arial", null, false, true), undo)
                    && text.get_Characters(2, 1).Font.NameAscii == "Arial" && chinese.NameFarEast == chineseFace
                    && text.get_Characters(2, 1).Font.NameComplexScript == "Arial");
                entries = 0;
                Check("choosing the font the text has already adds no undo entry",
                    TextFontTools.TryApply(window.Selection, new TypefaceName("Arial", null, false, true), undo) && entries == 0);

                // A whole table: every cell.
                var table = shapes.AddTable(2, 2, 260, 20, 300, 80);
                for (int r = 1; r <= 2; r++)
                    for (int c = 1; c <= 2; c++)
                        table.Table.Cell(r, c).Shape.TextFrame.TextRange.Text = "格" + r + c;
                table.Select();
                Check("a selected table: all of its cells",
                    TextFontTools.TryApply(window.Selection, yaHei, undo)
                    && table.Table.Cell(1, 1).Shape.TextFrame2.TextRange.Font.NameFarEast == expected.get_Characters(2, 1).Font.NameFarEast
                    && table.Table.Cell(2, 2).Shape.TextFrame2.TextRange.Font.NameFarEast == expected.get_Characters(2, 1).Font.NameFarEast);
            }
            finally
            {
                pres.Saved = Office.MsoTriState.msoTrue;
                pres.Close();
            }
        }

        private static void Check(string name, bool ok)
        {
            Console.WriteLine("font family: {0,-62} {1}", name, ok ? "OK" : "MISMATCH");
            if (!ok) throw new InvalidOperationException("Font family regression: " + name);
        }
    }
}
