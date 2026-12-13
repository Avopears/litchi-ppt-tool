using System;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>Presentation Fonts: the theme's fonts and every text's own fonts, symbols and maths left, one undo step.</summary>
    internal static class GlobalFontTests
    {
        private static int passed, failed;
        private const Office.MsoTextOrientation Across = Office.MsoTextOrientation.msoTextOrientationHorizontal;

        public static void Run(PowerPoint.Application app)
        {
            passed = failed = 0;
            var pres = app.Presentations.Add(Office.MsoTriState.msoTrue);
            try
            {
                // a title slide in the theme's fonts, with no notes page
                var first = pres.Slides.Add(1, PowerPoint.PpSlideLayout.ppLayoutTitle);
                first.Shapes[1].TextFrame.TextRange.Text = "Title 标题";
                var slide = pres.Slides.Add(2, PowerPoint.PpSlideLayout.ppLayoutBlank);
                var shapes = slide.Shapes;

                // fonts of its own, a symbol and a maths character among them
                var box = shapes.AddTextbox(Across, 20, 20, 300, 60);
                box.TextFrame.TextRange.Text = "Ab中文Jx";
                var text = box.TextFrame2.TextRange;
                text.Font.NameAscii = "Arial";
                text.Font.NameFarEast = "SimSun";
                text.get_Characters(1, 1).Font.Bold = Office.MsoTriState.msoTrue;
                text.get_Characters(1, 1).Font.Size = 30;
                text.get_Characters(5, 1).Font.NameAscii = "Wingdings";
                text.get_Characters(6, 1).Font.NameAscii = "Cambria Math";

                // the theme's fonts, chosen as such
                var themed = shapes.AddTextbox(Across, 20, 100, 300, 40);
                themed.TextFrame.TextRange.Text = "Theme 主题";
                themed.TextFrame2.TextRange.Font.NameAscii = "+mn-lt";
                themed.TextFrame2.TextRange.Font.NameFarEast = "+mn-ea";

                var table = shapes.AddTable(2, 2, 340, 20, 200, 60);
                var cell = table.Table.Cell(2, 2).Shape.TextFrame2.TextRange;
                cell.Text = "c 表";
                cell.Font.NameAscii = "Arial";
                cell.Font.NameFarEast = "SimSun";

                var g1 = shapes.AddTextbox(Across, 20, 160, 100, 30);
                g1.TextFrame.TextRange.Text = "g";
                g1.TextFrame2.TextRange.Font.NameAscii = "Georgia";
                var g2 = shapes.AddTextbox(Across, 140, 160, 100, 30);
                g2.TextFrame.TextRange.Text = "h";
                g2.TextFrame2.TextRange.Font.NameAscii = "Verdana";
                string g1Name = g1.Name, g2Name = g2.Name;
                var group = shapes.Range(new object[] { g1Name, g2Name }).Group();

                var notes = slide.NotesPage.Shapes.Placeholders[2].TextFrame2.TextRange;
                notes.Text = "note 备注";
                notes.Font.NameAscii = "Courier New";
                notes.Font.NameFarEast = "SimSun";

                var art = shapes.AddSmartArt(app.SmartArtLayouts[1], 20, 220, 300, 120);
                var node = art.SmartArt.AllNodes[1].TextFrame2.TextRange;
                node.Text = "s";
                node.Font.NameAscii = "Tahoma";

                Office.ThemeFontScheme scheme = pres.SlideMaster.Theme.ThemeFontScheme;
                string minorLatin = scheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name;
                string latin0, eastAsian0;
                GlobalFonts.Current(pres, out latin0, out eastAsian0);
                Check("the window shows a Chinese theme's Chinese font (its East Asian font is empty)",
                    latin0.Length > 0 && eastAsian0.Length > 0 && eastAsian0 == themed.TextFrame2.TextRange.get_Characters(7, 1).Font.NameFarEast,
                    "'" + latin0 + "' / '" + eastAsian0 + "' / theme ea '" + scheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name + "'");

                pres.Windows[1].Activate();
                int entries = 0;
                Action undo = delegate { entries++; app.StartNewUndoEntry(); };
                int changed = GlobalFonts.Apply(pres, "Times New Roman", "KaiTi", 1, pres.Slides.Count, GlobalFonts.KeepFor(null), undo);

                const string L = "Times New Roman", E = "KaiTi";
                Office.ThemeFonts major = scheme.MajorFont, minor = scheme.MinorFont;
                Check("the theme: headings and body, Latin and Chinese",
                    major.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name == L && major.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name == E
                    && minor.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name == L && minor.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name == E,
                    major.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name + " / " + minor.Item(Office.MsoFontLanguageIndex.msoThemeEastAsian).Name);
                string hans = HansFonts(scheme);
                Check("the theme's Chinese fonts (script Hans), headings and body", hans == E + "," + E, hans);
                Check("Chinese text in the theme's font is drawn in it", themed.TextFrame2.TextRange.get_Characters(7, 1).Font.NameFarEast == E,
                    themed.TextFrame2.TextRange.get_Characters(7, 1).Font.NameFarEast);
                string latin, eastAsian;
                GlobalFonts.Current(pres, out latin, out eastAsian);
                Check("the window shows them next time", latin == L && eastAsian == E, latin + " / " + eastAsian);
                Check("fonts of its own: Latin and Chinese, bold and size kept",
                    text.get_Characters(1, 1).Font.NameAscii == L && text.get_Characters(2, 1).Font.NameAscii == L
                    && text.get_Characters(3, 1).Font.NameFarEast == E && text.get_Characters(1, 1).Font.Bold == Office.MsoTriState.msoTrue
                    && text.get_Characters(1, 1).Font.Size == 30,
                    text.get_Characters(1, 1).Font.NameAscii + " / " + text.get_Characters(3, 1).Font.NameFarEast);
                Check("a symbol font and a maths font stay",
                    text.get_Characters(5, 1).Font.NameAscii == "Wingdings" && text.get_Characters(6, 1).Font.NameAscii == "Cambria Math",
                    text.get_Characters(5, 1).Font.NameAscii + " / " + text.get_Characters(6, 1).Font.NameAscii);
                // the object model reads a theme font as the font it stands for: change the theme again and see who follows
                GlobalFonts.SetTheme(pres.Designs[1], "Courier New", "FangSong");
                var themedText = themed.TextFrame2.TextRange;
                Check("text in the theme's fonts keeps following the theme; text given them does not",
                    themedText.get_Characters(1, 1).Font.NameAscii == "Courier New" && themedText.get_Characters(7, 1).Font.NameFarEast == "FangSong"
                    && first.Shapes[1].TextFrame2.TextRange.Font.NameAscii == "Courier New"
                    && text.get_Characters(1, 1).Font.NameAscii == L && text.get_Characters(3, 1).Font.NameFarEast == E,
                    themedText.get_Characters(1, 1).Font.NameAscii + " / " + themedText.get_Characters(7, 1).Font.NameFarEast + " / "
                    + first.Shapes[1].TextFrame2.TextRange.Font.NameAscii + " / " + text.get_Characters(1, 1).Font.NameAscii + " / "
                    + text.get_Characters(3, 1).Font.NameFarEast);
                Check("a table cell", cell.Font.NameAscii == L && cell.Font.NameFarEast == E, cell.Font.NameAscii);
                Check("shapes in a group",
                    group.GroupItems[g1Name].TextFrame2.TextRange.Font.NameAscii == L && group.GroupItems[g2Name].TextFrame2.TextRange.Font.NameAscii == L,
                    group.GroupItems[g1Name].TextFrame2.TextRange.Font.NameAscii);
                Check("the notes", notes.Font.NameAscii == L && notes.Font.NameFarEast == E, notes.Font.NameAscii);
                Check("SmartArt", node.Font.NameAscii == L, node.Font.NameAscii);
                Check("a slide without notes gets none", first.HasNotesPage == Office.MsoTriState.msoFalse);
                Check("one undo step, pieces counted", entries == 1 && changed >= 7, "entries " + entries + ", changed " + changed);

                app.CommandBars.ExecuteMso("Undo");
                Check("Ctrl+Z puts back the text's fonts and the theme's",
                    text.get_Characters(1, 1).Font.NameAscii == "Arial" && text.get_Characters(3, 1).Font.NameFarEast == "SimSun"
                    && pres.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name == minorLatin,
                    text.get_Characters(1, 1).Font.NameAscii + " / " + pres.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name);

                Check("nothing chosen: nothing changes, no undo step",
                    GlobalFonts.Apply(pres, " ", "", 1, pres.Slides.Count, null, undo) == 0 && entries == 1);

                // some slides only: a closing slide with fonts of its own, then only the middle slide changed
                var last = pres.Slides.Add(3, PowerPoint.PpSlideLayout.ppLayoutBlank);
                var end = last.Shapes.AddTextbox(Across, 20, 20, 300, 60);
                end.TextFrame.TextRange.Text = "End 结束";
                end.TextFrame2.TextRange.Font.NameAscii = "Impact";
                end.TextFrame2.TextRange.Font.NameFarEast = "SimHei";
                string titleBefore = first.Shapes[1].TextFrame2.TextRange.Font.NameAscii;
                string themedBefore = themed.TextFrame2.TextRange.Font.NameAscii;
                string minorBefore = pres.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name;
                entries = 0;
                GlobalFonts.Apply(pres, "Georgia", "FangSong", 2, 2, GlobalFonts.KeepFor(null), undo);
                Check("slide 2 only: its text, the theme's included, and its notes",
                    text.get_Characters(1, 1).Font.NameAscii == "Georgia" && text.get_Characters(3, 1).Font.NameFarEast == "FangSong"
                    && themed.TextFrame2.TextRange.Font.NameAscii == "Georgia" && themed.TextFrame2.TextRange.Font.NameFarEast == "FangSong"
                    && notes.Font.NameAscii == "Georgia" && entries == 1,
                    text.get_Characters(1, 1).Font.NameAscii + " / " + themed.TextFrame2.TextRange.Font.NameAscii + " (was " + themedBefore + ") / " + notes.Font.NameAscii);
                Check("slide 2 only: the title slide, the closing slide and the theme stay",
                    first.Shapes[1].TextFrame2.TextRange.Font.NameAscii == titleBefore
                    && end.TextFrame2.TextRange.Font.NameAscii == "Impact" && end.TextFrame2.TextRange.Font.NameFarEast == "SimHei"
                    && pres.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name == minorBefore,
                    first.Shapes[1].TextFrame2.TextRange.Font.NameAscii + " / " + end.TextFrame2.TextRange.Font.NameAscii + " / "
                    + pres.SlideMaster.Theme.ThemeFontScheme.MinorFont.Item(Office.MsoFontLanguageIndex.msoThemeLatin).Name);

                // the window: all the slides at first, and only slides of the presentation. On an STA thread of its own,
                // as PowerPoint's is: combo boxes with AutoComplete need one, and the tests run on an MTA thread.
                Exception error = null;
                var ui = new System.Threading.Thread(() => { try { WindowChecks(); } catch (Exception ex) { error = ex; } });
                ui.SetApartmentState(System.Threading.ApartmentState.STA);
                ui.Start();
                ui.Join();
                Check("window checks ran", error == null, error == null ? "" : error.GetType().Name + ": " + error.Message);
            }
            finally
            {
                pres.Saved = Office.MsoTriState.msoTrue;
                pres.Close();
            }
            Console.WriteLine("global font tests: {0} passed, {1} failed", passed, failed);
        }

        private static void WindowChecks()
        {
            var names = new[]
            {
                new TypefaceName("Arial", ""), new TypefaceName("Arial Black", ""), new TypefaceName("Times New Roman", ""),
                new TypefaceName("楷体", "KaiTi", true), new TypefaceName("微软雅黑", "Microsoft YaHei", true),
                new TypefaceName("Wingdings", "", false, false, true),
            };
            using (var form = new GlobalFontForm(names, "Arial", "楷体", 5, null))
            {
                int a, b;
                bool all = form.TryRange(out a, out b) && a == 1 && b == 5;
                form.ChooseSlides("2", "4");
                bool some = form.TryRange(out a, out b) && a == 2 && b == 4;
                form.ChooseSlides("4", "2");
                bool backwards = form.TryRange(out a, out b);
                form.ChooseSlides("0", "3");
                bool zero = form.TryRange(out a, out b);
                form.ChooseSlides("1", "6");
                bool beyond = form.TryRange(out a, out b);
                form.ChooseSlides("x", "3");
                bool words = form.TryRange(out a, out b);
                Check("window: 1 to 5 at first; 2 to 4 taken; 4 to 2, 0, 6 and words refused",
                    all && some && !backwards && !zero && !beyond && !words);
                form.ChooseSlides("1", "5");
                Check("window: the fonts as they were given", form.Latin == "Arial" && form.EastAsian == "楷体", form.Latin + " / " + form.EastAsian);

                Check("window: lists without symbol fonts, the Chinese one of Chinese fonts; typing narrows them (either name)",
                    Join(form.Suggestions(true, "")) == "Arial,Arial Black,Times New Roman,楷体,微软雅黑"
                    && Join(form.Suggestions(false, "")) == "楷体,微软雅黑"
                    && Join(form.Suggestions(true, "ar")) == "Arial,Arial Black"
                    && Join(form.Suggestions(false, "kai")) == "楷体" && Join(form.Suggestions(false, "雅")) == "微软雅黑",
                    Join(form.Suggestions(true, "")) + " | " + Join(form.Suggestions(false, "")) + " | " + Join(form.Suggestions(true, "ar")));

                form.Show();
                form.FocusField(1);
                bool closedAtFirst = !form.ListOpen(false);
                form.TypeInto(false, "雅");
                bool opened = form.ListOpen(false);
                form.Press(Keys.Enter);
                bool picked = form.EastAsian == "微软雅黑" && !form.ListOpen(false) && form.DialogResult == DialogResult.None;
                form.Press(Keys.Enter);
                bool onlyMoved = form.DialogResult == DialogResult.None;
                form.FocusField(0);
                form.Press(Keys.Down);
                bool downOpens = form.ListOpen(true);
                form.Press(Keys.Escape);
                bool escCloses = !form.ListOpen(true) && form.DialogResult == DialogResult.None;
                form.FocusField(4);
                form.Press(Keys.Enter);
                bool applied = form.DialogResult == DialogResult.OK;
                Check("window: typing opens the list, Enter takes the font, Enter again moves on, Esc closes the list, Enter on OK applies",
                    closedAtFirst && opened && picked && onlyMoved && downOpens && escCloses && applied,
                    string.Format("{0} {1} {2} {3} {4} {5} {6}, '{7}'", closedAtFirst, opened, picked, onlyMoved, downOpens, escCloses, applied, form.EastAsian));
                form.Hide();
            }
            using (var none = new GlobalFontForm(null, "", "", 0, null))
            {
                int a, b;
                Check("window: a presentation without slides", none.TryRange(out a, out b) && a == 0 && b == 0);
            }
        }

        private static string Join(string[] names) { return string.Join(",", names); }

        /// <summary>The theme's fonts for script Hans, headings then bodies, as its font scheme file has them.</summary>
        private static string HansFonts(Office.ThemeFontScheme scheme)
        {
            string file = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "litchi-test-fonts.xml");
            if (System.IO.File.Exists(file)) System.IO.File.Delete(file);
            scheme.Save(file);
            string xml = System.IO.File.ReadAllText(file);
            System.IO.File.Delete(file);
            var found = new System.Collections.Generic.List<string>();
            foreach (System.Text.RegularExpressions.Match m in System.Text.RegularExpressions.Regex.Matches(xml, "<a:font script=\"Hans\" typeface=\"([^\"]*)\""))
                found.Add(m.Groups[1].Value);
            return string.Join(",", found.ToArray());
        }

        private static void Check(string name, bool ok, string detail = "")
        {
            if (ok) passed++; else failed++;
            Console.WriteLine("global fonts: {0,-70} {1} {2}", name, ok ? "OK" : "MISMATCH", ok ? "" : detail);
        }
    }
}
