using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class TextSizeTools
    {
        public const float MinSize = 1f, MaxSize = 4000f;

        /// <summary>The sizes in the ribbon's list, in points: the same as in PowerPoint's own font size box.</summary>
        public static readonly float[] Sizes = { 8, 9, 10, 10.5f, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 40, 44, 48, 54, 60, 66, 72, 80, 88, 96 };

        private sealed class Change
        {
            public Office.Font2 Font;
            public float Original, Size;
        }

        /// <summary>Apply only the point size. False means the selection needs PowerPoint's own font command.</summary>
        public static bool TryApply(PowerPoint.Selection selection, float points, Action startUndo)
        {
            if (!(points >= MinSize && points <= MaxSize)) return false;
            var changes = new List<Change>();
            bool supported = TextSelection.VisitFonts(selection, delegate(Office.Font2 font)
            {
                float original = font.Size;
                if (original <= 0f) return false;
                if (original != points) changes.Add(new Change { Font = font, Original = original, Size = points });
                return true;
            });
            if (!supported) return false;
            Write(changes, startUndo);
            return true;
        }

        /// <summary>
        /// Increase or Decrease Font Size: every piece of the selected text one size up or down from its
        /// own size, as PowerPoint's own buttons do. False means the selection needs PowerPoint's own command.
        /// </summary>
        public static bool TryStep(PowerPoint.Selection selection, bool up, Action startUndo)
        {
            var changes = new List<Change>();
            bool supported = TextSelection.VisitFonts(selection, delegate(Office.Font2 font)
            {
                float original = font.Size;
                if (original <= 0f) return false;
                float size = Step(original, up);
                if (size != original) changes.Add(new Change { Font = font, Original = original, Size = size });
                return true;
            });
            if (!supported) return false;
            Write(changes, startUndo);
            return true;
        }

        /// <summary>
        /// The next size up or down: the next one in the list (8 to 96 points); below it a point at a time,
        /// down to 1; above it a tenth larger or smaller, in whole points, up to 4000.
        /// </summary>
        public static float Step(float size, bool up)
        {
            const float near = 0.05f;
            float least = Sizes[0], most = Sizes[Sizes.Length - 1];
            if (up)
            {
                if (size < least - near) return Math.Min(least, (float)Math.Floor(size + near) + 1);
                foreach (float s in Sizes) if (s > size + near) return s;
                return Math.Min(MaxSize, Math.Max((float)Math.Floor(size) + 1, (float)Math.Round(size * 1.1)));
            }
            if (size > most + near)
            {
                float smaller = Math.Min((float)Math.Ceiling(size) - 1, (float)Math.Round(size / 1.1));
                return Math.Max(most, smaller);
            }
            for (int i = Sizes.Length - 1; i >= 0; i--) if (Sizes[i] < size - near) return Sizes[i];
            return Math.Max(MinSize, (float)Math.Ceiling(size - near) - 1);
        }

        /// <summary>Writes the sizes as one undo step; on an error the fonts already changed go back.</summary>
        private static void Write(List<Change> changes, Action startUndo)
        {
            if (changes.Count == 0) return;
            if (startUndo != null) startUndo();
            int written = 0;
            try
            {
                for (; written < changes.Count; written++) changes[written].Font.Size = changes[written].Size;
            }
            catch
            {
                while (written > 0)
                {
                    Change previous = changes[--written];
                    try { previous.Font.Size = previous.Original; } catch { }
                }
                throw;
            }
        }

        /// <summary>The size all of the selected text has, or NaN when it varies or cannot be read.</summary>
        public static float CurrentSize(PowerPoint.Selection selection)
        {
            float size = float.NaN;
            bool same = true;
            bool read = TextSelection.VisitFonts(selection, delegate(Office.Font2 font)
            {
                float s = font.Size;
                if (float.IsNaN(size)) size = s;
                else if (s != size) same = false;
                return same;        // stop at the first difference
            });
            return read && same && size > 0f ? size : float.NaN;
        }
    }

    /// <summary>The colour of the selected text, as PowerPoint's Font Color sets it: the letters filled with one colour.</summary>
    internal static class TextColorTools
    {
        /// <summary>
        /// Colours the selected text: the characters selected (or the insertion point), else all of the text of the selected
        /// shapes and tables. False means the selection needs PowerPoint's own font command (a chart, SmartArt).
        /// </summary>
        public static bool TryApply(PowerPoint.Selection selection, System.Drawing.Color color, Action startUndo)
        {
            var fonts = new List<Office.Font2>();
            if (!TextSelection.VisitFonts(selection, delegate(Office.Font2 font) { fonts.Add(font); return true; })) return false;
            if (fonts.Count == 0) return true;
            if (startUndo != null) startUndo();
            int rgb = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.FromArgb(255, color));
            foreach (Office.Font2 font in fonts)
            {
                Office.FillFormat fill = font.Fill;
                fill.Visible = Office.MsoTriState.msoTrue;
                fill.Solid();
                fill.ForeColor.RGB = rgb;
            }
            return true;
        }

        /// <summary>The colour all of the selected text has, or null when it varies, is not one solid colour or cannot be read.</summary>
        public static System.Drawing.Color? Current(PowerPoint.Selection selection)
        {
            int rgb = -1;
            bool same = true;
            bool read = TextSelection.VisitFonts(selection, delegate(Office.Font2 font)
            {
                Office.FillFormat fill = font.Fill;
                if (fill.Type != Office.MsoFillType.msoFillSolid) { same = false; return false; }
                int c = fill.ForeColor.RGB;
                if (rgb < 0) rgb = c;
                else if (c != rgb) same = false;
                return same;
            });
            if (!read || !same || rgb < 0) return null;
            return System.Drawing.ColorTranslator.FromOle(rgb);
        }
    }

    /// <summary>Read the exact font runs a text-format command may act on, including an insertion point.</summary>
    internal static class TextSelection
    {
        /// <summary>What a font command can do with the current selection.</summary>
        public enum Target
        {
            /// <summary>Nothing with text is selected.</summary>
            None,
            /// <summary>Text, text boxes, shapes or tables: the add-in changes the font itself.</summary>
            Text,
            /// <summary>A chart or SmartArt, which keeps its own selection inside: PowerPoint's Font window can.</summary>
            PowerPoint
        }

        public static Target Classify(PowerPoint.Application app, PowerPoint.Selection selection)
        {
            if (VisitFonts(selection, delegate { return true; })) return Target.Text;
            try
            {
                if (app.CommandBars.GetEnabledMso("FontDialogPowerPoint")) return Target.PowerPoint;
            }
            catch (COMException) { }
            return Target.None;
        }

        public static bool VisitFonts(PowerPoint.Selection selection, Func<Office.Font2, bool> read)
        {
            if (selection == null) return false;
            try
            {
                if (selection.Type == PowerPoint.PpSelectionType.ppSelectionText)
                {
                    // TextRange2 retains the user's precise character selection or insertion point.
                    var range = selection.HasChildShapeRange ? selection.ChildShapeRange : selection.ShapeRange;
                    if (range.Count != 1) return false;
                    var host = range[1];
                    if (host.HasTable == Office.MsoTriState.msoTrue)
                    {
                        // Even with several cells selected Office exposes just the active cell's text.
                        List<PowerPoint.Cell> cells = SelectedCells(host.Table);
                        if (cells.Count > 1)
                        {
                            foreach (PowerPoint.Cell cell in cells)
                                if (!VisitRuns(cell.Shape.TextFrame2.TextRange, read)) return false;
                            return true;
                        }
                    }
                    return VisitRuns(selection.TextRange2, read);
                }
                else if (selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes)
                {
                    bool found = false;
                    var range = selection.HasChildShapeRange ? selection.ChildShapeRange : selection.ShapeRange;
                    foreach (PowerPoint.Shape shape in StyleTools.Leaves(range))
                    {
                        // A chart or SmartArt may have its own selection inside.
                        if (shape.HasChart == Office.MsoTriState.msoTrue || shape.HasSmartArt == Office.MsoTriState.msoTrue) return false;
                        if (shape.HasTable == Office.MsoTriState.msoTrue)
                        {
                            // the whole table is selected: all of its cells
                            PowerPoint.Table table = shape.Table;
                            for (int row = 1; row <= table.Rows.Count; row++)
                                for (int column = 1; column <= table.Columns.Count; column++)
                                    if (!VisitRuns(table.Cell(row, column).Shape.TextFrame2.TextRange, read)) return false;
                            found = true;
                            continue;
                        }
                        if (shape.HasTextFrame != Office.MsoTriState.msoTrue) continue;
                        if (!VisitRuns(shape.TextFrame2.TextRange, read)) return false;
                        found = true;
                    }
                    return found;
                }
                else return false;
            }
            catch (COMException) { return false; }  // Unsupported selection. No changes have been made.
        }

        private static List<PowerPoint.Cell> SelectedCells(PowerPoint.Table table)
        {
            var cells = new List<PowerPoint.Cell>();
            int rows = table.Rows.Count, columns = table.Columns.Count;
            for (int row = 1; row <= rows; row++)
                for (int column = 1; column <= columns; column++)
                {
                    PowerPoint.Cell cell = table.Cell(row, column);
                    if (cell.Selected) cells.Add(cell);
                }
            return cells;
        }

        private static bool VisitRuns(Office.TextRange2 text, Func<Office.Font2, bool> read)
        {
            if (text == null) return false;
            int length = text.Length;
            int count = length == 0 ? 0 : text.get_Runs(-1, -1).Count;
            if (length == 0 || count == 1) return read(text.Font);

            // Reading the font of a mixed text range reports the properties of only its first run.
            int first = text.Start, pastLast = first + length, next = first;
            for (int i = 1; i <= count; i++)
            {
                Office.TextRange2 run = text.get_Runs(i, 1);
                int start = Math.Max(first, run.Start);
                int end = Math.Min(pastLast, run.Start + run.Length);
                if (start != next || end <= start) return false;
                if (!read(text.get_Characters(start - first + 1, end - start).Font)) return false;
                next = end;
            }
            return next > first && next == pastLast;
        }
    }
}
