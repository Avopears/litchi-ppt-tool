using System;
using System.Collections.Generic;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    internal static class TextFontTools
    {
        private sealed class Change
        {
            public Action<string> Set;
            public string Original;
        }

        /// <summary>
        /// Sets the font of the selected text as PowerPoint's own font box does (checked by picking
        /// fonts in it): a Chinese (Japanese, Korean) font for all of the text, any other font for the
        /// Latin letters and digits only, so that choosing Arial after a Chinese font leaves the
        /// Chinese characters in that font. A font with Hebrew, Arabic or Thai letters is also made
        /// the font for those scripts. False means the selection needs PowerPoint's own Font window.
        /// </summary>
        public static bool TryApply(PowerPoint.Selection selection, TypefaceName face, Action startUndo)
        {
            if (face == null || string.IsNullOrWhiteSpace(face.Name)) return false;
            string family = face.Name.Trim();
            var changes = new List<Change>();
            bool supported = TextSelection.VisitFonts(selection, delegate(Office.Font2 font)
            {
                Record(changes, family, font.NameAscii, value => font.NameAscii = value);
                if (face.EastAsian) Record(changes, family, font.NameFarEast, value => font.NameFarEast = value);
                if (face.ComplexScript) Record(changes, family, font.NameComplexScript, value => font.NameComplexScript = value);
                return true;
            });
            if (!supported) return false;
            if (changes.Count == 0) return true;
            if (startUndo != null) startUndo();
            int written = 0;
            try
            {
                for (; written < changes.Count; written++) changes[written].Set(family);
            }
            catch
            {
                while (written > 0)
                {
                    Change change = changes[--written];
                    try { change.Set(change.Original); } catch { }
                }
                throw;
            }
            return true;
        }

        private static void Record(List<Change> changes, string family, string original, Action<string> set)
        {
            if (!string.Equals(family, original, StringComparison.OrdinalIgnoreCase))
                changes.Add(new Change { Original = original, Set = set });
        }
    }
}
