using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace PptSelectionExport
{
    /// <summary>One installed font family, by the name the UI shows and its name in the other language.</summary>
    internal sealed class TypefaceName
    {
        public readonly string Name, AlternateName;

        /// <summary>
        /// A Chinese, Japanese or Korean font. PowerPoint's own font box sets such a font for all the
        /// text, Asian characters and Latin letters alike; any other font only for the Latin letters
        /// and digits, so that Chinese text keeps its Chinese font. The add-in does the same.
        /// </summary>
        public readonly bool EastAsian;

        /// <summary>
        /// A font with Hebrew, Arabic or Thai letters (Arial, Calibri, Segoe UI, Tahoma...): PowerPoint's
        /// font box then also makes it the font for those scripts, and so does the add-in.
        /// </summary>
        public readonly bool ComplexScript;

        /// <summary>A symbol font (Wingdings and the like): its name would be drawn as symbols.</summary>
        public readonly bool Symbol;

        public TypefaceName(string name, string alternateName, bool eastAsian = false, bool complexScript = false, bool symbol = false)
        {
            Name = name;
            AlternateName = alternateName == null || string.Equals(alternateName, name, StringComparison.OrdinalIgnoreCase) ? "" : alternateName;
            EastAsian = eastAsian;
            ComplexScript = complexScript;
            Symbol = symbol;
        }

        public override string ToString() { return Name; }
    }

    /// <summary>The installed fonts, read once in the background and again after fonts are installed or removed.</summary>
    internal sealed class FontCatalog
    {
        private readonly object _gate = new object();
        private Task<TypefaceName[]> _names;

        public Task<TypefaceName[]> GetNamesAsync()
        {
            lock (_gate)
            {
                if (_names == null || _names.IsFaulted)
                {
                    bool chinese = Strings.Chinese;
                    _names = Task.Factory.StartNew(() => ReadNames(chinese), CancellationToken.None,
                        TaskCreationOptions.None, TaskScheduler.Default);
                }
                return _names;
            }
        }

        public void Invalidate(object sender, EventArgs e)
        {
            lock (_gate) { _names = null; }
        }

        // the languages a family's name may be given in, to find it among the faces GDI reports
        private static readonly int[] Languages = { 0x0804, 0x0409, 0x0404, 0x0411, 0x0412, 0 };

        private static TypefaceName[] ReadNames(bool chinese)
        {
            HashSet<string> eastAsian, complex, symbol;
            ReadCharsets(out eastAsian, out complex, out symbol);
            var names = new SortedDictionary<string, TypefaceName>(StringComparer.CurrentCultureIgnoreCase);
            using (var fonts = new InstalledFontCollection())
            {
                foreach (FontFamily family in fonts.Families)
                {
                    using (family)
                    {
                        string name = family.GetName(chinese ? 0x0804 : 0x0409);
                        string alternate = family.GetName(chinese ? 0x0409 : 0x0804);
                        if (name.Length == 0 || name.StartsWith("@", StringComparison.Ordinal)) continue;
                        bool asian = false, isComplex = false, isSymbol = false;
                        foreach (int language in Languages)
                        {
                            string face = language == 0 ? family.Name : family.GetName(language);
                            asian |= eastAsian.Contains(face);
                            isComplex |= complex.Contains(face);
                            isSymbol |= symbol.Contains(face);
                        }
                        names[name] = new TypefaceName(name, alternate, asian, isComplex, isSymbol && !asian);
                    }
                }
            }
            var result = new TypefaceName[names.Count];
            names.Values.CopyTo(result, 0);
            return result;
        }

        /// <summary>
        /// The faces that cover a Chinese, Japanese or Korean character set, those that cover Hebrew,
        /// Arabic or Thai, and the symbol fonts, as GDI names them.
        /// </summary>
        private static void ReadCharsets(out HashSet<string> eastAsian, out HashSet<string> complex, out HashSet<string> symbol)
        {
            var asian = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var scripts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var symbols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            eastAsian = asian;
            complex = scripts;
            symbol = symbols;
            IntPtr dc = GetDC(IntPtr.Zero);
            if (dc == IntPtr.Zero) return;
            try
            {
                var all = new LOGFONT { lfCharSet = 1 /* DEFAULT_CHARSET: every face in every character set */, lfFaceName = "" };
                EnumFontExProc proc = delegate(IntPtr logFont, IntPtr metric, uint type, IntPtr data)
                {
                    // ENUMLOGFONTEX starts with a LOGFONTW: lfCharSet at byte 23, lfFaceName at byte 28
                    byte charset = Marshal.ReadByte(logFont, 23);
                    string face = Marshal.PtrToStringUni(new IntPtr(logFont.ToInt64() + 28));
                    if (string.IsNullOrEmpty(face)) return 1;
                    if (face[0] == '@') face = face.Substring(1);
                    // SHIFTJIS, HANGUL, JOHAB, GB2312, CHINESEBIG5
                    if (charset == 128 || charset == 129 || charset == 130 || charset == 134 || charset == 136) asian.Add(face);
                    else if (charset == 177 || charset == 178 || charset == 222) scripts.Add(face);    // HEBREW, ARABIC, THAI
                    else if (charset == 2) symbols.Add(face);       // SYMBOL_CHARSET
                    return 1;
                };
                EnumFontFamiliesEx(dc, all, proc, IntPtr.Zero, 0);
                GC.KeepAlive(proc);
            }
            catch { }       // without it every font counts as a Latin one, which still works
            finally { ReleaseDC(IntPtr.Zero, dc); }
        }

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private sealed class LOGFONT
        {
            public int lfHeight, lfWidth, lfEscapement, lfOrientation, lfWeight;
            public byte lfItalic, lfUnderline, lfStrikeOut, lfCharSet, lfOutPrecision, lfClipPrecision, lfQuality, lfPitchAndFamily;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = 32)] public string lfFaceName;
        }

        private delegate int EnumFontExProc(IntPtr logFont, IntPtr metric, uint type, IntPtr data);

        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
        private static extern int EnumFontFamiliesEx(IntPtr dc, [In] LOGFONT logFont, EnumFontExProc proc, IntPtr data, uint flags);
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr dc);
    }
}
