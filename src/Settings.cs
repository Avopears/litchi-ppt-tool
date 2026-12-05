using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using Microsoft.Win32;

namespace PptSelectionExport
{
    /// <summary>User choices, remembered between PowerPoint sessions (HKCU\Software\PptSelectionExport).</summary>
    internal sealed class Settings
    {
        private const string KeyPath = @"Software\PptSelectionExport";

        public bool Transparent = true;
        public Color Color = Color.White;
        public bool OpenFolder = true;
        public string LastDir = "";
        /// <summary>Resolution for PNG / JPG export, in pixels per inch.</summary>
        public int Dpi = 300;
        /// <summary>Whether the last picture was saved as JPEG (preselects the file type next time).</summary>
        public bool ImageJpeg = false;
        /// <summary>Align and distribute relative to the first selected object instead of the whole selection.</summary>
        public bool AlignToObject = false;
        /// <summary>What the style buttons last applied; shown on the buttons. "None" = no fill / no outline.</summary>
        public Color FillColor = Color.FromArgb(0x3B, 0x82, 0xF6);
        public bool FillNone = false;
        public Color OutlineColor = Color.Black;
        public bool OutlineNone = false;
        /// <summary>What the text colour button last applied.</summary>
        public Color TextColor = Color.Black;
        public float OutlineWeight = 1.5f;
        public int OutlineDash = 0;
        /// <summary>Index into LineCaps.Caps; PowerPoint draws new lines with flat caps.</summary>
        public int OutlineCap = 2;
        /// <summary>"Slim down": pixels per inch the pictures keep (0 = all of them), JPEG quality, and whether photos may turn from PNG into JPEG.</summary>
        public int SlimPpi = 220;
        public int SlimQuality = 80;
        public bool SlimToJpeg = true;
        /// <summary>"Slide size": whether typing a width changes the height along with it.</summary>
        public bool SizeLockRatio = false;
        /// <summary>"Width and Height": whether the other side follows, keeping each shape's proportions.</summary>
        public bool ShapeLockRatio = true;
        /// <summary>"Matrix layout": the gaps between columns and rows in centimetres, and whether the shapes go in by position.</summary>
        public double MatrixGapX = 0.5, MatrixGapY = 0.5;
        public bool MatrixByPosition = false;
        /// <summary>"Matrix cut": how many pieces across and down.</summary>
        public int CutColumns = 3, CutRows = 3;
        /// <summary>3-D: how many degrees one click of a turning button turns (0.1 to 180).</summary>
        public double SpinStep = 15;
        /// <summary>3-D "Thickness": whether the bottom stays where it is (the face rises) instead of the face.</summary>
        public bool DepthKeepBottom = false;
        /// <summary>3-D "Stack with Gaps": the gap in points.</summary>
        public double StackGap = 10;
        /// <summary>Continuous Scroll: the wheel moves the slides one under the other in Normal view.</summary>
        public bool ContinuousScroll = false;
        /// <summary>Symbol library: the line weight of symbols put on a slide, in points.</summary>
        public float SymbolWeight = 1.5f;
        /// <summary>Symbol library: their size, 1 = a two-terminal part 60 pt (2.1 cm) long.</summary>
        public float SymbolScale = 1f;
        /// <summary>Colours chosen in the colour picker, most recent first.</summary>
        public readonly List<Color> RecentColors = new List<Color>();
        private const int MaxRecent = 12;

        /// <summary>Fonts chosen in the font list, most recent first.</summary>
        public readonly List<string> RecentFonts = new List<string>();
        private const int MaxRecentFonts = 6;

        public void AddRecentFont(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return;
            RecentFonts.RemoveAll(x => string.Equals(x, name, StringComparison.OrdinalIgnoreCase));
            RecentFonts.Insert(0, name);
            if (RecentFonts.Count > MaxRecentFonts) RecentFonts.RemoveRange(MaxRecentFonts, RecentFonts.Count - MaxRecentFonts);
        }

        public void AddRecent(Color c)
        {
            c = Color.FromArgb(255, c);
            RecentColors.RemoveAll(x => x.ToArgb() == c.ToArgb());
            RecentColors.Insert(0, c);
            if (RecentColors.Count > MaxRecent) RecentColors.RemoveRange(MaxRecent, RecentColors.Count - MaxRecent);
        }

        public static Settings Load()
        {
            var s = new Settings();
            try
            {
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(KeyPath))
                {
                    if (k == null) return s;
                    s.Transparent = Convert.ToInt32(k.GetValue("Transparent", 1), CultureInfo.InvariantCulture) != 0;
                    s.OpenFolder = Convert.ToInt32(k.GetValue("OpenFolder", 1), CultureInfo.InvariantCulture) != 0;
                    s.LastDir = Convert.ToString(k.GetValue("LastDir", ""), CultureInfo.InvariantCulture);
                    s.ImageJpeg = Convert.ToInt32(k.GetValue("ImageJpeg", 0), CultureInfo.InvariantCulture) != 0;
                    s.AlignToObject = Convert.ToInt32(k.GetValue("AlignToObject", 0), CultureInfo.InvariantCulture) != 0;
                    foreach (string hex in Convert.ToString(k.GetValue("RecentColors", ""), CultureInfo.InvariantCulture).Split(','))
                    {
                        Color rc;
                        if (s.RecentColors.Count < MaxRecent && TryParseHex(hex, out rc)) s.RecentColors.Add(rc);
                    }
                    var fonts = k.GetValue("RecentFonts") as string[];
                    if (fonts != null)
                        foreach (string font in fonts)
                            if (!string.IsNullOrWhiteSpace(font) && s.RecentFonts.Count < MaxRecentFonts) s.RecentFonts.Add(font);
                    Color sc;
                    if (TryParseHex(Convert.ToString(k.GetValue("FillColor", ""), CultureInfo.InvariantCulture), out sc)) s.FillColor = sc;
                    if (TryParseHex(Convert.ToString(k.GetValue("OutlineColor", ""), CultureInfo.InvariantCulture), out sc)) s.OutlineColor = sc;
                    if (TryParseHex(Convert.ToString(k.GetValue("TextColor", ""), CultureInfo.InvariantCulture), out sc)) s.TextColor = sc;
                    s.FillNone = Convert.ToInt32(k.GetValue("FillNone", 0), CultureInfo.InvariantCulture) != 0;
                    s.OutlineNone = Convert.ToInt32(k.GetValue("OutlineNone", 0), CultureInfo.InvariantCulture) != 0;
                    float weight;
                    if (float.TryParse(Convert.ToString(k.GetValue("OutlineWeight", "1.5"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out weight)
                        && weight >= StyleTools.MinWeight && weight <= StyleTools.MaxWeight) s.OutlineWeight = weight;
                    int dash = Convert.ToInt32(k.GetValue("OutlineDash", 0), CultureInfo.InvariantCulture);
                    if (dash >= 0 && dash < StyleTools.Dashes.Length) s.OutlineDash = dash;
                    int cap = Convert.ToInt32(k.GetValue("OutlineCap", 2), CultureInfo.InvariantCulture);
                    if (cap >= 0 && cap < LineCaps.Caps.Length) s.OutlineCap = cap;
                    int slimPpi = Convert.ToInt32(k.GetValue("SlimPpi", 220), CultureInfo.InvariantCulture);
                    if (slimPpi == 0 || (slimPpi >= 72 && slimPpi <= 600)) s.SlimPpi = slimPpi;
                    int slimQuality = Convert.ToInt32(k.GetValue("SlimQuality", 80), CultureInfo.InvariantCulture);
                    if (slimQuality >= 30 && slimQuality <= 100) s.SlimQuality = slimQuality;
                    s.SlimToJpeg = Convert.ToInt32(k.GetValue("SlimToJpeg", 1), CultureInfo.InvariantCulture) != 0;
                    s.SizeLockRatio = Convert.ToInt32(k.GetValue("SizeLockRatio", 0), CultureInfo.InvariantCulture) != 0;
                    s.ShapeLockRatio = Convert.ToInt32(k.GetValue("ShapeLockRatio", 1), CultureInfo.InvariantCulture) != 0;
                    double gap;
                    if (double.TryParse(Convert.ToString(k.GetValue("MatrixGapX", "0.5"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out gap) && gap >= -10 && gap <= 50) s.MatrixGapX = gap;
                    if (double.TryParse(Convert.ToString(k.GetValue("MatrixGapY", "0.5"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out gap) && gap >= -10 && gap <= 50) s.MatrixGapY = gap;
                    s.MatrixByPosition = Convert.ToInt32(k.GetValue("MatrixByPosition", 0), CultureInfo.InvariantCulture) != 0;
                    int cut = Convert.ToInt32(k.GetValue("CutColumns", 3), CultureInfo.InvariantCulture);
                    if (cut >= 1 && cut <= MatrixCut.MaxCount) s.CutColumns = cut;
                    cut = Convert.ToInt32(k.GetValue("CutRows", 3), CultureInfo.InvariantCulture);
                    if (cut >= 1 && cut <= MatrixCut.MaxCount) s.CutRows = cut;
                    double step;
                    if (double.TryParse(Convert.ToString(k.GetValue("SpinStep", "15"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out step)
                        && step >= 0.1 && step <= 180) s.SpinStep = step;
                    s.DepthKeepBottom = Convert.ToInt32(k.GetValue("DepthKeepBottom", 0), CultureInfo.InvariantCulture) != 0;
                    s.ContinuousScroll = Convert.ToInt32(k.GetValue("ContinuousScroll", 0), CultureInfo.InvariantCulture) != 0;
                    float symbol;
                    if (float.TryParse(Convert.ToString(k.GetValue("SymbolWeight", "1.5"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out symbol)
                        && symbol >= 0.25f && symbol <= 6) s.SymbolWeight = symbol;
                    if (float.TryParse(Convert.ToString(k.GetValue("SymbolScale", "1"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out symbol)
                        && symbol >= 0.25f && symbol <= 4) s.SymbolScale = symbol;
                    if (double.TryParse(Convert.ToString(k.GetValue("StackGap", "10"), CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out gap)
                        && gap >= -ThreeDSelection.MaxHeight && gap <= ThreeDSelection.MaxHeight) s.StackGap = gap;
                    int dpi = Convert.ToInt32(k.GetValue("Dpi", 300), CultureInfo.InvariantCulture);
                    if (dpi >= 48 && dpi <= 1200) s.Dpi = dpi;
                    Color c;
                    if (TryParseHex(Convert.ToString(k.GetValue("Color", "FFFFFF"), CultureInfo.InvariantCulture), out c)) s.Color = c;
                }
            }
            catch { }
            return s;
        }

        public void Save()
        {
            try
            {
                using (RegistryKey k = Registry.CurrentUser.CreateSubKey(KeyPath))
                {
                    k.SetValue("Transparent", Transparent ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("OpenFolder", OpenFolder ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("LastDir", LastDir ?? "", RegistryValueKind.String);
                    k.SetValue("Dpi", Dpi, RegistryValueKind.DWord);
                    k.SetValue("ImageJpeg", ImageJpeg ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("AlignToObject", AlignToObject ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("RecentColors", string.Join(",", RecentColors.ConvertAll(ToHex).ToArray()), RegistryValueKind.String);
                    k.SetValue("RecentFonts", RecentFonts.ToArray(), RegistryValueKind.MultiString);
                    k.SetValue("Color", ToHex(Color), RegistryValueKind.String);
                    k.SetValue("FillColor", ToHex(FillColor), RegistryValueKind.String);
                    k.SetValue("FillNone", FillNone ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("OutlineColor", ToHex(OutlineColor), RegistryValueKind.String);
                    k.SetValue("OutlineNone", OutlineNone ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("TextColor", ToHex(TextColor), RegistryValueKind.String);
                    k.SetValue("OutlineWeight", OutlineWeight.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("OutlineDash", OutlineDash, RegistryValueKind.DWord);
                    k.SetValue("OutlineCap", OutlineCap, RegistryValueKind.DWord);
                    k.SetValue("SlimPpi", SlimPpi, RegistryValueKind.DWord);
                    k.SetValue("SlimQuality", SlimQuality, RegistryValueKind.DWord);
                    k.SetValue("SlimToJpeg", SlimToJpeg ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("SizeLockRatio", SizeLockRatio ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("ShapeLockRatio", ShapeLockRatio ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("MatrixGapX", MatrixGapX.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("MatrixGapY", MatrixGapY.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("MatrixByPosition", MatrixByPosition ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("CutColumns", CutColumns, RegistryValueKind.DWord);
                    k.SetValue("CutRows", CutRows, RegistryValueKind.DWord);
                    k.SetValue("SpinStep", SpinStep.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("DepthKeepBottom", DepthKeepBottom ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("ContinuousScroll", ContinuousScroll ? 1 : 0, RegistryValueKind.DWord);
                    k.SetValue("SymbolWeight", SymbolWeight.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("SymbolScale", SymbolScale.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                    k.SetValue("StackGap", StackGap.ToString("0.##", CultureInfo.InvariantCulture), RegistryValueKind.String);
                }
            }
            catch { }
        }

        public static string ToHex(Color c)
        {
            return string.Format(CultureInfo.InvariantCulture, "{0:X2}{1:X2}{2:X2}", c.R, c.G, c.B);
        }

        public static bool TryParseHex(string hex, out Color c)
        {
            c = Color.White;
            if (hex == null) return false;
            hex = hex.Trim().TrimStart('#');
            int v;
            if (hex.Length != 6 || !int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out v)) return false;
            c = Color.FromArgb((v >> 16) & 0xFF, (v >> 8) & 0xFF, v & 0xFF);
            return true;
        }
    }
}
