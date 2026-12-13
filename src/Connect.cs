using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

[assembly: AssemblyTitle("PptSelectionExport")]
[assembly: AssemblyDescription("PowerPoint add-in: export the selected objects as PDF / SVG / PNG / JPG, and align, rotate, merge or restyle them")]
[assembly: AssemblyProduct("Litchi PPT Tool")]
[assembly: AssemblyVersion("1.12.10.0")]
[assembly: AssemblyFileVersion("1.12.10.0")]
[assembly: ComVisible(false)]

namespace PptSelectionExport
{
    // ---- the classic COM add-in contract (same IID as Extensibility.IDTExtensibility2)
    public enum ext_ConnectMode { ext_cm_AfterStartup = 0, ext_cm_Startup = 1, ext_cm_External = 2, ext_cm_CommandLine = 3 }
    public enum ext_DisconnectMode { ext_dm_HostShutdown = 0, ext_dm_UserClosed = 1 }

    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([In, MarshalAs(UnmanagedType.IDispatch)] object Application, [In] ext_ConnectMode ConnectMode, [In, MarshalAs(UnmanagedType.IDispatch)] object AddInInst, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection([In] ext_DisconnectMode RemoveMode, [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    /// <summary>The add-in: owns the "Litchi" ribbon tab and reacts to its buttons.</summary>
    [ComVisible(true)]
    [Guid("A0181EA2-7061-43C3-9086-B72894478235")]
    [ProgId("PptSelectionExport.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private enum Kind { Pdf, Svg, Image }

        private static readonly int[] DpiChoices = { 96, 150, 200, 300, 600 };

        private PowerPoint.Application _app;
        private ContinuousScroll _scroll;
        private readonly FontCatalog _fontCatalog = new FontCatalog();
        private Office.IRibbonUI _ribbon;
        private Settings _settings = Settings.Load();

        // the symbol library: a task pane per document window, or a window of its own where Office makes no task pane
        private Office.ICTPFactory _ctpFactory;
        private readonly Dictionary<int, Office.CustomTaskPane> _libraryPanes = new Dictionary<int, Office.CustomTaskPane>();
        private SymbolWindow _libraryWindow;

        // ------------------------------------------------------------ add-in lifetime

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            _app = (PowerPoint.Application)Application;
            try
            {
                // follow the display language of Office, not of Windows
                int lcid = _app.LanguageSettings.LanguageID[Office.MsoAppLanguageID.msoLanguageIDUI];
                Strings.Chinese = Strings.IsChineseLcid(lcid);
            }
            catch { }
            if (_settings.ContinuousScroll) SetContinuousScroll(true);
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            Microsoft.Win32.SystemEvents.InstalledFontsChanged -= _fontCatalog.Invalidate;
            if (_scroll != null) { _scroll.Dispose(); _scroll = null; }
            foreach (Office.CustomTaskPane ctp in _libraryPanes.Values) { try { ctp.Delete(); } catch { } }
            _libraryPanes.Clear();
            if (_libraryWindow != null) { try { _libraryWindow.Dispose(); } catch { } _libraryWindow = null; }
            _ctpFactory = null;
            _ribbon = null;
            _app = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        // ------------------------------------------------------------ ribbon

        public string GetCustomUI(string RibbonID)
        {
            string xml;
            using (Stream s = typeof(Connect).Assembly.GetManifestResourceStream("PptSelectionExport.Ribbon.xml"))
            using (var r = new StreamReader(s, Encoding.UTF8))
                xml = r.ReadToEnd();
            return Regex.Replace(xml, @"\{\{([a-z.]+)\}\}", m => SecurityElement.Escape(Strings.T(m.Groups[1].Value)));
        }

        public void OnRibbonLoad(Office.IRibbonUI ribbon)
        {
            if (_ribbon == null)
                Microsoft.Win32.SystemEvents.InstalledFontsChanged += _fontCatalog.Invalidate;
            _ribbon = ribbon;
            _fontCatalog.GetNamesAsync();
        }

        public object GetImage(Office.IRibbonControl control)
        {
            try
            {
                Bitmap bmp;
                AlignCommand cmd;
                TransformCommand turn;
                MergeCommand merge;
                OrderCommand order;
                if (AlignButtons.TryGetValue(control.Id, out cmd)) bmp = Icons.Align(cmd, 16);
                else if (OrderButtons.TryGetValue(control.Id, out order)) bmp = Icons.Order(order, 16);
                else if (TransformButtons.TryGetValue(control.Id, out turn)) bmp = Icons.Transform(turn, 16);
                else if (MergeButtons.TryGetValue(control.Id, out merge)) bmp = Icons.Merge(merge, 16);
                else switch (control.Id)
                {
                    case "btnPdf": bmp = Icons.Document("PDF", Color.FromArgb(212, 48, 40)); break;
                    case "btnSvg": bmp = Icons.Document("SVG", Color.FromArgb(234, 138, 20)); break;
                    case "btnImage": bmp = Icons.Document("PNG", Color.FromArgb(30, 136, 90)); break;
                    case "btnSlim": bmp = Icons.Slim(); break;
                    case "btnGlobalFonts": bmp = Icons.GlobalFonts(); break;
                    case "grpAbout":
                    case "btnAbout": bmp = Icons.About(); break;
                    case "grpLibrary":
                    case "btnLibrary": bmp = Icons.Library(); break;
                    case "grpSlide": bmp = Icons.SlideSize(); break;
                    case "grpFile": bmp = Icons.Slim(); break;
                    case "btnSlideSize": bmp = Icons.SlideSize(); break;
                    case "tglContinuous": bmp = Icons.ContinuousPages(); break;
                    case "btnMatrixLayout": bmp = Icons.MatrixLayoutGlyph(16); break;
                    case "btnMatrixCut": bmp = Icons.MatrixCutGlyph(16); break;
                    case "grpMatrix": bmp = Icons.MatrixLayoutGlyph(32); break;
                    case "grpShape": bmp = Icons.MatchCorners(32); break;
                    case "grpText": bmp = Icons.TextColor(_settings.TextColor, 32); break;
                    case "btnMatchCorners": bmp = Icons.MatchCorners(16); break;
                    case "mnuFont": bmp = Icons.FontGlyph(false, 16); break;
                    case "galFontSize": bmp = Icons.FontGlyph(true, 16); break;
                    case "galCornerRadius": bmp = Icons.CornerRadius(16); break;
                    case "btnShapeSize": bmp = Icons.SizeGlyph(SizeIcon.Resize, 16); break;
                    case "mnuUnifySize":
                    case "btnUnifyBoth": bmp = Icons.SizeGlyph(SizeIcon.Same, 16); break;
                    case "btnUnifyWidthRatio": bmp = Icons.SizeGlyph(SizeIcon.WidthRatio, 16); break;
                    case "btnUnifyHeightRatio": bmp = Icons.SizeGlyph(SizeIcon.HeightRatio, 16); break;
                    case "btnUnifyWidth": bmp = Icons.SizeGlyph(SizeIcon.Width, 16); break;
                    case "btnUnifyHeight": bmp = Icons.SizeGlyph(SizeIcon.Height, 16); break;
                    case "btnSpinXNeg": bmp = Icons.ThreeD(ThreeDIcon.SpinXLeft, 16); break;
                    case "btnSpinXPos": bmp = Icons.ThreeD(ThreeDIcon.SpinXRight, 16); break;
                    case "btnSpinYNeg": bmp = Icons.ThreeD(ThreeDIcon.SpinYUp, 16); break;
                    case "btnSpinYPos": bmp = Icons.ThreeD(ThreeDIcon.SpinYDown, 16); break;
                    case "btnSpinZNeg": bmp = Icons.ThreeD(ThreeDIcon.SpinZAnticlockwise, 16); break;
                    case "btnSpinZPos": bmp = Icons.ThreeD(ThreeDIcon.SpinZClockwise, 16); break;
                    case "galSpinStep": bmp = Icons.ThreeD(ThreeDIcon.Step, 16); break;
                    case "galDepth": bmp = Icons.ThreeD(ThreeDIcon.Depth, 16); break;
                    case "grpThreeD": bmp = Icons.ThreeD(ThreeDIcon.Depth, 32); break;
                    case "mnuHeight":
                    case "btnHeightSet": bmp = Icons.ThreeD(ThreeDIcon.Height, 16); break;
                    case "btnStack": bmp = Icons.ThreeD(ThreeDIcon.Stack, 16); break;
                    case "btnStackGap": bmp = Icons.ThreeD(ThreeDIcon.StackGap, 16); break;
                    case "btnHeightSame": bmp = Icons.ThreeD(ThreeDIcon.SameHeight, 16); break;
                    case "btnHeightCentre": bmp = Icons.ThreeD(ThreeDIcon.Centre, 16); break;
                    case "btnHeightOrder": bmp = Icons.ThreeD(ThreeDIcon.Order, 16); break;
                    case "tglTransparent": bmp = Icons.Checker(32); break;
                    case "tglColor": bmp = Icons.Swatch(_settings.Color, 32); break;
                    case "btnMoreColors": bmp = Icons.Palette(16); break;
                    case "tglAlignToObject": bmp = Icons.AlignToObject(16); break;
                    // shown when a group is collapsed
                    case "grpAlign": bmp = Icons.Align(AlignCommand.Left, 32); break;
                    case "grpRotate": bmp = Icons.Transform(TransformCommand.RotateRight, 32); break;
                    case "grpMerge": bmp = Icons.Merge(MergeCommand.Union, 32); break;
                    case "grpOrder": bmp = Icons.Order(OrderCommand.BringToFront, 32); break;
                    // shape style: the buttons show what they applied last
                    case "galFill": bmp = Icons.StyleColor(false, _settings.FillNone ? (Color?)null : _settings.FillColor, 16); break;
                    case "galOutline": bmp = Icons.StyleColor(true, _settings.OutlineNone ? (Color?)null : _settings.OutlineColor, 16); break;
                    case "galText": bmp = Icons.TextColor(_settings.TextColor, 16); break;
                    case "galWeight": bmp = Icons.Weight(16); break;
                    case "galDash": bmp = Icons.Dashes(16); break;
                    case "galCap": bmp = Icons.Cap(16); break;
                    case "btnFillNone":
                    case "btnOutlineNone": bmp = Icons.NoColor(16); break;
                    case "btnFillMore":
                    case "btnOutlineMore":
                    case "btnTextMore": bmp = Icons.Palette(16); break;
                    case "btnFillPick":
                    case "btnOutlinePick":
                    case "btnTextPick": bmp = Icons.Eyedropper(16); break;
                    case "btnFontGrow": bmp = Icons.FontStep(true, 16); break;
                    case "btnFontShrink": bmp = Icons.FontStep(false, 16); break;
                    case "grpStyle": bmp = Icons.StyleColor(false, _settings.FillColor, 32); break;
                    default:
                        Color c;
                        if (!Settings.TryParseHex(control.Tag, out c)) return null;
                        bmp = Icons.Swatch(c, 16);
                        break;
                }
                using (bmp) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public bool GetPressed(Office.IRibbonControl control)
        {
            switch (control.Id)
            {
                case "tglTransparent": return _settings.Transparent;
                case "tglColor": return !_settings.Transparent;
                case "chkOpenFolder": return _settings.OpenFolder;
                case "tglAlignToObject": return _settings.AlignToObject;
                case "tglContinuous": return _settings.ContinuousScroll;
            }
            return false;
        }

        public string GetColorSupertip(Office.IRibbonControl control)
        {
            return Strings.T("color.super", Settings.ToHex(_settings.Color));
        }

        /// <summary>The two background buttons behave like radio buttons.</summary>
        public void OnBackgroundMode(Office.IRibbonControl control, bool pressed)
        {
            _settings.Transparent = control.Id == "tglTransparent";
            _settings.Save();
            Refresh();
        }

        public void OnPresetColor(Office.IRibbonControl control)
        {
            Color c;
            if (!Settings.TryParseHex(control.Tag, out c)) return;
            SetColor(c);
        }

        public void OnPickColor(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            using (var dlg = new ColorPickerForm(_settings.Color, _settings.RecentColors, owner))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                _settings.AddRecent(dlg.SelectedColor);
                SetColor(dlg.SelectedColor);
            }
        }

        public int GetDpiIndex(Office.IRibbonControl control)
        {
            int i = Array.IndexOf(DpiChoices, _settings.Dpi);
            return i >= 0 ? i : Array.IndexOf(DpiChoices, 300);
        }

        public void OnDpiChanged(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex < 0 || selectedIndex >= DpiChoices.Length) return;
            _settings.Dpi = DpiChoices[selectedIndex];
            _settings.Save();
        }

        public void OnOption(Office.IRibbonControl control, bool pressed)
        {
            if (control.Id == "chkOpenFolder") _settings.OpenFolder = pressed;
            _settings.Save();
        }

        private void SetColor(Color c)
        {
            _settings.Color = Color.FromArgb(255, c);
            _settings.Transparent = false;     // choosing a colour means "use it"
            _settings.Save();
            Refresh();
        }

        private void Refresh()
        {
            if (_ribbon != null)
            {
                try { _ribbon.Invalidate(); } catch { }
            }
        }

        // ------------------------------------------------------------ export

        public void OnExportPdf(Office.IRibbonControl control) { Export(Kind.Pdf); }
        public void OnExportSvg(Office.IRibbonControl control) { Export(Kind.Svg); }
        public void OnExportImage(Office.IRibbonControl control) { Export(Kind.Image); }

        private void Export(Kind kind)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title", "msg.nowindow", "msg.noselection", out win, out sel, out isChild);
                if (range == null) return;

                PowerPoint.Presentation pres = win.Presentation;
                PowerPoint.Slide slide = null;
                try { slide = sel.SlideRange[1]; } catch { }
                if (kind == Kind.Pdf && slide == null)
                {
                    Info(owner, Strings.T("msg.pdfneedsslide"));
                    return;
                }

                string path = AskPath(owner, kind, pres, slide);
                if (path == null) return;

                var bg = new BackgroundOptions { Transparent = _settings.Transparent, Color = _settings.Color };
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try
                {
                    switch (kind)
                    {
                        case Kind.Pdf:
                            Exporter.ExportPdf(_app, pres, slide, range, isChild, path, bg);
                            break;
                        case Kind.Svg:
                            Exporter.ExportSvg(_app, pres, slide, range, isChild, path, bg);
                            break;
                        default:
                            string ext = Path.GetExtension(path).ToLowerInvariant();
                            bool jpeg = ext == ".jpg" || ext == ".jpeg";
                            Exporter.ExportImage(range, pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight, path, bg, _settings.Dpi, jpeg);
                            break;
                    }
                }
                finally { Cursor.Current = old; }

                _settings.LastDir = Path.GetDirectoryName(path);
                _settings.Save();
                if (_settings.OpenFolder)
                {
                    try { Process.Start("explorer.exe", "/select,\"" + path + "\""); } catch { }
                }
            }
            catch (Exception ex)
            {
                string msg = ex.Message;
                if (ex is IOException || ex is UnauthorizedAccessException || ex is ExternalException) msg += Strings.T("msg.locked");
                MessageBox.Show(owner, Strings.T("msg.failed", msg), Strings.T("title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private string AskPath(IWin32Window owner, Kind kind, PowerPoint.Presentation pres, PowerPoint.Slide slide)
        {
            string name = Strings.T("name.selection");
            try
            {
                name = Path.GetFileNameWithoutExtension(pres.Name);
                if (slide != null) name += "_P" + slide.SlideIndex;
            }
            catch { }
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');

            string dir = _settings.LastDir;
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
            {
                dir = null;
                try
                {
                    string p = pres.Path;
                    if (!string.IsNullOrEmpty(p) && p.IndexOf("://", StringComparison.Ordinal) < 0 && Directory.Exists(p)) dir = p;
                }
                catch { }
                if (dir == null) dir = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
            }

            using (var dlg = new SaveFileDialog())
            {
                switch (kind)
                {
                    case Kind.Pdf: dlg.Title = Strings.T("dlg.pdf"); dlg.Filter = Strings.T("filter.pdf"); dlg.DefaultExt = "pdf"; break;
                    case Kind.Svg: dlg.Title = Strings.T("dlg.svg"); dlg.Filter = Strings.T("filter.svg"); dlg.DefaultExt = "svg"; break;
                    default:
                        dlg.Title = Strings.T("dlg.img");
                        dlg.Filter = Strings.T("filter.img");
                        dlg.FilterIndex = _settings.ImageJpeg ? 2 : 1;
                        dlg.DefaultExt = _settings.ImageJpeg ? "jpg" : "png";
                        break;
                }
                dlg.AddExtension = true;
                dlg.OverwritePrompt = true;
                dlg.InitialDirectory = dir;
                dlg.FileName = name;
                if (dlg.ShowDialog(owner) != DialogResult.OK) return null;

                string path = dlg.FileName;
                if (kind == Kind.Image)
                {
                    // the chosen file type wins; make the extension agree with it
                    bool jpeg = dlg.FilterIndex == 2;
                    string ext = Path.GetExtension(path).ToLowerInvariant();
                    if (ext == ".png") jpeg = false;
                    else if (ext == ".jpg" || ext == ".jpeg") jpeg = true;
                    else path += jpeg ? ".jpg" : ".png";
                    _settings.ImageJpeg = jpeg;
                }
                return path;
            }
        }

        // ------------------------------------------------------------ corners and font

        private static readonly float[] CornerRadii = { 0, 2, 4, 6, 8, 12, 16 };

        public int GetRadiusCount(Office.IRibbonControl control) { return CornerRadii.Length; }
        public string GetRadiusId(Office.IRibbonControl control, int index) { return "radius" + index; }
        public string GetRadiusLabel(Office.IRibbonControl control, int index) { return StyleTools.FormatWeight(CornerRadii[index]); }

        public object GetRadiusImage(Office.IRibbonControl control, int index)
        {
            try
            {
                using (Bitmap bmp = Icons.RadiusSample(CornerRadii[index])) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public void OnRadiusPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex >= 0 && selectedIndex < CornerRadii.Length)
                ApplyCorners(false, CornerRadii[selectedIndex]);
        }

        /// <summary>"Custom Radius…" under the list, and "Match Corners".</summary>
        public void OnCorners(Office.IRibbonControl control)
        {
            ApplyCorners(control.Id == "btnMatchCorners", null);
        }

        /// <param name="match">Give every rounded rectangle the radius of the first one selected.</param>
        /// <param name="preset">The radius picked in the list; null asks for one.</param>
        private void ApplyCorners(bool match, float? preset)
        {
            IWin32Window owner = Owner();
            try
            {
                string selectionTip = match ? "corner.selecttwo" : "corner.select";
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                var range = SelectedShapes(owner, "corner.title", "msg.shape.nowindow", selectionTip, out win, out sel, out isChild);
                if (range == null) return;

                var corners = new CornerSelection(range, !match);
                if (corners.Count < (match ? 2 : 1))
                {
                    Info(owner, Strings.T(selectionTip), "corner.title");
                    return;
                }

                float radius = preset ?? corners.FirstRadius;
                if (!match && !preset.HasValue)
                {
                    float max = corners.MaximumRadius;
                    using (var dlg = new NumberForm(Strings.T("corner.title"), Strings.T("corner.caption"),
                                                    Strings.T("corner.hint", NumberForm.Format((float)Math.Floor(max * 100) / 100)),
                                                    0f, max, 1f, Math.Min(radius, max), owner))
                    {
                        if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                        radius = dlg.Value;
                    }
                }
                float applied = corners.Apply(radius, StartUndoEntry);
                if (applied < radius - 0.005f)
                    Info(owner, Strings.T("corner.limited", NumberForm.Format(radius), NumberForm.Format(applied)), "corner.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("corner.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------ width and height, same size

        /// <summary>Width and Height: a window with the size of the selection, previewed on the slide while typing; one undo step.</summary>
        public void OnShapeSize(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "shapesize.title", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                var shapes = new ShapeSizeSelection(range);
                bool accepted = false;
                int skipped = 0;
                try
                {
                    using (var dlg = new ShapeSizeForm(shapes, _settings, owner))
                    {
                        ShapeSizeForm form = dlg;
                        dlg.SizeTyped += delegate
                        {
                            SizeEntry w, h;
                            bool keep, lead;
                            if (!form.TryGet(out w, out h, out keep, out lead)) return;
                            shapes.Resize(w, h, keep, lead, StartUndoEntry);
                            HostIdle.Soon();            // the shapes have changed: have the slide show it now
                        };
                        dlg.KeepClear = OnScreen(win, shapes.Extent());
                        accepted = dlg.ShowDialog(owner) == DialogResult.OK;
                        if (accepted)
                        {
                            SizeEntry w, h;
                            bool keep, lead;
                            if (dlg.TryGet(out w, out h, out keep, out lead)) skipped = shapes.Resize(w, h, keep, lead, StartUndoEntry);
                            _settings.ShapeLockRatio = dlg.KeepRatio;
                            _settings.Save();
                        }
                    }
                }
                finally
                {
                    if (!accepted && shapes.Changed)
                    {
                        // The preview started an undo step. Undoing it puts the shapes back and leaves no empty
                        // step behind (a first Ctrl+Z that seems to do nothing); if that did not, put them back by hand.
                        try { _app.CommandBars.ExecuteMso("Undo"); } catch { }
                        if (!shapes.AsBefore()) shapes.Restore();
                    }
                }
                if (skipped > 0) Info(owner, Strings.T("shapesize.skipped", skipped), "shapesize.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("shapesize.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static readonly Dictionary<string, UnifyMode> UnifyButtons = new Dictionary<string, UnifyMode>
        {
            { "btnUnifyBoth", UnifyMode.Both }, { "btnUnifyWidthRatio", UnifyMode.WidthKeepRatio }, { "btnUnifyHeightRatio", UnifyMode.HeightKeepRatio },
            { "btnUnifyWidth", UnifyMode.WidthOnly }, { "btnUnifyHeight", UnifyMode.HeightOnly },
        };

        /// <summary>Same Size: the selected shapes as large as the first one selected, as one undo step.</summary>
        public void OnUnifySize(Office.IRibbonControl control)
        {
            UnifyMode mode;
            if (!UnifyButtons.TryGetValue(control.Id, out mode)) return;
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "unify.title", "msg.shape.nowindow", "unify.selecttwo", out win, out sel, out isChild);
                if (range == null) return;
                var shapes = new ShapeSizeSelection(range);
                if (shapes.Count < 2)
                {
                    Info(owner, Strings.T("unify.selecttwo"), "unify.title");
                    return;
                }
                int skipped;
                try { skipped = shapes.Unify(mode, StartUndoEntry); }
                catch { shapes.Restore(); throw; }
                if (skipped < 0) Info(owner, Strings.T("unify.noref"), "unify.title");
                else if (skipped > 0) Info(owner, Strings.T("shapesize.skipped", skipped), "unify.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("unify.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------ 3-D: turning about the object's own axes, thickness, height

        private static readonly double[] SpinSteps = { 1, 5, 10, 15, 30, 45, 90 };
        private static readonly float[] DepthPresets = { 0, 2, 5, 10, 20, 36, 50, 100 };

        /// <summary>The Step list: the usual angles, and the one typed under Other Angle… in its place among them.</summary>
        private List<double> StepList()
        {
            var list = new List<double>(SpinSteps);
            if (!list.Exists(a => Math.Abs(a - _settings.SpinStep) < 0.005))
            {
                list.Add(_settings.SpinStep);
                list.Sort();
            }
            return list;
        }

        public int GetSpinStepCount(Office.IRibbonControl control) { return StepList().Count; }
        public string GetSpinStepId(Office.IRibbonControl control, int index) { return "spinStep" + index; }

        public string GetSpinStepLabel(Office.IRibbonControl control, int index)
        {
            List<double> list = StepList();
            return index >= 0 && index < list.Count ? NumberForm.Format((float)list[index]) + "°" : "";
        }

        public int GetSpinStepIndex(Office.IRibbonControl control)
        {
            return StepList().FindIndex(a => Math.Abs(a - _settings.SpinStep) < 0.005);
        }

        public string GetSpinStepSupertip(Office.IRibbonControl control)
        {
            return Strings.T("spin.step.super", NumberForm.Format((float)_settings.SpinStep));
        }

        public void OnSpinStepPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            List<double> list = StepList();
            if (selectedIndex < 0 || selectedIndex >= list.Count) return;
            SetSpinStep(list[selectedIndex]);
        }

        /// <summary>Other Angle…: any step from 0.1° to 180°.</summary>
        public void OnSpinStepMore(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            using (var dlg = new NumberForm(Strings.T("spin.step.title"), Strings.T("spin.step.caption"), Strings.T("spin.step.hint"),
                                            0.1f, 180f, 1f, (float)_settings.SpinStep, owner))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                SetSpinStep(Math.Round(dlg.Value, 2));
            }
        }

        private void SetSpinStep(double degrees)
        {
            _settings.SpinStep = Math.Max(0.1, Math.Min(180, degrees));
            _settings.Save();
            RefreshStyle("galSpinStep");           // the mark in the list and the angle in the tooltip
        }

        /// <summary>
        /// The six turning buttons: the axis, and +1 for the way PowerPoint's own angle grows
        /// (X: the face turns right, Y: down, Z: clockwise), −1 for the other way.
        /// </summary>
        private static readonly Dictionary<string, KeyValuePair<SpinAxis, int>> SpinButtons = new Dictionary<string, KeyValuePair<SpinAxis, int>>
        {
            { "btnSpinXNeg", new KeyValuePair<SpinAxis, int>(SpinAxis.X, -1) }, { "btnSpinXPos", new KeyValuePair<SpinAxis, int>(SpinAxis.X, 1) },
            { "btnSpinYNeg", new KeyValuePair<SpinAxis, int>(SpinAxis.Y, -1) }, { "btnSpinYPos", new KeyValuePair<SpinAxis, int>(SpinAxis.Y, 1) },
            { "btnSpinZNeg", new KeyValuePair<SpinAxis, int>(SpinAxis.Z, -1) }, { "btnSpinZPos", new KeyValuePair<SpinAxis, int>(SpinAxis.Z, 1) },
        };

        /// <summary>Turn X / Y / Z, one way or the other: every selected object turns one step about its own axis, as one undo step.</summary>
        public void OnSpin(Office.IRibbonControl control)
        {
            KeyValuePair<SpinAxis, int> turn;
            if (!SpinButtons.TryGetValue(control.Id, out turn)) return;
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "spin.title", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                var objects = new ThreeDSelection(range);
                int skipped = objects.Spin(turn.Key, turn.Value * _settings.SpinStep, StartUndoEntry);
                if (skipped > 0) Info(owner, Strings.T("spin.skipped", skipped), "spin.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("spin.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public int GetDepthCount(Office.IRibbonControl control) { return DepthPresets.Length; }
        public string GetDepthId(Office.IRibbonControl control, int index) { return "depth" + index; }
        public string GetDepthLabel(Office.IRibbonControl control, int index) { return StyleTools.FormatWeight(DepthPresets[index]); }

        public object GetDepthImage(Office.IRibbonControl control, int index)
        {
            try
            {
                using (Bitmap bmp = Icons.DepthSample(DepthPresets[index])) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public void OnDepthPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex >= 0 && selectedIndex < DepthPresets.Length) ApplyDepth(DepthPresets[selectedIndex]);
        }

        public void OnDepthMore(Office.IRibbonControl control) { ApplyDepth(null); }

        /// <param name="preset">The depth picked in the list; null opens the window.</param>
        private void ApplyDepth(float? preset)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "depth.title", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                var objects = new ThreeDSelection(range);
                if (preset.HasValue)
                {
                    objects.SetDepth(SizeEntry.Points(preset.Value), _settings.DepthKeepBottom, StartUndoEntry);
                    return;
                }
                double[] span = objects.DepthRange();
                string current = objects.Count == 1 ? Strings.T("depth.current", ThreeDSelection.Pt(objects.FirstDepth))
                    : Math.Abs(span[1] - span[0]) < 0.005 ? Strings.T("depth.current.same", objects.Count, ThreeDSelection.Pt(span[0]))
                    : Strings.T("depth.current.many", objects.Count, ThreeDSelection.Pt(span[0]), ThreeDSelection.Pt(span[1]));
                var spec = new ThreeDValueForm.Spec
                {
                    Title = Strings.T("depth.title"), Current = current, Caption = Strings.T("depth.caption"),
                    Hint = Strings.T(objects.Count > 1 ? "depth.hint.many" : "depth.hint"), Invalid = Strings.T("depth.invalid"),
                    Note = Strings.T("threed.note"), Warning = objects.AllFlat ? Strings.T("threed.flat") : null,
                    Check = Strings.T("depth.check"), CheckOn = _settings.DepthKeepBottom,
                    Start = objects.FirstDepth, Min = 0, Max = ThreeDSelection.MaxDepth, Percent = true,
                    Faces = (e, keepBottom) => objects.FirstFaces(SizeEntry.None, e, keepBottom),
                    FacesOf = objects.Count > 1 ? Strings.T("faces.first") : null,
                };
                ThreeDWindow(owner, win, objects, spec,
                    (form, e) => objects.SetDepth(e, form.Checked, StartUndoEntry),
                    form => { _settings.DepthKeepBottom = form.Checked; _settings.Save(); });
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("depth.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>The Height menu: set the height, stack (with or without gaps), same height, order by height.</summary>
        public void OnHeight(Office.IRibbonControl control)
        {
            string id = control.Id;
            string title = id == "btnStackGap" ? "stack.title" : "height.title";
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, title, "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                var objects = new ThreeDSelection(range);
                if (id != "btnHeightSet" && id != "btnHeightCentre" && objects.Count < 2)
                {
                    Info(owner, Strings.T("height.selecttwo"), title);
                    return;
                }
                switch (id)
                {
                    case "btnStack":
                        try { objects.Stack(0, StartUndoEntry); }
                        catch { objects.Restore(); throw; }
                        return;
                    case "btnHeightSame":
                        objects.SameHeight(StartUndoEntry);
                        return;
                    case "btnHeightCentre":
                        objects.CentreOnGround(StartUndoEntry);
                        return;
                    case "btnHeightOrder":
                        objects.ArrangeByHeight(StartUndoEntry);
                        return;
                }
                ThreeDValueForm.Spec spec;
                if (id == "btnStackGap")
                {
                    spec = new ThreeDValueForm.Spec
                    {
                        Title = Strings.T("stack.title"), Current = Strings.T("stack.current", objects.Count), Caption = Strings.T("stack.caption"),
                        Hint = Strings.T("stack.hint"), Invalid = Strings.T("stack.invalid"), Note = Strings.T("threed.note"),
                        Warning = objects.AllFlat ? Strings.T("threed.flat") : null,
                        Start = _settings.StackGap, StartGiven = true, Min = -ThreeDSelection.MaxHeight, Max = ThreeDSelection.MaxHeight,
                    };
                    ThreeDWindow(owner, win, objects, spec,
                        (form, e) => objects.Stack(e.Given ? e.Value : 0, StartUndoEntry),
                        form =>
                        {
                            SizeEntry e;
                            if (form.TryGet(out e)) { _settings.StackGap = e.Given ? e.Value : 0; _settings.Save(); }
                        });
                    return;
                }
                double[] span = objects.HeightRange();
                double[] faces = objects.FirstFaces(SizeEntry.None, SizeEntry.None, false);
                string current = objects.Count == 1 ? Strings.T("height.current", ThreeDSelection.Pt(faces[0]), ThreeDSelection.Pt(faces[1]))
                    : Math.Abs(span[1] - span[0]) < 0.005 ? Strings.T("height.current.same", objects.Count, ThreeDSelection.Pt(span[0]))
                    : Strings.T("height.current.many", objects.Count, ThreeDSelection.Pt(span[0]), ThreeDSelection.Pt(span[1]), ThreeDSelection.Pt(objects.FirstHeight));
                spec = new ThreeDValueForm.Spec
                {
                    Title = Strings.T("height.title"), Current = current, Caption = Strings.T("height.caption"),
                    Hint = Strings.T(objects.Count > 1 ? "height.hint.many" : "height.hint"), Invalid = Strings.T("height.invalid"),
                    Note = Strings.T("threed.note"), Warning = objects.AllFlat ? Strings.T("threed.flat") : null,
                    Start = objects.FirstHeight, Min = -ThreeDSelection.MaxHeight, Max = ThreeDSelection.MaxHeight,
                    Faces = (e, keepBottom) => objects.FirstFaces(e, SizeEntry.None, false),
                    FacesOf = objects.Count > 1 ? Strings.T("faces.first") : null,
                };
                ThreeDWindow(owner, win, objects, spec, (form, e) => objects.MoveTo(e.Given ? e.Value : objects.FirstHeight, StartUndoEntry), null);
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T(title), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// Shows one of the 3-D windows, with the objects following on the slide while the user types.
        /// OK applies the value once more (and <paramref name="accepted"/> remembers the settings);
        /// Cancel takes the preview's undo step back.
        /// </summary>
        private void ThreeDWindow(IWin32Window owner, PowerPoint.DocumentWindow win, ThreeDSelection objects, ThreeDValueForm.Spec spec,
                                  Action<ThreeDValueForm, SizeEntry> apply, Action<ThreeDValueForm> accepted)
        {
            bool ok = false;
            try
            {
                using (var dlg = new ThreeDValueForm(spec, owner))
                {
                    ThreeDValueForm form = dlg;
                    dlg.ValueTyped += delegate
                    {
                        SizeEntry e;
                        if (!form.TryGet(out e)) return;
                        apply(form, e);
                        HostIdle.Soon();            // the objects have changed: have the slide show it now
                    };
                    double[] extent = objects.Extent();
                    if (extent != null) dlg.KeepClear = OnScreen(win, extent);
                    ok = dlg.ShowDialog(owner) == DialogResult.OK;
                    if (ok)
                    {
                        SizeEntry e;
                        if (dlg.TryGet(out e)) apply(dlg, e);
                        if (accepted != null) accepted(dlg);
                    }
                }
            }
            finally
            {
                if (!ok && objects.Changed)
                {
                    // as in the Width and Height window: undo the preview's step, by hand if that did not do it
                    try { _app.CommandBars.ExecuteMso("Undo"); } catch { }
                    if (!objects.AsBefore()) objects.Restore();
                }
            }
        }

        // ------------------------------------------------------------ continuous scroll

        public void OnContinuousScroll(Office.IRibbonControl control, bool pressed)
        {
            _settings.ContinuousScroll = pressed;
            _settings.Save();
            SetContinuousScroll(pressed);
        }

        private void SetContinuousScroll(bool on)
        {
            try
            {
                if (on)
                {
                    if (_scroll == null) _scroll = new ContinuousScroll(_app);
                    _scroll.Enable();
                }
                else if (_scroll != null) _scroll.Disable();
            }
            catch { }
        }

        /// <summary>The selection a font command works on, after saying why when there is none.</summary>
        private PowerPoint.Selection FontSelection(IWin32Window owner, string titleKey, out TextSelection.Target target)
        {
            target = TextSelection.Target.None;
            PowerPoint.Selection selection = null;
            try { selection = _app.ActiveWindow.Selection; }
            catch (COMException) { }
            if (selection != null) target = TextSelection.Classify(_app, selection);
            if (target == TextSelection.Target.None) Info(owner, Strings.T("font.select"), titleKey);
            else if (target == TextSelection.Target.PowerPoint) OpenFontDialog();
            return target == TextSelection.Target.Text ? selection : null;
        }

        /// <summary>PowerPoint's own Font window: for charts and SmartArt, and for separate Latin and Asian fonts.</summary>
        private void OpenFontDialog()
        {
            try
            {
                if (_app.CommandBars.GetEnabledMso("FontDialogPowerPoint")) _app.CommandBars.ExecuteMso("FontDialogPowerPoint");
            }
            catch (COMException) { }
        }

        /// <summary>"Font" is a drop-down menu (so that the ribbon draws its arrow) whose list is the add-in's own.</summary>
        public string GetFontMenu(Office.IRibbonControl control)
        {
            return RibbonPopup.FromMenu(OpenFontList);
        }

        private void OpenFontList()
        {
            IWin32Window owner = Owner();
            try
            {
                // The list opens whatever is selected, as the ribbon's own lists do; what is selected
                // is looked at when a font is chosen (ApplyTypeface says so if it is nothing with text).
                PowerPoint.Selection selection = null;
                try { selection = _app.ActiveWindow.Selection; }
                catch (COMException) { }
                var picker = new TypefacePicker(_fontCatalog.GetNamesAsync(), selection != null ? CurrentTypeface(selection) : null,
                                                _settings.RecentFonts, ApplyTypeface, OpenFontDialog);
                picker.Open(owner);
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("font.label"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>What the font list calls when a font is chosen: the selection may have changed since the list opened.</summary>
        private void ApplyTypeface(TypefaceName face)
        {
            IWin32Window owner = Owner();
            try
            {
                TextSelection.Target target;
                PowerPoint.Selection selection = FontSelection(owner, "font.label", out target);
                if (selection == null) return;
                if (!TextFontTools.TryApply(selection, face, StartUndoEntry)) { OpenFontDialog(); return; }
                _settings.AddRecentFont(face.Name);
                _settings.Save();
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("font.label"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>The font of the selected text, to mark it in the list: its Latin font, else its Asian font; null for a theme font.</summary>
        private static string CurrentTypeface(PowerPoint.Selection selection)
        {
            try
            {
                Office.TextRange2 text;
                if (selection.Type == PowerPoint.PpSelectionType.ppSelectionText) text = selection.TextRange2;
                else if (selection.Type == PowerPoint.PpSelectionType.ppSelectionShapes)
                {
                    // not worth walking a whole selection just to mark a line in the list
                    var range = selection.HasChildShapeRange ? selection.ChildShapeRange : selection.ShapeRange;
                    if (range.Count != 1 || range[1].HasTextFrame != Office.MsoTriState.msoTrue) return null;
                    text = range[1].TextFrame2.TextRange;
                }
                else return null;
                foreach (string name in new[] { text.Font.NameAscii, text.Font.NameFarEast })
                    if (!string.IsNullOrEmpty(name) && name[0] != '+') return name;
                return null;
            }
            catch (COMException) { return null; }
        }

        public int GetFontSizeCount(Office.IRibbonControl control) { return TextSizeTools.Sizes.Length; }
        public string GetFontSizeId(Office.IRibbonControl control, int index) { return "size" + index; }
        public string GetFontSizeLabel(Office.IRibbonControl control, int index) { return NumberForm.Format(TextSizeTools.Sizes[index]); }

        public void OnFontSizePicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex >= 0 && selectedIndex < TextSizeTools.Sizes.Length) ApplyFontSize(TextSizeTools.Sizes[selectedIndex]);
        }

        /// <summary>"More Sizes…" under the list.</summary>
        public void OnFontSizeMore(Office.IRibbonControl control)
        {
            ApplyFontSize(null);
        }

        /// <param name="points">The size picked in the list; null asks for one.</param>
        private void ApplyFontSize(float? points)
        {
            IWin32Window owner = Owner();
            try
            {
                TextSelection.Target target;
                PowerPoint.Selection selection = FontSelection(owner, "fontsize.label", out target);
                if (selection == null) return;
                if (!points.HasValue)
                {
                    using (var dlg = new NumberForm(Strings.T("fontsize.title"), Strings.T("fontsize.caption"), Strings.T("fontsize.hint"),
                                                    TextSizeTools.MinSize, TextSizeTools.MaxSize, 1f, TextSizeTools.CurrentSize(selection), owner))
                    {
                        if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                        points = (float)Math.Round(dlg.Value * 10) / 10;       // PowerPoint keeps tenths of a point
                    }
                }
                if (!TextSizeTools.TryApply(selection, points.Value, StartUndoEntry)) OpenFontDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("fontsize.label"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// Increase and Decrease Font Size (under Text): every piece of the selected text one size up or
        /// down from its own, as one undo step; charts and SmartArt get PowerPoint's own command.
        /// </summary>
        public void OnFontStep(Office.IRibbonControl control)
        {
            bool up = control.Id == "btnFontGrow";
            string title = up ? "fontstep.grow" : "fontstep.shrink";
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.Selection selection = null;
                try { selection = _app.ActiveWindow.Selection; }
                catch (COMException) { }
                TextSelection.Target target = selection != null ? TextSelection.Classify(_app, selection) : TextSelection.Target.None;
                if (target == TextSelection.Target.None) { Info(owner, Strings.T("font.select"), title); return; }
                if (target == TextSelection.Target.Text && TextSizeTools.TryStep(selection, up, StartUndoEntry)) return;
                string command = up ? "FontSizeIncrease" : "FontSizeDecrease";
                try
                {
                    if (_app.CommandBars.GetEnabledMso(command)) _app.CommandBars.ExecuteMso(command);
                }
                catch (COMException) { }
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T(title), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>
        /// Presentation Fonts: a window with a Latin font, a Chinese font and which slides; they become the fonts of
        /// the text of those slides (with all of them, of the theme, masters and layouts too), as one undo step.
        /// </summary>
        public void OnGlobalFonts(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.Presentation pres = null;
                try { if (_app.Presentations.Count > 0) pres = _app.ActivePresentation; }
                catch (COMException) { }
                if (pres == null) { Info(owner, Strings.T("globalfont.nopres"), "globalfont.title"); return; }
                string latin, eastAsian;
                GlobalFonts.Current(pres, out latin, out eastAsian);
                TypefaceName[] installed = null;
                try { installed = _fontCatalog.GetNamesAsync().Result; }
                catch (AggregateException) { }      // the lists are then empty; a name can still be typed
                using (var dlg = new GlobalFontForm(installed, latin, eastAsian, pres.Slides.Count, owner))   // the slides as they are now
                {
                    if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                    Cursor before = Cursor.Current;
                    Cursor.Current = Cursors.WaitCursor;
                    try { GlobalFonts.Apply(pres, dlg.Latin, dlg.EastAsian, dlg.First, dlg.Last, GlobalFonts.KeepFor(installed), StartUndoEntry); }
                    finally { Cursor.Current = before; }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("globalfont.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------ matrix layout, matrix cut

        /// <summary>
        /// Lays the selected shapes out in rows and columns. The slide follows the window while the
        /// user tries values; cancelling puts the shapes back. All of it is one undo step.
        /// </summary>
        public void OnMatrixLayout(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "matrix.layout.title", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                var layout = new GridLayout(range);
                if (layout.Count < 2)
                {
                    Info(owner, Strings.T("msg.matrix.needtwo"), "matrix.layout.title");
                    return;
                }

                StartUndoEntry();
                bool accepted = false;
                int unmoved = 0;
                try
                {
                    using (var dlg = new MatrixForm(MatrixMode.Layout, layout.Count, null, _settings, owner))
                    {
                        MatrixForm form = dlg;
                        EventHandler preview = delegate { if (form.Valid) layout.Apply(form.Grid()); };
                        dlg.OptionsChanged += preview;
                        preview(dlg, EventArgs.Empty);          // what the window proposes when it opens
                        dlg.KeepClear = OnScreen(win, layout.Extent(dlg.Grid()));
                        accepted = dlg.ShowDialog(owner) == DialogResult.OK;
                        if (accepted) unmoved = layout.Apply(dlg.Grid());
                    }
                }
                finally
                {
                    if (!accepted) layout.Restore();
                }
                if (unmoved > 0) Info(owner, Strings.T("msg.align.unmoved", unmoved), "matrix.layout.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("matrix.layout.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>Cuts the selected picture or shape into rows and columns of pieces, as one undo step.</summary>
        public void OnMatrixCut(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "matrix.cut.title", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                PowerPoint.Shapes shapes = null;
                if (!isChild && range.Count == 1 && MatrixCut.CanCut(range[1])) shapes = ShapesOf(range[1].Parent);
                if (shapes == null)
                {
                    Info(owner, Strings.T("msg.matrix.cut.unsupported"), "matrix.cut.title");
                    return;
                }
                PowerPoint.Shape shape = range[1];

                int columns, rows;
                using (var dlg = new MatrixForm(MatrixMode.Cut, 1, MatrixCut.HasText(shape) ? Strings.T("matrix.note.text") : null, _settings, owner))
                {
                    if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                    columns = dlg.Columns;
                    rows = dlg.Rows;
                }

                List<PowerPoint.Shape> pieces;
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try
                {
                    StartUndoEntry();
                    MatrixCut.Cut(shapes, shape, columns, rows, out pieces);
                }
                finally { Cursor.Current = old; }

                if (pieces.Count == 0)
                {
                    Info(owner, Strings.T("msg.matrix.cut.none"), "matrix.cut.title");
                    return;
                }
                try
                {
                    // leave the pieces selected: Matrix Layout is the usual next step
                    var indices = new object[pieces.Count];
                    for (int i = 0; i < pieces.Count; i++) indices[i] = pieces[i].ZOrderPosition;
                    shapes.Range(indices).Select(Office.MsoTriState.msoTrue);
                }
                catch { }
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("matrix.cut.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>An area of the slide (left, top, width, height in points) in screen pixels; empty when the view cannot tell.</summary>
        private static Rectangle OnScreen(PowerPoint.DocumentWindow win, double[] area)
        {
            try
            {
                if (area == null) return Rectangle.Empty;
                int left = win.PointsToScreenPixelsX((float)area[0]), top = win.PointsToScreenPixelsY((float)area[1]);
                int right = win.PointsToScreenPixelsX((float)(area[0] + area[2])), bottom = win.PointsToScreenPixelsY((float)(area[1] + area[3]));
                return right > left && bottom > top ? Rectangle.FromLTRB(left, top, right, bottom) : Rectangle.Empty;
            }
            catch { return Rectangle.Empty; }
        }

        /// <summary>The shapes of the slide, layout or master an object is on; null for anything else.</summary>
        private static PowerPoint.Shapes ShapesOf(object parent)
        {
            try
            {
                var slide = parent as PowerPoint.Slide;
                if (slide != null) return slide.Shapes;
                var layout = parent as PowerPoint.CustomLayout;
                if (layout != null) return layout.Shapes;
                var master = parent as PowerPoint.Master;
                if (master != null) return master.Shapes;
            }
            catch { }
            return null;
        }

        // ------------------------------------------------------------ slide size

        /// <summary>Asks for a slide size in centimetres and scales what is on the slides to fit it, as one undo step.</summary>
        public void OnSlideSize(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            PowerPoint.Presentation pres = null;
            try { pres = _app.ActivePresentation; } catch { }
            if (pres == null)
            {
                Info(owner, Strings.T("msg.slim.nowindow"), "size.title");
                return;
            }
            try
            {
                float width, height;
                using (var dlg = new SlideSizeForm(pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight, _settings, owner))
                {
                    if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                    width = dlg.WidthPoints;
                    height = dlg.HeightPoints;
                }
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try
                {
                    StartUndoEntry();
                    SlideResizer.Resize(pres, width, height);
                }
                finally { Cursor.Current = old; }
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.size.failed", ex.Message), Strings.T("size.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------ slim down

        /// <summary>
        /// Opens the "slim down" window on a temporary copy of the active presentation (as it is
        /// now, unsaved changes included). The window compresses that copy and saves the result
        /// under a new name; the open presentation is not touched.
        /// </summary>
        // ------------------------------------------------------------ symbol library

        /// <summary>Office hands over what makes task panes (it asks every add-in that can take it).</summary>
        public void CTPFactoryAvailable(Office.ICTPFactory CTPFactoryInst)
        {
            _ctpFactory = CTPFactoryInst;
        }

        /// <summary>
        /// Shows the symbol library in a task pane on the right of the active window, or hides it when it is showing.
        /// PowerPoint gives each document window its own panes, so each window gets its own library.
        /// </summary>
        public void OnLibrary(Office.IRibbonControl control)
        {
            PowerPoint.DocumentWindow win = null;
            try { win = _app.ActiveWindow; } catch { }
            int key = 0;
            try { if (win != null) key = win.HWND; } catch { }
            Office.CustomTaskPane ctp;
            if (key != 0 && _libraryPanes.TryGetValue(key, out ctp))
            {
                try { ctp.Visible = !ctp.Visible; return; }
                catch { _libraryPanes.Remove(key); }        // its window was closed
            }
            if (win != null && _ctpFactory != null)
            {
                try
                {
                    ctp = _ctpFactory.CreateCTP("PptSelectionExport.SymbolPane", Strings.T("lib.title"), win);
                    var pane = ctp.ContentControl as SymbolPane;
                    if (pane != null)
                    {
                        pane.Insert = InsertSymbol;
                        pane.Settings = _settings;
                        ctp.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                        // the width is in screen pixels: three columns of symbols at any display scaling
                        float scale = 1f;
                        try { scale = Math.Max(1f, GetDpiForWindow(new IntPtr(key)) / 96f); } catch (EntryPointNotFoundException) { }
                        try { ctp.Width = (int)Math.Round(330 * scale); } catch { }
                        ctp.Visible = true;
                        _libraryPanes[key] = ctp;
                        return;
                    }
                    try { ctp.Delete(); } catch { }
                }
                catch (COMException) { }        // the pane's class is not registered (an install from before it): use a window
            }
            ShowLibraryWindow();
        }

        private void ShowLibraryWindow()
        {
            if (_libraryWindow == null || _libraryWindow.IsDisposed)
            {
                Rectangle frame = Rectangle.Empty;
                IWin32Window owner = Owner();
                RECT r;
                if (owner != null && GetWindowRect(owner.Handle, out r)) frame = Rectangle.FromLTRB(r.L, r.T, r.R, r.B);
                _libraryWindow = new SymbolWindow(frame);
                _libraryWindow.Pane.Insert = InsertSymbol;
                _libraryWindow.Pane.Settings = _settings;
                _libraryWindow.Show(owner);
            }
            else if (_libraryWindow.Visible) _libraryWindow.Hide();
            else _libraryWindow.Show();
        }

        /// <summary>Puts a symbol in the middle of the slide in the active window, as one step to undo; returns what went wrong, or null.</summary>
        private string InsertSymbol(Symbol s)
        {
            PowerPoint.DocumentWindow win = null;
            try { win = _app.ActiveWindow; } catch { }
            if (win == null) return Strings.T("lib.err.nowindow");
            PowerPoint.Slide slide = null;
            try { slide = win.View.Slide as PowerPoint.Slide; } catch { }
            if (slide == null) return Strings.T("lib.err.noslide");
            float scale = _settings.SymbolScale, weight = _settings.SymbolWeight;
            PointF at = SymbolInserter.Place(slide, s, scale);
            try { _app.StartNewUndoEntry(); } catch { }
            PowerPoint.Shape shape = SymbolInserter.Draw(slide, s, at.X, at.Y, scale, weight, 0);
            try { shape.Select(Office.MsoTriState.msoTrue); } catch { }
            return null;
        }

        [StructLayout(LayoutKind.Sequential)] private struct RECT { public int L, T, R, B; }
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr h, out RECT r);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr h);

        // ------------------------------------------------------------ about

        /// <summary>About the add-in: its version, and checking for a newer one.</summary>
        public void OnAbout(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            bool closeAndInstall;
            using (var dlg = new AboutForm(false, owner))
            {
                dlg.ShowDialog(owner);
                closeAndInstall = dlg.CloseAndInstall;
            }
            if (closeAndInstall) CloseForUpdate();
        }

        /// <summary>
        /// The update's installer is running and waits for PowerPoint to end: saves every presentation that has a file,
        /// then closes every PowerPoint window as its close button would, so PowerPoint asks about anything never saved
        /// (Cancel there keeps PowerPoint open; the installer keeps waiting). Done once the ribbon's callback has returned.
        /// </summary>
        private void CloseForUpdate()
        {
            var timer = new Timer { Interval = 150 };
            timer.Tick += delegate
            {
                timer.Stop();
                timer.Dispose();
                try
                {
                    foreach (PowerPoint.Presentation p in _app.Presentations)
                    {
                        try
                        {
                            if (p.Saved == Office.MsoTriState.msoTrue || p.ReadOnly == Office.MsoTriState.msoTrue || string.IsNullOrEmpty(p.Path)) continue;
                            p.Save();
                        }
                        catch { }       // PowerPoint asks about it when its window closes
                    }
                }
                catch { }
                foreach (IntPtr frame in Frames()) PostMessage(frame, 0x0010 /* WM_CLOSE */, IntPtr.Zero, IntPtr.Zero);
            };
            timer.Start();
        }

        /// <summary>PowerPoint's own top-level windows (one per document window, and the start screen).</summary>
        private static List<IntPtr> Frames()
        {
            var list = new List<IntPtr>();
            uint me = (uint)Process.GetCurrentProcess().Id;
            EnumWindows(delegate (IntPtr h, IntPtr l)
            {
                uint pid;
                GetWindowThreadProcessId(h, out pid);
                if (pid == me && IsWindowVisible(h))
                {
                    var c = new StringBuilder(64);
                    GetClassName(h, c, c.Capacity);
                    if (c.ToString() == "PPTFrameClass") list.Add(h);
                }
                return true;
            }, IntPtr.Zero);
            return list;
        }

        private delegate bool EnumWindowsProc(IntPtr h, IntPtr l);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumWindowsProc proc, IntPtr l);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] private static extern int GetClassName(IntPtr h, StringBuilder s, int n);
        [DllImport("user32.dll")] private static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);

        public void OnSlim(Office.IRibbonControl control)
        {
            IWin32Window owner = Owner();
            PowerPoint.Presentation pres = null;
            try { pres = _app.ActivePresentation; } catch { }
            if (pres == null)
            {
                Info(owner, Strings.T("msg.slim.nowindow"), "slim.title");
                return;
            }

            string dir = Exporter.NewTempDir();
            try
            {
                // a presentation with macros stays one: as .pptx the copy would lose them
                bool macros = false;
                try { macros = pres.HasVBProject; } catch { }
                string input = Path.Combine(dir, macros ? "input.pptm" : "input.pptx");
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try
                {
                    pres.SaveCopyAs(input, macros ? PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentationMacroEnabled
                                                  : PowerPoint.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
                }
                finally { Cursor.Current = old; }

                string name = Strings.T("name.selection"), original = "", folder = null;
                try { name = Path.GetFileNameWithoutExtension(pres.Name); } catch { }
                foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
                try
                {
                    string p = pres.Path;       // empty for a presentation that was never saved, a URL for one in the cloud
                    if (!string.IsNullOrEmpty(p) && p.IndexOf("://", StringComparison.Ordinal) < 0 && Directory.Exists(p))
                    {
                        folder = p;
                        original = Path.GetFullPath(pres.FullName);
                    }
                }
                catch { }
                if (folder == null)
                    folder = !string.IsNullOrEmpty(_settings.LastDir) && Directory.Exists(_settings.LastDir) ? _settings.LastDir
                           : Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);

                using (var dlg = new SlimForm(input, dir, name, folder, original, _settings, owner)) dlg.ShowDialog(owner);
            }
            catch (InvalidDataException)
            {
                // the copy is not a zip package: PowerPoint encrypts a presentation that has a password to open
                Info(owner, Strings.T("err.cap.copy"), "slim.title");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.slim.failed", ex.Message), Strings.T("slim.title"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally { Exporter.TryDeleteDir(dir); }
        }

        // ------------------------------------------------------------ align

        private static readonly Dictionary<string, AlignCommand> AlignButtons = new Dictionary<string, AlignCommand>
        {
            { "btnAlignLeft", AlignCommand.Left },
            { "btnAlignCenter", AlignCommand.Center },
            { "btnAlignRight", AlignCommand.Right },
            { "btnAlignTop", AlignCommand.Top },
            { "btnAlignMiddle", AlignCommand.Middle },
            { "btnAlignBottom", AlignCommand.Bottom },
            { "btnDistributeH", AlignCommand.DistributeHorizontally },
            { "btnDistributeV", AlignCommand.DistributeVertically },
        };

        public void OnAlign(Office.IRibbonControl control)
        {
            AlignCommand cmd;
            if (AlignButtons.TryGetValue(control.Id, out cmd)) Align(cmd);
        }

        public void OnAlignToObject(Office.IRibbonControl control, bool pressed)
        {
            _settings.AlignToObject = pressed;
            _settings.Save();
        }

        private void Align(AlignCommand cmd)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title.align", "msg.align.nowindow", "msg.align.noselection", out win, out sel, out isChild);
                if (range == null) return;

                PowerPoint.PageSetup page = win.Presentation.PageSetup;
                StartUndoEntry();
                int unmoved;
                AlignResult result = Aligner.Apply(range, cmd, _settings.AlignToObject, page.SlideWidth, page.SlideHeight, out unmoved);
                if (result == AlignResult.NeedThree) Info(owner, Strings.T("msg.align.needthree"), "title.align");
                else if (unmoved > 0) Info(owner, Strings.T("msg.align.unmoved", unmoved), "title.align");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.align.failed", ex.Message), Strings.T("title.align"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ------------------------------------------------------------ rotate / flip, merge shapes

        private static readonly Dictionary<string, TransformCommand> TransformButtons = new Dictionary<string, TransformCommand>
        {
            { "btnRotateLeft", TransformCommand.RotateLeft },
            { "btnRotateRight", TransformCommand.RotateRight },
            { "btnFlipH", TransformCommand.FlipHorizontal },
            { "btnFlipV", TransformCommand.FlipVertical },
        };

        private static readonly Dictionary<string, MergeCommand> MergeButtons = new Dictionary<string, MergeCommand>
        {
            { "btnUnion", MergeCommand.Union },
            { "btnCombine", MergeCommand.Combine },
            { "btnSubtract", MergeCommand.Subtract },
            { "btnFragment", MergeCommand.Fragment },
        };

        public void OnTransform(Office.IRibbonControl control)
        {
            TransformCommand cmd;
            if (!TransformButtons.TryGetValue(control.Id, out cmd)) return;
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title.rotate", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                StartUndoEntry();
                ShapeTools.Transform(range, cmd);
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("title.rotate"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static readonly Dictionary<string, OrderCommand> OrderButtons = new Dictionary<string, OrderCommand>
        {
            { "btnBringToFront", OrderCommand.BringToFront },
            { "btnBringForward", OrderCommand.BringForward },
            { "btnSendToBack", OrderCommand.SendToBack },
            { "btnSendBackward", OrderCommand.SendBackward },
        };

        /// <summary>Stacking order: to front, to back, one step forward, one step backward.</summary>
        public void OnOrder(Office.IRibbonControl control)
        {
            OrderCommand cmd;
            if (!OrderButtons.TryGetValue(control.Id, out cmd)) return;
            IWin32Window owner = Owner();
            bool isChild = false;
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title.order", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                StartUndoEntry();
                // The object model cannot reorder shapes inside a group; PowerPoint's own command can.
                if (isChild) _app.CommandBars.ExecuteMso(ShapeTools.OrderMso(cmd));
                else ShapeTools.Order(range, cmd);
            }
            catch (Exception ex)
            {
                string text = isChild ? Strings.T("msg.order.child") : Strings.T("msg.shape.failed", ex.Message);
                MessageBox.Show(owner, text, Strings.T("title.order"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        public void OnMerge(Office.IRibbonControl control)
        {
            MergeCommand cmd;
            if (!MergeButtons.TryGetValue(control.Id, out cmd)) return;
            IWin32Window owner = Owner();
            MergeResult result;
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title.merge", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return;
                PowerPoint.Shapes shapes = null;
                try { shapes = sel.SlideRange[1].Shapes; } catch { }      // not on a slide (a master, say): the result is not selected
                StartUndoEntry();
                result = ShapeTools.Merge(range, isChild, cmd, shapes);
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.merge.failed", ex.Message), Strings.T("title.merge"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (result == MergeResult.NeedTwo) Info(owner, Strings.T("msg.merge.needtwo"), "title.merge");
            else if (result == MergeResult.Grouped) Info(owner, Strings.T("msg.merge.grouped"), "title.merge");
        }

        // ------------------------------------------------------------ shape style: fill, outline, weight, dashes

        private const int ColorCellSize = 18, LineItemWidth = 96, LineItemHeight = 18;   // as in Ribbon.xml

        /// <summary>The colour grid of the fill and outline lists: the picker's palette, then the colours used recently.</summary>
        private List<Color> StyleColors()
        {
            var list = new List<Color>();
            foreach (string hex in ColorPickerForm.Palette)
            {
                Color c;
                if (Settings.TryParseHex(hex, out c)) list.Add(c);
            }
            foreach (Color recent in _settings.RecentColors)
            {
                bool known = false;
                foreach (Color c in list) if (c.ToArgb() == Color.FromArgb(255, recent).ToArgb()) { known = true; break; }
                if (!known) list.Add(Color.FromArgb(255, recent));
            }
            return list;
        }

        public int GetColorCount(Office.IRibbonControl control) { return StyleColors().Count; }

        public string GetColorId(Office.IRibbonControl control, int index) { return control.Id + "Color" + index; }

        public object GetColorImage(Office.IRibbonControl control, int index)
        {
            try
            {
                List<Color> colors = StyleColors();
                if (index < 0 || index >= colors.Count) return null;
                using (Bitmap bmp = Icons.ColorCell(colors[index], ColorCellSize)) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public string GetColorTip(Office.IRibbonControl control, int index)
        {
            List<Color> colors = StyleColors();
            return index >= 0 && index < colors.Count ? "#" + Settings.ToHex(colors[index]) : "";
        }

        /// <summary>What a colour list colours: shape fills, outlines and lines, or text.</summary>
        private enum ColorTarget { Fill, Outline, Text }

        private static ColorTarget TargetOf(string controlId)
        {
            if (controlId.StartsWith("galOutline", StringComparison.Ordinal) || controlId.StartsWith("btnOutline", StringComparison.Ordinal)) return ColorTarget.Outline;
            if (controlId.StartsWith("galText", StringComparison.Ordinal) || controlId.StartsWith("btnText", StringComparison.Ordinal)) return ColorTarget.Text;
            return ColorTarget.Fill;
        }

        /// <summary>Marks the colour the button applied last, when it is in the grid.</summary>
        public int GetColorIndex(Office.IRibbonControl control)
        {
            ColorTarget target = TargetOf(control.Id);
            if ((target == ColorTarget.Outline && _settings.OutlineNone) || (target == ColorTarget.Fill && _settings.FillNone)) return -1;
            Color last = target == ColorTarget.Outline ? _settings.OutlineColor : target == ColorTarget.Text ? _settings.TextColor : _settings.FillColor;
            int argb = Color.FromArgb(255, last).ToArgb();
            List<Color> colors = StyleColors();
            for (int i = 0; i < colors.Count; i++) if (colors[i].ToArgb() == argb) return i;
            return -1;
        }

        public void OnColorPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            List<Color> colors = StyleColors();
            if (selectedIndex < 0 || selectedIndex >= colors.Count) return;
            ApplyColor(TargetOf(control.Id), colors[selectedIndex]);
        }

        /// <summary>The buttons under the lists: no fill / no outline, more colours, the eyedropper, more weights.</summary>
        public void OnStyleButton(Office.IRibbonControl control)
        {
            switch (control.Id)
            {
                case "btnFillNone": ApplyColor(ColorTarget.Fill, null); break;
                case "btnOutlineNone": ApplyColor(ColorTarget.Outline, null); break;
                case "btnFillMore":
                case "btnOutlineMore":
                case "btnTextMore": PickStyleColor(TargetOf(control.Id)); break;
                case "btnFillPick":
                case "btnOutlinePick":
                case "btnTextPick":
                    ColorTarget target = TargetOf(control.Id);
                    // a moment later, once the menu has closed: the screen is taken as it is then
                    Eyedropper.PickLater(Owner, picked =>
                    {
                        _settings.AddRecent(picked);
                        ApplyColor(target, picked);
                    });
                    break;
                case "btnWeightMore":
                    IWin32Window owner = Owner();
                    using (var dlg = new NumberForm(Strings.T("weight.title"), Strings.T("weight.caption"), Strings.T("weight.hint"),
                                                    StyleTools.MinWeight, StyleTools.MaxWeight, 0.25f, _settings.OutlineWeight, owner))
                    {
                        if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                        ApplyWeight((float)Math.Round(dlg.Value, 2));
                    }
                    break;
            }
        }

        private void PickStyleColor(ColorTarget target)
        {
            IWin32Window owner = Owner();
            Color current = target == ColorTarget.Outline ? _settings.OutlineColor : target == ColorTarget.Text ? _settings.TextColor : _settings.FillColor;
            string title = Strings.T(target == ColorTarget.Outline ? "picker.outline" : target == ColorTarget.Text ? "picker.text" : "picker.fill");
            using (var dlg = new ColorPickerForm(current, _settings.RecentColors, owner, title))
            {
                if (dlg.ShowDialog(owner) != DialogResult.OK) return;
                _settings.AddRecent(dlg.SelectedColor);
                ApplyColor(target, dlg.SelectedColor);
            }
        }

        /// <param name="color">Null = no fill / no outline.</param>
        private void ApplyColor(ColorTarget target, Color? color)
        {
            // the button remembers a colour only once it has really been applied
            bool done;
            if (target == ColorTarget.Text) done = color.HasValue && ApplyTextColor(color.Value);
            else done = ApplyStyle(range => target == ColorTarget.Outline ? StyleTools.SetOutlineColor(range, color) : StyleTools.SetFill(range, color));
            if (done)
            {
                switch (target)
                {
                    case ColorTarget.Outline:
                        _settings.OutlineNone = !color.HasValue;
                        if (color.HasValue) _settings.OutlineColor = Color.FromArgb(255, color.Value);
                        break;
                    case ColorTarget.Fill:
                        _settings.FillNone = !color.HasValue;
                        if (color.HasValue) _settings.FillColor = Color.FromArgb(255, color.Value);
                        break;
                    default:
                        _settings.TextColor = Color.FromArgb(255, color.Value);
                        break;
                }
            }
            _settings.Save();
            RefreshStyle("galFill", "galOutline", "galText", "grpText");      // all: the recent colours are shared; the Text group shows its colour when folded
        }

        /// <summary>Colours the selected text (or all text of the selected shapes) as one undo step; false when nothing was coloured.</summary>
        private bool ApplyTextColor(Color color)
        {
            IWin32Window owner = Owner();
            try
            {
                TextSelection.Target target;
                PowerPoint.Selection selection = FontSelection(owner, "title.style", out target);
                if (selection == null) return false;
                if (TextColorTools.TryApply(selection, color, StartUndoEntry)) return true;
                OpenFontDialog();
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("title.style"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            return false;
        }

        public int GetWeightCount(Office.IRibbonControl control) { return StyleTools.Weights.Length; }
        public string GetWeightId(Office.IRibbonControl control, int index) { return "weight" + index; }
        public string GetWeightLabel(Office.IRibbonControl control, int index) { return StyleTools.FormatWeight(StyleTools.Weights[index]); }

        public object GetWeightImage(Office.IRibbonControl control, int index)
        {
            try
            {
                using (Bitmap bmp = Icons.LinePreview(LineItemWidth, LineItemHeight, StyleTools.Weights[index], DashKind.Solid)) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public int GetWeightIndex(Office.IRibbonControl control)
        {
            for (int i = 0; i < StyleTools.Weights.Length; i++)
                if (Math.Abs(StyleTools.Weights[i] - _settings.OutlineWeight) < 0.005f) return i;
            return -1;
        }

        public void OnWeightPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex >= 0 && selectedIndex < StyleTools.Weights.Length) ApplyWeight(StyleTools.Weights[selectedIndex]);
        }

        private void ApplyWeight(float points)
        {
            if (ApplyStyle(range => StyleTools.SetWeight(range, points)))
            {
                _settings.OutlineWeight = points;
                _settings.Save();
            }
            RefreshStyle("galWeight");
        }

        private static readonly string[] DashKeys =
        {
            "dash.solid", "dash.rounddot", "dash.squaredot", "dash.dash", "dash.dashdot", "dash.longdash", "dash.longdashdot", "dash.longdashdotdot"
        };

        public int GetDashCount(Office.IRibbonControl control) { return StyleTools.Dashes.Length; }
        public string GetDashId(Office.IRibbonControl control, int index) { return "dash" + index; }
        public string GetDashLabel(Office.IRibbonControl control, int index) { return Strings.T(DashKeys[index]); }
        public int GetDashIndex(Office.IRibbonControl control) { return _settings.OutlineDash; }

        public object GetDashImage(Office.IRibbonControl control, int index)
        {
            try
            {
                using (Bitmap bmp = Icons.LinePreview(LineItemWidth, LineItemHeight, 1.5f, StyleTools.Dashes[index])) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public void OnDashPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex < 0 || selectedIndex >= StyleTools.Dashes.Length) return;
            DashKind dash = StyleTools.Dashes[selectedIndex];
            if (ApplyStyle(range => StyleTools.SetDash(range, dash)))
            {
                _settings.OutlineDash = selectedIndex;
                _settings.Save();
            }
            RefreshStyle("galDash");
        }

        private static readonly string[] CapKeys = { "cap.square", "cap.round", "cap.flat" };

        public int GetCapCount(Office.IRibbonControl control) { return LineCaps.Caps.Length; }
        public string GetCapId(Office.IRibbonControl control, int index) { return "cap" + index; }
        public string GetCapLabel(Office.IRibbonControl control, int index) { return Strings.T(CapKeys[index]); }
        public int GetCapIndex(Office.IRibbonControl control) { return _settings.OutlineCap; }

        public object GetCapImage(Office.IRibbonControl control, int index)
        {
            try
            {
                using (Bitmap bmp = Icons.CapPreview(LineItemWidth, LineItemHeight, LineCaps.Caps[index])) return Icons.ToPictureDisp(bmp);
            }
            catch { return null; }
        }

        public void OnCapPicked(Office.IRibbonControl control, string selectedId, int selectedIndex)
        {
            if (selectedIndex < 0 || selectedIndex >= LineCaps.Caps.Length) return;
            CapKind cap = LineCaps.Caps[selectedIndex];
            bool applied = ApplyStyle(range =>
            {
                // it works through a temporary copy of the presentation, which takes a moment for a large file
                Cursor old = Cursor.Current;
                Cursor.Current = Cursors.WaitCursor;
                try { return LineCaps.SetCap(_app, range, cap); }
                finally { Cursor.Current = old; }
            });
            if (applied)
            {
                _settings.OutlineCap = selectedIndex;
                _settings.Save();
            }
            RefreshStyle("galCap");
        }

        /// <summary>
        /// Applies one style setting to the selected shapes, as a single undo step.
        /// False (after telling the user why) when nothing was changed.
        /// </summary>
        private bool ApplyStyle(Func<PowerPoint.ShapeRange, int> change)
        {
            IWin32Window owner = Owner();
            try
            {
                PowerPoint.DocumentWindow win;
                PowerPoint.Selection sel;
                bool isChild;
                PowerPoint.ShapeRange range = SelectedShapes(owner, "title.style", "msg.shape.nowindow", "msg.shape.noselection", out win, out sel, out isChild);
                if (range == null) return false;
                StartUndoEntry();
                if (change(range) > 0) return true;
                Info(owner, Strings.T("msg.style.none"), "title.style");
            }
            catch (StyleNotice notice)
            {
                Info(owner, notice.Message, "title.style");
            }
            catch (Exception ex)
            {
                MessageBox.Show(owner, Strings.T("msg.shape.failed", ex.Message), Strings.T("title.style"), MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            return false;
        }

        private void RefreshStyle(params string[] controlIds)
        {
            if (_ribbon == null) return;
            foreach (string id in controlIds)
            {
                try { _ribbon.InvalidateControl(id); } catch { }
            }
        }

        // ------------------------------------------------------------ helpers

        /// <summary>So that one Undo takes back the whole command, and nothing the user did before it.</summary>
        private void StartUndoEntry()
        {
            try { _app.StartNewUndoEntry(); } catch { }
        }

        /// <summary>
        /// The shapes selected in the active window (or inside a group, when the selection is there),
        /// in the order they were selected. Null, after telling the user what to do, when there are none.
        /// </summary>
        private PowerPoint.ShapeRange SelectedShapes(IWin32Window owner, string titleKey, string noWindowKey, string noSelectionKey,
                                                     out PowerPoint.DocumentWindow win, out PowerPoint.Selection sel, out bool isChild)
        {
            sel = null;
            isChild = false;
            try { win = _app.ActiveWindow; }
            catch { win = null; }
            if (win == null)
            {
                Info(owner, Strings.T(noWindowKey), titleKey);
                return null;
            }

            sel = win.Selection;
            PowerPoint.PpSelectionType type = sel.Type;
            if (type != PowerPoint.PpSelectionType.ppSelectionShapes && type != PowerPoint.PpSelectionType.ppSelectionText)
            {
                Info(owner, Strings.T(noSelectionKey), titleKey);
                return null;
            }

            try { isChild = sel.HasChildShapeRange; } catch { }
            PowerPoint.ShapeRange range = isChild ? sel.ChildShapeRange : sel.ShapeRange;
            if (range.Count == 0)
            {
                Info(owner, Strings.T(noSelectionKey), titleKey);
                return null;
            }
            return range;
        }

        private static void Info(IWin32Window owner, string text, string titleKey = "title")
        {
            MessageBox.Show(owner, text, Strings.T(titleKey), MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private IWin32Window Owner()
        {
            try { return new WindowHandle(new IntPtr(_app.HWND)); }
            catch { return null; }
        }

        private sealed class WindowHandle : IWin32Window
        {
            private readonly IntPtr _h;
            public WindowHandle(IntPtr h) { _h = h; }
            public IntPtr Handle { get { return _h; } }
        }
    }
}
