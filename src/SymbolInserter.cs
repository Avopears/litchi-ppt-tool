using System;
using System.Collections.Generic;
using System.Drawing;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PptSelectionExport
{
    /// <summary>
    /// Puts a symbol on a slide as ordinary PowerPoint shapes, grouped: lines and freeforms, circles, arrows with
    /// PowerPoint's own arrowheads, text boxes. Everything can be recoloured, resized, ungrouped and edited point by point,
    /// and exports as vector graphics. One Ctrl+Z takes it away again.
    /// </summary>
    internal static class SymbolInserter
    {
        public const string Tag = "LITCHISYMBOL";
        private const Office.MsoTriState T = Office.MsoTriState.msoTrue, F = Office.MsoTriState.msoFalse;

        /// <summary>
        /// Draws <paramref name="s"/> on <paramref name="slide"/>, <paramref name="scale"/> times its own size (1 = a two-terminal
        /// part 60 pt long), with lines <paramref name="weight"/> pt wide in <paramref name="rgb"/> (0xBBGGRR), its top left
        /// corner at (left, top). Returns the group (or the one shape).
        /// </summary>
        public static PowerPoint.Shape Draw(PowerPoint.Slide slide, Symbol s, float left, float top, float scale, float weight, int rgb)
        {
            RectangleF b = s.Bounds;
            float ox = left - b.X * scale, oy = top - b.Y * scale;
            Func<PointF, PointF> at = delegate (PointF p) { return new PointF(ox + p.X * scale, oy + p.Y * scale); };
            PowerPoint.Shapes shapes = slide.Shapes;
            var made = new List<PowerPoint.Shape>();
            foreach (SymbolPart p in s.Parts)
            {
                switch (p.Kind)
                {
                    case PartKind.Stroke:
                    case PartKind.Fill:
                        foreach (Figure f in p.Figures)
                        {
                            PowerPoint.Shape sh = f.IsStraightLine ? Line(shapes, at(f.Start), at(f.End)) : Freeform(shapes, f, at);
                            if (p.Kind == PartKind.Fill) Style(sh, weight * 0.5f, rgb, true);
                            else Style(sh, weight, rgb, false);
                            made.Add(sh);
                        }
                        break;
                    case PartKind.Circle:
                    case PartKind.Dot:
                    {
                        PointF c = at(p.A);
                        float r = p.R * scale;
                        PowerPoint.Shape sh = shapes.AddShape(Office.MsoAutoShapeType.msoShapeOval, c.X - r, c.Y - r, 2 * r, 2 * r);
                        if (p.Kind == PartKind.Dot) { Style(sh, weight, rgb, true); sh.Line.Visible = F; }
                        else Style(sh, weight, rgb, false);
                        made.Add(sh);
                        break;
                    }
                    case PartKind.Arrow:
                    {
                        PowerPoint.Shape sh = Line(shapes, at(p.A), at(p.B));
                        Style(sh, weight, rgb, false);
                        sh.Line.EndArrowheadStyle = Office.MsoArrowheadStyle.msoArrowheadTriangle;
                        sh.Line.EndArrowheadLength = Office.MsoArrowheadLength.msoArrowheadLengthMedium;
                        sh.Line.EndArrowheadWidth = Office.MsoArrowheadWidth.msoArrowheadWidthMedium;
                        made.Add(sh);
                        break;
                    }
                    case PartKind.Text:
                        made.Add(Text(shapes, p, at(p.A), scale, rgb));
                        break;
                }
            }
            PowerPoint.Shape result;
            if (made.Count == 1) result = made[0];
            else
            {
                var names = new string[made.Count];
                for (int i = 0; i < made.Count; i++) names[i] = made[i].Name;
                result = shapes.Range(names).Group();
            }
            try { result.Name = s.Name; } catch { }
            try { result.Tags.Add(Tag, s.Id); } catch { }
            return result;
        }

        /// <summary>
        /// Where a new symbol goes: the middle of the slide; a little lower right each time when the last one is still
        /// there, so that symbols put in one after another do not hide each other.
        /// </summary>
        public static PointF Place(PowerPoint.Slide slide, Symbol s, float scale)
        {
            var pres = (PowerPoint.Presentation)slide.Parent;
            RectangleF b = s.Bounds;
            float w = b.Width * scale, h = b.Height * scale;
            float left = (pres.PageSetup.SlideWidth - w) / 2, top = (pres.PageSetup.SlideHeight - h) / 2;
            var taken = new List<PointF>();
            foreach (PowerPoint.Shape sh in slide.Shapes)
            {
                try { if (sh.Tags[Tag] != "") taken.Add(new PointF(sh.Left + sh.Width / 2, sh.Top + sh.Height / 2)); }
                catch { }
            }
            for (int i = 0; i < 30; i++)
            {
                bool free = true;
                foreach (PointF c in taken)
                    if (Math.Abs(c.X - (left + w / 2)) < 2 && Math.Abs(c.Y - (top + h / 2)) < 2) { free = false; break; }
                if (free) break;
                left += 14; top += 14;
            }
            return new PointF(left, top);
        }

        private static PowerPoint.Shape Line(PowerPoint.Shapes shapes, PointF a, PointF b)
        {
            return shapes.AddLine(a.X, a.Y, b.X, b.Y);
        }

        private static PowerPoint.Shape Freeform(PowerPoint.Shapes shapes, Figure f, Func<PointF, PointF> at)
        {
            PointF start = at(f.Start);
            PowerPoint.FreeformBuilder fb = shapes.BuildFreeform(Office.MsoEditingType.msoEditingCorner, start.X, start.Y);
            foreach (Segment s in f.Segments)
            {
                PointF to = at(s.To);
                if (s.Curve)
                {
                    PointF c1 = at(s.C1), c2 = at(s.C2);
                    fb.AddNodes(Office.MsoSegmentType.msoSegmentCurve, Office.MsoEditingType.msoEditingCorner, c1.X, c1.Y, c2.X, c2.Y, to.X, to.Y);
                }
                else fb.AddNodes(Office.MsoSegmentType.msoSegmentLine, Office.MsoEditingType.msoEditingAuto, to.X, to.Y);
            }
            return fb.ConvertToShape();
        }

        private static PowerPoint.Shape Text(PowerPoint.Shapes shapes, SymbolPart p, PointF c, float scale, int rgb)
        {
            SizeF size = Symbol.TextSize(p);
            float w = size.Width * scale, h = size.Height * scale;
            PowerPoint.Shape sh = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, c.X - w / 2, c.Y - h / 2, w, h);
            PowerPoint.TextFrame tf = sh.TextFrame;
            tf.MarginLeft = 0; tf.MarginRight = 0; tf.MarginTop = 0; tf.MarginBottom = 0;
            tf.WordWrap = F;
            tf.AutoSize = PowerPoint.PpAutoSize.ppAutoSizeNone;
            tf.VerticalAnchor = Office.MsoVerticalAnchor.msoAnchorMiddle;
            PowerPoint.TextRange tr = tf.TextRange;
            tr.Text = p.Text;
            tr.Font.Name = SymbolArt.TextFont;
            tr.Font.Size = p.R * scale;
            tr.Font.Bold = F;
            tr.Font.Italic = F;
            tr.Font.Color.RGB = rgb;
            tr.ParagraphFormat.Alignment = PowerPoint.PpParagraphAlignment.ppAlignCenter;
            tr.ParagraphFormat.SpaceBefore = 0;
            tr.ParagraphFormat.SpaceAfter = 0;
            // the theme's text box may have grown it: back to the box worked out
            sh.Left = c.X - w / 2; sh.Top = c.Y - h / 2; sh.Width = w; sh.Height = h;
            try { sh.Fill.Visible = F; sh.Line.Visible = F; } catch { }
            return sh;
        }

        /// <summary>A plain line or outline in the colour asked for, whatever the theme would give a new shape.</summary>
        private static void Style(PowerPoint.Shape sh, float weight, int rgb, bool filled)
        {
            try { sh.Shadow.Visible = F; } catch { }
            PowerPoint.LineFormat line = sh.Line;
            line.Visible = T;
            line.ForeColor.RGB = rgb;
            line.Weight = weight;
            line.DashStyle = Office.MsoLineDashStyle.msoLineSolid;
            try
            {
                if (filled)
                {
                    sh.Fill.Visible = T;
                    sh.Fill.Solid();
                    sh.Fill.ForeColor.RGB = rgb;
                    sh.Fill.Transparency = 0;
                }
                else sh.Fill.Visible = F;
            }
            catch { }       // a line has no fill to speak of
        }
    }
}
